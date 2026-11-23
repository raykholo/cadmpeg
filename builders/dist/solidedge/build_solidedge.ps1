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
    Public Const BuilderVersion As String = "2026.11.23.1"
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

    Private contourNote As String = ""
    Private Function InvokeTyped(ByVal owner As Object, ByVal typeName As String, ByVal member As String, ByVal values As Object()) As Object
984: Dim method As System.Reflection.MethodInfo = ApiType(typeName).GetMethod(member)
985: If method Is Nothing Then Throw New Exception("Installed " & typeName & "." & member & " signature missing")
986: If method.GetParameters().Length <> values.Length Then Throw New Exception(typeName & "." & member & " has " & CStr(method.GetParameters().Length) & " parameters; expected " & CStr(values.Length))
987: Return method.Invoke(owner, BindFlangeArguments(method, values))
    End Function
    ' Contour flange as the first feature. The L profile is the outer face when the thickness goes to the inside of the
    ' corner and the inner face when it goes to the outside; both cross sections are computed here from the legs, the
    ' bend radius and the thickness, and the measured volume and bounds must equal one of them. Real z87 run
    ' (2026-11-22): thickness inside gave 6171.327 mm3 and bounds x 0..50, z 0..30; outside 6491.327 and z -2..30, x to 52.
    Private Sub CheckContourBase(ByVal doc As Object, ByVal model As Object, ByVal legA As Double, ByVal legB As Double, ByVal width As Double, ByVal thickness As Double, ByVal radius As Double)
        stepName="contour flange geometry"
995: Dim measured As Double=ExactVolume(model.Body)
996: Dim bend As Double=(Math.PI/2)*(radius+thickness/2)
997: Dim inside As Double=width*thickness*((legA-radius-thickness)+(legB-radius-thickness)+bend)
998: Dim outside As Double=width*thickness*((legA-radius)+(legB-radius)+bend)
999: Dim low(2),high(2) As Double:model.Body.GetExactRange(low,high)
1000: Dim insideBox As Boolean=Math.Abs(low(2))<0.0000001 AndAlso Math.Abs(high(0)-legA)<0.0000001
1001: Dim outsideBox As Boolean=Math.Abs(low(2)+thickness)<0.0000001 AndAlso Math.Abs(high(0)-legA-thickness)<0.0000001
1002: If insideBox AndAlso Math.Abs(measured-inside)<=inside*0.0001 Then
            contourNote="thickness inside the corner"
        ElseIf outsideBox AndAlso Math.Abs(measured-outside)<=outside*0.0001 Then
            contourNote="thickness outside the corner"
        Else
1007: Throw New Exception("Contour flange volume " & CStr(measured*1000000000.0) & " mm3 matches neither side of the L: inside " & CStr(inside*1000000000.0) & ", outside " & CStr(outside*1000000000.0))
        End If
1009: If Math.Abs(high(1)-low(1)-width)>0.0000001 Then Throw New Exception("Contour flange width " & CStr((high(1)-low(1))*1000) & " mm; expected " & CStr(width*1000))
        LogMessage("Contour flange: " & contourNote)
    End Sub
    ' The flange's bend: the first of its two cylindrical faces (inner and outer). Unbends.Add takes one bend face and
    ' unfolds the whole bend (real run: S11a volume 15390.619, flat y to 76.953).
    Private Function BendFace(ByVal model As Object) As Object
        stepName="bend face lookup"
1016: Dim found As New List(Of Object)()
1017: Dim faces As Object=model.Body.Faces(ApiConstant("FeatureTopologyQueryTypeConstants","igQueryAll"))
        For i As Integer=1 To CInt(faces.Count)
1019: Dim face As Object=faces.Item(i)
1020: If IsBendFace(face) Then found.Add(face)
        Next
1022: If found.Count<>2 Then Throw New Exception("Expected the inner and outer bend face of one bend; found " & CStr(found.Count))
1023: Return found(0)
    End Function
    Private Function IsBendFace(ByVal face As Object) As Boolean
1026: Dim low(2),high(2) As Double
1027: face.GetRange(low,high)
1028: Dim spans As Integer=0
        For k As Integer=0 To 2
1030: If high(k)-low(k)>0.0000001 Then spans+=1
        Next
        ' a planar face of this part is flat in one axis; a bend face is curved in two
1033: Dim a1 As Double=high(1)-low(1),a2 As Double=high(2)-low(2),a0 As Double=high(0)-low(0)
1034: Return spans=3 OrElse (spans=2 AndAlso a0>0.0000001 AndAlso a1>0.0000001 AndAlso a2>0.0000001)
    End Function

    Private Function ParametricPlate(ByVal doc As Object, ByVal name As String, ByVal width As Double, ByVal height As Double, ByVal distance As Double, ByVal expression As String) As Object
        stepName="Variables.Add/plate_w"
1039: Dim variable As Object=doc.Variables.Add(name,width.ToString("R",Globalization.CultureInfo.InvariantCulture) & " mm",1)
1040: Dim profile As Object=doc.ProfileSets.Add().Profiles.Add(BasePlane(doc,"XY"))
1041: Dim points As Double(,)={{-width/2000,-height/2000},{width/2000,-height/2000},{width/2000,height/2000},{-width/2000,height/2000}}
1042: Dim lines(3) As Object
        For i As Integer=0 To 3
1044: Dim j As Integer=(i+1) Mod 4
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
1056: Dim dimension As Object=profile.Dimensions.AddLength(lines(0))
        dimension.Value=width/1000
        dimension.Formula=name
1059: If CInt(profile.End(1))<>0 Then Throw New Exception("Parametric rectangle invalid")
1060: Dim profiles As Array=TypedArray("Profile",New Object(){profile})
1061: Dim model As Object=doc.Models.AddFiniteExtrudedProtrusion(1,profiles,PlaneSide(profile.Plane,2,2),distance/1000)
        stepName="depth variable query"
1063: Dim variables As Object=doc.Variables.Query("*")
1064: Dim bound As Integer=0
        For i As Integer=1 To CInt(variables.Count)
1066: Dim candidate As Object=variables.Item(i)
            Try
1068: Dim variableName As String=CStr(doc.Variables.GetName(candidate))
1069: If variableName<>name AndAlso Math.Abs(CDbl(candidate.Value)-distance/1000)<0.000000001 Then
1070: candidate.Formula=expression
1071: If CStr(candidate.Formula).Replace(" ","").ToLowerInvariant()<>expression.Replace(" ","").ToLowerInvariant() Then Throw New Exception("Depth formula did not persist")
                    bound+=1
                End If
            Catch ex As System.MissingMemberException
                ' Query can include non-numeric table rows; those cannot be depth dimensions.
            End Try
        Next
1078: If bound<>1 Then Throw New Exception("Depth expression expected one dimension; bound " & bound)
1079: If Math.Abs(CDbl(variable.Value)-width/1000)>0.000000001 OrElse CStr(dimension.Formula).ToLowerInvariant()<>name.ToLowerInvariant() Then Throw New Exception("Native width parameter binding differs from recipe")
1080: Return model
    End Function

    Private Sub FlangeRelief(ByVal feature As Object, ByVal relief As String, ByVal width As Double, ByVal depth As Double)
1084: If relief<>"default" Then
1085: Dim value As Integer=ApiConstant("FlangeFeatureConstants",If(relief="round","seFlangeBendReliefRound","seFlangeBendReliefSquare"))
            stepName="FlangeRelief/Type"
            feature.BendReliefType=value
1088: If CInt(feature.BendReliefType)<>value Then Throw New Exception("Flange relief type did not persist")
        End If
1090: If width>=0 Then
            stepName="FlangeRelief/UseGlobalWidth"
            feature.UseGlobalBendReliefWidth=False
            stepName="FlangeRelief/Width"
            feature.BendReliefWidth=width
1095: If Math.Abs(CDbl(feature.BendReliefWidth)-width)>0.00000001 Then Throw New Exception("Flange relief width did not persist")
        End If
1097: If depth>=0 Then
            feature.UseGlobalBendReliefDepth=False
            stepName="FlangeRelief/Depth"
            feature.BendReliefDepth=depth
1101: If Math.Abs(CDbl(feature.BendReliefDepth)-depth)>0.00000001 Then Throw New Exception("Flange relief depth did not persist")
        End If
1103: If CInt(feature.Status)<>ApiConstant("FeatureStatusConstants","igFeatureOK") Then Throw New Exception("Flange relief edit left unhealthy feature Status=" & feature.Status)
    End Sub

    Private Sub ApplyAppearance(ByVal doc As Object, ByVal target As Object, ByVal color As String, ByVal kind As String)
        stepName="FaceStyles.Add"
1108: Dim parent As String = ""
1109: Dim style As Object=Nothing
        Try
            style=doc.FaceStyles.Item("FixtureBuilderSE_" & color)
        Catch ex As Exception
            style=doc.FaceStyles.Add("FixtureBuilderSE_" & color,parent)
        End Try
1115: Dim red As Single = If(color = "red", CSng(1), CSng(0)), blue As Single = If(color = "blue", CSng(1), CSng(0))
1116: Dim green As Single = If(color = "green", CSng(1), CSng(0))
        stepName="FaceStyle.SetDiffuse"
        style.SetDiffuse(red, green, blue)
        stepName="ApplyAppearance/" & kind
1120: If kind = "model" Then
            ApiType("Body").GetProperty("Style").SetValue(target.Body, style, Nothing)
        ElseIf kind = "occurrence" Then
            ApiType("Occurrence").GetProperty("FaceStyle").SetValue(target, style, Nothing)
        Else
            ApiType("Face").GetProperty("Style").SetValue(target, style, Nothing)
        End If
1127: Dim assigned As Object
1128: If kind="model" Then
            assigned=ApiType("Body").GetProperty("Style").GetValue(target.Body,Nothing)
        ElseIf kind="occurrence" Then
            assigned=ApiType("Occurrence").GetProperty("FaceStyle").GetValue(target,Nothing)
        Else
            assigned=ApiType("Face").GetProperty("Style").GetValue(target,Nothing)
        End If
1135: Dim r, g, b As Single
        assigned.GetDiffuse(r,g,b)
1137: If Math.Abs(r-red) > 0.00001 OrElse Math.Abs(g-green) > 0.00001 OrElse Math.Abs(b-blue) > 0.00001 Then Throw New Exception("Appearance did not retain requested RGB")
    End Sub

    Private Function Dependency(ByVal id As String) As String
        Try
1142: Dim filename As String = Path.Combine(RunFolder, id & ".par")
1143: If Not File.Exists(filename) Then Throw New Exception("Missing successful native dependency " & id)
1144: Return filename
        Catch ex As Exception
1146: If Not ex.Data.Contains("FixtureLine") Then ex.Data("FixtureLine") = Erl()
            Throw
        End Try
    End Function
    Private Sub ClearInitialRelations(ByVal occurrence As Object)
        Try
        ' Newly inserted occurrence has no user relations; remove automatic ground.
        For i As Integer = occurrence.Relations3d.Count To 1 Step -1
1154: occurrence.Relations3d.Item(i).Delete()
        Next
        Catch ex As Exception
1157: If Not ex.Data.Contains("FixtureLine") Then ex.Data("FixtureLine") = Erl()
            Throw
        End Try
    End Sub
    Private Function SafeError(ByVal ex As Exception) As String
        While ex.InnerException IsNot Nothing
            ex = ex.InnerException
        End While
1165: Dim message As String = ex.Message
        message = System.Text.RegularExpressions.Regex.Replace(message, "(?i)[A-Z]:\\[^\r\n""<>|]*|\\\\[^\r\n""<>|]+", "<path>")
        message = System.Text.RegularExpressions.Regex.Replace(message, "/(?:[^\s/]+/)+[^\s]*", "<path>")
        For Each value As String In New String() {Environment.UserName, Environment.MachineName}
1169: If value.Length > 0 Then message = System.Text.RegularExpressions.Regex.Replace(message, "(?i)\b" & System.Text.RegularExpressions.Regex.Escape(value) & "\b", "<private>")
        Next
1171: Return message
    End Function

    Private Sub BlankProperties(ByVal doc As Object)
1175: Dim sets As Object = doc.Properties
1176: Dim summary As Object = doc.SummaryInfo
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
1191: If prop Is Nothing Then Continue For
                Try
1193: Dim key As String = CStr(prop.Name).Replace(" ", "").Replace("-", "").ToLowerInvariant()
1194: If New List(Of String)(New String() {"author", "company", "lastauthor", "lastsavedby", "manager", "username", "hardware"}).Contains(key) Then prop.Value = ""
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
1206: Dim low() As Double = {Double.PositiveInfinity, Double.PositiveInfinity, Double.PositiveInfinity}
1207: Dim high() As Double = {Double.NegativeInfinity, Double.NegativeInfinity, Double.NegativeInfinity}
1208: Dim volume As Double = 0, bodies As Integer = 0, faces As Integer = 0, edges As Integer = 0
1209: Dim vertices As New SortedSet(Of String)()
        For i As Integer = 1 To CInt(doc.Models.Count)
1211: Dim body As Object = doc.Models.Item(i).Body
1212: Dim a(2), b(2) As Double
            body.GetExactRange(a, b)
            volume += ExactVolume(body) * 1000000000.0
            bodies += 1
            faces += CInt(body.Faces(ApiConstant("FeatureTopologyQueryTypeConstants", "igQueryAll")).Count)
            edges += CInt(body.Edges(ApiConstant("FeatureTopologyQueryTypeConstants", "igQueryAll")).Count)
            For j As Integer=1 To CInt(body.Vertices.Count)
1219: Dim point(2) As Double
                body.Vertices.Item(j).GetPointData(point)
                vertices.Add(String.Join(",",Array.ConvertAll(point,Function(v) Math.Round(v*1000,6).ToString("F6",Globalization.CultureInfo.InvariantCulture))))
            Next
            For k As Integer = 0 To 2
                low(k) = Math.Min(low(k), a(k) * 1000.0)
                high(k) = Math.Max(high(k), b(k) * 1000.0)
            Next
        Next
1228: If bodies = 0 OrElse Double.IsNaN(volume) OrElse Double.IsInfinity(volume) OrElse volume <= 0 Then Throw New Exception("Invalid measured solid volume")
        For k As Integer = 0 To 2
1230: If Double.IsNaN(low(k)) OrElse Double.IsInfinity(low(k)) OrElse Double.IsNaN(high(k)) OrElse Double.IsInfinity(high(k)) OrElse low(k) > high(k) Then Throw New Exception("Invalid measured bounds")
        Next
1232: Dim fingerprint As String
        Using hash As System.Security.Cryptography.SHA256=System.Security.Cryptography.SHA256.Create()
            fingerprint=Convert.ToBase64String(hash.ComputeHash(System.Text.Encoding.UTF8.GetBytes(String.Join(";",vertices))))
        End Using
1236: Return New Dictionary(Of String, Object) From {{"vertex_fingerprint",fingerprint},{"volume", volume}, {"bbox", New Object() {low, high}}, {"size", New Double() {high(0)-low(0), high(1)-low(1), high(2)-low(2)}}, {"bodies", bodies}, {"faces", faces}, {"edges", edges}}
    End Function
    Private acceptedMeasurements As New Dictionary(Of String,Dictionary(Of String,Object))()
    Private Sub MeasureSheet(ByVal doc As Object, ByVal measured As Dictionary(Of String,Object))
1240: Dim settings As New Dictionary(Of String,Object)()
        For Each entry As String() In New String()(){New String(){"thickness","seSheetMetalGlobalMaterialThickness"},New String(){"bend_radius","seSheetMetalGlobalBendRadius"},New String(){"k_factor","seSheetMetalGlobalNeutralFactor"}}
1242: Dim value As Object=Nothing
            doc.GetGlobalParameter(ApiConstant("SheetMetalGlobalConstants",entry(1)),value)
            settings(entry(0))=CDbl(value)*If(entry(0)="k_factor",1,1000)
        Next
        measured("solidworks_sheet")=settings
1247: If CInt(doc.FlatPatternModels.Count)>0 Then
1248: Dim low(2),high(2) As Double
            doc.FlatPatternModels.Item(1).Body.GetExactRange(low,high)
1250: Dim sizes() As Double={(high(0)-low(0))*1000,(high(1)-low(1))*1000,(high(2)-low(2))*1000}
            Array.Sort(sizes)
            measured("flat")=New Double(){sizes(2),sizes(1)}
        End If
    End Sub
    Private Sub CompareTwin(ByVal id As String, ByVal measured As Dictionary(Of String,Object), ByVal expected As Object, ByVal misses As List(Of String))
1256: Dim baseId As String=Nothing
1257: If expected.ContainsKey("differs_from") Then baseId=id.Substring(0,id.Length-1) & CStr(expected("differs_from"))
1258: If expected.ContainsKey("manual") AndAlso (id="P05d" OrElse id="P05f") Then baseId=If(id="P05d","P05c","P05e")
1259: If baseId Is Nothing Then Return
1260: If Not acceptedMeasurements.ContainsKey(baseId) Then
            misses.Add("differs_from: measured missing successful " & baseId & ", expected own base measurement")
            Return
        End If
1264: Dim previous As Dictionary(Of String,Object)=acceptedMeasurements(baseId)
1265: Dim same As Boolean=CDbl(previous("faces"))=CDbl(measured("faces")) AndAlso Math.Abs(CDbl(previous("volume"))-CDbl(measured("volume")))<=Math.Abs(CDbl(previous("volume")))*VolumeTolerance
        For i As Integer=0 To 1
            For k As Integer=0 To 2
1268: If Math.Abs(CDbl(previous("bbox")(i)(k))-CDbl(measured("bbox")(i)(k)))>LengthTolerance Then same=False
            Next
        Next
1271: If CStr(previous("vertex_fingerprint"))<>CStr(measured("vertex_fingerprint")) Then same=False
1272: If same Then misses.Add("differs_from " & baseId & ": measured identical volume=" & measured("volume") & ", faces=" & measured("faces") & " and bounds/vertices; expected changed geometry")
    End Sub

    Private Sub CompareNumber(ByVal misses As List(Of String), ByVal label As String, ByVal actual As Object, ByVal expected As Object, ByVal tolerance As Double)
1276: If expected Is Nothing Then Return
1277: Dim a As Double = CDbl(actual), b As Double = CDbl(expected)
1278: If Double.IsNaN(a) OrElse Double.IsInfinity(a) OrElse Math.Abs(a-b) > tolerance Then misses.Add(label & ": measured " & a.ToString("R", Globalization.CultureInfo.InvariantCulture) & ", expected " & b.ToString("R", Globalization.CultureInfo.InvariantCulture))
    End Sub
    Private Function ImportTemplate(ByVal pattern As String) As String
        ' STEP import needs a template; any installed metric template of the right kind works, ANSI Metric preferred.
1282: Dim root As String = Path.Combine(Path.GetDirectoryName(programFolder), "Template")
1283: If Not Directory.Exists(root) Then Return Nothing
1284: Dim found As New List(Of String)(Directory.GetFiles(root, pattern, SearchOption.AllDirectories))
        found.Sort(StringComparer.OrdinalIgnoreCase)
        For Each candidate As String In found
1287: If candidate.IndexOf("ANSI Metric", StringComparison.OrdinalIgnoreCase) >= 0 Then Return candidate
        Next
1289: Return If(found.Count > 0, found(0), Nothing)
    End Function
    Private Sub Readback(ByVal app As Object, ByVal id As String, ByVal nativeSuffix As String, ByVal row As Dictionary(Of String, Object))
        ' Reopen what was just saved (native, then the STEP translated back in) and compare with the pre-save measurement.
1293: Dim measured As Dictionary(Of String, Object) = CType(row("measured"), Dictionary(Of String, Object))
1294: Dim report As New Dictionary(Of String, Object)()
        For Each suffix As String In New String() {nativeSuffix, ".step"}
1296: Dim doc As Object = Nothing
1297: Dim misses As New List(Of String)()
1298: Dim kind As String = If(suffix = ".step", "STEP", "native")
            Try
1300: stepName = "readback/open " & kind
1301: Dim target As String = Path.Combine(RunFolder, id & suffix)
1302: If suffix = ".step" Then
1303: Dim template As String = ImportTemplate(If(nativeSuffix = ".asm", "*metric assembly.asm", "*metric part.par"))
1304: If template Is Nothing Then
                        report(kind) = "skipped: no installed metric template for STEP import"
                        Continue For
                    End If
1308: doc = app.Documents.OpenWithTemplate(target, template, False)
                Else
1310: doc = app.Documents.Open(target)
                End If
1312: stepName = "readback/measure " & kind
1313: If nativeSuffix = ".asm" Then
                    ' A suppressed or excluded occurrence is not counted by the live session but is stored in the file, so a
                    ' reopened assembly may hold more occurrences, never fewer.
1316: If CInt(doc.Occurrences.Count) < CInt(measured("components")) Then misses.Add(id & " " & kind & " components: measured " & CStr(doc.Occurrences.Count) & ", expected at least " & CStr(measured("components")))
1317: If suffix <> ".step" Then CompareNumber(misses, id & " native relationships", doc.Relations3d.Count, measured("relationships"), 0)
                    report(kind) = New Dictionary(Of String, Object) From {{"components", CInt(doc.Occurrences.Count)}}
                Else
1320: Dim got As Dictionary(Of String, Object) = MeasurePart(doc)
                    CompareNumber(misses, id & " " & kind & " volume", got("volume"), measured("volume"), Math.Abs(CDbl(measured("volume"))) * 0.0001)
1322: Dim lowGot As Double() = DirectCast(DirectCast(got("bbox"), Object())(0), Double()), highGot As Double() = DirectCast(DirectCast(got("bbox"), Object())(1), Double())
1323: Dim lowWant As Double() = DirectCast(DirectCast(measured("bbox"), Object())(0), Double()), highWant As Double() = DirectCast(DirectCast(measured("bbox"), Object())(1), Double())
                    For k As Integer = 0 To 2
                        CompareNumber(misses, id & " " & kind & " bbox low[" & CStr(k) & "]", lowGot(k), lowWant(k), 0.01)
                        CompareNumber(misses, id & " " & kind & " bbox high[" & CStr(k) & "]", highGot(k), highWant(k), 0.01)
                    Next
1328: If suffix <> ".step" Then CompareNumber(misses, id & " native faces", got("faces"), measured("faces"), 0)
                    report(kind) = New Dictionary(Of String, Object) From {{"volume", got("volume")}, {"bbox", got("bbox")}, {"faces", got("faces")}}
                End If
            Finally
1332: If doc IsNot Nothing Then doc.Close(False, System.Reflection.Missing.Value, False)
            End Try
1334: If misses.Count > 0 Then Throw New Exception("saved " & kind & " readback differs: " & String.Join("; ", misses.ToArray()))
        Next
        row("readback") = report
    End Sub
    Private Function CompareExpected(ByVal measured As Dictionary(Of String, Object), ByVal expected As Object) As List(Of String)
1339: Dim misses As New List(Of String)()
1340: If expected.ContainsKey("volume") AndAlso expected("volume") IsNot Nothing Then CompareNumber(misses, "volume", measured("volume"), expected("volume"), Math.Abs(CDbl(expected("volume"))) * VolumeTolerance)
1341: If expected.ContainsKey("bbox") AndAlso expected("bbox") IsNot Nothing Then
            For i As Integer = 0 To 1
                For k As Integer = 0 To 2
                    CompareNumber(misses, "bbox[" & i & "][" & k & "]", measured("bbox")(i)(k), expected("bbox")(i)(k), LengthTolerance)
                Next
            Next
        End If
1348: If expected.ContainsKey("size") AndAlso expected("size") IsNot Nothing Then
            For k As Integer = 0 To 2
                CompareNumber(misses, "size[" & k & "]", measured("size")(k), expected("size")(k), LengthTolerance)
            Next
        End If
        For Each key As String In New String() {"bodies", "faces", "edges"}
1354: If expected.ContainsKey(key) Then CompareNumber(misses, key, measured(key), expected(key), 0)
        Next
1356: If expected.ContainsKey("solidworks_sheet") Then
1357: If Not measured.ContainsKey("solidworks_sheet") Then
                misses.Add("sheet settings: measured missing, expected native sheet settings")
            Else
                For Each key As String In New String(){"thickness","bend_radius","k_factor"}
1361: If expected("solidworks_sheet").ContainsKey(key) Then CompareNumber(misses,"sheet." & key,measured("solidworks_sheet")(key),expected("solidworks_sheet")(key),If(key="k_factor",0.00000001,LengthTolerance))
                Next
            End If
        End If
1365: If expected.ContainsKey("flat") AndAlso expected("flat") IsNot Nothing Then
1366: If Not measured.ContainsKey("flat") Then
                misses.Add("flat: measured missing, expected flat dimensions")
            Else
                For k As Integer=0 To 1
                    CompareNumber(misses,"flat[" & k & "]",measured("flat")(k),expected("flat")(k),LengthTolerance)
                Next
            End If
        End If
1374: Return misses
    End Function

    Public Sub Run(ByVal output As String, ByVal payload As String)
1378: Dim app As Object = System.Runtime.InteropServices.Marshal.GetActiveObject("SolidEdge.Application")
1379: Dim oldAlerts As Boolean = CBool(app.DisplayAlerts)
1380: Dim serializer As New JavaScriptSerializer()
        serializer.MaxJsonLength = Integer.MaxValue
1382: Dim rows As New List(Of Object)()
        acceptedMeasurements.Clear()
        Try
            app.DisplayAlerts = False
1386: Dim version As String = CStr(app.Version)
1387: Dim parts As String() = version.Split("."c)
1388: If parts.Length <> 4 Then Throw New Exception("Expected Solid Edge aa.bb.cc.dd version")
1389: Dim build As String = parts(2) & "." & parts(3)
            ' Never reuse, empty or overwrite an existing folder: take the first free build_solidedge-<version>[-n].
1391: Dim stem As String = "build_solidedge-SolidEdge-" & BuilderVersion
1392: Dim attempt As Integer = 1
            Do
                RunFolder = Path.Combine(output, If(attempt = 1, stem, stem & "-" & CStr(attempt)))
1395: If Not Directory.Exists(RunFolder) AndAlso Not File.Exists(RunFolder) AndAlso Not File.Exists(RunFolder & ".zip") Then Exit Do
                attempt += 1
            Loop
            Directory.CreateDirectory(RunFolder)
            RunFolder = Path.GetFullPath(RunFolder)
            LogMessage("Output folder: " & RunFolder)
            For Each design As Object In CType(serializer.DeserializeObject(payload), Object())
1402: Dim id As String = CStr(design("id"))
                currentRecipe=id
1404: Dim row As New Dictionary(Of String, Object) From {{"id", id}, {"app", "SolidEdge"}, {"version", version}, {"build", build}, {"output", System.IO.Path.GetFileName(RunFolder)}, {"status", "not_scripted"}, {"error", CStr(design("why_not"))}, {"files", New String() {}}, {"seconds", 0.0}}
1405: Dim nativeSuffix As String = CStr(design("suffix"))
1406: Dim clock As System.Diagnostics.Stopwatch = System.Diagnostics.Stopwatch.StartNew()
1407: Dim doc As Object = Nothing
                Try
1409: If CBool(design("scripted")) Then
1410: stepName = "Documents.Add"
1411: doc = app.Documents.Add(CStr(design("progid")))
1412: stepName = "ModelingMode"
1413: If CStr(design("suffix")) <> ".asm" Then doc.ModelingMode = 2
1414: stepName = "runtime interop"
                        InitializeInterop(app)
1416: If nativeSuffix=".asm" Then
                            stepName="privacy/initial assembly save"
1418: BlankProperties(doc)
1419: doc.SaveAs(Path.Combine(RunFolder,id & nativeSuffix))
                        End If
1421: BuildDesign(doc, id)
1422: If nativeSuffix=".asm" Then row("measured")=New Dictionary(Of String,Object) From {{"components",CInt(doc.Occurrences.Count)},{"relationships",CInt(doc.Relations3d.Count)},{"joints",jointRecords.ToArray()}}
1423: stepName = "measure/expect"
1424: If nativeSuffix <> ".asm" Then
1425: Dim measured As Dictionary(Of String, Object) = MeasurePart(doc)
1426: If nativeSuffix=".psm" Then MeasureSheet(doc,measured)
                            row("measured") = measured
1428: Dim misses As List(Of String) = CompareExpected(measured, design("expect"))
                            CompareTwin(id,measured,design("expect"),misses)
                            row("mismatches") = misses
1431: If misses.Count > 0 Then
                                row("status") = "fail"
1433: Throw New Exception(String.Join("; ", misses.ToArray()))
                            End If
                        End If
1436: stepName = "privacy/native"
1437: BlankProperties(doc)
1438: stepName = "SaveAs/native"
1439: doc.SaveAs(Path.Combine(RunFolder, id & nativeSuffix))
1440: stepName = "privacy/STEP"
1441: BlankProperties(doc)
1442: stepName = "SaveAs/STEP"
1443: doc.SaveAs(Path.Combine(RunFolder, id & ".step"))
                        For Each suffix As String In New String() {nativeSuffix, ".step"}
1445: Dim saved As New FileInfo(Path.Combine(RunFolder, id & suffix))
1446: If Not saved.Exists OrElse saved.Length = 0 Then Throw New Exception("Save did not produce " & id & suffix)
                        Next
                        row("status") = "ok"
                        row("error") = ""
                        row("files") = New String() {id & nativeSuffix, id & ".step"}
1451: If nativeSuffix<>".asm" Then acceptedMeasurements(id)=CType(row("measured"),Dictionary(Of String,Object))
                    End If
                Catch ex As Exception
                    LogDispatchFailure(ex, stepName)
1455: Dim location As Integer = Erl()
1456: If ex.Data.Contains("FixtureLine") Then location = CInt(ex.Data("FixtureLine"))
1457: Dim errorText As String = id & ": " & stepName & ": line " & CStr(location) & ": " & SafeError(ex)
                    File.AppendAllText(Path.Combine(RunFolder, "FixtureBuilder.log"), errorText & Environment.NewLine)
1459: If CStr(row("status")) <> "fail" Then row("status") = If(ex.Data.Contains("ExpectationMismatch"),"fail","failed")
1460: If nativeSuffix=".asm" Then row("joints")=jointRecords.ToArray()
                    row("error") = errorText
                Finally
1463: If doc IsNot Nothing Then
                        Try
1465: stepName = "Close"
1466: doc.Close(False, System.Reflection.Missing.Value, False)
                        Catch ex As Exception
1468: Dim errorText As String = id & ": Close: line " & CStr(Erl()) & ": " & SafeError(ex)
                            File.AppendAllText(Path.Combine(RunFolder, "FixtureBuilder.log"), errorText & Environment.NewLine)
                            row("status") = "failed"
                            row("error") = If(CStr(row("error")) = "", errorText, CStr(row("error")) & "; " & errorText)
                        End Try
                    End If
1474: If CStr(row("status")) = "ok" Then
                        Try
                            Readback(app, id, nativeSuffix, row)
                        Catch ex As Exception
1478: Dim location As Integer = Erl()
1479: If ex.Data.Contains("FixtureLine") Then location = CInt(ex.Data("FixtureLine"))
1480: Dim errorText As String = id & ": " & stepName & ": line " & CStr(location) & ": " & SafeError(ex)
                            File.AppendAllText(Path.Combine(RunFolder, "FixtureBuilder.log"), errorText & Environment.NewLine)
                            row("status") = "failed"
                            row("error") = errorText
                        End Try
                    End If
1486: If CStr(row("status")) = "failed" OrElse CStr(row("status")) = "fail" Then
                        ' Close first: Windows may lock a partially saved document.
                        For Each suffix As String In New String() {nativeSuffix, ".step"}
                            Try
                                File.Delete(Path.Combine(RunFolder, id & suffix))
                            Catch ex As Exception
1492: Dim errorText As String = id & ": cleanup: line " & CStr(Erl()) & ": " & SafeError(ex)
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
1514: Dim arc10, arc6, arc8, axial18, axis12, axisline11, bend18, chamfer14, chamfer15, chamfer16, circle10, circle14, circle15, circle16, circle4, circle5, componentmodel12, componentmodel15, componentmodel19, componentmodel22, componentmodel6, componentmodel9, corner13, diagnostic13, diagnostic16, dimension11, dimension12, dimension13, dimension14, dimension15, dimension16, dimension17, dimension19, dimension20, dimension21, dimension22, dimension24, dimension25, dimension5, dimension6, dimension7, dimension8, dimension9, edge10, edge12, edge13, edge14, edge15, edge16, edge26, edge27, edge28, edge29, edge7, extent13, face10, face12, face13, face14, face15, face16, face17, face19, face20, face23, face7, face9, feature10, feature12, feature14, feature16, feature18, feature19, feature22, feature24, feature27, feature8, feature9, filename1, filename4, flange14, flange17, ground3, ground6, hem17, hole16, hole19, hole20, hole24, hole26, holedata15, holedata18, holedata19, holedata23, holedata25, line10, line11, line12, line13, line14, line15, line16, line17, line18, line19, line20, line21, line22, line23, line4, line5, line6, line7, line8, line9, mirror20, mirror27, mirror28, mirror33, model, occurrence2, occurrence5, path1, pattern19, pattern22, pattern23, plane1, plane10, plane11, plane12, plane13, plane14, plane16, plane17, plane18, plane19, plane2, plane20, plane21, plane22, plane24, plane25, plane26, plane27, plane3, plane32, plane4, plane5, point13, point16, point17, point21, point23, profile12, profile13, profile14, profile15, profile16, profile19, profile20, profile22, profile3, profile4, profile7, ps11, ps12, ps13, ps14, ps15, ps18, ps19, ps2, ps21, ps3, ps6, reference11, reference14, reference17, reference21, reference24, reference8, relation12, relation25, round13, round14, round15, round16, round17, round30, thinwall13, unbend16, validation10, validation12, validation14, validation16, validation17, validation18, validation21, validation22, validation23, validation24, validation26, validation6, validation7, validation8, vertex14, vertex15, volume11, volume12, volume13, volume14, volume15, volume16, volume17, volume18, volume19, volume20, volume21, volume23, volume24, volume25, volume27, volume28, volume29, volume31, volume34, volume7, volume8, volume9, width114, width215 As Object
1515: Dim array1, array10, array100, array101, array102, array103, array104, array105, array106, array107, array108, array109, array11, array110, array111, array112, array113, array114, array115, array116, array117, array118, array119, array12, array120, array121, array122, array123, array124, array125, array126, array127, array128, array129, array13, array130, array131, array132, array133, array134, array135, array136, array137, array138, array139, array14, array140, array141, array142, array143, array144, array145, array146, array147, array148, array149, array15, array150, array151, array152, array153, array154, array155, array156, array157, array158, array159, array16, array160, array161, array162, array163, array164, array165, array166, array167, array168, array169, array17, array170, array171, array172, array173, array174, array18, array19, array2, array20, array21, array22, array23, array24, array25, array26, array27, array28, array29, array3, array30, array31, array32, array33, array34, array35, array36, array37, array38, array39, array4, array40, array41, array42, array43, array44, array45, array46, array47, array48, array49, array5, array50, array51, array52, array53, array54, array55, array56, array57, array58, array59, array6, array60, array61, array62, array63, array64, array65, array66, array67, array68, array69, array7, array70, array71, array72, array73, array74, array75, array76, array77, array78, array79, array8, array80, array81, array82, array83, array84, array85, array86, array87, array88, array89, array9, array90, array91, array92, array93, array94, array95, array96, array97, array98, array99 As Array
        Try
        flangeDiagnosticText = ""
        jointRecords.Clear()
        Select Case id
            Case "P01a"
1521: stepName = "helpers.BasePlane"
1522: plane1 = BasePlane(doc, "XY")
1523: stepName = "doc.ProfileSets.Add"
1524: ps2 = doc.ProfileSets.Add()
1525: stepName = "ps2.Profiles.Add"
1526: profile3 = ps2.Profiles.Add(plane1)
1527: stepName = "profile3.Lines2d.AddBy2Points"
1528: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
1529: stepName = "profile3.Lines2d.AddBy2Points"
1530: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
1531: stepName = "profile3.Lines2d.AddBy2Points"
1532: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
1533: stepName = "profile3.Lines2d.AddBy2Points"
1534: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
1535: stepName = "profile3.Relations2d.AddKeypoint"
1536: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
1537: stepName = "profile3.Relations2d.AddKeypoint"
1538: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
1539: stepName = "profile3.Relations2d.AddKeypoint"
1540: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
1541: stepName = "profile3.Relations2d.AddKeypoint"
1542: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
1543: stepName = "profile3.Relations2d.AddFix"
1544: profile3.Relations2d.AddFix(line4)
1545: stepName = "profile3.Relations2d.AddFix"
1546: profile3.Relations2d.AddFix(line6)
1547: stepName = "profile3.Dimensions.Constraint"
1548: profile3.Dimensions.Constraint = False
1549: stepName = "profile3.Dimensions.AddLength"
1550: dimension8 = profile3.Dimensions.AddLength(line4)
1551: stepName = "profile3.Dimensions.AddLength"
1552: dimension9 = profile3.Dimensions.AddLength(line5)
1553: stepName = "profile3.End"
1554: validation10 = profile3.[End](12)
1555: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
1556: stepName = "profile3.Visible"
1557: profile3.Visible = False
1558: stepName = "helpers.BodyVolume"
1559: volume11 = BodyVolume(doc)
1560: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
1561: array1 = TypedArray("Profile", New Object() {profile3})
1562: model = doc.Models.AddFiniteExtrudedProtrusion(1, array1, PlaneSide(plane1, 2, 2), 0.01)
1563: stepName = "helpers.CheckFeature"
1564: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
1565: stepName = "model.ExtrudedProtrusions.Item"
1566: feature12 = model.ExtrudedProtrusions.Item(1)
            Case "P01b"
1568: stepName = "helpers.BasePlane"
1569: plane1 = BasePlane(doc, "XY")
1570: stepName = "doc.ProfileSets.Add"
1571: ps2 = doc.ProfileSets.Add()
1572: stepName = "ps2.Profiles.Add"
1573: profile3 = ps2.Profiles.Add(plane1)
1574: stepName = "profile3.Lines2d.AddBy2Points"
1575: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
1576: stepName = "profile3.Lines2d.AddBy2Points"
1577: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
1578: stepName = "profile3.Lines2d.AddBy2Points"
1579: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
1580: stepName = "profile3.Lines2d.AddBy2Points"
1581: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
1582: stepName = "profile3.Relations2d.AddKeypoint"
1583: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
1584: stepName = "profile3.Relations2d.AddKeypoint"
1585: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
1586: stepName = "profile3.Relations2d.AddKeypoint"
1587: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
1588: stepName = "profile3.Relations2d.AddKeypoint"
1589: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
1590: stepName = "profile3.Relations2d.AddFix"
1591: profile3.Relations2d.AddFix(line4)
1592: stepName = "profile3.Relations2d.AddFix"
1593: profile3.Relations2d.AddFix(line6)
1594: stepName = "profile3.Dimensions.Constraint"
1595: profile3.Dimensions.Constraint = False
1596: stepName = "profile3.Dimensions.AddLength"
1597: dimension8 = profile3.Dimensions.AddLength(line4)
1598: stepName = "profile3.Dimensions.AddLength"
1599: dimension9 = profile3.Dimensions.AddLength(line5)
1600: stepName = "profile3.End"
1601: validation10 = profile3.[End](12)
1602: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
1603: stepName = "profile3.Visible"
1604: profile3.Visible = False
1605: stepName = "helpers.BodyVolume"
1606: volume11 = BodyVolume(doc)
1607: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
1608: array2 = TypedArray("Profile", New Object() {profile3})
1609: model = doc.Models.AddFiniteExtrudedProtrusion(1, array2, PlaneSide(plane1, 2, 2), 0.012)
1610: stepName = "helpers.CheckFeature"
1611: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
1612: stepName = "model.ExtrudedProtrusions.Item"
1613: feature12 = model.ExtrudedProtrusions.Item(1)
            Case "P02a"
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
1659: array3 = TypedArray("Profile", New Object() {profile3})
1660: model = doc.Models.AddFiniteRevolvedProtrusion(1, array3, axis12, 2, 6.283185307179586)
1661: stepName = "helpers.CheckFeature"
1662: CheckFeature(doc, model, volume13, "add", "doc.Models.AddFiniteRevolvedProtrusion", True)
1663: stepName = "model.RevolvedProtrusions.Item"
1664: feature14 = model.RevolvedProtrusions.Item(1)
            Case "P02b"
1666: stepName = "helpers.BasePlane"
1667: plane1 = BasePlane(doc, "XZ")
1668: stepName = "doc.ProfileSets.Add"
1669: ps2 = doc.ProfileSets.Add()
1670: stepName = "ps2.Profiles.Add"
1671: profile3 = ps2.Profiles.Add(plane1)
1672: stepName = "profile3.Lines2d.AddBy2Points"
1673: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1))
1674: stepName = "profile3.Lines2d.AddBy2Points"
1675: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.04, 0), Coordinate(profile3, 0.03, 0.0, 0.04, 1))
1676: stepName = "profile3.Lines2d.AddBy2Points"
1677: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.0, 0.04, 0), Coordinate(profile3, 0.03, 0.0, 0.04, 1), Coordinate(profile3, 0.02, 0.0, 0.04, 0), Coordinate(profile3, 0.02, 0.0, 0.04, 1))
1678: stepName = "profile3.Lines2d.AddBy2Points"
1679: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.0, 0.04, 0), Coordinate(profile3, 0.02, 0.0, 0.04, 1), Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1))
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
1703: stepName = "profile3.Lines2d.AddBy2Points"
1704: axisline11 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.1, 0), Coordinate(profile3, 0.0, 0.0, 0.1, 1))
1705: stepName = "profile3.SetAxisOfRevolution"
1706: axis12 = profile3.SetAxisOfRevolution(axisline11)
1707: stepName = "helpers.BodyVolume"
1708: volume13 = BodyVolume(doc)
1709: stepName = "doc.Models.AddFiniteRevolvedProtrusion"
1710: array4 = TypedArray("Profile", New Object() {profile3})
1711: model = doc.Models.AddFiniteRevolvedProtrusion(1, array4, axis12, 2, 4.71238898038469)
1712: stepName = "helpers.CheckFeature"
1713: CheckFeature(doc, model, volume13, "add", "doc.Models.AddFiniteRevolvedProtrusion", True)
1714: stepName = "model.RevolvedProtrusions.Item"
1715: feature14 = model.RevolvedProtrusions.Item(1)
            Case "P03a"
1717: stepName = "helpers.BasePlane"
1718: plane1 = BasePlane(doc, "XY")
1719: stepName = "doc.ProfileSets.Add"
1720: ps2 = doc.ProfileSets.Add()
1721: stepName = "ps2.Profiles.Add"
1722: profile3 = ps2.Profiles.Add(plane1)
1723: stepName = "profile3.Lines2d.AddBy2Points"
1724: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
1725: stepName = "profile3.Lines2d.AddBy2Points"
1726: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
1727: stepName = "profile3.Lines2d.AddBy2Points"
1728: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
1729: stepName = "profile3.Lines2d.AddBy2Points"
1730: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
1731: stepName = "profile3.Relations2d.AddKeypoint"
1732: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
1733: stepName = "profile3.Relations2d.AddKeypoint"
1734: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
1735: stepName = "profile3.Relations2d.AddKeypoint"
1736: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
1737: stepName = "profile3.Relations2d.AddKeypoint"
1738: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
1739: stepName = "profile3.Relations2d.AddFix"
1740: profile3.Relations2d.AddFix(line4)
1741: stepName = "profile3.Relations2d.AddFix"
1742: profile3.Relations2d.AddFix(line6)
1743: stepName = "profile3.Dimensions.Constraint"
1744: profile3.Dimensions.Constraint = False
1745: stepName = "profile3.Dimensions.AddLength"
1746: dimension8 = profile3.Dimensions.AddLength(line4)
1747: stepName = "profile3.Dimensions.AddLength"
1748: dimension9 = profile3.Dimensions.AddLength(line5)
1749: stepName = "profile3.End"
1750: validation10 = profile3.[End](12)
1751: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
1752: stepName = "profile3.Visible"
1753: profile3.Visible = False
1754: stepName = "helpers.BodyVolume"
1755: volume11 = BodyVolume(doc)
1756: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
1757: array5 = TypedArray("Profile", New Object() {profile3})
1758: model = doc.Models.AddFiniteExtrudedProtrusion(1, array5, PlaneSide(plane1, 2, 2), 0.01)
1759: stepName = "helpers.CheckFeature"
1760: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
1761: stepName = "model.ExtrudedProtrusions.Item"
1762: feature12 = model.ExtrudedProtrusions.Item(1)
1763: stepName = "helpers.FaceAt"
1764: face13 = FaceAt(model, 0.0, 0.0, 0.01, 0, 0, 1)
1765: stepName = "doc.RefPlanes.AddParallelByDistance"
1766: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
1767: stepName = "doc.ProfileSets.Add"
1768: ps15 = doc.ProfileSets.Add()
1769: stepName = "ps15.Profiles.Add"
1770: profile16 = ps15.Profiles.Add(plane14)
1771: stepName = "profile16.Holes2d.Add"
1772: point17 = profile16.Holes2d.Add(Coordinate(profile16, 0.0, 0.0, 0.01, 0), Coordinate(profile16, 0.0, 0.0, 0.01, 1))
1773: stepName = "profile16.End"
1774: validation18 = profile16.[End](1)
1775: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
1776: stepName = "profile16.Visible"
1777: profile16.Visible = False
1778: stepName = "doc.HoleDataCollection.Add"
1779: holedata19 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.005, 0.0, 0.0, 0.0, 0.0, 0)
1780: stepName = "helpers.BodyVolume"
1781: volume21 = BodyVolume(doc)
1782: stepName = "model.Holes.AddThroughAll"
1783: hole20 = model.Holes.AddThroughAll(profile16, 1, holedata19)
1784: stepName = "helpers.CheckFeature"
1785: CheckFeature(doc, hole20, volume21, "change", "model.Holes.AddThroughAll", False)
            Case "P03b"
1787: stepName = "helpers.BasePlane"
1788: plane1 = BasePlane(doc, "XY")
1789: stepName = "doc.ProfileSets.Add"
1790: ps2 = doc.ProfileSets.Add()
1791: stepName = "ps2.Profiles.Add"
1792: profile3 = ps2.Profiles.Add(plane1)
1793: stepName = "profile3.Lines2d.AddBy2Points"
1794: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
1795: stepName = "profile3.Lines2d.AddBy2Points"
1796: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
1797: stepName = "profile3.Lines2d.AddBy2Points"
1798: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
1799: stepName = "profile3.Lines2d.AddBy2Points"
1800: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
1801: stepName = "profile3.Relations2d.AddKeypoint"
1802: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
1803: stepName = "profile3.Relations2d.AddKeypoint"
1804: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
1805: stepName = "profile3.Relations2d.AddKeypoint"
1806: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
1807: stepName = "profile3.Relations2d.AddKeypoint"
1808: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
1809: stepName = "profile3.Relations2d.AddFix"
1810: profile3.Relations2d.AddFix(line4)
1811: stepName = "profile3.Relations2d.AddFix"
1812: profile3.Relations2d.AddFix(line6)
1813: stepName = "profile3.Dimensions.Constraint"
1814: profile3.Dimensions.Constraint = False
1815: stepName = "profile3.Dimensions.AddLength"
1816: dimension8 = profile3.Dimensions.AddLength(line4)
1817: stepName = "profile3.Dimensions.AddLength"
1818: dimension9 = profile3.Dimensions.AddLength(line5)
1819: stepName = "profile3.End"
1820: validation10 = profile3.[End](12)
1821: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
1822: stepName = "profile3.Visible"
1823: profile3.Visible = False
1824: stepName = "helpers.BodyVolume"
1825: volume11 = BodyVolume(doc)
1826: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
1827: array6 = TypedArray("Profile", New Object() {profile3})
1828: model = doc.Models.AddFiniteExtrudedProtrusion(1, array6, PlaneSide(plane1, 2, 2), 0.01)
1829: stepName = "helpers.CheckFeature"
1830: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
1831: stepName = "model.ExtrudedProtrusions.Item"
1832: feature12 = model.ExtrudedProtrusions.Item(1)
1833: stepName = "helpers.FaceAt"
1834: face13 = FaceAt(model, 0.0, 0.0, 0.01, 0, 0, 1)
1835: stepName = "doc.RefPlanes.AddParallelByDistance"
1836: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
1837: stepName = "doc.ProfileSets.Add"
1838: ps15 = doc.ProfileSets.Add()
1839: stepName = "ps15.Profiles.Add"
1840: profile16 = ps15.Profiles.Add(plane14)
1841: stepName = "profile16.Holes2d.Add"
1842: point17 = profile16.Holes2d.Add(Coordinate(profile16, 0.0, 0.0, 0.01, 0), Coordinate(profile16, 0.0, 0.0, 0.01, 1))
1843: stepName = "profile16.End"
1844: validation18 = profile16.[End](1)
1845: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
1846: stepName = "profile16.Visible"
1847: profile16.Visible = False
1848: stepName = "doc.HoleDataCollection.Add"
1849: holedata19 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igCounterboreHole"), 0.005, 0.009, 0.003, 0.0, 0.0, 0)
1850: stepName = "helpers.BodyVolume"
1851: volume21 = BodyVolume(doc)
1852: stepName = "model.Holes.AddThroughAll"
1853: hole20 = model.Holes.AddThroughAll(profile16, 1, holedata19)
1854: stepName = "helpers.CheckFeature"
1855: CheckFeature(doc, hole20, volume21, "change", "model.Holes.AddThroughAll", False)
            Case "P04a"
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
1897: array7 = TypedArray("Profile", New Object() {profile3})
1898: model = doc.Models.AddFiniteExtrudedProtrusion(1, array7, PlaneSide(plane1, 2, 2), 0.01)
1899: stepName = "helpers.CheckFeature"
1900: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
1901: stepName = "model.ExtrudedProtrusions.Item"
1902: feature12 = model.ExtrudedProtrusions.Item(1)
1903: stepName = "helpers.EdgeAt"
1904: edge13 = EdgeAt(model, 0.01, 0.015, 0.005, 2)
1905: stepName = "helpers.BodyVolume"
1906: volume15 = BodyVolume(doc)
1907: stepName = "model.Rounds.Add"
1908: array8 = TypedArray("Edge", New Object() {edge13})
1909: array9 = TypedArray("Double", New Object() {0.002})
1910: round14 = model.Rounds.Add(1, array8, array9)
1911: stepName = "helpers.CheckFeature"
1912: CheckFeature(doc, round14, volume15, "change", "model.Rounds.Add", False)
            Case "P04b"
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
1954: array10 = TypedArray("Profile", New Object() {profile3})
1955: model = doc.Models.AddFiniteExtrudedProtrusion(1, array10, PlaneSide(plane1, 2, 2), 0.01)
1956: stepName = "helpers.CheckFeature"
1957: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
1958: stepName = "model.ExtrudedProtrusions.Item"
1959: feature12 = model.ExtrudedProtrusions.Item(1)
1960: stepName = "helpers.EdgeAt"
1961: edge13 = EdgeAt(model, 0.01, 0.015, 0.005, 2)
1962: stepName = "helpers.BodyVolume"
1963: volume15 = BodyVolume(doc)
1964: stepName = "model.Rounds.Add"
1965: array11 = TypedArray("Edge", New Object() {edge13})
1966: array12 = TypedArray("Double", New Object() {0.003})
1967: round14 = model.Rounds.Add(1, array11, array12)
1968: stepName = "helpers.CheckFeature"
1969: CheckFeature(doc, round14, volume15, "change", "model.Rounds.Add", False)
            Case "P04c"
1971: stepName = "helpers.BasePlane"
1972: plane1 = BasePlane(doc, "XY")
1973: stepName = "doc.ProfileSets.Add"
1974: ps2 = doc.ProfileSets.Add()
1975: stepName = "ps2.Profiles.Add"
1976: profile3 = ps2.Profiles.Add(plane1)
1977: stepName = "profile3.Lines2d.AddBy2Points"
1978: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
1979: stepName = "profile3.Lines2d.AddBy2Points"
1980: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
1981: stepName = "profile3.Lines2d.AddBy2Points"
1982: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
1983: stepName = "profile3.Lines2d.AddBy2Points"
1984: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
1985: stepName = "profile3.Relations2d.AddKeypoint"
1986: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
1987: stepName = "profile3.Relations2d.AddKeypoint"
1988: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
1989: stepName = "profile3.Relations2d.AddKeypoint"
1990: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
1991: stepName = "profile3.Relations2d.AddKeypoint"
1992: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
1993: stepName = "profile3.Relations2d.AddFix"
1994: profile3.Relations2d.AddFix(line4)
1995: stepName = "profile3.Relations2d.AddFix"
1996: profile3.Relations2d.AddFix(line6)
1997: stepName = "profile3.Dimensions.Constraint"
1998: profile3.Dimensions.Constraint = False
1999: stepName = "profile3.Dimensions.AddLength"
2000: dimension8 = profile3.Dimensions.AddLength(line4)
2001: stepName = "profile3.Dimensions.AddLength"
2002: dimension9 = profile3.Dimensions.AddLength(line5)
2003: stepName = "profile3.End"
2004: validation10 = profile3.[End](12)
2005: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
2006: stepName = "profile3.Visible"
2007: profile3.Visible = False
2008: stepName = "helpers.BodyVolume"
2009: volume11 = BodyVolume(doc)
2010: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
2011: array13 = TypedArray("Profile", New Object() {profile3})
2012: model = doc.Models.AddFiniteExtrudedProtrusion(1, array13, PlaneSide(plane1, 2, 2), 0.01)
2013: stepName = "helpers.CheckFeature"
2014: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
2015: stepName = "model.ExtrudedProtrusions.Item"
2016: feature12 = model.ExtrudedProtrusions.Item(1)
2017: stepName = "helpers.EdgeAt"
2018: edge13 = EdgeAt(model, 0.01, 0.015, 0.005, 2)
2019: stepName = "helpers.EdgeAt"
2020: edge14 = EdgeAt(model, -0.01, 0.015, 0.005, 2)
2021: stepName = "helpers.BodyVolume"
2022: volume16 = BodyVolume(doc)
2023: stepName = "model.Rounds.Add"
2024: array14 = TypedArray("Edge", New Object() {edge13, edge14})
2025: array15 = TypedArray("Double", New Object() {0.002, 0.002})
2026: round15 = model.Rounds.Add(2, array14, array15)
2027: stepName = "helpers.CheckFeature"
2028: CheckFeature(doc, round15, volume16, "change", "model.Rounds.Add", False)
            Case "P04d"
2030: stepName = "helpers.BasePlane"
2031: plane1 = BasePlane(doc, "XY")
2032: stepName = "doc.ProfileSets.Add"
2033: ps2 = doc.ProfileSets.Add()
2034: stepName = "ps2.Profiles.Add"
2035: profile3 = ps2.Profiles.Add(plane1)
2036: stepName = "profile3.Lines2d.AddBy2Points"
2037: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
2038: stepName = "profile3.Lines2d.AddBy2Points"
2039: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
2040: stepName = "profile3.Lines2d.AddBy2Points"
2041: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
2042: stepName = "profile3.Lines2d.AddBy2Points"
2043: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
2044: stepName = "profile3.Relations2d.AddKeypoint"
2045: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
2046: stepName = "profile3.Relations2d.AddKeypoint"
2047: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
2048: stepName = "profile3.Relations2d.AddKeypoint"
2049: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
2050: stepName = "profile3.Relations2d.AddKeypoint"
2051: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
2052: stepName = "profile3.Relations2d.AddFix"
2053: profile3.Relations2d.AddFix(line4)
2054: stepName = "profile3.Relations2d.AddFix"
2055: profile3.Relations2d.AddFix(line6)
2056: stepName = "profile3.Dimensions.Constraint"
2057: profile3.Dimensions.Constraint = False
2058: stepName = "profile3.Dimensions.AddLength"
2059: dimension8 = profile3.Dimensions.AddLength(line4)
2060: stepName = "profile3.Dimensions.AddLength"
2061: dimension9 = profile3.Dimensions.AddLength(line5)
2062: stepName = "profile3.End"
2063: validation10 = profile3.[End](12)
2064: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
2065: stepName = "profile3.Visible"
2066: profile3.Visible = False
2067: stepName = "helpers.BodyVolume"
2068: volume11 = BodyVolume(doc)
2069: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
2070: array16 = TypedArray("Profile", New Object() {profile3})
2071: model = doc.Models.AddFiniteExtrudedProtrusion(1, array16, PlaneSide(plane1, 2, 2), 0.01)
2072: stepName = "helpers.CheckFeature"
2073: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
2074: stepName = "model.ExtrudedProtrusions.Item"
2075: feature12 = model.ExtrudedProtrusions.Item(1)
2076: stepName = "helpers.EdgeAt"
2077: edge13 = EdgeAt(model, 0.01, 0.015, 0.005, 2)
2078: stepName = "helpers.VertexAt"
2079: vertex14 = VertexAt(edge13, 0.01, 0.015, 0.0)
2080: stepName = "helpers.VertexAt"
2081: vertex15 = VertexAt(edge13, 0.01, 0.015, 0.01)
2082: stepName = "helpers.BodyVolume"
2083: volume17 = BodyVolume(doc)
2084: stepName = "model.Rounds.AddVariable"
2085: array17 = TypedArray("Edge", New Object() {edge13})
2086: array18 = TypedArray("Vertex", New Object() {vertex14, vertex15})
2087: array19 = TypedArray("Double", New Object() {0.001, 0.003})
2088: round16 = model.Rounds.AddVariable(1, array17, 2, array18, array19)
2089: stepName = "helpers.CheckFeature"
2090: CheckFeature(doc, round16, volume17, "change", "model.Rounds.AddVariable", False)
            Case "P04e"
2092: stepName = "helpers.BasePlane"
2093: plane1 = BasePlane(doc, "XY")
2094: stepName = "doc.ProfileSets.Add"
2095: ps2 = doc.ProfileSets.Add()
2096: stepName = "ps2.Profiles.Add"
2097: profile3 = ps2.Profiles.Add(plane1)
2098: stepName = "profile3.Lines2d.AddBy2Points"
2099: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
2100: stepName = "profile3.Lines2d.AddBy2Points"
2101: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
2102: stepName = "profile3.Lines2d.AddBy2Points"
2103: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
2104: stepName = "profile3.Lines2d.AddBy2Points"
2105: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
2106: stepName = "profile3.Relations2d.AddKeypoint"
2107: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
2108: stepName = "profile3.Relations2d.AddKeypoint"
2109: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
2110: stepName = "profile3.Relations2d.AddKeypoint"
2111: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
2112: stepName = "profile3.Relations2d.AddKeypoint"
2113: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
2114: stepName = "profile3.Relations2d.AddFix"
2115: profile3.Relations2d.AddFix(line4)
2116: stepName = "profile3.Relations2d.AddFix"
2117: profile3.Relations2d.AddFix(line6)
2118: stepName = "profile3.Dimensions.Constraint"
2119: profile3.Dimensions.Constraint = False
2120: stepName = "profile3.Dimensions.AddLength"
2121: dimension8 = profile3.Dimensions.AddLength(line4)
2122: stepName = "profile3.Dimensions.AddLength"
2123: dimension9 = profile3.Dimensions.AddLength(line5)
2124: stepName = "profile3.End"
2125: validation10 = profile3.[End](12)
2126: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
2127: stepName = "profile3.Visible"
2128: profile3.Visible = False
2129: stepName = "helpers.BodyVolume"
2130: volume11 = BodyVolume(doc)
2131: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
2132: array20 = TypedArray("Profile", New Object() {profile3})
2133: model = doc.Models.AddFiniteExtrudedProtrusion(1, array20, PlaneSide(plane1, 2, 2), 0.01)
2134: stepName = "helpers.CheckFeature"
2135: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
2136: stepName = "model.ExtrudedProtrusions.Item"
2137: feature12 = model.ExtrudedProtrusions.Item(1)
2138: stepName = "helpers.EdgeAt"
2139: edge13 = EdgeAt(model, 0.01, 0.015, 0.005, 2)
2140: stepName = "helpers.VertexAt"
2141: vertex14 = VertexAt(edge13, 0.01, 0.015, 0.0)
2142: stepName = "helpers.VertexAt"
2143: vertex15 = VertexAt(edge13, 0.01, 0.015, 0.01)
2144: stepName = "helpers.BodyVolume"
2145: volume17 = BodyVolume(doc)
2146: stepName = "model.Rounds.AddVariable"
2147: array21 = TypedArray("Edge", New Object() {edge13})
2148: array22 = TypedArray("Vertex", New Object() {vertex14, vertex15})
2149: array23 = TypedArray("Double", New Object() {0.003, 0.001})
2150: round16 = model.Rounds.AddVariable(1, array21, 2, array22, array23)
2151: stepName = "helpers.CheckFeature"
2152: CheckFeature(doc, round16, volume17, "change", "model.Rounds.AddVariable", False)
            Case "P05a"
2154: stepName = "helpers.BasePlane"
2155: plane1 = BasePlane(doc, "XY")
2156: stepName = "doc.ProfileSets.Add"
2157: ps2 = doc.ProfileSets.Add()
2158: stepName = "ps2.Profiles.Add"
2159: profile3 = ps2.Profiles.Add(plane1)
2160: stepName = "profile3.Lines2d.AddBy2Points"
2161: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
2162: stepName = "profile3.Lines2d.AddBy2Points"
2163: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
2164: stepName = "profile3.Lines2d.AddBy2Points"
2165: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
2166: stepName = "profile3.Lines2d.AddBy2Points"
2167: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
2168: stepName = "profile3.Relations2d.AddKeypoint"
2169: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
2170: stepName = "profile3.Relations2d.AddKeypoint"
2171: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
2172: stepName = "profile3.Relations2d.AddKeypoint"
2173: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
2174: stepName = "profile3.Relations2d.AddKeypoint"
2175: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
2176: stepName = "profile3.Relations2d.AddFix"
2177: profile3.Relations2d.AddFix(line4)
2178: stepName = "profile3.Relations2d.AddFix"
2179: profile3.Relations2d.AddFix(line6)
2180: stepName = "profile3.Dimensions.Constraint"
2181: profile3.Dimensions.Constraint = False
2182: stepName = "profile3.Dimensions.AddLength"
2183: dimension8 = profile3.Dimensions.AddLength(line4)
2184: stepName = "profile3.Dimensions.AddLength"
2185: dimension9 = profile3.Dimensions.AddLength(line5)
2186: stepName = "profile3.End"
2187: validation10 = profile3.[End](12)
2188: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
2189: stepName = "profile3.Visible"
2190: profile3.Visible = False
2191: stepName = "helpers.BodyVolume"
2192: volume11 = BodyVolume(doc)
2193: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
2194: array24 = TypedArray("Profile", New Object() {profile3})
2195: model = doc.Models.AddFiniteExtrudedProtrusion(1, array24, PlaneSide(plane1, 2, 2), 0.01)
2196: stepName = "helpers.CheckFeature"
2197: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
2198: stepName = "model.ExtrudedProtrusions.Item"
2199: feature12 = model.ExtrudedProtrusions.Item(1)
2200: stepName = "helpers.EdgeAt"
2201: edge13 = EdgeAt(model, 0.0, 0.015, 0.01, 0)
2202: stepName = "helpers.BodyVolume"
2203: volume15 = BodyVolume(doc)
2204: stepName = "model.Chamfers.AddEqualSetback"
2205: array25 = TypedArray("Edge", New Object() {edge13})
2206: chamfer14 = model.Chamfers.AddEqualSetback(1, array25, 0.001)
2207: stepName = "helpers.CheckFeature"
2208: CheckFeature(doc, chamfer14, volume15, "change", "model.Chamfers.AddEqualSetback", False)
            Case "P05b"
2210: stepName = "helpers.BasePlane"
2211: plane1 = BasePlane(doc, "XY")
2212: stepName = "doc.ProfileSets.Add"
2213: ps2 = doc.ProfileSets.Add()
2214: stepName = "ps2.Profiles.Add"
2215: profile3 = ps2.Profiles.Add(plane1)
2216: stepName = "profile3.Lines2d.AddBy2Points"
2217: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
2218: stepName = "profile3.Lines2d.AddBy2Points"
2219: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
2220: stepName = "profile3.Lines2d.AddBy2Points"
2221: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
2222: stepName = "profile3.Lines2d.AddBy2Points"
2223: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
2224: stepName = "profile3.Relations2d.AddKeypoint"
2225: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
2226: stepName = "profile3.Relations2d.AddKeypoint"
2227: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
2228: stepName = "profile3.Relations2d.AddKeypoint"
2229: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
2230: stepName = "profile3.Relations2d.AddKeypoint"
2231: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
2232: stepName = "profile3.Relations2d.AddFix"
2233: profile3.Relations2d.AddFix(line4)
2234: stepName = "profile3.Relations2d.AddFix"
2235: profile3.Relations2d.AddFix(line6)
2236: stepName = "profile3.Dimensions.Constraint"
2237: profile3.Dimensions.Constraint = False
2238: stepName = "profile3.Dimensions.AddLength"
2239: dimension8 = profile3.Dimensions.AddLength(line4)
2240: stepName = "profile3.Dimensions.AddLength"
2241: dimension9 = profile3.Dimensions.AddLength(line5)
2242: stepName = "profile3.End"
2243: validation10 = profile3.[End](12)
2244: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
2245: stepName = "profile3.Visible"
2246: profile3.Visible = False
2247: stepName = "helpers.BodyVolume"
2248: volume11 = BodyVolume(doc)
2249: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
2250: array26 = TypedArray("Profile", New Object() {profile3})
2251: model = doc.Models.AddFiniteExtrudedProtrusion(1, array26, PlaneSide(plane1, 2, 2), 0.01)
2252: stepName = "helpers.CheckFeature"
2253: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
2254: stepName = "model.ExtrudedProtrusions.Item"
2255: feature12 = model.ExtrudedProtrusions.Item(1)
2256: stepName = "helpers.EdgeAt"
2257: edge13 = EdgeAt(model, 0.0, 0.015, 0.01, 0)
2258: stepName = "helpers.BodyVolume"
2259: volume15 = BodyVolume(doc)
2260: stepName = "model.Chamfers.AddEqualSetback"
2261: array27 = TypedArray("Edge", New Object() {edge13})
2262: chamfer14 = model.Chamfers.AddEqualSetback(1, array27, 0.0015)
2263: stepName = "helpers.CheckFeature"
2264: CheckFeature(doc, chamfer14, volume15, "change", "model.Chamfers.AddEqualSetback", False)
            Case "P05c"
2266: stepName = "helpers.BasePlane"
2267: plane1 = BasePlane(doc, "XY")
2268: stepName = "doc.ProfileSets.Add"
2269: ps2 = doc.ProfileSets.Add()
2270: stepName = "ps2.Profiles.Add"
2271: profile3 = ps2.Profiles.Add(plane1)
2272: stepName = "profile3.Lines2d.AddBy2Points"
2273: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
2274: stepName = "profile3.Lines2d.AddBy2Points"
2275: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
2276: stepName = "profile3.Lines2d.AddBy2Points"
2277: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
2278: stepName = "profile3.Lines2d.AddBy2Points"
2279: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
2280: stepName = "profile3.Relations2d.AddKeypoint"
2281: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
2282: stepName = "profile3.Relations2d.AddKeypoint"
2283: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
2284: stepName = "profile3.Relations2d.AddKeypoint"
2285: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
2286: stepName = "profile3.Relations2d.AddKeypoint"
2287: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
2288: stepName = "profile3.Relations2d.AddFix"
2289: profile3.Relations2d.AddFix(line4)
2290: stepName = "profile3.Relations2d.AddFix"
2291: profile3.Relations2d.AddFix(line6)
2292: stepName = "profile3.Dimensions.Constraint"
2293: profile3.Dimensions.Constraint = False
2294: stepName = "profile3.Dimensions.AddLength"
2295: dimension8 = profile3.Dimensions.AddLength(line4)
2296: stepName = "profile3.Dimensions.AddLength"
2297: dimension9 = profile3.Dimensions.AddLength(line5)
2298: stepName = "profile3.End"
2299: validation10 = profile3.[End](12)
2300: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
2301: stepName = "profile3.Visible"
2302: profile3.Visible = False
2303: stepName = "helpers.BodyVolume"
2304: volume11 = BodyVolume(doc)
2305: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
2306: array28 = TypedArray("Profile", New Object() {profile3})
2307: model = doc.Models.AddFiniteExtrudedProtrusion(1, array28, PlaneSide(plane1, 2, 2), 0.01)
2308: stepName = "helpers.CheckFeature"
2309: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
2310: stepName = "model.ExtrudedProtrusions.Item"
2311: feature12 = model.ExtrudedProtrusions.Item(1)
2312: stepName = "helpers.EdgeAt"
2313: edge13 = EdgeAt(model, 0.0, 0.015, 0.01, 0)
2314: stepName = "helpers.ChamferFace"
2315: face14 = ChamferFace(model, edge13, False)
2316: stepName = "helpers.BodyVolume"
2317: volume16 = BodyVolume(doc)
2318: stepName = "model.Chamfers.AddUnequalSetback"
2319: array29 = TypedArray("Edge", New Object() {edge13})
2320: chamfer15 = model.Chamfers.AddUnequalSetback(face14, 1, array29, 0.001, 0.002)
2321: stepName = "helpers.CheckFeature"
2322: CheckFeature(doc, chamfer15, volume16, "change", "model.Chamfers.AddUnequalSetback", False)
            Case "P05d"
2324: stepName = "helpers.BasePlane"
2325: plane1 = BasePlane(doc, "XY")
2326: stepName = "doc.ProfileSets.Add"
2327: ps2 = doc.ProfileSets.Add()
2328: stepName = "ps2.Profiles.Add"
2329: profile3 = ps2.Profiles.Add(plane1)
2330: stepName = "profile3.Lines2d.AddBy2Points"
2331: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
2332: stepName = "profile3.Lines2d.AddBy2Points"
2333: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
2334: stepName = "profile3.Lines2d.AddBy2Points"
2335: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
2336: stepName = "profile3.Lines2d.AddBy2Points"
2337: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
2338: stepName = "profile3.Relations2d.AddKeypoint"
2339: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
2340: stepName = "profile3.Relations2d.AddKeypoint"
2341: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
2342: stepName = "profile3.Relations2d.AddKeypoint"
2343: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
2344: stepName = "profile3.Relations2d.AddKeypoint"
2345: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
2346: stepName = "profile3.Relations2d.AddFix"
2347: profile3.Relations2d.AddFix(line4)
2348: stepName = "profile3.Relations2d.AddFix"
2349: profile3.Relations2d.AddFix(line6)
2350: stepName = "profile3.Dimensions.Constraint"
2351: profile3.Dimensions.Constraint = False
2352: stepName = "profile3.Dimensions.AddLength"
2353: dimension8 = profile3.Dimensions.AddLength(line4)
2354: stepName = "profile3.Dimensions.AddLength"
2355: dimension9 = profile3.Dimensions.AddLength(line5)
2356: stepName = "profile3.End"
2357: validation10 = profile3.[End](12)
2358: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
2359: stepName = "profile3.Visible"
2360: profile3.Visible = False
2361: stepName = "helpers.BodyVolume"
2362: volume11 = BodyVolume(doc)
2363: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
2364: array30 = TypedArray("Profile", New Object() {profile3})
2365: model = doc.Models.AddFiniteExtrudedProtrusion(1, array30, PlaneSide(plane1, 2, 2), 0.01)
2366: stepName = "helpers.CheckFeature"
2367: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
2368: stepName = "model.ExtrudedProtrusions.Item"
2369: feature12 = model.ExtrudedProtrusions.Item(1)
2370: stepName = "helpers.EdgeAt"
2371: edge13 = EdgeAt(model, 0.0, 0.015, 0.01, 0)
2372: stepName = "helpers.ChamferFace"
2373: face14 = ChamferFace(model, edge13, True)
2374: stepName = "helpers.BodyVolume"
2375: volume16 = BodyVolume(doc)
2376: stepName = "model.Chamfers.AddUnequalSetback"
2377: array31 = TypedArray("Edge", New Object() {edge13})
2378: chamfer15 = model.Chamfers.AddUnequalSetback(face14, 1, array31, 0.001, 0.002)
2379: stepName = "helpers.CheckFeature"
2380: CheckFeature(doc, chamfer15, volume16, "change", "model.Chamfers.AddUnequalSetback", False)
            Case "P05e"
2382: stepName = "helpers.BasePlane"
2383: plane1 = BasePlane(doc, "XY")
2384: stepName = "doc.ProfileSets.Add"
2385: ps2 = doc.ProfileSets.Add()
2386: stepName = "ps2.Profiles.Add"
2387: profile3 = ps2.Profiles.Add(plane1)
2388: stepName = "profile3.Lines2d.AddBy2Points"
2389: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
2390: stepName = "profile3.Lines2d.AddBy2Points"
2391: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
2392: stepName = "profile3.Lines2d.AddBy2Points"
2393: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
2394: stepName = "profile3.Lines2d.AddBy2Points"
2395: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
2396: stepName = "profile3.Relations2d.AddKeypoint"
2397: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
2398: stepName = "profile3.Relations2d.AddKeypoint"
2399: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
2400: stepName = "profile3.Relations2d.AddKeypoint"
2401: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
2402: stepName = "profile3.Relations2d.AddKeypoint"
2403: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
2404: stepName = "profile3.Relations2d.AddFix"
2405: profile3.Relations2d.AddFix(line4)
2406: stepName = "profile3.Relations2d.AddFix"
2407: profile3.Relations2d.AddFix(line6)
2408: stepName = "profile3.Dimensions.Constraint"
2409: profile3.Dimensions.Constraint = False
2410: stepName = "profile3.Dimensions.AddLength"
2411: dimension8 = profile3.Dimensions.AddLength(line4)
2412: stepName = "profile3.Dimensions.AddLength"
2413: dimension9 = profile3.Dimensions.AddLength(line5)
2414: stepName = "profile3.End"
2415: validation10 = profile3.[End](12)
2416: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
2417: stepName = "profile3.Visible"
2418: profile3.Visible = False
2419: stepName = "helpers.BodyVolume"
2420: volume11 = BodyVolume(doc)
2421: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
2422: array32 = TypedArray("Profile", New Object() {profile3})
2423: model = doc.Models.AddFiniteExtrudedProtrusion(1, array32, PlaneSide(plane1, 2, 2), 0.01)
2424: stepName = "helpers.CheckFeature"
2425: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
2426: stepName = "model.ExtrudedProtrusions.Item"
2427: feature12 = model.ExtrudedProtrusions.Item(1)
2428: stepName = "helpers.EdgeAt"
2429: edge13 = EdgeAt(model, 0.0, 0.015, 0.01, 0)
2430: stepName = "helpers.FaceAt"
2431: face14 = FaceAt(model, 0.0, 0.0, 0.01, 0, 0, 1)
2432: stepName = "helpers.BodyVolume"
2433: volume16 = BodyVolume(doc)
2434: stepName = "model.Chamfers.AddSetbackAngle"
2435: array33 = TypedArray("Edge", New Object() {edge13})
2436: chamfer15 = model.Chamfers.AddSetbackAngle(face14, 1, array33, 0.002, 0.5235987755982988)
2437: stepName = "helpers.CheckFeature"
2438: CheckFeature(doc, chamfer15, volume16, "change", "model.Chamfers.AddSetbackAngle", False)
            Case "P05f"
2440: stepName = "helpers.BasePlane"
2441: plane1 = BasePlane(doc, "XY")
2442: stepName = "doc.ProfileSets.Add"
2443: ps2 = doc.ProfileSets.Add()
2444: stepName = "ps2.Profiles.Add"
2445: profile3 = ps2.Profiles.Add(plane1)
2446: stepName = "profile3.Lines2d.AddBy2Points"
2447: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
2448: stepName = "profile3.Lines2d.AddBy2Points"
2449: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
2450: stepName = "profile3.Lines2d.AddBy2Points"
2451: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
2452: stepName = "profile3.Lines2d.AddBy2Points"
2453: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
2454: stepName = "profile3.Relations2d.AddKeypoint"
2455: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
2456: stepName = "profile3.Relations2d.AddKeypoint"
2457: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
2458: stepName = "profile3.Relations2d.AddKeypoint"
2459: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
2460: stepName = "profile3.Relations2d.AddKeypoint"
2461: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
2462: stepName = "profile3.Relations2d.AddFix"
2463: profile3.Relations2d.AddFix(line4)
2464: stepName = "profile3.Relations2d.AddFix"
2465: profile3.Relations2d.AddFix(line6)
2466: stepName = "profile3.Dimensions.Constraint"
2467: profile3.Dimensions.Constraint = False
2468: stepName = "profile3.Dimensions.AddLength"
2469: dimension8 = profile3.Dimensions.AddLength(line4)
2470: stepName = "profile3.Dimensions.AddLength"
2471: dimension9 = profile3.Dimensions.AddLength(line5)
2472: stepName = "profile3.End"
2473: validation10 = profile3.[End](12)
2474: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
2475: stepName = "profile3.Visible"
2476: profile3.Visible = False
2477: stepName = "helpers.BodyVolume"
2478: volume11 = BodyVolume(doc)
2479: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
2480: array34 = TypedArray("Profile", New Object() {profile3})
2481: model = doc.Models.AddFiniteExtrudedProtrusion(1, array34, PlaneSide(plane1, 2, 2), 0.01)
2482: stepName = "helpers.CheckFeature"
2483: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
2484: stepName = "model.ExtrudedProtrusions.Item"
2485: feature12 = model.ExtrudedProtrusions.Item(1)
2486: stepName = "helpers.EdgeAt"
2487: edge13 = EdgeAt(model, 0.0, 0.015, 0.01, 0)
2488: stepName = "helpers.FaceAt"
2489: face14 = FaceAt(model, 0.0, 0.0, 0.01, 0, 0, 1)
2490: stepName = "helpers.OtherFace"
2491: face15 = OtherFace(model, edge13, face14)
2492: stepName = "helpers.BodyVolume"
2493: volume17 = BodyVolume(doc)
2494: stepName = "model.Chamfers.AddSetbackAngle"
2495: array35 = TypedArray("Edge", New Object() {edge13})
2496: chamfer16 = model.Chamfers.AddSetbackAngle(face15, 1, array35, 0.002, 0.5235987755982988)
2497: stepName = "helpers.CheckFeature"
2498: CheckFeature(doc, chamfer16, volume17, "change", "model.Chamfers.AddSetbackAngle", False)
            Case "P06a"
2500: stepName = "helpers.BasePlane"
2501: plane1 = BasePlane(doc, "XY")
2502: stepName = "doc.ProfileSets.Add"
2503: ps2 = doc.ProfileSets.Add()
2504: stepName = "ps2.Profiles.Add"
2505: profile3 = ps2.Profiles.Add(plane1)
2506: stepName = "profile3.Lines2d.AddBy2Points"
2507: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
2508: stepName = "profile3.Lines2d.AddBy2Points"
2509: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
2510: stepName = "profile3.Lines2d.AddBy2Points"
2511: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
2512: stepName = "profile3.Lines2d.AddBy2Points"
2513: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
2514: stepName = "profile3.Relations2d.AddKeypoint"
2515: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
2516: stepName = "profile3.Relations2d.AddKeypoint"
2517: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
2518: stepName = "profile3.Relations2d.AddKeypoint"
2519: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
2520: stepName = "profile3.Relations2d.AddKeypoint"
2521: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
2522: stepName = "profile3.Relations2d.AddFix"
2523: profile3.Relations2d.AddFix(line4)
2524: stepName = "profile3.Relations2d.AddFix"
2525: profile3.Relations2d.AddFix(line6)
2526: stepName = "profile3.Dimensions.Constraint"
2527: profile3.Dimensions.Constraint = False
2528: stepName = "profile3.Dimensions.AddLength"
2529: dimension8 = profile3.Dimensions.AddLength(line4)
2530: stepName = "profile3.Dimensions.AddLength"
2531: dimension9 = profile3.Dimensions.AddLength(line5)
2532: stepName = "profile3.End"
2533: validation10 = profile3.[End](12)
2534: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
2535: stepName = "profile3.Visible"
2536: profile3.Visible = False
2537: stepName = "helpers.BodyVolume"
2538: volume11 = BodyVolume(doc)
2539: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
2540: array36 = TypedArray("Profile", New Object() {profile3})
2541: model = doc.Models.AddFiniteExtrudedProtrusion(1, array36, PlaneSide(plane1, 2, 2), 0.01)
2542: stepName = "helpers.CheckFeature"
2543: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
2544: stepName = "model.ExtrudedProtrusions.Item"
2545: feature12 = model.ExtrudedProtrusions.Item(1)
2546: stepName = "helpers.FaceAt"
2547: face14 = FaceAt(model, 0.0, 0.0, 0.01, 0, 0, 1)
2548: stepName = "helpers.BodyVolume"
2549: volume15 = BodyVolume(doc)
2550: stepName = "model.Thinwalls.Add"
2551: array37 = TypedArray("Face", New Object() {face14})
2552: thinwall13 = model.Thinwalls.Add(ApiConstant("FeaturePropertyConstants", "igInside"), 0.0015, array37)
2553: stepName = "helpers.CheckFeature"
2554: CheckFeature(doc, thinwall13, volume15, "change", "model.Thinwalls.Add", False)
            Case "P06b"
2556: stepName = "helpers.BasePlane"
2557: plane1 = BasePlane(doc, "XY")
2558: stepName = "doc.ProfileSets.Add"
2559: ps2 = doc.ProfileSets.Add()
2560: stepName = "ps2.Profiles.Add"
2561: profile3 = ps2.Profiles.Add(plane1)
2562: stepName = "profile3.Lines2d.AddBy2Points"
2563: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
2564: stepName = "profile3.Lines2d.AddBy2Points"
2565: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
2566: stepName = "profile3.Lines2d.AddBy2Points"
2567: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
2568: stepName = "profile3.Lines2d.AddBy2Points"
2569: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
2570: stepName = "profile3.Relations2d.AddKeypoint"
2571: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
2572: stepName = "profile3.Relations2d.AddKeypoint"
2573: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
2574: stepName = "profile3.Relations2d.AddKeypoint"
2575: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
2576: stepName = "profile3.Relations2d.AddKeypoint"
2577: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
2578: stepName = "profile3.Relations2d.AddFix"
2579: profile3.Relations2d.AddFix(line4)
2580: stepName = "profile3.Relations2d.AddFix"
2581: profile3.Relations2d.AddFix(line6)
2582: stepName = "profile3.Dimensions.Constraint"
2583: profile3.Dimensions.Constraint = False
2584: stepName = "profile3.Dimensions.AddLength"
2585: dimension8 = profile3.Dimensions.AddLength(line4)
2586: stepName = "profile3.Dimensions.AddLength"
2587: dimension9 = profile3.Dimensions.AddLength(line5)
2588: stepName = "profile3.End"
2589: validation10 = profile3.[End](12)
2590: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
2591: stepName = "profile3.Visible"
2592: profile3.Visible = False
2593: stepName = "helpers.BodyVolume"
2594: volume11 = BodyVolume(doc)
2595: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
2596: array38 = TypedArray("Profile", New Object() {profile3})
2597: model = doc.Models.AddFiniteExtrudedProtrusion(1, array38, PlaneSide(plane1, 2, 2), 0.01)
2598: stepName = "helpers.CheckFeature"
2599: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
2600: stepName = "model.ExtrudedProtrusions.Item"
2601: feature12 = model.ExtrudedProtrusions.Item(1)
2602: stepName = "helpers.FaceAt"
2603: face14 = FaceAt(model, 0.0, 0.0, 0.01, 0, 0, 1)
2604: stepName = "helpers.BodyVolume"
2605: volume15 = BodyVolume(doc)
2606: stepName = "model.Thinwalls.Add"
2607: array39 = TypedArray("Face", New Object() {face14})
2608: thinwall13 = model.Thinwalls.Add(ApiConstant("FeaturePropertyConstants", "igInside"), 0.002, array39)
2609: stepName = "helpers.CheckFeature"
2610: CheckFeature(doc, thinwall13, volume15, "change", "model.Thinwalls.Add", False)
            Case "P07a"
2612: stepName = "helpers.BasePlane"
2613: plane1 = BasePlane(doc, "XY")
2614: stepName = "doc.ProfileSets.Add"
2615: ps2 = doc.ProfileSets.Add()
2616: stepName = "ps2.Profiles.Add"
2617: profile3 = ps2.Profiles.Add(plane1)
2618: stepName = "profile3.Lines2d.AddBy2Points"
2619: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.06, 0.0, 0.0, 0), Coordinate(profile3, 0.06, 0.0, 0.0, 1))
2620: stepName = "profile3.Lines2d.AddBy2Points"
2621: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.06, 0.0, 0.0, 0), Coordinate(profile3, 0.06, 0.0, 0.0, 1), Coordinate(profile3, 0.06, 0.04, 0.0, 0), Coordinate(profile3, 0.06, 0.04, 0.0, 1))
2622: stepName = "profile3.Lines2d.AddBy2Points"
2623: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.06, 0.04, 0.0, 0), Coordinate(profile3, 0.06, 0.04, 0.0, 1), Coordinate(profile3, 0.0, 0.04, 0.0, 0), Coordinate(profile3, 0.0, 0.04, 0.0, 1))
2624: stepName = "profile3.Lines2d.AddBy2Points"
2625: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.04, 0.0, 0), Coordinate(profile3, 0.0, 0.04, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
2626: stepName = "profile3.Relations2d.AddKeypoint"
2627: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
2628: stepName = "profile3.Relations2d.AddKeypoint"
2629: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
2630: stepName = "profile3.Relations2d.AddKeypoint"
2631: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
2632: stepName = "profile3.Relations2d.AddKeypoint"
2633: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
2634: stepName = "profile3.Relations2d.AddFix"
2635: profile3.Relations2d.AddFix(line4)
2636: stepName = "profile3.Relations2d.AddFix"
2637: profile3.Relations2d.AddFix(line6)
2638: stepName = "profile3.Dimensions.Constraint"
2639: profile3.Dimensions.Constraint = False
2640: stepName = "profile3.Dimensions.AddLength"
2641: dimension8 = profile3.Dimensions.AddLength(line4)
2642: stepName = "profile3.Dimensions.AddLength"
2643: dimension9 = profile3.Dimensions.AddLength(line5)
2644: stepName = "profile3.End"
2645: validation10 = profile3.[End](12)
2646: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
2647: stepName = "profile3.Visible"
2648: profile3.Visible = False
2649: stepName = "helpers.BodyVolume"
2650: volume11 = BodyVolume(doc)
2651: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
2652: array40 = TypedArray("Profile", New Object() {profile3})
2653: model = doc.Models.AddFiniteExtrudedProtrusion(1, array40, PlaneSide(plane1, 2, 2), 0.005)
2654: stepName = "helpers.CheckFeature"
2655: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
2656: stepName = "model.ExtrudedProtrusions.Item"
2657: feature12 = model.ExtrudedProtrusions.Item(1)
2658: stepName = "helpers.FaceAt"
2659: face13 = FaceAt(model, 0.005, 0.005, 0.005, 0, 0, 1)
2660: stepName = "doc.RefPlanes.AddParallelByDistance"
2661: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
2662: stepName = "doc.ProfileSets.Add"
2663: ps15 = doc.ProfileSets.Add()
2664: stepName = "ps15.Profiles.Add"
2665: profile16 = ps15.Profiles.Add(plane14)
2666: stepName = "profile16.Holes2d.Add"
2667: point17 = profile16.Holes2d.Add(Coordinate(profile16, 0.005, 0.005, 0.005, 0), Coordinate(profile16, 0.005, 0.005, 0.005, 1))
2668: stepName = "profile16.End"
2669: validation18 = profile16.[End](1)
2670: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
2671: stepName = "profile16.Visible"
2672: profile16.Visible = False
2673: stepName = "doc.HoleDataCollection.Add"
2674: holedata19 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.004, 0.0, 0.0, 0.0, 0.0, 0)
2675: stepName = "helpers.BodyVolume"
2676: volume21 = BodyVolume(doc)
2677: stepName = "model.Holes.AddThroughAll"
2678: hole20 = model.Holes.AddThroughAll(profile16, 1, holedata19)
2679: stepName = "helpers.CheckFeature"
2680: CheckFeature(doc, hole20, volume21, "change", "model.Holes.AddThroughAll", False)
2681: stepName = "helpers.BasePlane"
2682: plane22 = BasePlane(doc, "XY")
2683: stepName = "helpers.BodyVolume"
2684: volume24 = BodyVolume(doc)
2685: stepName = "model.Patterns.AddByRectangular"
2686: array41 = TypedArray("Hole", New Object() {hole20})
2687: pattern23 = model.Patterns.AddByRectangular(1, array41, plane22, 3, 2, 0.01, 0.01, 0, ApiConstant("PatternOffsetTypeConstants", "sePatternFixedOffset"), 0)
2688: stepName = "helpers.CheckFeature"
2689: CheckFeature(doc, pattern23, volume24, "change", "model.Patterns.AddByRectangular", False)
            Case "P07b"
2691: stepName = "helpers.BasePlane"
2692: plane1 = BasePlane(doc, "XY")
2693: stepName = "doc.ProfileSets.Add"
2694: ps2 = doc.ProfileSets.Add()
2695: stepName = "ps2.Profiles.Add"
2696: profile3 = ps2.Profiles.Add(plane1)
2697: stepName = "profile3.Lines2d.AddBy2Points"
2698: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.06, 0.0, 0.0, 0), Coordinate(profile3, 0.06, 0.0, 0.0, 1))
2699: stepName = "profile3.Lines2d.AddBy2Points"
2700: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.06, 0.0, 0.0, 0), Coordinate(profile3, 0.06, 0.0, 0.0, 1), Coordinate(profile3, 0.06, 0.04, 0.0, 0), Coordinate(profile3, 0.06, 0.04, 0.0, 1))
2701: stepName = "profile3.Lines2d.AddBy2Points"
2702: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.06, 0.04, 0.0, 0), Coordinate(profile3, 0.06, 0.04, 0.0, 1), Coordinate(profile3, 0.0, 0.04, 0.0, 0), Coordinate(profile3, 0.0, 0.04, 0.0, 1))
2703: stepName = "profile3.Lines2d.AddBy2Points"
2704: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.04, 0.0, 0), Coordinate(profile3, 0.0, 0.04, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
2705: stepName = "profile3.Relations2d.AddKeypoint"
2706: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
2707: stepName = "profile3.Relations2d.AddKeypoint"
2708: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
2709: stepName = "profile3.Relations2d.AddKeypoint"
2710: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
2711: stepName = "profile3.Relations2d.AddKeypoint"
2712: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
2713: stepName = "profile3.Relations2d.AddFix"
2714: profile3.Relations2d.AddFix(line4)
2715: stepName = "profile3.Relations2d.AddFix"
2716: profile3.Relations2d.AddFix(line6)
2717: stepName = "profile3.Dimensions.Constraint"
2718: profile3.Dimensions.Constraint = False
2719: stepName = "profile3.Dimensions.AddLength"
2720: dimension8 = profile3.Dimensions.AddLength(line4)
2721: stepName = "profile3.Dimensions.AddLength"
2722: dimension9 = profile3.Dimensions.AddLength(line5)
2723: stepName = "profile3.End"
2724: validation10 = profile3.[End](12)
2725: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
2726: stepName = "profile3.Visible"
2727: profile3.Visible = False
2728: stepName = "helpers.BodyVolume"
2729: volume11 = BodyVolume(doc)
2730: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
2731: array42 = TypedArray("Profile", New Object() {profile3})
2732: model = doc.Models.AddFiniteExtrudedProtrusion(1, array42, PlaneSide(plane1, 2, 2), 0.005)
2733: stepName = "helpers.CheckFeature"
2734: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
2735: stepName = "model.ExtrudedProtrusions.Item"
2736: feature12 = model.ExtrudedProtrusions.Item(1)
2737: stepName = "helpers.FaceAt"
2738: face13 = FaceAt(model, 0.005, 0.005, 0.005, 0, 0, 1)
2739: stepName = "doc.RefPlanes.AddParallelByDistance"
2740: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
2741: stepName = "doc.ProfileSets.Add"
2742: ps15 = doc.ProfileSets.Add()
2743: stepName = "ps15.Profiles.Add"
2744: profile16 = ps15.Profiles.Add(plane14)
2745: stepName = "profile16.Holes2d.Add"
2746: point17 = profile16.Holes2d.Add(Coordinate(profile16, 0.005, 0.005, 0.005, 0), Coordinate(profile16, 0.005, 0.005, 0.005, 1))
2747: stepName = "profile16.End"
2748: validation18 = profile16.[End](1)
2749: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
2750: stepName = "profile16.Visible"
2751: profile16.Visible = False
2752: stepName = "doc.HoleDataCollection.Add"
2753: holedata19 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.004, 0.0, 0.0, 0.0, 0.0, 0)
2754: stepName = "helpers.BodyVolume"
2755: volume21 = BodyVolume(doc)
2756: stepName = "model.Holes.AddThroughAll"
2757: hole20 = model.Holes.AddThroughAll(profile16, 1, holedata19)
2758: stepName = "helpers.CheckFeature"
2759: CheckFeature(doc, hole20, volume21, "change", "model.Holes.AddThroughAll", False)
2760: stepName = "helpers.BasePlane"
2761: plane22 = BasePlane(doc, "XY")
2762: stepName = "helpers.BodyVolume"
2763: volume24 = BodyVolume(doc)
2764: stepName = "model.Patterns.AddByRectangular"
2765: array43 = TypedArray("Hole", New Object() {hole20})
2766: pattern23 = model.Patterns.AddByRectangular(1, array43, plane22, 4, 2, 0.01, 0.01, 0, ApiConstant("PatternOffsetTypeConstants", "sePatternFixedOffset"), 0)
2767: stepName = "helpers.CheckFeature"
2768: CheckFeature(doc, pattern23, volume24, "change", "model.Patterns.AddByRectangular", False)
            Case "P08a"
2770: stepName = "helpers.BasePlane"
2771: plane1 = BasePlane(doc, "XY")
2772: stepName = "doc.ProfileSets.Add"
2773: ps2 = doc.ProfileSets.Add()
2774: stepName = "ps2.Profiles.Add"
2775: profile3 = ps2.Profiles.Add(plane1)
2776: stepName = "profile3.Circles2d.AddByCenterRadius"
2777: circle4 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), 0.03)
2778: stepName = "profile3.Relations2d.AddFix"
2779: profile3.Relations2d.AddFix(circle4)
2780: stepName = "profile3.Dimensions.Constraint"
2781: profile3.Dimensions.Constraint = False
2782: stepName = "profile3.Dimensions.AddCircularDiameter"
2783: dimension5 = profile3.Dimensions.AddCircularDiameter(circle4)
2784: stepName = "profile3.End"
2785: validation6 = profile3.[End](12)
2786: If CInt(validation6) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation6))
2787: stepName = "profile3.Visible"
2788: profile3.Visible = False
2789: stepName = "helpers.BodyVolume"
2790: volume7 = BodyVolume(doc)
2791: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
2792: array44 = TypedArray("Profile", New Object() {profile3})
2793: model = doc.Models.AddFiniteExtrudedProtrusion(1, array44, PlaneSide(plane1, 2, 2), 0.005)
2794: stepName = "helpers.CheckFeature"
2795: CheckFeature(doc, model, volume7, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
2796: stepName = "model.ExtrudedProtrusions.Item"
2797: feature8 = model.ExtrudedProtrusions.Item(1)
2798: stepName = "helpers.FaceAt"
2799: face9 = FaceAt(model, 0.02, 0.0, 0.005, 0, 0, 1)
2800: stepName = "doc.RefPlanes.AddParallelByDistance"
2801: plane10 = doc.RefPlanes.AddParallelByDistance(face9, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
2802: stepName = "doc.ProfileSets.Add"
2803: ps11 = doc.ProfileSets.Add()
2804: stepName = "ps11.Profiles.Add"
2805: profile12 = ps11.Profiles.Add(plane10)
2806: stepName = "profile12.Holes2d.Add"
2807: point13 = profile12.Holes2d.Add(Coordinate(profile12, 0.02, 0.0, 0.005, 0), Coordinate(profile12, 0.02, 0.0, 0.005, 1))
2808: stepName = "profile12.End"
2809: validation14 = profile12.[End](1)
2810: If CInt(validation14) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation14))
2811: stepName = "profile12.Visible"
2812: profile12.Visible = False
2813: stepName = "doc.HoleDataCollection.Add"
2814: holedata15 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.006, 0.0, 0.0, 0.0, 0.0, 0)
2815: stepName = "helpers.BodyVolume"
2816: volume17 = BodyVolume(doc)
2817: stepName = "model.Holes.AddThroughAll"
2818: hole16 = model.Holes.AddThroughAll(profile12, 1, holedata15)
2819: stepName = "helpers.CheckFeature"
2820: CheckFeature(doc, hole16, volume17, "change", "model.Holes.AddThroughAll", False)
2821: stepName = "helpers.BasePlane"
2822: plane18 = BasePlane(doc, "XY")
2823: stepName = "helpers.BodyVolume"
2824: volume20 = BodyVolume(doc)
2825: stepName = "model.Patterns.AddByCircular"
2826: array45 = TypedArray("Hole", New Object() {hole16})
2827: array46 = TypedArray("Double", New Object() {0, 0, 0})
2828: pattern19 = model.Patterns.AddByCircular(1, array45, plane18, 6, 1.0471975511965976, array46, ApiConstant("PatternOffsetTypeConstants", "sePatternFixedOffset"), ApiConstant("PatternCurveAnchorSideConstants", "sePatternCurveLeftSide"), False)
2829: stepName = "helpers.CheckFeature"
2830: CheckFeature(doc, pattern19, volume20, "change", "model.Patterns.AddByCircular", False)
            Case "P08b"
2832: stepName = "helpers.BasePlane"
2833: plane1 = BasePlane(doc, "XY")
2834: stepName = "doc.ProfileSets.Add"
2835: ps2 = doc.ProfileSets.Add()
2836: stepName = "ps2.Profiles.Add"
2837: profile3 = ps2.Profiles.Add(plane1)
2838: stepName = "profile3.Circles2d.AddByCenterRadius"
2839: circle4 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), 0.03)
2840: stepName = "profile3.Relations2d.AddFix"
2841: profile3.Relations2d.AddFix(circle4)
2842: stepName = "profile3.Dimensions.Constraint"
2843: profile3.Dimensions.Constraint = False
2844: stepName = "profile3.Dimensions.AddCircularDiameter"
2845: dimension5 = profile3.Dimensions.AddCircularDiameter(circle4)
2846: stepName = "profile3.End"
2847: validation6 = profile3.[End](12)
2848: If CInt(validation6) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation6))
2849: stepName = "profile3.Visible"
2850: profile3.Visible = False
2851: stepName = "helpers.BodyVolume"
2852: volume7 = BodyVolume(doc)
2853: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
2854: array47 = TypedArray("Profile", New Object() {profile3})
2855: model = doc.Models.AddFiniteExtrudedProtrusion(1, array47, PlaneSide(plane1, 2, 2), 0.005)
2856: stepName = "helpers.CheckFeature"
2857: CheckFeature(doc, model, volume7, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
2858: stepName = "model.ExtrudedProtrusions.Item"
2859: feature8 = model.ExtrudedProtrusions.Item(1)
2860: stepName = "helpers.FaceAt"
2861: face9 = FaceAt(model, 0.02, 0.0, 0.005, 0, 0, 1)
2862: stepName = "doc.RefPlanes.AddParallelByDistance"
2863: plane10 = doc.RefPlanes.AddParallelByDistance(face9, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
2864: stepName = "doc.ProfileSets.Add"
2865: ps11 = doc.ProfileSets.Add()
2866: stepName = "ps11.Profiles.Add"
2867: profile12 = ps11.Profiles.Add(plane10)
2868: stepName = "profile12.Holes2d.Add"
2869: point13 = profile12.Holes2d.Add(Coordinate(profile12, 0.02, 0.0, 0.005, 0), Coordinate(profile12, 0.02, 0.0, 0.005, 1))
2870: stepName = "profile12.End"
2871: validation14 = profile12.[End](1)
2872: If CInt(validation14) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation14))
2873: stepName = "profile12.Visible"
2874: profile12.Visible = False
2875: stepName = "doc.HoleDataCollection.Add"
2876: holedata15 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.006, 0.0, 0.0, 0.0, 0.0, 0)
2877: stepName = "helpers.BodyVolume"
2878: volume17 = BodyVolume(doc)
2879: stepName = "model.Holes.AddThroughAll"
2880: hole16 = model.Holes.AddThroughAll(profile12, 1, holedata15)
2881: stepName = "helpers.CheckFeature"
2882: CheckFeature(doc, hole16, volume17, "change", "model.Holes.AddThroughAll", False)
2883: stepName = "helpers.BasePlane"
2884: plane18 = BasePlane(doc, "XY")
2885: stepName = "helpers.BodyVolume"
2886: volume20 = BodyVolume(doc)
2887: stepName = "model.Patterns.AddByCircular"
2888: array48 = TypedArray("Hole", New Object() {hole16})
2889: array49 = TypedArray("Double", New Object() {0, 0, 0})
2890: pattern19 = model.Patterns.AddByCircular(1, array48, plane18, 8, 0.7853981633974483, array49, ApiConstant("PatternOffsetTypeConstants", "sePatternFixedOffset"), ApiConstant("PatternCurveAnchorSideConstants", "sePatternCurveLeftSide"), False)
2891: stepName = "helpers.CheckFeature"
2892: CheckFeature(doc, pattern19, volume20, "change", "model.Patterns.AddByCircular", False)
            Case "P09a"
2894: stepName = "helpers.BasePlane"
2895: plane1 = BasePlane(doc, "XY")
2896: stepName = "doc.ProfileSets.Add"
2897: ps2 = doc.ProfileSets.Add()
2898: stepName = "ps2.Profiles.Add"
2899: profile3 = ps2.Profiles.Add(plane1)
2900: stepName = "profile3.Lines2d.AddBy2Points"
2901: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
2902: stepName = "profile3.Lines2d.AddBy2Points"
2903: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
2904: stepName = "profile3.Lines2d.AddBy2Points"
2905: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
2906: stepName = "profile3.Lines2d.AddBy2Points"
2907: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
2908: stepName = "profile3.Relations2d.AddKeypoint"
2909: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
2910: stepName = "profile3.Relations2d.AddKeypoint"
2911: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
2912: stepName = "profile3.Relations2d.AddKeypoint"
2913: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
2914: stepName = "profile3.Relations2d.AddKeypoint"
2915: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
2916: stepName = "profile3.Relations2d.AddFix"
2917: profile3.Relations2d.AddFix(line4)
2918: stepName = "profile3.Relations2d.AddFix"
2919: profile3.Relations2d.AddFix(line6)
2920: stepName = "profile3.Dimensions.Constraint"
2921: profile3.Dimensions.Constraint = False
2922: stepName = "profile3.Dimensions.AddLength"
2923: dimension8 = profile3.Dimensions.AddLength(line4)
2924: stepName = "profile3.Dimensions.AddLength"
2925: dimension9 = profile3.Dimensions.AddLength(line5)
2926: stepName = "profile3.End"
2927: validation10 = profile3.[End](12)
2928: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
2929: stepName = "profile3.Visible"
2930: profile3.Visible = False
2931: stepName = "helpers.BodyVolume"
2932: volume11 = BodyVolume(doc)
2933: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
2934: array50 = TypedArray("Profile", New Object() {profile3})
2935: model = doc.Models.AddFiniteExtrudedProtrusion(1, array50, PlaneSide(plane1, 2, 2), 0.01)
2936: stepName = "helpers.CheckFeature"
2937: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
2938: stepName = "model.ExtrudedProtrusions.Item"
2939: feature12 = model.ExtrudedProtrusions.Item(1)
2940: stepName = "helpers.FaceAt"
2941: face13 = FaceAt(model, 0.0, 0.015, 0.005, 0, 1, 0)
2942: stepName = "doc.RefPlanes.AddParallelByDistance"
2943: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
2944: stepName = "doc.ProfileSets.Add"
2945: ps15 = doc.ProfileSets.Add()
2946: stepName = "ps15.Profiles.Add"
2947: profile16 = ps15.Profiles.Add(plane14)
2948: stepName = "profile16.Lines2d.AddBy2Points"
2949: line17 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, -0.0025, 0.015, 0.0025, 0), Coordinate(profile16, -0.0025, 0.015, 0.0025, 1), Coordinate(profile16, 0.0025, 0.015, 0.0025, 0), Coordinate(profile16, 0.0025, 0.015, 0.0025, 1))
2950: stepName = "profile16.Lines2d.AddBy2Points"
2951: line18 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, 0.0025, 0.015, 0.0025, 0), Coordinate(profile16, 0.0025, 0.015, 0.0025, 1), Coordinate(profile16, 0.0025, 0.015, 0.0075, 0), Coordinate(profile16, 0.0025, 0.015, 0.0075, 1))
2952: stepName = "profile16.Lines2d.AddBy2Points"
2953: line19 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, 0.0025, 0.015, 0.0075, 0), Coordinate(profile16, 0.0025, 0.015, 0.0075, 1), Coordinate(profile16, -0.0025, 0.015, 0.0075, 0), Coordinate(profile16, -0.0025, 0.015, 0.0075, 1))
2954: stepName = "profile16.Lines2d.AddBy2Points"
2955: line20 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, -0.0025, 0.015, 0.0075, 0), Coordinate(profile16, -0.0025, 0.015, 0.0075, 1), Coordinate(profile16, -0.0025, 0.015, 0.0025, 0), Coordinate(profile16, -0.0025, 0.015, 0.0025, 1))
2956: stepName = "profile16.Relations2d.AddKeypoint"
2957: profile16.Relations2d.AddKeypoint(line17, 1, line18, 0)
2958: stepName = "profile16.Relations2d.AddKeypoint"
2959: profile16.Relations2d.AddKeypoint(line18, 1, line19, 0)
2960: stepName = "profile16.Relations2d.AddKeypoint"
2961: profile16.Relations2d.AddKeypoint(line19, 1, line20, 0)
2962: stepName = "profile16.Relations2d.AddKeypoint"
2963: profile16.Relations2d.AddKeypoint(line20, 1, line17, 0)
2964: stepName = "profile16.Relations2d.AddFix"
2965: profile16.Relations2d.AddFix(line17)
2966: stepName = "profile16.Relations2d.AddFix"
2967: profile16.Relations2d.AddFix(line19)
2968: stepName = "profile16.Dimensions.Constraint"
2969: profile16.Dimensions.Constraint = False
2970: stepName = "profile16.Dimensions.AddLength"
2971: dimension21 = profile16.Dimensions.AddLength(line17)
2972: stepName = "profile16.Dimensions.AddLength"
2973: dimension22 = profile16.Dimensions.AddLength(line18)
2974: stepName = "profile16.End"
2975: validation23 = profile16.[End](1)
2976: If CInt(validation23) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation23))
2977: stepName = "profile16.Visible"
2978: profile16.Visible = False
2979: stepName = "helpers.BodyVolume"
2980: volume25 = BodyVolume(doc)
2981: stepName = "model.ExtrudedProtrusions.AddFinite"
2982: feature24 = model.ExtrudedProtrusions.AddFinite(profile16, 1, PlaneSide(plane14, 1, 2), 0.005)
2983: stepName = "helpers.CheckFeature"
2984: CheckFeature(doc, feature24, volume25, "add", "model.ExtrudedProtrusions.AddFinite", False)
2985: stepName = "helpers.BasePlane"
2986: plane26 = BasePlane(doc, "XZ")
2987: stepName = "helpers.BodyVolume"
2988: volume28 = BodyVolume(doc)
2989: stepName = "model.MirrorCopies.Add"
2990: array51 = TypedArray("ExtrudedProtrusion", New Object() {feature24})
2991: mirror27 = model.MirrorCopies.Add(plane26, 1, array51)
2992: stepName = "helpers.CheckFeature"
2993: CheckFeature(doc, mirror27, volume28, "add", "model.MirrorCopies.Add", False)
            Case "P09b"
2995: stepName = "helpers.BasePlane"
2996: plane1 = BasePlane(doc, "XY")
2997: stepName = "doc.ProfileSets.Add"
2998: ps2 = doc.ProfileSets.Add()
2999: stepName = "ps2.Profiles.Add"
3000: profile3 = ps2.Profiles.Add(plane1)
3001: stepName = "profile3.Lines2d.AddBy2Points"
3002: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
3003: stepName = "profile3.Lines2d.AddBy2Points"
3004: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
3005: stepName = "profile3.Lines2d.AddBy2Points"
3006: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
3007: stepName = "profile3.Lines2d.AddBy2Points"
3008: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
3009: stepName = "profile3.Relations2d.AddKeypoint"
3010: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
3011: stepName = "profile3.Relations2d.AddKeypoint"
3012: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
3013: stepName = "profile3.Relations2d.AddKeypoint"
3014: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
3015: stepName = "profile3.Relations2d.AddKeypoint"
3016: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
3017: stepName = "profile3.Relations2d.AddFix"
3018: profile3.Relations2d.AddFix(line4)
3019: stepName = "profile3.Relations2d.AddFix"
3020: profile3.Relations2d.AddFix(line6)
3021: stepName = "profile3.Dimensions.Constraint"
3022: profile3.Dimensions.Constraint = False
3023: stepName = "profile3.Dimensions.AddLength"
3024: dimension8 = profile3.Dimensions.AddLength(line4)
3025: stepName = "profile3.Dimensions.AddLength"
3026: dimension9 = profile3.Dimensions.AddLength(line5)
3027: stepName = "profile3.End"
3028: validation10 = profile3.[End](12)
3029: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
3030: stepName = "profile3.Visible"
3031: profile3.Visible = False
3032: stepName = "helpers.BodyVolume"
3033: volume11 = BodyVolume(doc)
3034: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
3035: array52 = TypedArray("Profile", New Object() {profile3})
3036: model = doc.Models.AddFiniteExtrudedProtrusion(1, array52, PlaneSide(plane1, 2, 2), 0.01)
3037: stepName = "helpers.CheckFeature"
3038: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
3039: stepName = "model.ExtrudedProtrusions.Item"
3040: feature12 = model.ExtrudedProtrusions.Item(1)
3041: stepName = "helpers.FaceAt"
3042: face13 = FaceAt(model, 0.0, 0.015, 0.005, 0, 1, 0)
3043: stepName = "doc.RefPlanes.AddParallelByDistance"
3044: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
3045: stepName = "doc.ProfileSets.Add"
3046: ps15 = doc.ProfileSets.Add()
3047: stepName = "ps15.Profiles.Add"
3048: profile16 = ps15.Profiles.Add(plane14)
3049: stepName = "profile16.Lines2d.AddBy2Points"
3050: line17 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, -0.003, 0.015, 0.0025, 0), Coordinate(profile16, -0.003, 0.015, 0.0025, 1), Coordinate(profile16, 0.003, 0.015, 0.0025, 0), Coordinate(profile16, 0.003, 0.015, 0.0025, 1))
3051: stepName = "profile16.Lines2d.AddBy2Points"
3052: line18 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, 0.003, 0.015, 0.0025, 0), Coordinate(profile16, 0.003, 0.015, 0.0025, 1), Coordinate(profile16, 0.003, 0.015, 0.0075, 0), Coordinate(profile16, 0.003, 0.015, 0.0075, 1))
3053: stepName = "profile16.Lines2d.AddBy2Points"
3054: line19 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, 0.003, 0.015, 0.0075, 0), Coordinate(profile16, 0.003, 0.015, 0.0075, 1), Coordinate(profile16, -0.003, 0.015, 0.0075, 0), Coordinate(profile16, -0.003, 0.015, 0.0075, 1))
3055: stepName = "profile16.Lines2d.AddBy2Points"
3056: line20 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, -0.003, 0.015, 0.0075, 0), Coordinate(profile16, -0.003, 0.015, 0.0075, 1), Coordinate(profile16, -0.003, 0.015, 0.0025, 0), Coordinate(profile16, -0.003, 0.015, 0.0025, 1))
3057: stepName = "profile16.Relations2d.AddKeypoint"
3058: profile16.Relations2d.AddKeypoint(line17, 1, line18, 0)
3059: stepName = "profile16.Relations2d.AddKeypoint"
3060: profile16.Relations2d.AddKeypoint(line18, 1, line19, 0)
3061: stepName = "profile16.Relations2d.AddKeypoint"
3062: profile16.Relations2d.AddKeypoint(line19, 1, line20, 0)
3063: stepName = "profile16.Relations2d.AddKeypoint"
3064: profile16.Relations2d.AddKeypoint(line20, 1, line17, 0)
3065: stepName = "profile16.Relations2d.AddFix"
3066: profile16.Relations2d.AddFix(line17)
3067: stepName = "profile16.Relations2d.AddFix"
3068: profile16.Relations2d.AddFix(line19)
3069: stepName = "profile16.Dimensions.Constraint"
3070: profile16.Dimensions.Constraint = False
3071: stepName = "profile16.Dimensions.AddLength"
3072: dimension21 = profile16.Dimensions.AddLength(line17)
3073: stepName = "profile16.Dimensions.AddLength"
3074: dimension22 = profile16.Dimensions.AddLength(line18)
3075: stepName = "profile16.End"
3076: validation23 = profile16.[End](1)
3077: If CInt(validation23) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation23))
3078: stepName = "profile16.Visible"
3079: profile16.Visible = False
3080: stepName = "helpers.BodyVolume"
3081: volume25 = BodyVolume(doc)
3082: stepName = "model.ExtrudedProtrusions.AddFinite"
3083: feature24 = model.ExtrudedProtrusions.AddFinite(profile16, 1, PlaneSide(plane14, 1, 2), 0.005)
3084: stepName = "helpers.CheckFeature"
3085: CheckFeature(doc, feature24, volume25, "add", "model.ExtrudedProtrusions.AddFinite", False)
3086: stepName = "helpers.BasePlane"
3087: plane26 = BasePlane(doc, "XZ")
3088: stepName = "helpers.BodyVolume"
3089: volume28 = BodyVolume(doc)
3090: stepName = "model.MirrorCopies.Add"
3091: array53 = TypedArray("ExtrudedProtrusion", New Object() {feature24})
3092: mirror27 = model.MirrorCopies.Add(plane26, 1, array53)
3093: stepName = "helpers.CheckFeature"
3094: CheckFeature(doc, mirror27, volume28, "add", "model.MirrorCopies.Add", False)
            Case "P10a"
3096: stepName = "helpers.BasePlane"
3097: plane1 = BasePlane(doc, "XY")
3098: stepName = "doc.ProfileSets.Add"
3099: ps2 = doc.ProfileSets.Add()
3100: stepName = "ps2.Profiles.Add"
3101: profile3 = ps2.Profiles.Add(plane1)
3102: stepName = "profile3.Lines2d.AddBy2Points"
3103: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1))
3104: stepName = "profile3.Dimensions.Constraint"
3105: profile3.Dimensions.Constraint = False
3106: stepName = "profile3.Dimensions.AddLength"
3107: dimension5 = profile3.Dimensions.AddLength(line4)
3108: stepName = "profile3.Arcs2d.AddByCenterStartEnd"
3109: arc6 = profile3.Arcs2d.AddByCenterStartEnd(Coordinate(profile3, 0.03, 0.01, 0.0, 0), Coordinate(profile3, 0.03, 0.01, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1), Coordinate(profile3, 0.04, 0.01, 0.0, 0), Coordinate(profile3, 0.04, 0.01, 0.0, 1))
3110: stepName = "profile3.Dimensions.Constraint"
3111: profile3.Dimensions.Constraint = False
3112: stepName = "profile3.Dimensions.AddCircularDiameter"
3113: dimension7 = profile3.Dimensions.AddCircularDiameter(arc6)
3114: stepName = "profile3.Lines2d.AddBy2Points"
3115: line8 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.04, 0.01, 0.0, 0), Coordinate(profile3, 0.04, 0.01, 0.0, 1), Coordinate(profile3, 0.04, 0.03, 0.0, 0), Coordinate(profile3, 0.04, 0.03, 0.0, 1))
3116: stepName = "profile3.Dimensions.Constraint"
3117: profile3.Dimensions.Constraint = False
3118: stepName = "profile3.Dimensions.AddLength"
3119: dimension9 = profile3.Dimensions.AddLength(line8)
3120: stepName = "profile3.Relations2d.AddKeypoint"
3121: profile3.Relations2d.AddKeypoint(line4, 1, arc6, 1)
3122: stepName = "profile3.Relations2d.AddKeypoint"
3123: profile3.Relations2d.AddKeypoint(arc6, 2, line8, 0)
3124: stepName = "profile3.Relations2d.AddFix"
3125: profile3.Relations2d.AddFix(line4)
3126: stepName = "profile3.End"
3127: validation10 = profile3.[End](12)
3128: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
3129: stepName = "profile3.Visible"
3130: profile3.Visible = False
3131: stepName = "helpers.BasePlane"
3132: plane11 = BasePlane(doc, "YZ")
3133: stepName = "doc.ProfileSets.Add"
3134: ps12 = doc.ProfileSets.Add()
3135: stepName = "ps12.Profiles.Add"
3136: profile13 = ps12.Profiles.Add(plane11)
3137: stepName = "profile13.Circles2d.AddByCenterRadius"
3138: circle14 = profile13.Circles2d.AddByCenterRadius(Coordinate(profile13, 0.0, 0.0, 0.0, 0), Coordinate(profile13, 0.0, 0.0, 0.0, 1), 0.002)
3139: stepName = "profile13.Relations2d.AddFix"
3140: profile13.Relations2d.AddFix(circle14)
3141: stepName = "profile13.Dimensions.Constraint"
3142: profile13.Dimensions.Constraint = False
3143: stepName = "profile13.Dimensions.AddCircularDiameter"
3144: dimension15 = profile13.Dimensions.AddCircularDiameter(circle14)
3145: stepName = "profile13.End"
3146: validation16 = profile13.[End](1)
3147: If CInt(validation16) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation16))
3148: stepName = "profile13.Visible"
3149: profile13.Visible = False
3150: stepName = "helpers.BodyVolume"
3151: volume17 = BodyVolume(doc)
3152: stepName = "doc.Models.AddSweptProtrusion"
3153: array54 = TypedArray("Profile", New Object() {profile3})
3154: array55 = TypedArray("Int32", New Object() {ApiConstant("FeaturePropertyConstants", "igProfileBasedCrossSection")})
3155: array56 = TypedArray("Profile", New Object() {profile13})
3156: array57 = TypedArray("Int32", New Object() {ApiConstant("FeaturePropertyConstants", "igProfileBasedCrossSection")})
3157: array58 = TypedArray("Object", New Object() {TypedArray("Double", New Object() {0, 0})})
3158: model = TrySectionShapes(doc.Models, "AddSweptProtrusion", New Object() {1, array54, array55, 1, array56, array57, array58, Nothing, ApiConstant("FeaturePropertyConstants", "igLeft"), ApiConstant("FeaturePropertyConstants", "igNone"), 0, Nothing, ApiConstant("FeaturePropertyConstants", "igNone"), 0, Nothing})
3159: stepName = "helpers.CheckFeature"
3160: CheckFeature(doc, model, volume17, "add", "doc.Models.AddSweptProtrusion", True)
3161: stepName = "model.SweptProtrusions.Item"
3162: feature18 = model.SweptProtrusions.Item(1)
            Case "P10b"
3164: stepName = "helpers.BasePlane"
3165: plane1 = BasePlane(doc, "XY")
3166: stepName = "doc.ProfileSets.Add"
3167: ps2 = doc.ProfileSets.Add()
3168: stepName = "ps2.Profiles.Add"
3169: profile3 = ps2.Profiles.Add(plane1)
3170: stepName = "profile3.Lines2d.AddBy2Points"
3171: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1))
3172: stepName = "profile3.Dimensions.Constraint"
3173: profile3.Dimensions.Constraint = False
3174: stepName = "profile3.Dimensions.AddLength"
3175: dimension5 = profile3.Dimensions.AddLength(line4)
3176: stepName = "profile3.Arcs2d.AddByCenterStartEnd"
3177: arc6 = profile3.Arcs2d.AddByCenterStartEnd(Coordinate(profile3, 0.03, 0.01, 0.0, 0), Coordinate(profile3, 0.03, 0.01, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1), Coordinate(profile3, 0.04, 0.01, 0.0, 0), Coordinate(profile3, 0.04, 0.01, 0.0, 1))
3178: stepName = "profile3.Dimensions.Constraint"
3179: profile3.Dimensions.Constraint = False
3180: stepName = "profile3.Dimensions.AddCircularDiameter"
3181: dimension7 = profile3.Dimensions.AddCircularDiameter(arc6)
3182: stepName = "profile3.Lines2d.AddBy2Points"
3183: line8 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.04, 0.01, 0.0, 0), Coordinate(profile3, 0.04, 0.01, 0.0, 1), Coordinate(profile3, 0.04, 0.03, 0.0, 0), Coordinate(profile3, 0.04, 0.03, 0.0, 1))
3184: stepName = "profile3.Dimensions.Constraint"
3185: profile3.Dimensions.Constraint = False
3186: stepName = "profile3.Dimensions.AddLength"
3187: dimension9 = profile3.Dimensions.AddLength(line8)
3188: stepName = "profile3.Relations2d.AddKeypoint"
3189: profile3.Relations2d.AddKeypoint(line4, 1, arc6, 1)
3190: stepName = "profile3.Relations2d.AddKeypoint"
3191: profile3.Relations2d.AddKeypoint(arc6, 2, line8, 0)
3192: stepName = "profile3.Relations2d.AddFix"
3193: profile3.Relations2d.AddFix(line4)
3194: stepName = "profile3.End"
3195: validation10 = profile3.[End](12)
3196: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
3197: stepName = "profile3.Visible"
3198: profile3.Visible = False
3199: stepName = "helpers.BasePlane"
3200: plane11 = BasePlane(doc, "YZ")
3201: stepName = "doc.ProfileSets.Add"
3202: ps12 = doc.ProfileSets.Add()
3203: stepName = "ps12.Profiles.Add"
3204: profile13 = ps12.Profiles.Add(plane11)
3205: stepName = "profile13.Circles2d.AddByCenterRadius"
3206: circle14 = profile13.Circles2d.AddByCenterRadius(Coordinate(profile13, 0.0, 0.0, 0.0, 0), Coordinate(profile13, 0.0, 0.0, 0.0, 1), 0.0025)
3207: stepName = "profile13.Relations2d.AddFix"
3208: profile13.Relations2d.AddFix(circle14)
3209: stepName = "profile13.Dimensions.Constraint"
3210: profile13.Dimensions.Constraint = False
3211: stepName = "profile13.Dimensions.AddCircularDiameter"
3212: dimension15 = profile13.Dimensions.AddCircularDiameter(circle14)
3213: stepName = "profile13.End"
3214: validation16 = profile13.[End](1)
3215: If CInt(validation16) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation16))
3216: stepName = "profile13.Visible"
3217: profile13.Visible = False
3218: stepName = "helpers.BodyVolume"
3219: volume17 = BodyVolume(doc)
3220: stepName = "doc.Models.AddSweptProtrusion"
3221: array59 = TypedArray("Profile", New Object() {profile3})
3222: array60 = TypedArray("Int32", New Object() {ApiConstant("FeaturePropertyConstants", "igProfileBasedCrossSection")})
3223: array61 = TypedArray("Profile", New Object() {profile13})
3224: array62 = TypedArray("Int32", New Object() {ApiConstant("FeaturePropertyConstants", "igProfileBasedCrossSection")})
3225: array63 = TypedArray("Object", New Object() {TypedArray("Double", New Object() {0, 0})})
3226: model = TrySectionShapes(doc.Models, "AddSweptProtrusion", New Object() {1, array59, array60, 1, array61, array62, array63, Nothing, ApiConstant("FeaturePropertyConstants", "igLeft"), ApiConstant("FeaturePropertyConstants", "igNone"), 0, Nothing, ApiConstant("FeaturePropertyConstants", "igNone"), 0, Nothing})
3227: stepName = "helpers.CheckFeature"
3228: CheckFeature(doc, model, volume17, "add", "doc.Models.AddSweptProtrusion", True)
3229: stepName = "model.SweptProtrusions.Item"
3230: feature18 = model.SweptProtrusions.Item(1)
            Case "P11a"
3232: stepName = "helpers.BasePlane"
3233: plane1 = BasePlane(doc, "XY")
3234: stepName = "doc.ProfileSets.Add"
3235: ps2 = doc.ProfileSets.Add()
3236: stepName = "ps2.Profiles.Add"
3237: profile3 = ps2.Profiles.Add(plane1)
3238: stepName = "profile3.Lines2d.AddBy2Points"
3239: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.01, 0.0, 0), Coordinate(profile3, -0.01, -0.01, 0.0, 1), Coordinate(profile3, 0.01, -0.01, 0.0, 0), Coordinate(profile3, 0.01, -0.01, 0.0, 1))
3240: stepName = "profile3.Lines2d.AddBy2Points"
3241: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.01, 0.0, 0), Coordinate(profile3, 0.01, -0.01, 0.0, 1), Coordinate(profile3, 0.01, 0.01, 0.0, 0), Coordinate(profile3, 0.01, 0.01, 0.0, 1))
3242: stepName = "profile3.Lines2d.AddBy2Points"
3243: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.01, 0.0, 0), Coordinate(profile3, 0.01, 0.01, 0.0, 1), Coordinate(profile3, -0.01, 0.01, 0.0, 0), Coordinate(profile3, -0.01, 0.01, 0.0, 1))
3244: stepName = "profile3.Lines2d.AddBy2Points"
3245: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.01, 0.0, 0), Coordinate(profile3, -0.01, 0.01, 0.0, 1), Coordinate(profile3, -0.01, -0.01, 0.0, 0), Coordinate(profile3, -0.01, -0.01, 0.0, 1))
3246: stepName = "profile3.Relations2d.AddKeypoint"
3247: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
3248: stepName = "profile3.Relations2d.AddKeypoint"
3249: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
3250: stepName = "profile3.Relations2d.AddKeypoint"
3251: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
3252: stepName = "profile3.Relations2d.AddKeypoint"
3253: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
3254: stepName = "profile3.Relations2d.AddFix"
3255: profile3.Relations2d.AddFix(line4)
3256: stepName = "profile3.Relations2d.AddFix"
3257: profile3.Relations2d.AddFix(line6)
3258: stepName = "profile3.Dimensions.Constraint"
3259: profile3.Dimensions.Constraint = False
3260: stepName = "profile3.Dimensions.AddLength"
3261: dimension8 = profile3.Dimensions.AddLength(line4)
3262: stepName = "profile3.Dimensions.AddLength"
3263: dimension9 = profile3.Dimensions.AddLength(line5)
3264: stepName = "profile3.End"
3265: validation10 = profile3.[End](1)
3266: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
3267: stepName = "profile3.Visible"
3268: profile3.Visible = False
3269: stepName = "helpers.BasePlane"
3270: plane11 = BasePlane(doc, "XY")
3271: stepName = "doc.RefPlanes.AddParallelByDistance"
3272: plane12 = doc.RefPlanes.AddParallelByDistance(plane11, 0.03, PlaneSide(plane11, 2, 2))
3273: stepName = "doc.ProfileSets.Add"
3274: ps13 = doc.ProfileSets.Add()
3275: stepName = "ps13.Profiles.Add"
3276: profile14 = ps13.Profiles.Add(plane12)
3277: stepName = "profile14.Circles2d.AddByCenterRadius"
3278: circle15 = profile14.Circles2d.AddByCenterRadius(Coordinate(profile14, 0.0, 0.0, 0.03, 0), Coordinate(profile14, 0.0, 0.0, 0.03, 1), 0.005)
3279: stepName = "profile14.Relations2d.AddFix"
3280: profile14.Relations2d.AddFix(circle15)
3281: stepName = "profile14.Dimensions.Constraint"
3282: profile14.Dimensions.Constraint = False
3283: stepName = "profile14.Dimensions.AddCircularDiameter"
3284: dimension16 = profile14.Dimensions.AddCircularDiameter(circle15)
3285: stepName = "profile14.End"
3286: validation17 = profile14.[End](1)
3287: If CInt(validation17) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation17))
3288: stepName = "profile14.Visible"
3289: profile14.Visible = False
3290: stepName = "helpers.ValidateLoftSections"
3291: array64 = TypedArray("Profile", New Object() {profile3, profile14})
3292: array65 = TypedArray("Object", New Object() {plane1, plane12})
3293: ValidateLoftSections(array64, array65)
3294: stepName = "helpers.BodyVolume"
3295: volume18 = BodyVolume(doc)
3296: stepName = "doc.Models.AddLoftedProtrusion"
3297: array66 = TypedArray("Profile", New Object() {profile3, profile14})
3298: array67 = TypedArray("Int32", New Object() {ApiConstant("FeaturePropertyConstants", "igProfileBasedCrossSection"), ApiConstant("FeaturePropertyConstants", "igProfileBasedCrossSection")})
3299: array68 = TypedArray("Object", New Object() {TypedArray("Double", New Object() {Coordinate(profile3, -0.01, -0.01, 0.0, 0), Coordinate(profile3, -0.01, -0.01, 0.0, 1)}), TypedArray("Double", New Object() {0, 0})})
3300: model = TrySectionShapes(doc.Models, "AddLoftedProtrusion", New Object() {2, array66, array67, array68, Nothing, ApiConstant("FeaturePropertyConstants", "igLeft"), ApiConstant("FeaturePropertyConstants", "igNone"), 0, Nothing, ApiConstant("FeaturePropertyConstants", "igNone"), 0, Nothing, ApiConstant("FeaturePropertyConstants", "igNone"), 0, ApiConstant("FeaturePropertyConstants", "igNone"), 0})
3301: stepName = "helpers.CheckFeature"
3302: CheckFeature(doc, model, volume18, "add", "doc.Models.AddLoftedProtrusion", True)
3303: stepName = "model.LoftedProtrusions.Item"
3304: feature19 = model.LoftedProtrusions.Item(1)
            Case "P11b"
3306: stepName = "helpers.BasePlane"
3307: plane1 = BasePlane(doc, "XY")
3308: stepName = "doc.ProfileSets.Add"
3309: ps2 = doc.ProfileSets.Add()
3310: stepName = "ps2.Profiles.Add"
3311: profile3 = ps2.Profiles.Add(plane1)
3312: stepName = "profile3.Lines2d.AddBy2Points"
3313: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.01, 0.0, 0), Coordinate(profile3, -0.01, -0.01, 0.0, 1), Coordinate(profile3, 0.01, -0.01, 0.0, 0), Coordinate(profile3, 0.01, -0.01, 0.0, 1))
3314: stepName = "profile3.Lines2d.AddBy2Points"
3315: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.01, 0.0, 0), Coordinate(profile3, 0.01, -0.01, 0.0, 1), Coordinate(profile3, 0.01, 0.01, 0.0, 0), Coordinate(profile3, 0.01, 0.01, 0.0, 1))
3316: stepName = "profile3.Lines2d.AddBy2Points"
3317: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.01, 0.0, 0), Coordinate(profile3, 0.01, 0.01, 0.0, 1), Coordinate(profile3, -0.01, 0.01, 0.0, 0), Coordinate(profile3, -0.01, 0.01, 0.0, 1))
3318: stepName = "profile3.Lines2d.AddBy2Points"
3319: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.01, 0.0, 0), Coordinate(profile3, -0.01, 0.01, 0.0, 1), Coordinate(profile3, -0.01, -0.01, 0.0, 0), Coordinate(profile3, -0.01, -0.01, 0.0, 1))
3320: stepName = "profile3.Relations2d.AddKeypoint"
3321: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
3322: stepName = "profile3.Relations2d.AddKeypoint"
3323: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
3324: stepName = "profile3.Relations2d.AddKeypoint"
3325: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
3326: stepName = "profile3.Relations2d.AddKeypoint"
3327: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
3328: stepName = "profile3.Relations2d.AddFix"
3329: profile3.Relations2d.AddFix(line4)
3330: stepName = "profile3.Relations2d.AddFix"
3331: profile3.Relations2d.AddFix(line6)
3332: stepName = "profile3.Dimensions.Constraint"
3333: profile3.Dimensions.Constraint = False
3334: stepName = "profile3.Dimensions.AddLength"
3335: dimension8 = profile3.Dimensions.AddLength(line4)
3336: stepName = "profile3.Dimensions.AddLength"
3337: dimension9 = profile3.Dimensions.AddLength(line5)
3338: stepName = "profile3.End"
3339: validation10 = profile3.[End](1)
3340: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
3341: stepName = "profile3.Visible"
3342: profile3.Visible = False
3343: stepName = "helpers.BasePlane"
3344: plane11 = BasePlane(doc, "XY")
3345: stepName = "doc.RefPlanes.AddParallelByDistance"
3346: plane12 = doc.RefPlanes.AddParallelByDistance(plane11, 0.04, PlaneSide(plane11, 2, 2))
3347: stepName = "doc.ProfileSets.Add"
3348: ps13 = doc.ProfileSets.Add()
3349: stepName = "ps13.Profiles.Add"
3350: profile14 = ps13.Profiles.Add(plane12)
3351: stepName = "profile14.Circles2d.AddByCenterRadius"
3352: circle15 = profile14.Circles2d.AddByCenterRadius(Coordinate(profile14, 0.0, 0.0, 0.04, 0), Coordinate(profile14, 0.0, 0.0, 0.04, 1), 0.005)
3353: stepName = "profile14.Relations2d.AddFix"
3354: profile14.Relations2d.AddFix(circle15)
3355: stepName = "profile14.Dimensions.Constraint"
3356: profile14.Dimensions.Constraint = False
3357: stepName = "profile14.Dimensions.AddCircularDiameter"
3358: dimension16 = profile14.Dimensions.AddCircularDiameter(circle15)
3359: stepName = "profile14.End"
3360: validation17 = profile14.[End](1)
3361: If CInt(validation17) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation17))
3362: stepName = "profile14.Visible"
3363: profile14.Visible = False
3364: stepName = "helpers.ValidateLoftSections"
3365: array69 = TypedArray("Profile", New Object() {profile3, profile14})
3366: array70 = TypedArray("Object", New Object() {plane1, plane12})
3367: ValidateLoftSections(array69, array70)
3368: stepName = "helpers.BodyVolume"
3369: volume18 = BodyVolume(doc)
3370: stepName = "doc.Models.AddLoftedProtrusion"
3371: array71 = TypedArray("Profile", New Object() {profile3, profile14})
3372: array72 = TypedArray("Int32", New Object() {ApiConstant("FeaturePropertyConstants", "igProfileBasedCrossSection"), ApiConstant("FeaturePropertyConstants", "igProfileBasedCrossSection")})
3373: array73 = TypedArray("Object", New Object() {TypedArray("Double", New Object() {Coordinate(profile3, -0.01, -0.01, 0.0, 0), Coordinate(profile3, -0.01, -0.01, 0.0, 1)}), TypedArray("Double", New Object() {0, 0})})
3374: model = TrySectionShapes(doc.Models, "AddLoftedProtrusion", New Object() {2, array71, array72, array73, Nothing, ApiConstant("FeaturePropertyConstants", "igLeft"), ApiConstant("FeaturePropertyConstants", "igNone"), 0, Nothing, ApiConstant("FeaturePropertyConstants", "igNone"), 0, Nothing, ApiConstant("FeaturePropertyConstants", "igNone"), 0, ApiConstant("FeaturePropertyConstants", "igNone"), 0})
3375: stepName = "helpers.CheckFeature"
3376: CheckFeature(doc, model, volume18, "add", "doc.Models.AddLoftedProtrusion", True)
3377: stepName = "model.LoftedProtrusions.Item"
3378: feature19 = model.LoftedProtrusions.Item(1)
            Case "P12a"
3380: stepName = "helpers.ParametricPlate"
3381: model = ParametricPlate(doc, "plate_w", 20, 30, 10, "plate_w/2")
3382: stepName = "helpers.CheckFeature"
3383: CheckFeature(doc, model, 0.0, "add", "parametric plate", True)
            Case "P12b"
3385: stepName = "helpers.ParametricPlate"
3386: model = ParametricPlate(doc, "plate_w", 25, 30, 12.5, "plate_w/2")
3387: stepName = "helpers.CheckFeature"
3388: CheckFeature(doc, model, 0.0, "add", "parametric plate", True)
            Case "P13a"
3390: stepName = "helpers.BasePlane"
3391: plane1 = BasePlane(doc, "XY")
3392: stepName = "doc.RefPlanes.AddParallelByDistance"
3393: plane2 = doc.RefPlanes.AddParallelByDistance(plane1, 0.015, PlaneSide(plane1, 2, 2))
3394: stepName = "doc.ProfileSets.Add"
3395: ps3 = doc.ProfileSets.Add()
3396: stepName = "ps3.Profiles.Add"
3397: profile4 = ps3.Profiles.Add(plane2)
3398: stepName = "profile4.Circles2d.AddByCenterRadius"
3399: circle5 = profile4.Circles2d.AddByCenterRadius(Coordinate(profile4, 0.0, 0.0, 0.015, 0), Coordinate(profile4, 0.0, 0.0, 0.015, 1), 0.005)
3400: stepName = "profile4.Relations2d.AddFix"
3401: profile4.Relations2d.AddFix(circle5)
3402: stepName = "profile4.Dimensions.Constraint"
3403: profile4.Dimensions.Constraint = False
3404: stepName = "profile4.Dimensions.AddCircularDiameter"
3405: dimension6 = profile4.Dimensions.AddCircularDiameter(circle5)
3406: stepName = "profile4.End"
3407: validation7 = profile4.[End](12)
3408: If CInt(validation7) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation7))
3409: stepName = "profile4.Visible"
3410: profile4.Visible = False
3411: stepName = "helpers.BodyVolume"
3412: volume8 = BodyVolume(doc)
3413: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
3414: array74 = TypedArray("Profile", New Object() {profile4})
3415: model = doc.Models.AddFiniteExtrudedProtrusion(1, array74, PlaneSide(plane2, 2, 2), 0.005)
3416: stepName = "helpers.CheckFeature"
3417: CheckFeature(doc, model, volume8, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
3418: stepName = "model.ExtrudedProtrusions.Item"
3419: feature9 = model.ExtrudedProtrusions.Item(1)
            Case "P13b"
3421: stepName = "helpers.BasePlane"
3422: plane1 = BasePlane(doc, "XY")
3423: stepName = "doc.RefPlanes.AddParallelByDistance"
3424: plane2 = doc.RefPlanes.AddParallelByDistance(plane1, 0.02, PlaneSide(plane1, 2, 2))
3425: stepName = "doc.ProfileSets.Add"
3426: ps3 = doc.ProfileSets.Add()
3427: stepName = "ps3.Profiles.Add"
3428: profile4 = ps3.Profiles.Add(plane2)
3429: stepName = "profile4.Circles2d.AddByCenterRadius"
3430: circle5 = profile4.Circles2d.AddByCenterRadius(Coordinate(profile4, 0.0, 0.0, 0.02, 0), Coordinate(profile4, 0.0, 0.0, 0.02, 1), 0.005)
3431: stepName = "profile4.Relations2d.AddFix"
3432: profile4.Relations2d.AddFix(circle5)
3433: stepName = "profile4.Dimensions.Constraint"
3434: profile4.Dimensions.Constraint = False
3435: stepName = "profile4.Dimensions.AddCircularDiameter"
3436: dimension6 = profile4.Dimensions.AddCircularDiameter(circle5)
3437: stepName = "profile4.End"
3438: validation7 = profile4.[End](12)
3439: If CInt(validation7) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation7))
3440: stepName = "profile4.Visible"
3441: profile4.Visible = False
3442: stepName = "helpers.BodyVolume"
3443: volume8 = BodyVolume(doc)
3444: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
3445: array75 = TypedArray("Profile", New Object() {profile4})
3446: model = doc.Models.AddFiniteExtrudedProtrusion(1, array75, PlaneSide(plane2, 2, 2), 0.005)
3447: stepName = "helpers.CheckFeature"
3448: CheckFeature(doc, model, volume8, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
3449: stepName = "model.ExtrudedProtrusions.Item"
3450: feature9 = model.ExtrudedProtrusions.Item(1)
            Case "P14a"
3452: stepName = "helpers.Path3D"
3453: array76 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 0.02, 0.0, 0.0, 0.02, 0.02, 0.01})
3454: path1 = Path3D(doc, array76)
3455: stepName = "helpers.BasePlane"
3456: plane2 = BasePlane(doc, "YZ")
3457: stepName = "doc.ProfileSets.Add"
3458: ps3 = doc.ProfileSets.Add()
3459: stepName = "ps3.Profiles.Add"
3460: profile4 = ps3.Profiles.Add(plane2)
3461: stepName = "profile4.Circles2d.AddByCenterRadius"
3462: circle5 = profile4.Circles2d.AddByCenterRadius(Coordinate(profile4, 0.0, 0.0, 0.0, 0), Coordinate(profile4, 0.0, 0.0, 0.0, 1), 0.0015)
3463: stepName = "profile4.Relations2d.AddFix"
3464: profile4.Relations2d.AddFix(circle5)
3465: stepName = "profile4.Dimensions.Constraint"
3466: profile4.Dimensions.Constraint = False
3467: stepName = "profile4.Dimensions.AddCircularDiameter"
3468: dimension6 = profile4.Dimensions.AddCircularDiameter(circle5)
3469: stepName = "profile4.End"
3470: validation7 = profile4.[End](1)
3471: If CInt(validation7) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation7))
3472: stepName = "profile4.Visible"
3473: profile4.Visible = False
3474: stepName = "helpers.BodyVolume"
3475: volume8 = BodyVolume(doc)
3476: stepName = "helpers.Sweep3D"
3477: model = Sweep3D(doc, path1, profile4)
3478: stepName = "helpers.CheckFeature"
3479: CheckFeature(doc, model, volume8, "add", "doc.Models.AddSweptProtrusion", True)
3480: stepName = "model.SweptProtrusions.Item"
3481: feature9 = model.SweptProtrusions.Item(1)
            Case "P14b"
3483: stepName = "helpers.Path3D"
3484: array77 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 0.02, 0.0, 0.0, 0.02, 0.02, 0.015})
3485: path1 = Path3D(doc, array77)
3486: stepName = "helpers.BasePlane"
3487: plane2 = BasePlane(doc, "YZ")
3488: stepName = "doc.ProfileSets.Add"
3489: ps3 = doc.ProfileSets.Add()
3490: stepName = "ps3.Profiles.Add"
3491: profile4 = ps3.Profiles.Add(plane2)
3492: stepName = "profile4.Circles2d.AddByCenterRadius"
3493: circle5 = profile4.Circles2d.AddByCenterRadius(Coordinate(profile4, 0.0, 0.0, 0.0, 0), Coordinate(profile4, 0.0, 0.0, 0.0, 1), 0.0015)
3494: stepName = "profile4.Relations2d.AddFix"
3495: profile4.Relations2d.AddFix(circle5)
3496: stepName = "profile4.Dimensions.Constraint"
3497: profile4.Dimensions.Constraint = False
3498: stepName = "profile4.Dimensions.AddCircularDiameter"
3499: dimension6 = profile4.Dimensions.AddCircularDiameter(circle5)
3500: stepName = "profile4.End"
3501: validation7 = profile4.[End](1)
3502: If CInt(validation7) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation7))
3503: stepName = "profile4.Visible"
3504: profile4.Visible = False
3505: stepName = "helpers.BodyVolume"
3506: volume8 = BodyVolume(doc)
3507: stepName = "helpers.Sweep3D"
3508: model = Sweep3D(doc, path1, profile4)
3509: stepName = "helpers.CheckFeature"
3510: CheckFeature(doc, model, volume8, "add", "doc.Models.AddSweptProtrusion", True)
3511: stepName = "model.SweptProtrusions.Item"
3512: feature9 = model.SweptProtrusions.Item(1)
            Case "P15a"
3514: stepName = "helpers.BasePlane"
3515: plane1 = BasePlane(doc, "XY")
3516: stepName = "doc.ProfileSets.Add"
3517: ps2 = doc.ProfileSets.Add()
3518: stepName = "ps2.Profiles.Add"
3519: profile3 = ps2.Profiles.Add(plane1)
3520: stepName = "profile3.Lines2d.AddBy2Points"
3521: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
3522: stepName = "profile3.Lines2d.AddBy2Points"
3523: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
3524: stepName = "profile3.Lines2d.AddBy2Points"
3525: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
3526: stepName = "profile3.Lines2d.AddBy2Points"
3527: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
3528: stepName = "profile3.Relations2d.AddKeypoint"
3529: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
3530: stepName = "profile3.Relations2d.AddKeypoint"
3531: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
3532: stepName = "profile3.Relations2d.AddKeypoint"
3533: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
3534: stepName = "profile3.Relations2d.AddKeypoint"
3535: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
3536: stepName = "profile3.Relations2d.AddFix"
3537: profile3.Relations2d.AddFix(line4)
3538: stepName = "profile3.Relations2d.AddFix"
3539: profile3.Relations2d.AddFix(line6)
3540: stepName = "profile3.Dimensions.Constraint"
3541: profile3.Dimensions.Constraint = False
3542: stepName = "profile3.Dimensions.AddLength"
3543: dimension8 = profile3.Dimensions.AddLength(line4)
3544: stepName = "profile3.Dimensions.AddLength"
3545: dimension9 = profile3.Dimensions.AddLength(line5)
3546: stepName = "profile3.End"
3547: validation10 = profile3.[End](12)
3548: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
3549: stepName = "profile3.Visible"
3550: profile3.Visible = False
3551: stepName = "helpers.BodyVolume"
3552: volume11 = BodyVolume(doc)
3553: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
3554: array78 = TypedArray("Profile", New Object() {profile3})
3555: model = doc.Models.AddFiniteExtrudedProtrusion(1, array78, PlaneSide(plane1, 2, 2), 0.01)
3556: stepName = "helpers.CheckFeature"
3557: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
3558: stepName = "model.ExtrudedProtrusions.Item"
3559: feature12 = model.ExtrudedProtrusions.Item(1)
3560: stepName = "helpers.ApplyAppearance"
3561: ApplyAppearance(doc, model, "red", "model")
            Case "P15b"
3563: stepName = "helpers.BasePlane"
3564: plane1 = BasePlane(doc, "XY")
3565: stepName = "doc.ProfileSets.Add"
3566: ps2 = doc.ProfileSets.Add()
3567: stepName = "ps2.Profiles.Add"
3568: profile3 = ps2.Profiles.Add(plane1)
3569: stepName = "profile3.Lines2d.AddBy2Points"
3570: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
3571: stepName = "profile3.Lines2d.AddBy2Points"
3572: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
3573: stepName = "profile3.Lines2d.AddBy2Points"
3574: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
3575: stepName = "profile3.Lines2d.AddBy2Points"
3576: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
3577: stepName = "profile3.Relations2d.AddKeypoint"
3578: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
3579: stepName = "profile3.Relations2d.AddKeypoint"
3580: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
3581: stepName = "profile3.Relations2d.AddKeypoint"
3582: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
3583: stepName = "profile3.Relations2d.AddKeypoint"
3584: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
3585: stepName = "profile3.Relations2d.AddFix"
3586: profile3.Relations2d.AddFix(line4)
3587: stepName = "profile3.Relations2d.AddFix"
3588: profile3.Relations2d.AddFix(line6)
3589: stepName = "profile3.Dimensions.Constraint"
3590: profile3.Dimensions.Constraint = False
3591: stepName = "profile3.Dimensions.AddLength"
3592: dimension8 = profile3.Dimensions.AddLength(line4)
3593: stepName = "profile3.Dimensions.AddLength"
3594: dimension9 = profile3.Dimensions.AddLength(line5)
3595: stepName = "profile3.End"
3596: validation10 = profile3.[End](12)
3597: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
3598: stepName = "profile3.Visible"
3599: profile3.Visible = False
3600: stepName = "helpers.BodyVolume"
3601: volume11 = BodyVolume(doc)
3602: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
3603: array79 = TypedArray("Profile", New Object() {profile3})
3604: model = doc.Models.AddFiniteExtrudedProtrusion(1, array79, PlaneSide(plane1, 2, 2), 0.01)
3605: stepName = "helpers.CheckFeature"
3606: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
3607: stepName = "model.ExtrudedProtrusions.Item"
3608: feature12 = model.ExtrudedProtrusions.Item(1)
3609: stepName = "helpers.ApplyAppearance"
3610: ApplyAppearance(doc, model, "red", "model")
3611: stepName = "helpers.ApplyAppearance"
3612: ApplyAppearance(doc, model, "red", "model")
3613: stepName = "helpers.FaceAt"
3614: face13 = FaceAt(model, 0.0, 0.0, 0.01, 0, 0, 1)
3615: stepName = "helpers.ApplyAppearance"
3616: ApplyAppearance(doc, face13, "blue", "face")
            Case "P16a"
3618: stepName = "helpers.BasePlane"
3619: plane1 = BasePlane(doc, "XY")
3620: stepName = "doc.ProfileSets.Add"
3621: ps2 = doc.ProfileSets.Add()
3622: stepName = "ps2.Profiles.Add"
3623: profile3 = ps2.Profiles.Add(plane1)
3624: stepName = "profile3.Circles2d.AddByCenterRadius"
3625: circle4 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), 0.0025)
3626: stepName = "profile3.Relations2d.AddFix"
3627: profile3.Relations2d.AddFix(circle4)
3628: stepName = "profile3.Dimensions.Constraint"
3629: profile3.Dimensions.Constraint = False
3630: stepName = "profile3.Dimensions.AddCircularDiameter"
3631: dimension5 = profile3.Dimensions.AddCircularDiameter(circle4)
3632: stepName = "profile3.End"
3633: validation6 = profile3.[End](12)
3634: If CInt(validation6) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation6))
3635: stepName = "profile3.Visible"
3636: profile3.Visible = False
3637: stepName = "helpers.BodyVolume"
3638: volume7 = BodyVolume(doc)
3639: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
3640: array80 = TypedArray("Profile", New Object() {profile3})
3641: model = doc.Models.AddFiniteExtrudedProtrusion(1, array80, PlaneSide(plane1, 2, 2), 0.02)
3642: stepName = "helpers.CheckFeature"
3643: CheckFeature(doc, model, volume7, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
3644: stepName = "model.ExtrudedProtrusions.Item"
3645: feature8 = model.ExtrudedProtrusions.Item(1)
            Case "S01a"
3647: stepName = "helpers.BasePlane"
3648: plane1 = BasePlane(doc, "XY")
3649: stepName = "doc.ProfileSets.Add"
3650: ps2 = doc.ProfileSets.Add()
3651: stepName = "ps2.Profiles.Add"
3652: profile3 = ps2.Profiles.Add(plane1)
3653: stepName = "profile3.Lines2d.AddBy2Points"
3654: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
3655: stepName = "profile3.Lines2d.AddBy2Points"
3656: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
3657: stepName = "profile3.Lines2d.AddBy2Points"
3658: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
3659: stepName = "profile3.Lines2d.AddBy2Points"
3660: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
3661: stepName = "profile3.Relations2d.AddKeypoint"
3662: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
3663: stepName = "profile3.Relations2d.AddKeypoint"
3664: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
3665: stepName = "profile3.Relations2d.AddKeypoint"
3666: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
3667: stepName = "profile3.Relations2d.AddKeypoint"
3668: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
3669: stepName = "profile3.Relations2d.AddFix"
3670: profile3.Relations2d.AddFix(line4)
3671: stepName = "profile3.Relations2d.AddFix"
3672: profile3.Relations2d.AddFix(line6)
3673: stepName = "profile3.Dimensions.Constraint"
3674: profile3.Dimensions.Constraint = False
3675: stepName = "profile3.Dimensions.AddLength"
3676: dimension8 = profile3.Dimensions.AddLength(line4)
3677: stepName = "profile3.Dimensions.AddLength"
3678: dimension9 = profile3.Dimensions.AddLength(line5)
3679: stepName = "profile3.End"
3680: validation10 = profile3.[End](12)
3681: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
3682: stepName = "profile3.Visible"
3683: profile3.Visible = False
3684: stepName = "doc.SetGlobalParameter"
3685: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
3686: stepName = "doc.SetGlobalParameter"
3687: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
3688: stepName = "doc.SetGlobalParameter"
3689: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
3690: stepName = "helpers.BodyVolume"
3691: volume11 = BodyVolume(doc)
3692: stepName = "doc.Models.AddBaseTab"
3693: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
3694: stepName = "helpers.CheckFeature"
3695: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
            Case "S01b"
3697: stepName = "helpers.BasePlane"
3698: plane1 = BasePlane(doc, "XY")
3699: stepName = "doc.ProfileSets.Add"
3700: ps2 = doc.ProfileSets.Add()
3701: stepName = "ps2.Profiles.Add"
3702: profile3 = ps2.Profiles.Add(plane1)
3703: stepName = "profile3.Lines2d.AddBy2Points"
3704: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
3705: stepName = "profile3.Lines2d.AddBy2Points"
3706: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
3707: stepName = "profile3.Lines2d.AddBy2Points"
3708: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
3709: stepName = "profile3.Lines2d.AddBy2Points"
3710: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
3711: stepName = "profile3.Relations2d.AddKeypoint"
3712: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
3713: stepName = "profile3.Relations2d.AddKeypoint"
3714: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
3715: stepName = "profile3.Relations2d.AddKeypoint"
3716: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
3717: stepName = "profile3.Relations2d.AddKeypoint"
3718: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
3719: stepName = "profile3.Relations2d.AddFix"
3720: profile3.Relations2d.AddFix(line4)
3721: stepName = "profile3.Relations2d.AddFix"
3722: profile3.Relations2d.AddFix(line6)
3723: stepName = "profile3.Dimensions.Constraint"
3724: profile3.Dimensions.Constraint = False
3725: stepName = "profile3.Dimensions.AddLength"
3726: dimension8 = profile3.Dimensions.AddLength(line4)
3727: stepName = "profile3.Dimensions.AddLength"
3728: dimension9 = profile3.Dimensions.AddLength(line5)
3729: stepName = "profile3.End"
3730: validation10 = profile3.[End](12)
3731: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
3732: stepName = "profile3.Visible"
3733: profile3.Visible = False
3734: stepName = "doc.SetGlobalParameter"
3735: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.0025)
3736: stepName = "doc.SetGlobalParameter"
3737: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
3738: stepName = "doc.SetGlobalParameter"
3739: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
3740: stepName = "helpers.BodyVolume"
3741: volume11 = BodyVolume(doc)
3742: stepName = "doc.Models.AddBaseTab"
3743: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
3744: stepName = "helpers.CheckFeature"
3745: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
            Case "S02a"
3747: stepName = "helpers.BasePlane"
3748: plane1 = BasePlane(doc, "XY")
3749: stepName = "doc.ProfileSets.Add"
3750: ps2 = doc.ProfileSets.Add()
3751: stepName = "ps2.Profiles.Add"
3752: profile3 = ps2.Profiles.Add(plane1)
3753: stepName = "profile3.Lines2d.AddBy2Points"
3754: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
3755: stepName = "profile3.Lines2d.AddBy2Points"
3756: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
3757: stepName = "profile3.Lines2d.AddBy2Points"
3758: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
3759: stepName = "profile3.Lines2d.AddBy2Points"
3760: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
3761: stepName = "profile3.Relations2d.AddKeypoint"
3762: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
3763: stepName = "profile3.Relations2d.AddKeypoint"
3764: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
3765: stepName = "profile3.Relations2d.AddKeypoint"
3766: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
3767: stepName = "profile3.Relations2d.AddKeypoint"
3768: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
3769: stepName = "profile3.Relations2d.AddFix"
3770: profile3.Relations2d.AddFix(line4)
3771: stepName = "profile3.Relations2d.AddFix"
3772: profile3.Relations2d.AddFix(line6)
3773: stepName = "profile3.Dimensions.Constraint"
3774: profile3.Dimensions.Constraint = False
3775: stepName = "profile3.Dimensions.AddLength"
3776: dimension8 = profile3.Dimensions.AddLength(line4)
3777: stepName = "profile3.Dimensions.AddLength"
3778: dimension9 = profile3.Dimensions.AddLength(line5)
3779: stepName = "profile3.End"
3780: validation10 = profile3.[End](12)
3781: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
3782: stepName = "profile3.Visible"
3783: profile3.Visible = False
3784: stepName = "doc.SetGlobalParameter"
3785: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
3786: stepName = "doc.SetGlobalParameter"
3787: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
3788: stepName = "doc.SetGlobalParameter"
3789: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
3790: stepName = "helpers.BodyVolume"
3791: volume11 = BodyVolume(doc)
3792: stepName = "doc.Models.AddBaseTab"
3793: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
3794: stepName = "helpers.CheckFeature"
3795: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
3796: stepName = "helpers.EdgeAt"
3797: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
3798: stepName = "helpers.FlangeDiagnostic"
3799: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
3800: stepName = "helpers.BodyVolume"
3801: volume15 = BodyVolume(doc)
3802: stepName = "model.MultiEdgeFlanges.Add"
3803: array81 = TypedArray("Object", New Object() {edge12})
3804: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array81, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
3805: stepName = "helpers.CheckFeature"
3806: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
            Case "S02b"
3808: stepName = "helpers.BasePlane"
3809: plane1 = BasePlane(doc, "XY")
3810: stepName = "doc.ProfileSets.Add"
3811: ps2 = doc.ProfileSets.Add()
3812: stepName = "ps2.Profiles.Add"
3813: profile3 = ps2.Profiles.Add(plane1)
3814: stepName = "profile3.Lines2d.AddBy2Points"
3815: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
3816: stepName = "profile3.Lines2d.AddBy2Points"
3817: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
3818: stepName = "profile3.Lines2d.AddBy2Points"
3819: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
3820: stepName = "profile3.Lines2d.AddBy2Points"
3821: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
3822: stepName = "profile3.Relations2d.AddKeypoint"
3823: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
3824: stepName = "profile3.Relations2d.AddKeypoint"
3825: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
3826: stepName = "profile3.Relations2d.AddKeypoint"
3827: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
3828: stepName = "profile3.Relations2d.AddKeypoint"
3829: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
3830: stepName = "profile3.Relations2d.AddFix"
3831: profile3.Relations2d.AddFix(line4)
3832: stepName = "profile3.Relations2d.AddFix"
3833: profile3.Relations2d.AddFix(line6)
3834: stepName = "profile3.Dimensions.Constraint"
3835: profile3.Dimensions.Constraint = False
3836: stepName = "profile3.Dimensions.AddLength"
3837: dimension8 = profile3.Dimensions.AddLength(line4)
3838: stepName = "profile3.Dimensions.AddLength"
3839: dimension9 = profile3.Dimensions.AddLength(line5)
3840: stepName = "profile3.End"
3841: validation10 = profile3.[End](12)
3842: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
3843: stepName = "profile3.Visible"
3844: profile3.Visible = False
3845: stepName = "doc.SetGlobalParameter"
3846: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
3847: stepName = "doc.SetGlobalParameter"
3848: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
3849: stepName = "doc.SetGlobalParameter"
3850: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
3851: stepName = "helpers.BodyVolume"
3852: volume11 = BodyVolume(doc)
3853: stepName = "doc.Models.AddBaseTab"
3854: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
3855: stepName = "helpers.CheckFeature"
3856: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
3857: stepName = "helpers.EdgeAt"
3858: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
3859: stepName = "helpers.FlangeDiagnostic"
3860: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.025, 0.001, 0.44, 1.5707963267948966)
3861: stepName = "helpers.BodyVolume"
3862: volume15 = BodyVolume(doc)
3863: stepName = "model.MultiEdgeFlanges.Add"
3864: array82 = TypedArray("Object", New Object() {edge12})
3865: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array82, 2, 0.025, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
3866: stepName = "helpers.CheckFeature"
3867: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
            Case "S02c"
3869: stepName = "helpers.BasePlane"
3870: plane1 = BasePlane(doc, "XY")
3871: stepName = "doc.ProfileSets.Add"
3872: ps2 = doc.ProfileSets.Add()
3873: stepName = "ps2.Profiles.Add"
3874: profile3 = ps2.Profiles.Add(plane1)
3875: stepName = "profile3.Lines2d.AddBy2Points"
3876: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
3877: stepName = "profile3.Lines2d.AddBy2Points"
3878: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
3879: stepName = "profile3.Lines2d.AddBy2Points"
3880: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
3881: stepName = "profile3.Lines2d.AddBy2Points"
3882: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
3883: stepName = "profile3.Relations2d.AddKeypoint"
3884: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
3885: stepName = "profile3.Relations2d.AddKeypoint"
3886: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
3887: stepName = "profile3.Relations2d.AddKeypoint"
3888: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
3889: stepName = "profile3.Relations2d.AddKeypoint"
3890: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
3891: stepName = "profile3.Relations2d.AddFix"
3892: profile3.Relations2d.AddFix(line4)
3893: stepName = "profile3.Relations2d.AddFix"
3894: profile3.Relations2d.AddFix(line6)
3895: stepName = "profile3.Dimensions.Constraint"
3896: profile3.Dimensions.Constraint = False
3897: stepName = "profile3.Dimensions.AddLength"
3898: dimension8 = profile3.Dimensions.AddLength(line4)
3899: stepName = "profile3.Dimensions.AddLength"
3900: dimension9 = profile3.Dimensions.AddLength(line5)
3901: stepName = "profile3.End"
3902: validation10 = profile3.[End](12)
3903: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
3904: stepName = "profile3.Visible"
3905: profile3.Visible = False
3906: stepName = "doc.SetGlobalParameter"
3907: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
3908: stepName = "doc.SetGlobalParameter"
3909: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
3910: stepName = "doc.SetGlobalParameter"
3911: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
3912: stepName = "helpers.BodyVolume"
3913: volume11 = BodyVolume(doc)
3914: stepName = "doc.Models.AddBaseTab"
3915: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
3916: stepName = "helpers.CheckFeature"
3917: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
3918: stepName = "helpers.EdgeAt"
3919: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
3920: stepName = "helpers.FlangeDiagnostic"
3921: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.0471975511965976)
3922: stepName = "helpers.BodyVolume"
3923: volume15 = BodyVolume(doc)
3924: stepName = "model.MultiEdgeFlanges.Add"
3925: array83 = TypedArray("Object", New Object() {edge12})
3926: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array83, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.0471975511965976, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
3927: stepName = "helpers.CheckFeature"
3928: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
            Case "S02d"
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
3982: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
3983: stepName = "helpers.BodyVolume"
3984: volume15 = BodyVolume(doc)
3985: stepName = "model.MultiEdgeFlanges.Add"
3986: array84 = TypedArray("Object", New Object() {edge12})
3987: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array84, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igInsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
3988: stepName = "helpers.CheckFeature"
3989: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
            Case "S02e"
3991: stepName = "helpers.BasePlane"
3992: plane1 = BasePlane(doc, "XY")
3993: stepName = "doc.ProfileSets.Add"
3994: ps2 = doc.ProfileSets.Add()
3995: stepName = "ps2.Profiles.Add"
3996: profile3 = ps2.Profiles.Add(plane1)
3997: stepName = "profile3.Lines2d.AddBy2Points"
3998: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
3999: stepName = "profile3.Lines2d.AddBy2Points"
4000: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
4001: stepName = "profile3.Lines2d.AddBy2Points"
4002: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
4003: stepName = "profile3.Lines2d.AddBy2Points"
4004: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
4005: stepName = "profile3.Relations2d.AddKeypoint"
4006: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
4007: stepName = "profile3.Relations2d.AddKeypoint"
4008: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
4009: stepName = "profile3.Relations2d.AddKeypoint"
4010: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
4011: stepName = "profile3.Relations2d.AddKeypoint"
4012: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
4013: stepName = "profile3.Relations2d.AddFix"
4014: profile3.Relations2d.AddFix(line4)
4015: stepName = "profile3.Relations2d.AddFix"
4016: profile3.Relations2d.AddFix(line6)
4017: stepName = "profile3.Dimensions.Constraint"
4018: profile3.Dimensions.Constraint = False
4019: stepName = "profile3.Dimensions.AddLength"
4020: dimension8 = profile3.Dimensions.AddLength(line4)
4021: stepName = "profile3.Dimensions.AddLength"
4022: dimension9 = profile3.Dimensions.AddLength(line5)
4023: stepName = "profile3.End"
4024: validation10 = profile3.[End](12)
4025: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
4026: stepName = "profile3.Visible"
4027: profile3.Visible = False
4028: stepName = "doc.SetGlobalParameter"
4029: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
4030: stepName = "doc.SetGlobalParameter"
4031: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
4032: stepName = "doc.SetGlobalParameter"
4033: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
4034: stepName = "helpers.BodyVolume"
4035: volume11 = BodyVolume(doc)
4036: stepName = "doc.Models.AddBaseTab"
4037: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
4038: stepName = "helpers.CheckFeature"
4039: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
4040: stepName = "helpers.EdgeAt"
4041: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
4042: stepName = "helpers.FlangeDiagnostic"
4043: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
4044: stepName = "helpers.BodyVolume"
4045: volume15 = BodyVolume(doc)
4046: stepName = "model.MultiEdgeFlanges.Add"
4047: array85 = TypedArray("Object", New Object() {edge12})
4048: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array85, 2, 0.02, ApiConstant("FeaturePropertyConstants", "igOutside"), System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
4049: stepName = "helpers.CheckFeature"
4050: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
            Case "S02f"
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
4103: stepName = "helpers.FlangeExtent"
4104: extent13 = FlangeExtent(edge12, "width")
4105: stepName = "helpers.FlangeWidth1"
4106: width114 = FlangeWidth1(edge12, "width", 0.02, 0.05)
4107: stepName = "helpers.FlangeWidth2"
4108: width215 = FlangeWidth2(edge12, "width", 0.02, 0.05)
4109: stepName = "helpers.FlangeDiagnostic"
4110: diagnostic16 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
4111: stepName = "helpers.BodyVolume"
4112: volume18 = BodyVolume(doc)
4113: stepName = "model.MultiEdgeFlanges.Add"
4114: array86 = TypedArray("Object", New Object() {edge12})
4115: flange17 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array86, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, extent13, width114, width215, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
4116: stepName = "helpers.CheckFeature"
4117: CheckFeature(doc, flange17, volume18, "add", "model.MultiEdgeFlanges.Add", False)
4118: stepName = "helpers.PartialFlange"
4119: PartialFlange(doc, model, 0.02, 0.05, -1.0)
            Case "S02g"
4121: stepName = "helpers.BasePlane"
4122: plane1 = BasePlane(doc, "XY")
4123: stepName = "doc.ProfileSets.Add"
4124: ps2 = doc.ProfileSets.Add()
4125: stepName = "ps2.Profiles.Add"
4126: profile3 = ps2.Profiles.Add(plane1)
4127: stepName = "profile3.Lines2d.AddBy2Points"
4128: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
4129: stepName = "profile3.Lines2d.AddBy2Points"
4130: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
4131: stepName = "profile3.Lines2d.AddBy2Points"
4132: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
4133: stepName = "profile3.Lines2d.AddBy2Points"
4134: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
4135: stepName = "profile3.Relations2d.AddKeypoint"
4136: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
4137: stepName = "profile3.Relations2d.AddKeypoint"
4138: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
4139: stepName = "profile3.Relations2d.AddKeypoint"
4140: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
4141: stepName = "profile3.Relations2d.AddKeypoint"
4142: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
4143: stepName = "profile3.Relations2d.AddFix"
4144: profile3.Relations2d.AddFix(line4)
4145: stepName = "profile3.Relations2d.AddFix"
4146: profile3.Relations2d.AddFix(line6)
4147: stepName = "profile3.Dimensions.Constraint"
4148: profile3.Dimensions.Constraint = False
4149: stepName = "profile3.Dimensions.AddLength"
4150: dimension8 = profile3.Dimensions.AddLength(line4)
4151: stepName = "profile3.Dimensions.AddLength"
4152: dimension9 = profile3.Dimensions.AddLength(line5)
4153: stepName = "profile3.End"
4154: validation10 = profile3.[End](12)
4155: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
4156: stepName = "profile3.Visible"
4157: profile3.Visible = False
4158: stepName = "doc.SetGlobalParameter"
4159: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
4160: stepName = "doc.SetGlobalParameter"
4161: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
4162: stepName = "doc.SetGlobalParameter"
4163: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
4164: stepName = "helpers.BodyVolume"
4165: volume11 = BodyVolume(doc)
4166: stepName = "doc.Models.AddBaseTab"
4167: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
4168: stepName = "helpers.CheckFeature"
4169: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
4170: stepName = "helpers.EdgeAt"
4171: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
4172: stepName = "helpers.FlangeExtent"
4173: extent13 = FlangeExtent(edge12, "offset")
4174: stepName = "helpers.FlangeWidth1"
4175: width114 = FlangeWidth1(edge12, "offset", 0.01, 0.03)
4176: stepName = "helpers.FlangeWidth2"
4177: width215 = FlangeWidth2(edge12, "offset", 0.01, 0.03)
4178: stepName = "helpers.FlangeDiagnostic"
4179: diagnostic16 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
4180: stepName = "helpers.BodyVolume"
4181: volume18 = BodyVolume(doc)
4182: stepName = "model.MultiEdgeFlanges.Add"
4183: array87 = TypedArray("Object", New Object() {edge12})
4184: flange17 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array87, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, extent13, width114, width215, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
4185: stepName = "helpers.CheckFeature"
4186: CheckFeature(doc, flange17, volume18, "add", "model.MultiEdgeFlanges.Add", False)
4187: stepName = "helpers.PartialFlange"
4188: PartialFlange(doc, model, 0.01, -1.0, 0.03)
            Case "S02h"
4190: stepName = "helpers.BasePlane"
4191: plane1 = BasePlane(doc, "XY")
4192: stepName = "doc.ProfileSets.Add"
4193: ps2 = doc.ProfileSets.Add()
4194: stepName = "ps2.Profiles.Add"
4195: profile3 = ps2.Profiles.Add(plane1)
4196: stepName = "profile3.Lines2d.AddBy2Points"
4197: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
4198: stepName = "profile3.Lines2d.AddBy2Points"
4199: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
4200: stepName = "profile3.Lines2d.AddBy2Points"
4201: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
4202: stepName = "profile3.Lines2d.AddBy2Points"
4203: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
4204: stepName = "profile3.Relations2d.AddKeypoint"
4205: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
4206: stepName = "profile3.Relations2d.AddKeypoint"
4207: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
4208: stepName = "profile3.Relations2d.AddKeypoint"
4209: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
4210: stepName = "profile3.Relations2d.AddKeypoint"
4211: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
4212: stepName = "profile3.Relations2d.AddFix"
4213: profile3.Relations2d.AddFix(line4)
4214: stepName = "profile3.Relations2d.AddFix"
4215: profile3.Relations2d.AddFix(line6)
4216: stepName = "profile3.Dimensions.Constraint"
4217: profile3.Dimensions.Constraint = False
4218: stepName = "profile3.Dimensions.AddLength"
4219: dimension8 = profile3.Dimensions.AddLength(line4)
4220: stepName = "profile3.Dimensions.AddLength"
4221: dimension9 = profile3.Dimensions.AddLength(line5)
4222: stepName = "profile3.End"
4223: validation10 = profile3.[End](12)
4224: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
4225: stepName = "profile3.Visible"
4226: profile3.Visible = False
4227: stepName = "doc.SetGlobalParameter"
4228: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
4229: stepName = "doc.SetGlobalParameter"
4230: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
4231: stepName = "doc.SetGlobalParameter"
4232: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
4233: stepName = "helpers.BodyVolume"
4234: volume11 = BodyVolume(doc)
4235: stepName = "doc.Models.AddBaseTab"
4236: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
4237: stepName = "helpers.CheckFeature"
4238: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
4239: stepName = "helpers.EdgeAt"
4240: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
4241: stepName = "helpers.FlangeDiagnostic"
4242: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
4243: stepName = "helpers.BodyVolume"
4244: volume15 = BodyVolume(doc)
4245: stepName = "model.MultiEdgeFlanges.Add"
4246: array88 = TypedArray("Object", New Object() {edge12})
4247: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array88, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
4248: stepName = "helpers.CheckFeature"
4249: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
4250: stepName = "helpers.FlangeRelief"
4251: FlangeRelief(flange14, "default", -1.0, 0.001)
            Case "S03a"
4253: stepName = "helpers.BasePlane"
4254: plane1 = BasePlane(doc, "XY")
4255: stepName = "doc.ProfileSets.Add"
4256: ps2 = doc.ProfileSets.Add()
4257: stepName = "ps2.Profiles.Add"
4258: profile3 = ps2.Profiles.Add(plane1)
4259: stepName = "profile3.Lines2d.AddBy2Points"
4260: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
4261: stepName = "profile3.Lines2d.AddBy2Points"
4262: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
4263: stepName = "profile3.Lines2d.AddBy2Points"
4264: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
4265: stepName = "profile3.Lines2d.AddBy2Points"
4266: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
4267: stepName = "profile3.Relations2d.AddKeypoint"
4268: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
4269: stepName = "profile3.Relations2d.AddKeypoint"
4270: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
4271: stepName = "profile3.Relations2d.AddKeypoint"
4272: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
4273: stepName = "profile3.Relations2d.AddKeypoint"
4274: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
4275: stepName = "profile3.Relations2d.AddFix"
4276: profile3.Relations2d.AddFix(line4)
4277: stepName = "profile3.Relations2d.AddFix"
4278: profile3.Relations2d.AddFix(line6)
4279: stepName = "profile3.Dimensions.Constraint"
4280: profile3.Dimensions.Constraint = False
4281: stepName = "profile3.Dimensions.AddLength"
4282: dimension8 = profile3.Dimensions.AddLength(line4)
4283: stepName = "profile3.Dimensions.AddLength"
4284: dimension9 = profile3.Dimensions.AddLength(line5)
4285: stepName = "profile3.End"
4286: validation10 = profile3.[End](12)
4287: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
4288: stepName = "profile3.Visible"
4289: profile3.Visible = False
4290: stepName = "doc.SetGlobalParameter"
4291: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
4292: stepName = "doc.SetGlobalParameter"
4293: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
4294: stepName = "doc.SetGlobalParameter"
4295: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
4296: stepName = "helpers.BodyVolume"
4297: volume11 = BodyVolume(doc)
4298: stepName = "doc.Models.AddBaseTab"
4299: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
4300: stepName = "helpers.CheckFeature"
4301: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
4302: stepName = "helpers.BodyVolume"
4303: volume12 = BodyVolume(doc)
4304: stepName = "helpers.MultiFlange"
4305: corner13 = MultiFlange(doc, model, "{""edges"":[{""edge"":{""through"":[50,60,2],""dir"":""X""}},{""edge"":{""through"":[100,30,2],""dir"":""Y""}}],""height"":20,""angle"":90,""direction"":""+Z"",""height_datum"":""default"",""bend_position"":""default"",""bend_radius"":1,""corner_relief"":""round"",""corner_relief_size"":4,""corner_gap"":0.5}", 0.002, 0.001, 0.44)
4306: stepName = "helpers.CheckFeature"
4307: CheckFeature(doc, corner13, volume12, "add", "multi-edge flange", False)
            Case "S03b"
4309: stepName = "helpers.BasePlane"
4310: plane1 = BasePlane(doc, "XY")
4311: stepName = "doc.ProfileSets.Add"
4312: ps2 = doc.ProfileSets.Add()
4313: stepName = "ps2.Profiles.Add"
4314: profile3 = ps2.Profiles.Add(plane1)
4315: stepName = "profile3.Lines2d.AddBy2Points"
4316: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
4317: stepName = "profile3.Lines2d.AddBy2Points"
4318: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
4319: stepName = "profile3.Lines2d.AddBy2Points"
4320: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
4321: stepName = "profile3.Lines2d.AddBy2Points"
4322: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
4323: stepName = "profile3.Relations2d.AddKeypoint"
4324: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
4325: stepName = "profile3.Relations2d.AddKeypoint"
4326: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
4327: stepName = "profile3.Relations2d.AddKeypoint"
4328: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
4329: stepName = "profile3.Relations2d.AddKeypoint"
4330: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
4331: stepName = "profile3.Relations2d.AddFix"
4332: profile3.Relations2d.AddFix(line4)
4333: stepName = "profile3.Relations2d.AddFix"
4334: profile3.Relations2d.AddFix(line6)
4335: stepName = "profile3.Dimensions.Constraint"
4336: profile3.Dimensions.Constraint = False
4337: stepName = "profile3.Dimensions.AddLength"
4338: dimension8 = profile3.Dimensions.AddLength(line4)
4339: stepName = "profile3.Dimensions.AddLength"
4340: dimension9 = profile3.Dimensions.AddLength(line5)
4341: stepName = "profile3.End"
4342: validation10 = profile3.[End](12)
4343: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
4344: stepName = "profile3.Visible"
4345: profile3.Visible = False
4346: stepName = "doc.SetGlobalParameter"
4347: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
4348: stepName = "doc.SetGlobalParameter"
4349: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
4350: stepName = "doc.SetGlobalParameter"
4351: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
4352: stepName = "helpers.BodyVolume"
4353: volume11 = BodyVolume(doc)
4354: stepName = "doc.Models.AddBaseTab"
4355: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
4356: stepName = "helpers.CheckFeature"
4357: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
4358: stepName = "helpers.BodyVolume"
4359: volume12 = BodyVolume(doc)
4360: stepName = "helpers.MultiFlange"
4361: corner13 = MultiFlange(doc, model, "{""edges"":[{""edge"":{""through"":[50,60,2],""dir"":""X""}},{""edge"":{""through"":[100,30,2],""dir"":""Y""}}],""height"":20,""angle"":90,""direction"":""+Z"",""height_datum"":""default"",""bend_position"":""default"",""bend_radius"":1,""corner_relief"":""square"",""corner_relief_size"":4,""corner_gap"":0.5}", 0.002, 0.001, 0.44)
4362: stepName = "helpers.CheckFeature"
4363: CheckFeature(doc, corner13, volume12, "add", "multi-edge flange", False)
            Case "S03c"
4365: stepName = "helpers.BasePlane"
4366: plane1 = BasePlane(doc, "XY")
4367: stepName = "doc.ProfileSets.Add"
4368: ps2 = doc.ProfileSets.Add()
4369: stepName = "ps2.Profiles.Add"
4370: profile3 = ps2.Profiles.Add(plane1)
4371: stepName = "profile3.Lines2d.AddBy2Points"
4372: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
4373: stepName = "profile3.Lines2d.AddBy2Points"
4374: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
4375: stepName = "profile3.Lines2d.AddBy2Points"
4376: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
4377: stepName = "profile3.Lines2d.AddBy2Points"
4378: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
4379: stepName = "profile3.Relations2d.AddKeypoint"
4380: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
4381: stepName = "profile3.Relations2d.AddKeypoint"
4382: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
4383: stepName = "profile3.Relations2d.AddKeypoint"
4384: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
4385: stepName = "profile3.Relations2d.AddKeypoint"
4386: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
4387: stepName = "profile3.Relations2d.AddFix"
4388: profile3.Relations2d.AddFix(line4)
4389: stepName = "profile3.Relations2d.AddFix"
4390: profile3.Relations2d.AddFix(line6)
4391: stepName = "profile3.Dimensions.Constraint"
4392: profile3.Dimensions.Constraint = False
4393: stepName = "profile3.Dimensions.AddLength"
4394: dimension8 = profile3.Dimensions.AddLength(line4)
4395: stepName = "profile3.Dimensions.AddLength"
4396: dimension9 = profile3.Dimensions.AddLength(line5)
4397: stepName = "profile3.End"
4398: validation10 = profile3.[End](12)
4399: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
4400: stepName = "profile3.Visible"
4401: profile3.Visible = False
4402: stepName = "doc.SetGlobalParameter"
4403: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
4404: stepName = "doc.SetGlobalParameter"
4405: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
4406: stepName = "doc.SetGlobalParameter"
4407: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
4408: stepName = "helpers.BodyVolume"
4409: volume11 = BodyVolume(doc)
4410: stepName = "doc.Models.AddBaseTab"
4411: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
4412: stepName = "helpers.CheckFeature"
4413: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
4414: stepName = "helpers.BodyVolume"
4415: volume12 = BodyVolume(doc)
4416: stepName = "helpers.MultiFlange"
4417: corner13 = MultiFlange(doc, model, "{""edges"":[{""edge"":{""through"":[50,60,2],""dir"":""X""}},{""edge"":{""through"":[100,30,2],""dir"":""Y""}}],""height"":20,""angle"":90,""direction"":""+Z"",""height_datum"":""default"",""bend_position"":""default"",""bend_radius"":1,""corner_relief"":""tear"",""corner_relief_size"":4,""corner_gap"":0.5}", 0.002, 0.001, 0.44)
4418: stepName = "helpers.CheckFeature"
4419: CheckFeature(doc, corner13, volume12, "add", "multi-edge flange", False)
            Case "S03d"
4421: stepName = "helpers.BasePlane"
4422: plane1 = BasePlane(doc, "XY")
4423: stepName = "doc.ProfileSets.Add"
4424: ps2 = doc.ProfileSets.Add()
4425: stepName = "ps2.Profiles.Add"
4426: profile3 = ps2.Profiles.Add(plane1)
4427: stepName = "profile3.Lines2d.AddBy2Points"
4428: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
4429: stepName = "profile3.Lines2d.AddBy2Points"
4430: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
4431: stepName = "profile3.Lines2d.AddBy2Points"
4432: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
4433: stepName = "profile3.Lines2d.AddBy2Points"
4434: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
4435: stepName = "profile3.Relations2d.AddKeypoint"
4436: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
4437: stepName = "profile3.Relations2d.AddKeypoint"
4438: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
4439: stepName = "profile3.Relations2d.AddKeypoint"
4440: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
4441: stepName = "profile3.Relations2d.AddKeypoint"
4442: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
4443: stepName = "profile3.Relations2d.AddFix"
4444: profile3.Relations2d.AddFix(line4)
4445: stepName = "profile3.Relations2d.AddFix"
4446: profile3.Relations2d.AddFix(line6)
4447: stepName = "profile3.Dimensions.Constraint"
4448: profile3.Dimensions.Constraint = False
4449: stepName = "profile3.Dimensions.AddLength"
4450: dimension8 = profile3.Dimensions.AddLength(line4)
4451: stepName = "profile3.Dimensions.AddLength"
4452: dimension9 = profile3.Dimensions.AddLength(line5)
4453: stepName = "profile3.End"
4454: validation10 = profile3.[End](12)
4455: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
4456: stepName = "profile3.Visible"
4457: profile3.Visible = False
4458: stepName = "doc.SetGlobalParameter"
4459: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
4460: stepName = "doc.SetGlobalParameter"
4461: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
4462: stepName = "doc.SetGlobalParameter"
4463: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
4464: stepName = "helpers.BodyVolume"
4465: volume11 = BodyVolume(doc)
4466: stepName = "doc.Models.AddBaseTab"
4467: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
4468: stepName = "helpers.CheckFeature"
4469: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
4470: stepName = "helpers.BodyVolume"
4471: volume12 = BodyVolume(doc)
4472: stepName = "helpers.MultiFlange"
4473: corner13 = MultiFlange(doc, model, "{""edges"":[{""edge"":{""through"":[50,60,2],""dir"":""X""}},{""edge"":{""through"":[100,30,2],""dir"":""Y""}}],""height"":20,""angle"":90,""direction"":""+Z"",""height_datum"":""default"",""bend_position"":""default"",""bend_radius"":1,""corner_relief"":""round"",""corner_relief_size"":5,""corner_gap"":0.5}", 0.002, 0.001, 0.44)
4474: stepName = "helpers.CheckFeature"
4475: CheckFeature(doc, corner13, volume12, "add", "multi-edge flange", False)
            Case "S03e"
4477: stepName = "helpers.BasePlane"
4478: plane1 = BasePlane(doc, "XY")
4479: stepName = "doc.ProfileSets.Add"
4480: ps2 = doc.ProfileSets.Add()
4481: stepName = "ps2.Profiles.Add"
4482: profile3 = ps2.Profiles.Add(plane1)
4483: stepName = "profile3.Lines2d.AddBy2Points"
4484: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
4485: stepName = "profile3.Lines2d.AddBy2Points"
4486: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
4487: stepName = "profile3.Lines2d.AddBy2Points"
4488: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
4489: stepName = "profile3.Lines2d.AddBy2Points"
4490: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
4491: stepName = "profile3.Relations2d.AddKeypoint"
4492: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
4493: stepName = "profile3.Relations2d.AddKeypoint"
4494: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
4495: stepName = "profile3.Relations2d.AddKeypoint"
4496: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
4497: stepName = "profile3.Relations2d.AddKeypoint"
4498: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
4499: stepName = "profile3.Relations2d.AddFix"
4500: profile3.Relations2d.AddFix(line4)
4501: stepName = "profile3.Relations2d.AddFix"
4502: profile3.Relations2d.AddFix(line6)
4503: stepName = "profile3.Dimensions.Constraint"
4504: profile3.Dimensions.Constraint = False
4505: stepName = "profile3.Dimensions.AddLength"
4506: dimension8 = profile3.Dimensions.AddLength(line4)
4507: stepName = "profile3.Dimensions.AddLength"
4508: dimension9 = profile3.Dimensions.AddLength(line5)
4509: stepName = "profile3.End"
4510: validation10 = profile3.[End](12)
4511: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
4512: stepName = "profile3.Visible"
4513: profile3.Visible = False
4514: stepName = "doc.SetGlobalParameter"
4515: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
4516: stepName = "doc.SetGlobalParameter"
4517: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
4518: stepName = "doc.SetGlobalParameter"
4519: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
4520: stepName = "helpers.BodyVolume"
4521: volume11 = BodyVolume(doc)
4522: stepName = "doc.Models.AddBaseTab"
4523: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
4524: stepName = "helpers.CheckFeature"
4525: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
4526: stepName = "helpers.BodyVolume"
4527: volume12 = BodyVolume(doc)
4528: stepName = "helpers.MultiFlange"
4529: corner13 = MultiFlange(doc, model, "{""edges"":[{""edge"":{""through"":[50,60,2],""dir"":""X""}},{""edge"":{""through"":[100,30,2],""dir"":""Y""}}],""height"":20,""angle"":90,""direction"":""+Z"",""height_datum"":""default"",""bend_position"":""default"",""bend_radius"":1,""corner_relief"":""round"",""corner_relief_size"":4,""corner_gap"":0.8}", 0.002, 0.001, 0.44)
4530: stepName = "helpers.CheckFeature"
4531: CheckFeature(doc, corner13, volume12, "add", "multi-edge flange", False)
            Case "S04a"
4533: stepName = "helpers.BasePlane"
4534: plane1 = BasePlane(doc, "XY")
4535: stepName = "doc.ProfileSets.Add"
4536: ps2 = doc.ProfileSets.Add()
4537: stepName = "ps2.Profiles.Add"
4538: profile3 = ps2.Profiles.Add(plane1)
4539: stepName = "profile3.Lines2d.AddBy2Points"
4540: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
4541: stepName = "profile3.Lines2d.AddBy2Points"
4542: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
4543: stepName = "profile3.Lines2d.AddBy2Points"
4544: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
4545: stepName = "profile3.Lines2d.AddBy2Points"
4546: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
4547: stepName = "profile3.Relations2d.AddKeypoint"
4548: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
4549: stepName = "profile3.Relations2d.AddKeypoint"
4550: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
4551: stepName = "profile3.Relations2d.AddKeypoint"
4552: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
4553: stepName = "profile3.Relations2d.AddKeypoint"
4554: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
4555: stepName = "profile3.Relations2d.AddFix"
4556: profile3.Relations2d.AddFix(line4)
4557: stepName = "profile3.Relations2d.AddFix"
4558: profile3.Relations2d.AddFix(line6)
4559: stepName = "profile3.Dimensions.Constraint"
4560: profile3.Dimensions.Constraint = False
4561: stepName = "profile3.Dimensions.AddLength"
4562: dimension8 = profile3.Dimensions.AddLength(line4)
4563: stepName = "profile3.Dimensions.AddLength"
4564: dimension9 = profile3.Dimensions.AddLength(line5)
4565: stepName = "profile3.End"
4566: validation10 = profile3.[End](12)
4567: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
4568: stepName = "profile3.Visible"
4569: profile3.Visible = False
4570: stepName = "doc.SetGlobalParameter"
4571: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
4572: stepName = "doc.SetGlobalParameter"
4573: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
4574: stepName = "doc.SetGlobalParameter"
4575: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
4576: stepName = "helpers.BodyVolume"
4577: volume11 = BodyVolume(doc)
4578: stepName = "doc.Models.AddBaseTab"
4579: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
4580: stepName = "helpers.CheckFeature"
4581: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
4582: stepName = "helpers.EdgeAt"
4583: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
4584: stepName = "helpers.FlangeDiagnostic"
4585: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
4586: stepName = "helpers.BodyVolume"
4587: volume15 = BodyVolume(doc)
4588: stepName = "model.MultiEdgeFlanges.Add"
4589: array89 = TypedArray("Object", New Object() {edge12})
4590: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array89, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
4591: stepName = "helpers.CheckFeature"
4592: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
4593: stepName = "helpers.BodyVolume"
4594: volume16 = BodyVolume(doc)
4595: stepName = "helpers.MakeHem"
4596: hem17 = MakeHem(doc, model, "single", "-Y", 0.001, 0.008, 0.002, 0.44)
4597: stepName = "helpers.CheckFeature"
4598: CheckFeature(doc, hem17, volume16, "add", "hem", False)
            Case "S04b"
4600: stepName = "helpers.BasePlane"
4601: plane1 = BasePlane(doc, "XY")
4602: stepName = "doc.ProfileSets.Add"
4603: ps2 = doc.ProfileSets.Add()
4604: stepName = "ps2.Profiles.Add"
4605: profile3 = ps2.Profiles.Add(plane1)
4606: stepName = "profile3.Lines2d.AddBy2Points"
4607: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
4608: stepName = "profile3.Lines2d.AddBy2Points"
4609: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
4610: stepName = "profile3.Lines2d.AddBy2Points"
4611: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
4612: stepName = "profile3.Lines2d.AddBy2Points"
4613: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
4614: stepName = "profile3.Relations2d.AddKeypoint"
4615: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
4616: stepName = "profile3.Relations2d.AddKeypoint"
4617: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
4618: stepName = "profile3.Relations2d.AddKeypoint"
4619: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
4620: stepName = "profile3.Relations2d.AddKeypoint"
4621: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
4622: stepName = "profile3.Relations2d.AddFix"
4623: profile3.Relations2d.AddFix(line4)
4624: stepName = "profile3.Relations2d.AddFix"
4625: profile3.Relations2d.AddFix(line6)
4626: stepName = "profile3.Dimensions.Constraint"
4627: profile3.Dimensions.Constraint = False
4628: stepName = "profile3.Dimensions.AddLength"
4629: dimension8 = profile3.Dimensions.AddLength(line4)
4630: stepName = "profile3.Dimensions.AddLength"
4631: dimension9 = profile3.Dimensions.AddLength(line5)
4632: stepName = "profile3.End"
4633: validation10 = profile3.[End](12)
4634: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
4635: stepName = "profile3.Visible"
4636: profile3.Visible = False
4637: stepName = "doc.SetGlobalParameter"
4638: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
4639: stepName = "doc.SetGlobalParameter"
4640: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
4641: stepName = "doc.SetGlobalParameter"
4642: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
4643: stepName = "helpers.BodyVolume"
4644: volume11 = BodyVolume(doc)
4645: stepName = "doc.Models.AddBaseTab"
4646: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
4647: stepName = "helpers.CheckFeature"
4648: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
4649: stepName = "helpers.EdgeAt"
4650: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
4651: stepName = "helpers.FlangeDiagnostic"
4652: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
4653: stepName = "helpers.BodyVolume"
4654: volume15 = BodyVolume(doc)
4655: stepName = "model.MultiEdgeFlanges.Add"
4656: array90 = TypedArray("Object", New Object() {edge12})
4657: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array90, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
4658: stepName = "helpers.CheckFeature"
4659: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
4660: stepName = "helpers.BodyVolume"
4661: volume16 = BodyVolume(doc)
4662: stepName = "helpers.MakeHem"
4663: hem17 = MakeHem(doc, model, "single", "-Y", 0.0015, 0.008, 0.002, 0.44)
4664: stepName = "helpers.CheckFeature"
4665: CheckFeature(doc, hem17, volume16, "add", "hem", False)
            Case "S04c"
4667: stepName = "helpers.BasePlane"
4668: plane1 = BasePlane(doc, "XY")
4669: stepName = "doc.ProfileSets.Add"
4670: ps2 = doc.ProfileSets.Add()
4671: stepName = "ps2.Profiles.Add"
4672: profile3 = ps2.Profiles.Add(plane1)
4673: stepName = "profile3.Lines2d.AddBy2Points"
4674: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
4675: stepName = "profile3.Lines2d.AddBy2Points"
4676: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
4677: stepName = "profile3.Lines2d.AddBy2Points"
4678: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
4679: stepName = "profile3.Lines2d.AddBy2Points"
4680: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
4681: stepName = "profile3.Relations2d.AddKeypoint"
4682: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
4683: stepName = "profile3.Relations2d.AddKeypoint"
4684: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
4685: stepName = "profile3.Relations2d.AddKeypoint"
4686: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
4687: stepName = "profile3.Relations2d.AddKeypoint"
4688: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
4689: stepName = "profile3.Relations2d.AddFix"
4690: profile3.Relations2d.AddFix(line4)
4691: stepName = "profile3.Relations2d.AddFix"
4692: profile3.Relations2d.AddFix(line6)
4693: stepName = "profile3.Dimensions.Constraint"
4694: profile3.Dimensions.Constraint = False
4695: stepName = "profile3.Dimensions.AddLength"
4696: dimension8 = profile3.Dimensions.AddLength(line4)
4697: stepName = "profile3.Dimensions.AddLength"
4698: dimension9 = profile3.Dimensions.AddLength(line5)
4699: stepName = "profile3.End"
4700: validation10 = profile3.[End](12)
4701: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
4702: stepName = "profile3.Visible"
4703: profile3.Visible = False
4704: stepName = "doc.SetGlobalParameter"
4705: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
4706: stepName = "doc.SetGlobalParameter"
4707: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
4708: stepName = "doc.SetGlobalParameter"
4709: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
4710: stepName = "helpers.BodyVolume"
4711: volume11 = BodyVolume(doc)
4712: stepName = "doc.Models.AddBaseTab"
4713: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
4714: stepName = "helpers.CheckFeature"
4715: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
4716: stepName = "helpers.EdgeAt"
4717: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
4718: stepName = "helpers.FlangeDiagnostic"
4719: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
4720: stepName = "helpers.BodyVolume"
4721: volume15 = BodyVolume(doc)
4722: stepName = "model.MultiEdgeFlanges.Add"
4723: array91 = TypedArray("Object", New Object() {edge12})
4724: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array91, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
4725: stepName = "helpers.CheckFeature"
4726: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
4727: stepName = "helpers.BodyVolume"
4728: volume16 = BodyVolume(doc)
4729: stepName = "helpers.MakeHem"
4730: hem17 = MakeHem(doc, model, "double", "-Y", -1.0, -1.0, 0.002, 0.44)
4731: stepName = "helpers.CheckFeature"
4732: CheckFeature(doc, hem17, volume16, "add", "hem", False)
            Case "S04d"
4734: stepName = "helpers.BasePlane"
4735: plane1 = BasePlane(doc, "XY")
4736: stepName = "doc.ProfileSets.Add"
4737: ps2 = doc.ProfileSets.Add()
4738: stepName = "ps2.Profiles.Add"
4739: profile3 = ps2.Profiles.Add(plane1)
4740: stepName = "profile3.Lines2d.AddBy2Points"
4741: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
4742: stepName = "profile3.Lines2d.AddBy2Points"
4743: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
4744: stepName = "profile3.Lines2d.AddBy2Points"
4745: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
4746: stepName = "profile3.Lines2d.AddBy2Points"
4747: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
4748: stepName = "profile3.Relations2d.AddKeypoint"
4749: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
4750: stepName = "profile3.Relations2d.AddKeypoint"
4751: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
4752: stepName = "profile3.Relations2d.AddKeypoint"
4753: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
4754: stepName = "profile3.Relations2d.AddKeypoint"
4755: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
4756: stepName = "profile3.Relations2d.AddFix"
4757: profile3.Relations2d.AddFix(line4)
4758: stepName = "profile3.Relations2d.AddFix"
4759: profile3.Relations2d.AddFix(line6)
4760: stepName = "profile3.Dimensions.Constraint"
4761: profile3.Dimensions.Constraint = False
4762: stepName = "profile3.Dimensions.AddLength"
4763: dimension8 = profile3.Dimensions.AddLength(line4)
4764: stepName = "profile3.Dimensions.AddLength"
4765: dimension9 = profile3.Dimensions.AddLength(line5)
4766: stepName = "profile3.End"
4767: validation10 = profile3.[End](12)
4768: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
4769: stepName = "profile3.Visible"
4770: profile3.Visible = False
4771: stepName = "doc.SetGlobalParameter"
4772: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
4773: stepName = "doc.SetGlobalParameter"
4774: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
4775: stepName = "doc.SetGlobalParameter"
4776: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
4777: stepName = "helpers.BodyVolume"
4778: volume11 = BodyVolume(doc)
4779: stepName = "doc.Models.AddBaseTab"
4780: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
4781: stepName = "helpers.CheckFeature"
4782: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
4783: stepName = "helpers.EdgeAt"
4784: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
4785: stepName = "helpers.FlangeDiagnostic"
4786: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
4787: stepName = "helpers.BodyVolume"
4788: volume15 = BodyVolume(doc)
4789: stepName = "model.MultiEdgeFlanges.Add"
4790: array92 = TypedArray("Object", New Object() {edge12})
4791: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array92, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
4792: stepName = "helpers.CheckFeature"
4793: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
4794: stepName = "helpers.BodyVolume"
4795: volume16 = BodyVolume(doc)
4796: stepName = "helpers.MakeHem"
4797: hem17 = MakeHem(doc, model, "teardrop", "-Y", -1.0, -1.0, 0.002, 0.44)
4798: stepName = "helpers.CheckFeature"
4799: CheckFeature(doc, hem17, volume16, "add", "hem", False)
            Case "S04e"
4801: stepName = "helpers.BasePlane"
4802: plane1 = BasePlane(doc, "XY")
4803: stepName = "doc.ProfileSets.Add"
4804: ps2 = doc.ProfileSets.Add()
4805: stepName = "ps2.Profiles.Add"
4806: profile3 = ps2.Profiles.Add(plane1)
4807: stepName = "profile3.Lines2d.AddBy2Points"
4808: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
4809: stepName = "profile3.Lines2d.AddBy2Points"
4810: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
4811: stepName = "profile3.Lines2d.AddBy2Points"
4812: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
4813: stepName = "profile3.Lines2d.AddBy2Points"
4814: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
4815: stepName = "profile3.Relations2d.AddKeypoint"
4816: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
4817: stepName = "profile3.Relations2d.AddKeypoint"
4818: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
4819: stepName = "profile3.Relations2d.AddKeypoint"
4820: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
4821: stepName = "profile3.Relations2d.AddKeypoint"
4822: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
4823: stepName = "profile3.Relations2d.AddFix"
4824: profile3.Relations2d.AddFix(line4)
4825: stepName = "profile3.Relations2d.AddFix"
4826: profile3.Relations2d.AddFix(line6)
4827: stepName = "profile3.Dimensions.Constraint"
4828: profile3.Dimensions.Constraint = False
4829: stepName = "profile3.Dimensions.AddLength"
4830: dimension8 = profile3.Dimensions.AddLength(line4)
4831: stepName = "profile3.Dimensions.AddLength"
4832: dimension9 = profile3.Dimensions.AddLength(line5)
4833: stepName = "profile3.End"
4834: validation10 = profile3.[End](12)
4835: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
4836: stepName = "profile3.Visible"
4837: profile3.Visible = False
4838: stepName = "doc.SetGlobalParameter"
4839: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
4840: stepName = "doc.SetGlobalParameter"
4841: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
4842: stepName = "doc.SetGlobalParameter"
4843: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
4844: stepName = "helpers.BodyVolume"
4845: volume11 = BodyVolume(doc)
4846: stepName = "doc.Models.AddBaseTab"
4847: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
4848: stepName = "helpers.CheckFeature"
4849: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
4850: stepName = "helpers.EdgeAt"
4851: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
4852: stepName = "helpers.FlangeDiagnostic"
4853: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
4854: stepName = "helpers.BodyVolume"
4855: volume15 = BodyVolume(doc)
4856: stepName = "model.MultiEdgeFlanges.Add"
4857: array93 = TypedArray("Object", New Object() {edge12})
4858: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array93, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
4859: stepName = "helpers.CheckFeature"
4860: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
4861: stepName = "helpers.BodyVolume"
4862: volume16 = BodyVolume(doc)
4863: stepName = "helpers.MakeHem"
4864: hem17 = MakeHem(doc, model, "rolled", "-Y", -1.0, -1.0, 0.002, 0.44)
4865: stepName = "helpers.CheckFeature"
4866: CheckFeature(doc, hem17, volume16, "add", "hem", False)
            Case "S04f"
4868: stepName = "helpers.BasePlane"
4869: plane1 = BasePlane(doc, "XY")
4870: stepName = "doc.ProfileSets.Add"
4871: ps2 = doc.ProfileSets.Add()
4872: stepName = "ps2.Profiles.Add"
4873: profile3 = ps2.Profiles.Add(plane1)
4874: stepName = "profile3.Lines2d.AddBy2Points"
4875: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
4876: stepName = "profile3.Lines2d.AddBy2Points"
4877: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
4878: stepName = "profile3.Lines2d.AddBy2Points"
4879: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
4880: stepName = "profile3.Lines2d.AddBy2Points"
4881: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
4882: stepName = "profile3.Relations2d.AddKeypoint"
4883: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
4884: stepName = "profile3.Relations2d.AddKeypoint"
4885: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
4886: stepName = "profile3.Relations2d.AddKeypoint"
4887: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
4888: stepName = "profile3.Relations2d.AddKeypoint"
4889: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
4890: stepName = "profile3.Relations2d.AddFix"
4891: profile3.Relations2d.AddFix(line4)
4892: stepName = "profile3.Relations2d.AddFix"
4893: profile3.Relations2d.AddFix(line6)
4894: stepName = "profile3.Dimensions.Constraint"
4895: profile3.Dimensions.Constraint = False
4896: stepName = "profile3.Dimensions.AddLength"
4897: dimension8 = profile3.Dimensions.AddLength(line4)
4898: stepName = "profile3.Dimensions.AddLength"
4899: dimension9 = profile3.Dimensions.AddLength(line5)
4900: stepName = "profile3.End"
4901: validation10 = profile3.[End](12)
4902: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
4903: stepName = "profile3.Visible"
4904: profile3.Visible = False
4905: stepName = "doc.SetGlobalParameter"
4906: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
4907: stepName = "doc.SetGlobalParameter"
4908: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
4909: stepName = "doc.SetGlobalParameter"
4910: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
4911: stepName = "helpers.BodyVolume"
4912: volume11 = BodyVolume(doc)
4913: stepName = "doc.Models.AddBaseTab"
4914: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
4915: stepName = "helpers.CheckFeature"
4916: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
4917: stepName = "helpers.EdgeAt"
4918: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
4919: stepName = "helpers.FlangeDiagnostic"
4920: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
4921: stepName = "helpers.BodyVolume"
4922: volume15 = BodyVolume(doc)
4923: stepName = "model.MultiEdgeFlanges.Add"
4924: array94 = TypedArray("Object", New Object() {edge12})
4925: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array94, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
4926: stepName = "helpers.CheckFeature"
4927: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
4928: stepName = "helpers.BodyVolume"
4929: volume16 = BodyVolume(doc)
4930: stepName = "helpers.MakeHem"
4931: hem17 = MakeHem(doc, model, "single", "+Y", 0.001, 0.008, 0.002, 0.44)
4932: stepName = "helpers.CheckFeature"
4933: CheckFeature(doc, hem17, volume16, "add", "hem", False)
            Case "S04g"
4935: stepName = "helpers.BasePlane"
4936: plane1 = BasePlane(doc, "XY")
4937: stepName = "doc.ProfileSets.Add"
4938: ps2 = doc.ProfileSets.Add()
4939: stepName = "ps2.Profiles.Add"
4940: profile3 = ps2.Profiles.Add(plane1)
4941: stepName = "profile3.Lines2d.AddBy2Points"
4942: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
4943: stepName = "profile3.Lines2d.AddBy2Points"
4944: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
4945: stepName = "profile3.Lines2d.AddBy2Points"
4946: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
4947: stepName = "profile3.Lines2d.AddBy2Points"
4948: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
4949: stepName = "profile3.Relations2d.AddKeypoint"
4950: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
4951: stepName = "profile3.Relations2d.AddKeypoint"
4952: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
4953: stepName = "profile3.Relations2d.AddKeypoint"
4954: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
4955: stepName = "profile3.Relations2d.AddKeypoint"
4956: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
4957: stepName = "profile3.Relations2d.AddFix"
4958: profile3.Relations2d.AddFix(line4)
4959: stepName = "profile3.Relations2d.AddFix"
4960: profile3.Relations2d.AddFix(line6)
4961: stepName = "profile3.Dimensions.Constraint"
4962: profile3.Dimensions.Constraint = False
4963: stepName = "profile3.Dimensions.AddLength"
4964: dimension8 = profile3.Dimensions.AddLength(line4)
4965: stepName = "profile3.Dimensions.AddLength"
4966: dimension9 = profile3.Dimensions.AddLength(line5)
4967: stepName = "profile3.End"
4968: validation10 = profile3.[End](12)
4969: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
4970: stepName = "profile3.Visible"
4971: profile3.Visible = False
4972: stepName = "doc.SetGlobalParameter"
4973: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
4974: stepName = "doc.SetGlobalParameter"
4975: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
4976: stepName = "doc.SetGlobalParameter"
4977: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
4978: stepName = "helpers.BodyVolume"
4979: volume11 = BodyVolume(doc)
4980: stepName = "doc.Models.AddBaseTab"
4981: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
4982: stepName = "helpers.CheckFeature"
4983: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
4984: stepName = "helpers.EdgeAt"
4985: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
4986: stepName = "helpers.FlangeDiagnostic"
4987: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
4988: stepName = "helpers.BodyVolume"
4989: volume15 = BodyVolume(doc)
4990: stepName = "model.MultiEdgeFlanges.Add"
4991: array95 = TypedArray("Object", New Object() {edge12})
4992: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array95, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
4993: stepName = "helpers.CheckFeature"
4994: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
4995: stepName = "helpers.BodyVolume"
4996: volume16 = BodyVolume(doc)
4997: stepName = "helpers.MakeHem"
4998: hem17 = MakeHem(doc, model, "single", "-Y", 0.001, 0.012, 0.002, 0.44)
4999: stepName = "helpers.CheckFeature"
5000: CheckFeature(doc, hem17, volume16, "add", "hem", False)
            Case "S05a"
5002: stepName = "helpers.BasePlane"
5003: plane1 = BasePlane(doc, "XY")
5004: stepName = "doc.ProfileSets.Add"
5005: ps2 = doc.ProfileSets.Add()
5006: stepName = "ps2.Profiles.Add"
5007: profile3 = ps2.Profiles.Add(plane1)
5008: stepName = "profile3.Lines2d.AddBy2Points"
5009: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
5010: stepName = "profile3.Lines2d.AddBy2Points"
5011: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
5012: stepName = "profile3.Lines2d.AddBy2Points"
5013: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
5014: stepName = "profile3.Lines2d.AddBy2Points"
5015: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
5016: stepName = "profile3.Relations2d.AddKeypoint"
5017: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
5018: stepName = "profile3.Relations2d.AddKeypoint"
5019: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
5020: stepName = "profile3.Relations2d.AddKeypoint"
5021: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
5022: stepName = "profile3.Relations2d.AddKeypoint"
5023: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
5024: stepName = "profile3.Relations2d.AddFix"
5025: profile3.Relations2d.AddFix(line4)
5026: stepName = "profile3.Relations2d.AddFix"
5027: profile3.Relations2d.AddFix(line6)
5028: stepName = "profile3.Dimensions.Constraint"
5029: profile3.Dimensions.Constraint = False
5030: stepName = "profile3.Dimensions.AddLength"
5031: dimension8 = profile3.Dimensions.AddLength(line4)
5032: stepName = "profile3.Dimensions.AddLength"
5033: dimension9 = profile3.Dimensions.AddLength(line5)
5034: stepName = "profile3.End"
5035: validation10 = profile3.[End](12)
5036: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
5037: stepName = "profile3.Visible"
5038: profile3.Visible = False
5039: stepName = "doc.SetGlobalParameter"
5040: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
5041: stepName = "doc.SetGlobalParameter"
5042: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
5043: stepName = "doc.SetGlobalParameter"
5044: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
5045: stepName = "helpers.BodyVolume"
5046: volume11 = BodyVolume(doc)
5047: stepName = "doc.Models.AddBaseTab"
5048: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
5049: stepName = "helpers.CheckFeature"
5050: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
5051: stepName = "helpers.BodyVolume"
5052: volume12 = BodyVolume(doc)
5053: stepName = "helpers.MultiFlange"
5054: corner13 = MultiFlange(doc, model, "{""edges"":[{""edge"":{""through"":[50,60,2],""dir"":""X""}},{""edge"":{""through"":[100,30,2],""dir"":""Y""}}],""height"":20,""angle"":90,""direction"":""+Z"",""height_datum"":""default"",""bend_position"":""default"",""bend_radius"":1,""corner_relief"":""round"",""corner_relief_size"":4,""corner_gap"":0.5}", 0.002, 0.001, 0.44)
5055: stepName = "helpers.CheckFeature"
5056: CheckFeature(doc, corner13, volume12, "add", "multi-edge flange", False)
5057: stepName = "helpers.MakeFlatPattern"
5058: MakeFlatPattern(doc, model)
            Case "S06a"
5060: stepName = "helpers.BasePlane"
5061: plane1 = BasePlane(doc, "XY")
5062: stepName = "doc.ProfileSets.Add"
5063: ps2 = doc.ProfileSets.Add()
5064: stepName = "ps2.Profiles.Add"
5065: profile3 = ps2.Profiles.Add(plane1)
5066: stepName = "profile3.Lines2d.AddBy2Points"
5067: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
5068: stepName = "profile3.Lines2d.AddBy2Points"
5069: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
5070: stepName = "profile3.Lines2d.AddBy2Points"
5071: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
5072: stepName = "profile3.Lines2d.AddBy2Points"
5073: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
5074: stepName = "profile3.Relations2d.AddKeypoint"
5075: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
5076: stepName = "profile3.Relations2d.AddKeypoint"
5077: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
5078: stepName = "profile3.Relations2d.AddKeypoint"
5079: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
5080: stepName = "profile3.Relations2d.AddKeypoint"
5081: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
5082: stepName = "profile3.Relations2d.AddFix"
5083: profile3.Relations2d.AddFix(line4)
5084: stepName = "profile3.Relations2d.AddFix"
5085: profile3.Relations2d.AddFix(line6)
5086: stepName = "profile3.Dimensions.Constraint"
5087: profile3.Dimensions.Constraint = False
5088: stepName = "profile3.Dimensions.AddLength"
5089: dimension8 = profile3.Dimensions.AddLength(line4)
5090: stepName = "profile3.Dimensions.AddLength"
5091: dimension9 = profile3.Dimensions.AddLength(line5)
5092: stepName = "profile3.End"
5093: validation10 = profile3.[End](12)
5094: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
5095: stepName = "profile3.Visible"
5096: profile3.Visible = False
5097: stepName = "doc.SetGlobalParameter"
5098: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
5099: stepName = "doc.SetGlobalParameter"
5100: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
5101: stepName = "doc.SetGlobalParameter"
5102: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
5103: stepName = "helpers.BodyVolume"
5104: volume11 = BodyVolume(doc)
5105: stepName = "doc.Models.AddBaseTab"
5106: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
5107: stepName = "helpers.CheckFeature"
5108: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
5109: stepName = "helpers.EdgeAt"
5110: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
5111: stepName = "helpers.FlangeDiagnostic"
5112: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
5113: stepName = "helpers.BodyVolume"
5114: volume15 = BodyVolume(doc)
5115: stepName = "model.MultiEdgeFlanges.Add"
5116: array96 = TypedArray("Object", New Object() {edge12})
5117: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array96, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), ApiConstant("FlangeFeatureConstants", "seFlangeBendReliefRound"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
5118: stepName = "helpers.CheckFeature"
5119: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
5120: stepName = "helpers.FlangeRelief"
5121: FlangeRelief(flange14, "round", 0.003, -1.0)
            Case "S06b"
5123: stepName = "helpers.BasePlane"
5124: plane1 = BasePlane(doc, "XY")
5125: stepName = "doc.ProfileSets.Add"
5126: ps2 = doc.ProfileSets.Add()
5127: stepName = "ps2.Profiles.Add"
5128: profile3 = ps2.Profiles.Add(plane1)
5129: stepName = "profile3.Lines2d.AddBy2Points"
5130: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
5131: stepName = "profile3.Lines2d.AddBy2Points"
5132: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
5133: stepName = "profile3.Lines2d.AddBy2Points"
5134: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
5135: stepName = "profile3.Lines2d.AddBy2Points"
5136: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
5137: stepName = "profile3.Relations2d.AddKeypoint"
5138: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
5139: stepName = "profile3.Relations2d.AddKeypoint"
5140: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
5141: stepName = "profile3.Relations2d.AddKeypoint"
5142: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
5143: stepName = "profile3.Relations2d.AddKeypoint"
5144: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
5145: stepName = "profile3.Relations2d.AddFix"
5146: profile3.Relations2d.AddFix(line4)
5147: stepName = "profile3.Relations2d.AddFix"
5148: profile3.Relations2d.AddFix(line6)
5149: stepName = "profile3.Dimensions.Constraint"
5150: profile3.Dimensions.Constraint = False
5151: stepName = "profile3.Dimensions.AddLength"
5152: dimension8 = profile3.Dimensions.AddLength(line4)
5153: stepName = "profile3.Dimensions.AddLength"
5154: dimension9 = profile3.Dimensions.AddLength(line5)
5155: stepName = "profile3.End"
5156: validation10 = profile3.[End](12)
5157: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
5158: stepName = "profile3.Visible"
5159: profile3.Visible = False
5160: stepName = "doc.SetGlobalParameter"
5161: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
5162: stepName = "doc.SetGlobalParameter"
5163: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
5164: stepName = "doc.SetGlobalParameter"
5165: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
5166: stepName = "helpers.BodyVolume"
5167: volume11 = BodyVolume(doc)
5168: stepName = "doc.Models.AddBaseTab"
5169: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
5170: stepName = "helpers.CheckFeature"
5171: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
5172: stepName = "helpers.EdgeAt"
5173: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
5174: stepName = "helpers.FlangeDiagnostic"
5175: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
5176: stepName = "helpers.BodyVolume"
5177: volume15 = BodyVolume(doc)
5178: stepName = "model.MultiEdgeFlanges.Add"
5179: array97 = TypedArray("Object", New Object() {edge12})
5180: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array97, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
5181: stepName = "helpers.CheckFeature"
5182: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
5183: stepName = "helpers.FlangeRelief"
5184: FlangeRelief(flange14, "straight", 0.003, -1.0)
            Case "S06c"
5186: stepName = "helpers.BasePlane"
5187: plane1 = BasePlane(doc, "XY")
5188: stepName = "doc.ProfileSets.Add"
5189: ps2 = doc.ProfileSets.Add()
5190: stepName = "ps2.Profiles.Add"
5191: profile3 = ps2.Profiles.Add(plane1)
5192: stepName = "profile3.Lines2d.AddBy2Points"
5193: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
5194: stepName = "profile3.Lines2d.AddBy2Points"
5195: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
5196: stepName = "profile3.Lines2d.AddBy2Points"
5197: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
5198: stepName = "profile3.Lines2d.AddBy2Points"
5199: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
5200: stepName = "profile3.Relations2d.AddKeypoint"
5201: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
5202: stepName = "profile3.Relations2d.AddKeypoint"
5203: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
5204: stepName = "profile3.Relations2d.AddKeypoint"
5205: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
5206: stepName = "profile3.Relations2d.AddKeypoint"
5207: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
5208: stepName = "profile3.Relations2d.AddFix"
5209: profile3.Relations2d.AddFix(line4)
5210: stepName = "profile3.Relations2d.AddFix"
5211: profile3.Relations2d.AddFix(line6)
5212: stepName = "profile3.Dimensions.Constraint"
5213: profile3.Dimensions.Constraint = False
5214: stepName = "profile3.Dimensions.AddLength"
5215: dimension8 = profile3.Dimensions.AddLength(line4)
5216: stepName = "profile3.Dimensions.AddLength"
5217: dimension9 = profile3.Dimensions.AddLength(line5)
5218: stepName = "profile3.End"
5219: validation10 = profile3.[End](12)
5220: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
5221: stepName = "profile3.Visible"
5222: profile3.Visible = False
5223: stepName = "doc.SetGlobalParameter"
5224: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
5225: stepName = "doc.SetGlobalParameter"
5226: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
5227: stepName = "doc.SetGlobalParameter"
5228: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
5229: stepName = "helpers.BodyVolume"
5230: volume11 = BodyVolume(doc)
5231: stepName = "doc.Models.AddBaseTab"
5232: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
5233: stepName = "helpers.CheckFeature"
5234: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
5235: stepName = "helpers.EdgeAt"
5236: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
5237: stepName = "helpers.FlangeDiagnostic"
5238: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
5239: stepName = "helpers.BodyVolume"
5240: volume15 = BodyVolume(doc)
5241: stepName = "model.MultiEdgeFlanges.Add"
5242: array98 = TypedArray("Object", New Object() {edge12})
5243: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array98, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
5244: stepName = "helpers.CheckFeature"
5245: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
5246: stepName = "helpers.FlangeRelief"
5247: FlangeRelief(flange14, "default", 0.003, -1.0)
            Case "S06d"
5249: stepName = "helpers.BasePlane"
5250: plane1 = BasePlane(doc, "XY")
5251: stepName = "doc.ProfileSets.Add"
5252: ps2 = doc.ProfileSets.Add()
5253: stepName = "ps2.Profiles.Add"
5254: profile3 = ps2.Profiles.Add(plane1)
5255: stepName = "profile3.Lines2d.AddBy2Points"
5256: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
5257: stepName = "profile3.Lines2d.AddBy2Points"
5258: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
5259: stepName = "profile3.Lines2d.AddBy2Points"
5260: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
5261: stepName = "profile3.Lines2d.AddBy2Points"
5262: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
5263: stepName = "profile3.Relations2d.AddKeypoint"
5264: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
5265: stepName = "profile3.Relations2d.AddKeypoint"
5266: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
5267: stepName = "profile3.Relations2d.AddKeypoint"
5268: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
5269: stepName = "profile3.Relations2d.AddKeypoint"
5270: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
5271: stepName = "profile3.Relations2d.AddFix"
5272: profile3.Relations2d.AddFix(line4)
5273: stepName = "profile3.Relations2d.AddFix"
5274: profile3.Relations2d.AddFix(line6)
5275: stepName = "profile3.Dimensions.Constraint"
5276: profile3.Dimensions.Constraint = False
5277: stepName = "profile3.Dimensions.AddLength"
5278: dimension8 = profile3.Dimensions.AddLength(line4)
5279: stepName = "profile3.Dimensions.AddLength"
5280: dimension9 = profile3.Dimensions.AddLength(line5)
5281: stepName = "profile3.End"
5282: validation10 = profile3.[End](12)
5283: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
5284: stepName = "profile3.Visible"
5285: profile3.Visible = False
5286: stepName = "doc.SetGlobalParameter"
5287: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
5288: stepName = "doc.SetGlobalParameter"
5289: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
5290: stepName = "doc.SetGlobalParameter"
5291: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
5292: stepName = "helpers.BodyVolume"
5293: volume11 = BodyVolume(doc)
5294: stepName = "doc.Models.AddBaseTab"
5295: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
5296: stepName = "helpers.CheckFeature"
5297: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
5298: stepName = "helpers.EdgeAt"
5299: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
5300: stepName = "helpers.FlangeDiagnostic"
5301: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
5302: stepName = "helpers.BodyVolume"
5303: volume15 = BodyVolume(doc)
5304: stepName = "model.MultiEdgeFlanges.Add"
5305: array99 = TypedArray("Object", New Object() {edge12})
5306: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array99, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), ApiConstant("FlangeFeatureConstants", "seFlangeBendReliefRound"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
5307: stepName = "helpers.CheckFeature"
5308: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
5309: stepName = "helpers.FlangeRelief"
5310: FlangeRelief(flange14, "round", -1.0, -1.0)
            Case "S07a"
5312: stepName = "helpers.BasePlane"
5313: plane1 = BasePlane(doc, "XY")
5314: stepName = "doc.ProfileSets.Add"
5315: ps2 = doc.ProfileSets.Add()
5316: stepName = "ps2.Profiles.Add"
5317: profile3 = ps2.Profiles.Add(plane1)
5318: stepName = "profile3.Lines2d.AddBy2Points"
5319: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
5320: stepName = "profile3.Lines2d.AddBy2Points"
5321: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
5322: stepName = "profile3.Lines2d.AddBy2Points"
5323: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
5324: stepName = "profile3.Lines2d.AddBy2Points"
5325: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
5326: stepName = "profile3.Relations2d.AddKeypoint"
5327: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
5328: stepName = "profile3.Relations2d.AddKeypoint"
5329: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
5330: stepName = "profile3.Relations2d.AddKeypoint"
5331: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
5332: stepName = "profile3.Relations2d.AddKeypoint"
5333: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
5334: stepName = "profile3.Relations2d.AddFix"
5335: profile3.Relations2d.AddFix(line4)
5336: stepName = "profile3.Relations2d.AddFix"
5337: profile3.Relations2d.AddFix(line6)
5338: stepName = "profile3.Dimensions.Constraint"
5339: profile3.Dimensions.Constraint = False
5340: stepName = "profile3.Dimensions.AddLength"
5341: dimension8 = profile3.Dimensions.AddLength(line4)
5342: stepName = "profile3.Dimensions.AddLength"
5343: dimension9 = profile3.Dimensions.AddLength(line5)
5344: stepName = "profile3.End"
5345: validation10 = profile3.[End](12)
5346: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
5347: stepName = "profile3.Visible"
5348: profile3.Visible = False
5349: stepName = "doc.SetGlobalParameter"
5350: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
5351: stepName = "doc.SetGlobalParameter"
5352: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
5353: stepName = "doc.SetGlobalParameter"
5354: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
5355: stepName = "helpers.BodyVolume"
5356: volume11 = BodyVolume(doc)
5357: stepName = "doc.Models.AddBaseTab"
5358: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
5359: stepName = "helpers.CheckFeature"
5360: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
5361: stepName = "helpers.EdgeAt"
5362: edge12 = EdgeAt(model, 0.1, 0.06, 0.001, 2)
5363: stepName = "helpers.BodyVolume"
5364: volume14 = BodyVolume(doc)
5365: stepName = "model.Rounds.Add"
5366: array100 = TypedArray("Edge", New Object() {edge12})
5367: array101 = TypedArray("Double", New Object() {0.003})
5368: round13 = model.Rounds.Add(1, array100, array101)
5369: stepName = "helpers.CheckFeature"
5370: CheckFeature(doc, round13, volume14, "change", "model.Rounds.Add", False)
            Case "S07b"
5372: stepName = "helpers.BasePlane"
5373: plane1 = BasePlane(doc, "XY")
5374: stepName = "doc.ProfileSets.Add"
5375: ps2 = doc.ProfileSets.Add()
5376: stepName = "ps2.Profiles.Add"
5377: profile3 = ps2.Profiles.Add(plane1)
5378: stepName = "profile3.Lines2d.AddBy2Points"
5379: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
5380: stepName = "profile3.Lines2d.AddBy2Points"
5381: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
5382: stepName = "profile3.Lines2d.AddBy2Points"
5383: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
5384: stepName = "profile3.Lines2d.AddBy2Points"
5385: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
5386: stepName = "profile3.Relations2d.AddKeypoint"
5387: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
5388: stepName = "profile3.Relations2d.AddKeypoint"
5389: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
5390: stepName = "profile3.Relations2d.AddKeypoint"
5391: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
5392: stepName = "profile3.Relations2d.AddKeypoint"
5393: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
5394: stepName = "profile3.Relations2d.AddFix"
5395: profile3.Relations2d.AddFix(line4)
5396: stepName = "profile3.Relations2d.AddFix"
5397: profile3.Relations2d.AddFix(line6)
5398: stepName = "profile3.Dimensions.Constraint"
5399: profile3.Dimensions.Constraint = False
5400: stepName = "profile3.Dimensions.AddLength"
5401: dimension8 = profile3.Dimensions.AddLength(line4)
5402: stepName = "profile3.Dimensions.AddLength"
5403: dimension9 = profile3.Dimensions.AddLength(line5)
5404: stepName = "profile3.End"
5405: validation10 = profile3.[End](12)
5406: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
5407: stepName = "profile3.Visible"
5408: profile3.Visible = False
5409: stepName = "doc.SetGlobalParameter"
5410: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
5411: stepName = "doc.SetGlobalParameter"
5412: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
5413: stepName = "doc.SetGlobalParameter"
5414: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
5415: stepName = "helpers.BodyVolume"
5416: volume11 = BodyVolume(doc)
5417: stepName = "doc.Models.AddBaseTab"
5418: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
5419: stepName = "helpers.CheckFeature"
5420: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
5421: stepName = "helpers.EdgeAt"
5422: edge12 = EdgeAt(model, 0.1, 0.06, 0.001, 2)
5423: stepName = "helpers.BodyVolume"
5424: volume14 = BodyVolume(doc)
5425: stepName = "model.Rounds.Add"
5426: array102 = TypedArray("Edge", New Object() {edge12})
5427: array103 = TypedArray("Double", New Object() {0.005})
5428: round13 = model.Rounds.Add(1, array102, array103)
5429: stepName = "helpers.CheckFeature"
5430: CheckFeature(doc, round13, volume14, "change", "model.Rounds.Add", False)
            Case "S07c"
5432: stepName = "helpers.BasePlane"
5433: plane1 = BasePlane(doc, "XY")
5434: stepName = "doc.ProfileSets.Add"
5435: ps2 = doc.ProfileSets.Add()
5436: stepName = "ps2.Profiles.Add"
5437: profile3 = ps2.Profiles.Add(plane1)
5438: stepName = "profile3.Lines2d.AddBy2Points"
5439: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
5440: stepName = "profile3.Lines2d.AddBy2Points"
5441: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
5442: stepName = "profile3.Lines2d.AddBy2Points"
5443: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
5444: stepName = "profile3.Lines2d.AddBy2Points"
5445: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
5446: stepName = "profile3.Relations2d.AddKeypoint"
5447: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
5448: stepName = "profile3.Relations2d.AddKeypoint"
5449: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
5450: stepName = "profile3.Relations2d.AddKeypoint"
5451: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
5452: stepName = "profile3.Relations2d.AddKeypoint"
5453: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
5454: stepName = "profile3.Relations2d.AddFix"
5455: profile3.Relations2d.AddFix(line4)
5456: stepName = "profile3.Relations2d.AddFix"
5457: profile3.Relations2d.AddFix(line6)
5458: stepName = "profile3.Dimensions.Constraint"
5459: profile3.Dimensions.Constraint = False
5460: stepName = "profile3.Dimensions.AddLength"
5461: dimension8 = profile3.Dimensions.AddLength(line4)
5462: stepName = "profile3.Dimensions.AddLength"
5463: dimension9 = profile3.Dimensions.AddLength(line5)
5464: stepName = "profile3.End"
5465: validation10 = profile3.[End](12)
5466: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
5467: stepName = "profile3.Visible"
5468: profile3.Visible = False
5469: stepName = "doc.SetGlobalParameter"
5470: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
5471: stepName = "doc.SetGlobalParameter"
5472: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
5473: stepName = "doc.SetGlobalParameter"
5474: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
5475: stepName = "helpers.BodyVolume"
5476: volume11 = BodyVolume(doc)
5477: stepName = "doc.Models.AddBaseTab"
5478: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
5479: stepName = "helpers.CheckFeature"
5480: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
5481: stepName = "helpers.EdgeAt"
5482: edge12 = EdgeAt(model, 0.0, 0.0, 0.001, 2)
5483: stepName = "helpers.EdgeAt"
5484: edge13 = EdgeAt(model, 0.1, 0.0, 0.001, 2)
5485: stepName = "helpers.EdgeAt"
5486: edge14 = EdgeAt(model, 0.1, 0.06, 0.001, 2)
5487: stepName = "helpers.EdgeAt"
5488: edge15 = EdgeAt(model, 0.0, 0.06, 0.001, 2)
5489: stepName = "helpers.BodyVolume"
5490: volume17 = BodyVolume(doc)
5491: stepName = "model.Rounds.Add"
5492: array104 = TypedArray("Edge", New Object() {edge12, edge13, edge14, edge15})
5493: array105 = TypedArray("Double", New Object() {0.003, 0.003, 0.003, 0.003})
5494: round16 = model.Rounds.Add(4, array104, array105)
5495: stepName = "helpers.CheckFeature"
5496: CheckFeature(doc, round16, volume17, "change", "model.Rounds.Add", False)
            Case "S13a"
5498: stepName = "helpers.BasePlane"
5499: plane1 = BasePlane(doc, "XY")
5500: stepName = "doc.ProfileSets.Add"
5501: ps2 = doc.ProfileSets.Add()
5502: stepName = "ps2.Profiles.Add"
5503: profile3 = ps2.Profiles.Add(plane1)
5504: stepName = "profile3.Lines2d.AddBy2Points"
5505: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
5506: stepName = "profile3.Lines2d.AddBy2Points"
5507: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
5508: stepName = "profile3.Lines2d.AddBy2Points"
5509: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
5510: stepName = "profile3.Lines2d.AddBy2Points"
5511: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
5512: stepName = "profile3.Relations2d.AddKeypoint"
5513: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
5514: stepName = "profile3.Relations2d.AddKeypoint"
5515: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
5516: stepName = "profile3.Relations2d.AddKeypoint"
5517: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
5518: stepName = "profile3.Relations2d.AddKeypoint"
5519: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
5520: stepName = "profile3.Relations2d.AddFix"
5521: profile3.Relations2d.AddFix(line4)
5522: stepName = "profile3.Relations2d.AddFix"
5523: profile3.Relations2d.AddFix(line6)
5524: stepName = "profile3.Dimensions.Constraint"
5525: profile3.Dimensions.Constraint = False
5526: stepName = "profile3.Dimensions.AddLength"
5527: dimension8 = profile3.Dimensions.AddLength(line4)
5528: stepName = "profile3.Dimensions.AddLength"
5529: dimension9 = profile3.Dimensions.AddLength(line5)
5530: stepName = "profile3.End"
5531: validation10 = profile3.[End](12)
5532: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
5533: stepName = "profile3.Visible"
5534: profile3.Visible = False
5535: stepName = "doc.SetGlobalParameter"
5536: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
5537: stepName = "doc.SetGlobalParameter"
5538: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
5539: stepName = "doc.SetGlobalParameter"
5540: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
5541: stepName = "helpers.BodyVolume"
5542: volume11 = BodyVolume(doc)
5543: stepName = "doc.Models.AddBaseTab"
5544: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
5545: stepName = "helpers.CheckFeature"
5546: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
5547: stepName = "helpers.FaceAt"
5548: face12 = FaceAt(model, 0.01, 0.01, 0.002, 0, 0, 1)
5549: stepName = "doc.RefPlanes.AddParallelByDistance"
5550: plane13 = doc.RefPlanes.AddParallelByDistance(face12, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
5551: stepName = "doc.ProfileSets.Add"
5552: ps14 = doc.ProfileSets.Add()
5553: stepName = "ps14.Profiles.Add"
5554: profile15 = ps14.Profiles.Add(plane13)
5555: stepName = "profile15.Holes2d.Add"
5556: point16 = profile15.Holes2d.Add(Coordinate(profile15, 0.01, 0.01, 0.002, 0), Coordinate(profile15, 0.01, 0.01, 0.002, 1))
5557: stepName = "profile15.End"
5558: validation17 = profile15.[End](1)
5559: If CInt(validation17) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation17))
5560: stepName = "profile15.Visible"
5561: profile15.Visible = False
5562: stepName = "doc.HoleDataCollection.Add"
5563: holedata18 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.006, 0.0, 0.0, 0.0, 0.0, 0)
5564: stepName = "helpers.BodyVolume"
5565: volume20 = BodyVolume(doc)
5566: stepName = "model.Holes.AddThroughAll"
5567: hole19 = model.Holes.AddThroughAll(profile15, 1, holedata18)
5568: stepName = "helpers.CheckFeature"
5569: CheckFeature(doc, hole19, volume20, "change", "model.Holes.AddThroughAll", False)
            Case "S13b"
5571: stepName = "helpers.BasePlane"
5572: plane1 = BasePlane(doc, "XY")
5573: stepName = "doc.ProfileSets.Add"
5574: ps2 = doc.ProfileSets.Add()
5575: stepName = "ps2.Profiles.Add"
5576: profile3 = ps2.Profiles.Add(plane1)
5577: stepName = "profile3.Lines2d.AddBy2Points"
5578: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
5579: stepName = "profile3.Lines2d.AddBy2Points"
5580: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
5581: stepName = "profile3.Lines2d.AddBy2Points"
5582: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
5583: stepName = "profile3.Lines2d.AddBy2Points"
5584: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
5585: stepName = "profile3.Relations2d.AddKeypoint"
5586: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
5587: stepName = "profile3.Relations2d.AddKeypoint"
5588: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
5589: stepName = "profile3.Relations2d.AddKeypoint"
5590: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
5591: stepName = "profile3.Relations2d.AddKeypoint"
5592: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
5593: stepName = "profile3.Relations2d.AddFix"
5594: profile3.Relations2d.AddFix(line4)
5595: stepName = "profile3.Relations2d.AddFix"
5596: profile3.Relations2d.AddFix(line6)
5597: stepName = "profile3.Dimensions.Constraint"
5598: profile3.Dimensions.Constraint = False
5599: stepName = "profile3.Dimensions.AddLength"
5600: dimension8 = profile3.Dimensions.AddLength(line4)
5601: stepName = "profile3.Dimensions.AddLength"
5602: dimension9 = profile3.Dimensions.AddLength(line5)
5603: stepName = "profile3.End"
5604: validation10 = profile3.[End](12)
5605: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
5606: stepName = "profile3.Visible"
5607: profile3.Visible = False
5608: stepName = "doc.SetGlobalParameter"
5609: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
5610: stepName = "doc.SetGlobalParameter"
5611: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
5612: stepName = "doc.SetGlobalParameter"
5613: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
5614: stepName = "helpers.BodyVolume"
5615: volume11 = BodyVolume(doc)
5616: stepName = "doc.Models.AddBaseTab"
5617: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
5618: stepName = "helpers.CheckFeature"
5619: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
5620: stepName = "helpers.FaceAt"
5621: face12 = FaceAt(model, 0.01, 0.01, 0.002, 0, 0, 1)
5622: stepName = "doc.RefPlanes.AddParallelByDistance"
5623: plane13 = doc.RefPlanes.AddParallelByDistance(face12, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
5624: stepName = "doc.ProfileSets.Add"
5625: ps14 = doc.ProfileSets.Add()
5626: stepName = "ps14.Profiles.Add"
5627: profile15 = ps14.Profiles.Add(plane13)
5628: stepName = "profile15.Holes2d.Add"
5629: point16 = profile15.Holes2d.Add(Coordinate(profile15, 0.01, 0.01, 0.002, 0), Coordinate(profile15, 0.01, 0.01, 0.002, 1))
5630: stepName = "profile15.End"
5631: validation17 = profile15.[End](1)
5632: If CInt(validation17) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation17))
5633: stepName = "profile15.Visible"
5634: profile15.Visible = False
5635: stepName = "doc.HoleDataCollection.Add"
5636: holedata18 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.006, 0.0, 0.0, 0.0, 0.0, 0)
5637: stepName = "helpers.BodyVolume"
5638: volume20 = BodyVolume(doc)
5639: stepName = "model.Holes.AddThroughAll"
5640: hole19 = model.Holes.AddThroughAll(profile15, 1, holedata18)
5641: stepName = "helpers.CheckFeature"
5642: CheckFeature(doc, hole19, volume20, "change", "model.Holes.AddThroughAll", False)
5643: stepName = "helpers.BasePlane"
5644: plane21 = BasePlane(doc, "XY")
5645: stepName = "helpers.BodyVolume"
5646: volume23 = BodyVolume(doc)
5647: stepName = "model.Patterns.AddByRectangular"
5648: array106 = TypedArray("Hole", New Object() {hole19})
5649: pattern22 = model.Patterns.AddByRectangular(1, array106, plane21, 3, 1, 0.015, 0.015, 0, ApiConstant("PatternOffsetTypeConstants", "sePatternFixedOffset"), 0)
5650: stepName = "helpers.CheckFeature"
5651: CheckFeature(doc, pattern22, volume23, "change", "model.Patterns.AddByRectangular", False)
            Case "S13c"
5653: stepName = "helpers.BasePlane"
5654: plane1 = BasePlane(doc, "XY")
5655: stepName = "doc.ProfileSets.Add"
5656: ps2 = doc.ProfileSets.Add()
5657: stepName = "ps2.Profiles.Add"
5658: profile3 = ps2.Profiles.Add(plane1)
5659: stepName = "profile3.Lines2d.AddBy2Points"
5660: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
5661: stepName = "profile3.Lines2d.AddBy2Points"
5662: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
5663: stepName = "profile3.Lines2d.AddBy2Points"
5664: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
5665: stepName = "profile3.Lines2d.AddBy2Points"
5666: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
5667: stepName = "profile3.Relations2d.AddKeypoint"
5668: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
5669: stepName = "profile3.Relations2d.AddKeypoint"
5670: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
5671: stepName = "profile3.Relations2d.AddKeypoint"
5672: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
5673: stepName = "profile3.Relations2d.AddKeypoint"
5674: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
5675: stepName = "profile3.Relations2d.AddFix"
5676: profile3.Relations2d.AddFix(line4)
5677: stepName = "profile3.Relations2d.AddFix"
5678: profile3.Relations2d.AddFix(line6)
5679: stepName = "profile3.Dimensions.Constraint"
5680: profile3.Dimensions.Constraint = False
5681: stepName = "profile3.Dimensions.AddLength"
5682: dimension8 = profile3.Dimensions.AddLength(line4)
5683: stepName = "profile3.Dimensions.AddLength"
5684: dimension9 = profile3.Dimensions.AddLength(line5)
5685: stepName = "profile3.End"
5686: validation10 = profile3.[End](12)
5687: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
5688: stepName = "profile3.Visible"
5689: profile3.Visible = False
5690: stepName = "doc.SetGlobalParameter"
5691: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
5692: stepName = "doc.SetGlobalParameter"
5693: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
5694: stepName = "doc.SetGlobalParameter"
5695: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
5696: stepName = "helpers.BodyVolume"
5697: volume11 = BodyVolume(doc)
5698: stepName = "doc.Models.AddBaseTab"
5699: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
5700: stepName = "helpers.CheckFeature"
5701: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
5702: stepName = "helpers.FaceAt"
5703: face12 = FaceAt(model, 0.01, 0.01, 0.002, 0, 0, 1)
5704: stepName = "doc.RefPlanes.AddParallelByDistance"
5705: plane13 = doc.RefPlanes.AddParallelByDistance(face12, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
5706: stepName = "doc.ProfileSets.Add"
5707: ps14 = doc.ProfileSets.Add()
5708: stepName = "ps14.Profiles.Add"
5709: profile15 = ps14.Profiles.Add(plane13)
5710: stepName = "profile15.Holes2d.Add"
5711: point16 = profile15.Holes2d.Add(Coordinate(profile15, 0.01, 0.01, 0.002, 0), Coordinate(profile15, 0.01, 0.01, 0.002, 1))
5712: stepName = "profile15.End"
5713: validation17 = profile15.[End](1)
5714: If CInt(validation17) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation17))
5715: stepName = "profile15.Visible"
5716: profile15.Visible = False
5717: stepName = "doc.HoleDataCollection.Add"
5718: holedata18 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.006, 0.0, 0.0, 0.0, 0.0, 0)
5719: stepName = "helpers.BodyVolume"
5720: volume20 = BodyVolume(doc)
5721: stepName = "model.Holes.AddThroughAll"
5722: hole19 = model.Holes.AddThroughAll(profile15, 1, holedata18)
5723: stepName = "helpers.CheckFeature"
5724: CheckFeature(doc, hole19, volume20, "change", "model.Holes.AddThroughAll", False)
5725: stepName = "helpers.BasePlane"
5726: plane21 = BasePlane(doc, "XY")
5727: stepName = "helpers.BodyVolume"
5728: volume23 = BodyVolume(doc)
5729: stepName = "model.Patterns.AddByRectangular"
5730: array107 = TypedArray("Hole", New Object() {hole19})
5731: pattern22 = model.Patterns.AddByRectangular(1, array107, plane21, 3, 1, 0.015, 0.015, 0, ApiConstant("PatternOffsetTypeConstants", "sePatternFixedOffset"), 0)
5732: stepName = "helpers.CheckFeature"
5733: CheckFeature(doc, pattern22, volume23, "change", "model.Patterns.AddByRectangular", False)
5734: stepName = "helpers.BasePlane"
5735: plane24 = BasePlane(doc, "YZ")
5736: stepName = "doc.RefPlanes.AddParallelByDistance"
5737: plane25 = doc.RefPlanes.AddParallelByDistance(plane24, 0.05, PlaneSide(plane24, 0, 2))
5738: stepName = "helpers.BasePlane"
5739: plane26 = BasePlane(doc, "YZ")
5740: stepName = "doc.RefPlanes.AddParallelByDistance"
5741: plane27 = doc.RefPlanes.AddParallelByDistance(plane26, 0.05, PlaneSide(plane26, 0, 2))
5742: stepName = "helpers.BodyVolume"
5743: volume29 = BodyVolume(doc)
5744: stepName = "model.MirrorCopies.Add"
5745: array108 = TypedArray("Object", New Object() {hole19, pattern22})
5746: mirror28 = model.MirrorCopies.Add(plane27, 2, array108)
5747: stepName = "helpers.CheckFeature"
5748: CheckFeature(doc, mirror28, volume29, "change", "model.MirrorCopies.Add", False)
            Case "S13d"
5750: stepName = "helpers.BasePlane"
5751: plane1 = BasePlane(doc, "XY")
5752: stepName = "doc.ProfileSets.Add"
5753: ps2 = doc.ProfileSets.Add()
5754: stepName = "ps2.Profiles.Add"
5755: profile3 = ps2.Profiles.Add(plane1)
5756: stepName = "profile3.Lines2d.AddBy2Points"
5757: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
5758: stepName = "profile3.Lines2d.AddBy2Points"
5759: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
5760: stepName = "profile3.Lines2d.AddBy2Points"
5761: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
5762: stepName = "profile3.Lines2d.AddBy2Points"
5763: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
5764: stepName = "profile3.Relations2d.AddKeypoint"
5765: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
5766: stepName = "profile3.Relations2d.AddKeypoint"
5767: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
5768: stepName = "profile3.Relations2d.AddKeypoint"
5769: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
5770: stepName = "profile3.Relations2d.AddKeypoint"
5771: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
5772: stepName = "profile3.Relations2d.AddFix"
5773: profile3.Relations2d.AddFix(line4)
5774: stepName = "profile3.Relations2d.AddFix"
5775: profile3.Relations2d.AddFix(line6)
5776: stepName = "profile3.Dimensions.Constraint"
5777: profile3.Dimensions.Constraint = False
5778: stepName = "profile3.Dimensions.AddLength"
5779: dimension8 = profile3.Dimensions.AddLength(line4)
5780: stepName = "profile3.Dimensions.AddLength"
5781: dimension9 = profile3.Dimensions.AddLength(line5)
5782: stepName = "profile3.End"
5783: validation10 = profile3.[End](12)
5784: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
5785: stepName = "profile3.Visible"
5786: profile3.Visible = False
5787: stepName = "doc.SetGlobalParameter"
5788: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
5789: stepName = "doc.SetGlobalParameter"
5790: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
5791: stepName = "doc.SetGlobalParameter"
5792: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
5793: stepName = "helpers.BodyVolume"
5794: volume11 = BodyVolume(doc)
5795: stepName = "doc.Models.AddBaseTab"
5796: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
5797: stepName = "helpers.CheckFeature"
5798: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
5799: stepName = "helpers.FaceAt"
5800: face12 = FaceAt(model, 0.01, 0.01, 0.002, 0, 0, 1)
5801: stepName = "doc.RefPlanes.AddParallelByDistance"
5802: plane13 = doc.RefPlanes.AddParallelByDistance(face12, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
5803: stepName = "doc.ProfileSets.Add"
5804: ps14 = doc.ProfileSets.Add()
5805: stepName = "ps14.Profiles.Add"
5806: profile15 = ps14.Profiles.Add(plane13)
5807: stepName = "profile15.Holes2d.Add"
5808: point16 = profile15.Holes2d.Add(Coordinate(profile15, 0.01, 0.01, 0.002, 0), Coordinate(profile15, 0.01, 0.01, 0.002, 1))
5809: stepName = "profile15.End"
5810: validation17 = profile15.[End](1)
5811: If CInt(validation17) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation17))
5812: stepName = "profile15.Visible"
5813: profile15.Visible = False
5814: stepName = "doc.HoleDataCollection.Add"
5815: holedata18 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.006, 0.0, 0.0, 0.0, 0.0, 0)
5816: stepName = "helpers.BodyVolume"
5817: volume20 = BodyVolume(doc)
5818: stepName = "model.Holes.AddThroughAll"
5819: hole19 = model.Holes.AddThroughAll(profile15, 1, holedata18)
5820: stepName = "helpers.CheckFeature"
5821: CheckFeature(doc, hole19, volume20, "change", "model.Holes.AddThroughAll", False)
5822: stepName = "helpers.BasePlane"
5823: plane21 = BasePlane(doc, "XY")
5824: stepName = "helpers.BodyVolume"
5825: volume23 = BodyVolume(doc)
5826: stepName = "model.Patterns.AddByRectangular"
5827: array109 = TypedArray("Hole", New Object() {hole19})
5828: pattern22 = model.Patterns.AddByRectangular(1, array109, plane21, 3, 1, 0.015, 0.015, 0, ApiConstant("PatternOffsetTypeConstants", "sePatternFixedOffset"), 0)
5829: stepName = "helpers.CheckFeature"
5830: CheckFeature(doc, pattern22, volume23, "change", "model.Patterns.AddByRectangular", False)
5831: stepName = "helpers.BasePlane"
5832: plane24 = BasePlane(doc, "YZ")
5833: stepName = "doc.RefPlanes.AddParallelByDistance"
5834: plane25 = doc.RefPlanes.AddParallelByDistance(plane24, 0.05, PlaneSide(plane24, 0, 2))
5835: stepName = "helpers.BasePlane"
5836: plane26 = BasePlane(doc, "YZ")
5837: stepName = "doc.RefPlanes.AddParallelByDistance"
5838: plane27 = doc.RefPlanes.AddParallelByDistance(plane26, 0.05, PlaneSide(plane26, 0, 2))
5839: stepName = "helpers.BodyVolume"
5840: volume29 = BodyVolume(doc)
5841: stepName = "model.MirrorCopies.Add"
5842: array110 = TypedArray("Object", New Object() {hole19, pattern22})
5843: mirror28 = model.MirrorCopies.Add(plane27, 2, array110)
5844: stepName = "helpers.CheckFeature"
5845: CheckFeature(doc, mirror28, volume29, "change", "model.MirrorCopies.Add", False)
5846: stepName = "helpers.MakeFlatPattern"
5847: MakeFlatPattern(doc, model)
            Case "A01a"
5849: stepName = "helpers.Dependency"
5850: filename1 = Dependency("P01a")
5851: stepName = "doc.Occurrences.AddByFilename"
5852: occurrence2 = doc.Occurrences.AddByFilename(filename1)
5853: stepName = "helpers.ClearInitialRelations"
5854: ClearInitialRelations(occurrence2)
5855: stepName = "occurrence2.PutTransform"
5856: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
5857: stepName = "doc.Relations3d.AddGround"
5858: ground3 = doc.Relations3d.AddGround(occurrence2)
5859: stepName = "helpers.Dependency"
5860: filename4 = Dependency("P02a")
5861: stepName = "doc.Occurrences.AddByFilename"
5862: occurrence5 = doc.Occurrences.AddByFilename(filename4)
5863: stepName = "helpers.ClearInitialRelations"
5864: ClearInitialRelations(occurrence5)
5865: stepName = "occurrence5.PutTransform"
5866: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
5867: stepName = "helpers.CheckAssembly"
5868: CheckAssembly(doc, 2, 1, 0)
            Case "A01b"
5870: stepName = "helpers.Dependency"
5871: filename1 = Dependency("P01a")
5872: stepName = "doc.Occurrences.AddByFilename"
5873: occurrence2 = doc.Occurrences.AddByFilename(filename1)
5874: stepName = "helpers.ClearInitialRelations"
5875: ClearInitialRelations(occurrence2)
5876: stepName = "occurrence2.PutTransform"
5877: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
5878: stepName = "doc.Relations3d.AddGround"
5879: ground3 = doc.Relations3d.AddGround(occurrence2)
5880: stepName = "helpers.Dependency"
5881: filename4 = Dependency("P02a")
5882: stepName = "doc.Occurrences.AddByFilename"
5883: occurrence5 = doc.Occurrences.AddByFilename(filename4)
5884: stepName = "helpers.ClearInitialRelations"
5885: ClearInitialRelations(occurrence5)
5886: stepName = "occurrence5.PutTransform"
5887: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
5888: stepName = "ground3.Delete"
5889: ground3.Delete()
5890: stepName = "helpers.CheckAssembly"
5891: CheckAssembly(doc, 2, 0, 0)
            Case "A01c"
5893: stepName = "helpers.Dependency"
5894: filename1 = Dependency("P01a")
5895: stepName = "doc.Occurrences.AddByFilename"
5896: occurrence2 = doc.Occurrences.AddByFilename(filename1)
5897: stepName = "helpers.ClearInitialRelations"
5898: ClearInitialRelations(occurrence2)
5899: stepName = "occurrence2.PutTransform"
5900: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
5901: stepName = "doc.Relations3d.AddGround"
5902: ground3 = doc.Relations3d.AddGround(occurrence2)
5903: stepName = "helpers.Dependency"
5904: filename4 = Dependency("P02a")
5905: stepName = "doc.Occurrences.AddByFilename"
5906: occurrence5 = doc.Occurrences.AddByFilename(filename4)
5907: stepName = "helpers.ClearInitialRelations"
5908: ClearInitialRelations(occurrence5)
5909: stepName = "occurrence5.PutTransform"
5910: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
5911: stepName = "doc.Relations3d.AddGround"
5912: ground6 = doc.Relations3d.AddGround(occurrence5)
5913: stepName = "helpers.CheckAssembly"
5914: CheckAssembly(doc, 2, 2, 0)
            Case "A01d"
5916: stepName = "helpers.Dependency"
5917: filename1 = Dependency("P01a")
5918: stepName = "doc.Occurrences.AddByFilename"
5919: occurrence2 = doc.Occurrences.AddByFilename(filename1)
5920: stepName = "helpers.ClearInitialRelations"
5921: ClearInitialRelations(occurrence2)
5922: stepName = "occurrence2.PutTransform"
5923: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
5924: stepName = "doc.Relations3d.AddGround"
5925: ground3 = doc.Relations3d.AddGround(occurrence2)
5926: stepName = "helpers.Dependency"
5927: filename4 = Dependency("P02a")
5928: stepName = "doc.Occurrences.AddByFilename"
5929: occurrence5 = doc.Occurrences.AddByFilename(filename4)
5930: stepName = "helpers.ClearInitialRelations"
5931: ClearInitialRelations(occurrence5)
5932: stepName = "occurrence5.PutTransform"
5933: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
5934: stepName = "occurrence5.Visible"
5935: occurrence5.Visible = False
5936: stepName = "helpers.CheckAssembly"
5937: CheckAssembly(doc, 2, 1, 0)
            Case "A01e"
5939: stepName = "helpers.Dependency"
5940: filename1 = Dependency("P01a")
5941: stepName = "doc.Occurrences.AddByFilename"
5942: occurrence2 = doc.Occurrences.AddByFilename(filename1)
5943: stepName = "helpers.ClearInitialRelations"
5944: ClearInitialRelations(occurrence2)
5945: stepName = "occurrence2.PutTransform"
5946: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
5947: stepName = "doc.Relations3d.AddGround"
5948: ground3 = doc.Relations3d.AddGround(occurrence2)
5949: stepName = "helpers.Dependency"
5950: filename4 = Dependency("P02a")
5951: stepName = "doc.Occurrences.AddByFilename"
5952: occurrence5 = doc.Occurrences.AddByFilename(filename4)
5953: stepName = "helpers.ClearInitialRelations"
5954: ClearInitialRelations(occurrence5)
5955: stepName = "occurrence5.PutTransform"
5956: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
5957: stepName = "helpers.SuppressOccurrence"
5958: SuppressOccurrence(occurrence5, True)
5959: stepName = "helpers.CheckAssembly"
5960: CheckAssembly(doc, 1, 1, 0)
            Case "A02a"
5962: stepName = "helpers.Dependency"
5963: filename1 = Dependency("P01a")
5964: stepName = "doc.Occurrences.AddByFilename"
5965: occurrence2 = doc.Occurrences.AddByFilename(filename1)
5966: stepName = "helpers.ClearInitialRelations"
5967: ClearInitialRelations(occurrence2)
5968: stepName = "occurrence2.PutTransform"
5969: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
5970: stepName = "doc.Relations3d.AddGround"
5971: ground3 = doc.Relations3d.AddGround(occurrence2)
5972: stepName = "helpers.Dependency"
5973: filename4 = Dependency("P02a")
5974: stepName = "doc.Occurrences.AddByFilename"
5975: occurrence5 = doc.Occurrences.AddByFilename(filename4)
5976: stepName = "helpers.ClearInitialRelations"
5977: ClearInitialRelations(occurrence5)
5978: stepName = "occurrence5.PutTransform"
5979: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
5980: stepName = "occurrence5.OccurrenceDocument.Models.Item"
5981: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
5982: stepName = "helpers.FaceAt"
5983: face7 = FaceAt(componentmodel6, 0.025, 0.0, 0.0, 0, 0, -1)
5984: stepName = "doc.CreateReference"
5985: reference8 = doc.CreateReference(occurrence5, face7)
5986: stepName = "occurrence2.OccurrenceDocument.Models.Item"
5987: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
5988: stepName = "helpers.FaceAt"
5989: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.01, 0, 0, 1)
5990: stepName = "doc.CreateReference"
5991: reference11 = doc.CreateReference(occurrence2, face10)
5992: stepName = "doc.Relations3d.AddPlanar"
5993: array111 = TypedArray("Double", New Object() {0.025, 0.0, 0.0})
5994: array112 = TypedArray("Double", New Object() {0.0, 0.0, 0.01})
5995: relation12 = doc.Relations3d.AddPlanar(reference8, reference11, False, array111, array112)
5996: stepName = "relation12.FixedOffset"
5997: relation12.FixedOffset = True
5998: stepName = "relation12.Offset"
5999: relation12.Offset = 0.0
6000: stepName = "relation12.NormalsAligned"
6001: relation12.NormalsAligned = False
6002: stepName = "helpers.CheckJoint"
6003: CheckJoint(relation12, "planar", 0.0, 0.0, False)
6004: stepName = "helpers.CheckAssembly"
6005: CheckAssembly(doc, 2, 2, 1)
            Case "A02b"
6007: stepName = "helpers.Dependency"
6008: filename1 = Dependency("P01a")
6009: stepName = "doc.Occurrences.AddByFilename"
6010: occurrence2 = doc.Occurrences.AddByFilename(filename1)
6011: stepName = "helpers.ClearInitialRelations"
6012: ClearInitialRelations(occurrence2)
6013: stepName = "occurrence2.PutTransform"
6014: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
6015: stepName = "doc.Relations3d.AddGround"
6016: ground3 = doc.Relations3d.AddGround(occurrence2)
6017: stepName = "helpers.Dependency"
6018: filename4 = Dependency("P02a")
6019: stepName = "doc.Occurrences.AddByFilename"
6020: occurrence5 = doc.Occurrences.AddByFilename(filename4)
6021: stepName = "helpers.ClearInitialRelations"
6022: ClearInitialRelations(occurrence5)
6023: stepName = "occurrence5.PutTransform"
6024: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
6025: stepName = "occurrence5.OccurrenceDocument.Models.Item"
6026: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
6027: stepName = "helpers.FaceAt"
6028: face7 = FaceAt(componentmodel6, 0.025, 0.0, 0.0, 0, 0, -1)
6029: stepName = "doc.CreateReference"
6030: reference8 = doc.CreateReference(occurrence5, face7)
6031: stepName = "occurrence2.OccurrenceDocument.Models.Item"
6032: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
6033: stepName = "helpers.FaceAt"
6034: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.01, 0, 0, 1)
6035: stepName = "doc.CreateReference"
6036: reference11 = doc.CreateReference(occurrence2, face10)
6037: stepName = "doc.Relations3d.AddPlanar"
6038: array113 = TypedArray("Double", New Object() {0.025, 0.0, 0.0})
6039: array114 = TypedArray("Double", New Object() {0.0, 0.0, 0.01})
6040: relation12 = doc.Relations3d.AddPlanar(reference8, reference11, False, array113, array114)
6041: stepName = "relation12.FixedOffset"
6042: relation12.FixedOffset = True
6043: stepName = "relation12.Offset"
6044: relation12.Offset = 0.005
6045: stepName = "relation12.NormalsAligned"
6046: relation12.NormalsAligned = False
6047: stepName = "helpers.CheckJoint"
6048: CheckJoint(relation12, "planar", 0.005, 0.0, False)
6049: stepName = "helpers.CheckAssembly"
6050: CheckAssembly(doc, 2, 2, 1)
            Case "A03a"
6052: stepName = "helpers.Dependency"
6053: filename1 = Dependency("P01a")
6054: stepName = "doc.Occurrences.AddByFilename"
6055: occurrence2 = doc.Occurrences.AddByFilename(filename1)
6056: stepName = "helpers.ClearInitialRelations"
6057: ClearInitialRelations(occurrence2)
6058: stepName = "occurrence2.PutTransform"
6059: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
6060: stepName = "doc.Relations3d.AddGround"
6061: ground3 = doc.Relations3d.AddGround(occurrence2)
6062: stepName = "helpers.Dependency"
6063: filename4 = Dependency("P02a")
6064: stepName = "doc.Occurrences.AddByFilename"
6065: occurrence5 = doc.Occurrences.AddByFilename(filename4)
6066: stepName = "helpers.ClearInitialRelations"
6067: ClearInitialRelations(occurrence5)
6068: stepName = "occurrence5.PutTransform"
6069: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
6070: stepName = "occurrence5.OccurrenceDocument.Models.Item"
6071: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
6072: stepName = "helpers.FaceAt"
6073: face7 = FaceAt(componentmodel6, 0.025, 0.0, 0.0, 0, 0, -1)
6074: stepName = "doc.CreateReference"
6075: reference8 = doc.CreateReference(occurrence5, face7)
6076: stepName = "occurrence2.OccurrenceDocument.Models.Item"
6077: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
6078: stepName = "helpers.FaceAt"
6079: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.0, 0, 0, -1)
6080: stepName = "doc.CreateReference"
6081: reference11 = doc.CreateReference(occurrence2, face10)
6082: stepName = "doc.Relations3d.AddPlanar"
6083: array115 = TypedArray("Double", New Object() {0.025, 0.0, 0.0})
6084: array116 = TypedArray("Double", New Object() {0.0, 0.0, 0.0})
6085: relation12 = doc.Relations3d.AddPlanar(reference8, reference11, True, array115, array116)
6086: stepName = "relation12.FixedOffset"
6087: relation12.FixedOffset = True
6088: stepName = "relation12.Offset"
6089: relation12.Offset = 0.0
6090: stepName = "relation12.NormalsAligned"
6091: relation12.NormalsAligned = True
6092: stepName = "helpers.CheckJoint"
6093: CheckJoint(relation12, "planar", 0.0, 0.0, True)
6094: stepName = "helpers.CheckAssembly"
6095: CheckAssembly(doc, 2, 2, 1)
            Case "A03b"
6097: stepName = "helpers.Dependency"
6098: filename1 = Dependency("P01a")
6099: stepName = "doc.Occurrences.AddByFilename"
6100: occurrence2 = doc.Occurrences.AddByFilename(filename1)
6101: stepName = "helpers.ClearInitialRelations"
6102: ClearInitialRelations(occurrence2)
6103: stepName = "occurrence2.PutTransform"
6104: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
6105: stepName = "doc.Relations3d.AddGround"
6106: ground3 = doc.Relations3d.AddGround(occurrence2)
6107: stepName = "helpers.Dependency"
6108: filename4 = Dependency("P02a")
6109: stepName = "doc.Occurrences.AddByFilename"
6110: occurrence5 = doc.Occurrences.AddByFilename(filename4)
6111: stepName = "helpers.ClearInitialRelations"
6112: ClearInitialRelations(occurrence5)
6113: stepName = "occurrence5.PutTransform"
6114: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
6115: stepName = "occurrence5.OccurrenceDocument.Models.Item"
6116: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
6117: stepName = "helpers.FaceAt"
6118: face7 = FaceAt(componentmodel6, 0.025, 0.0, 0.0, 0, 0, -1)
6119: stepName = "doc.CreateReference"
6120: reference8 = doc.CreateReference(occurrence5, face7)
6121: stepName = "occurrence2.OccurrenceDocument.Models.Item"
6122: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
6123: stepName = "helpers.FaceAt"
6124: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.0, 0, 0, -1)
6125: stepName = "doc.CreateReference"
6126: reference11 = doc.CreateReference(occurrence2, face10)
6127: stepName = "doc.Relations3d.AddPlanar"
6128: array117 = TypedArray("Double", New Object() {0.025, 0.0, 0.0})
6129: array118 = TypedArray("Double", New Object() {0.0, 0.0, 0.0})
6130: relation12 = doc.Relations3d.AddPlanar(reference8, reference11, True, array117, array118)
6131: stepName = "relation12.FixedOffset"
6132: relation12.FixedOffset = True
6133: stepName = "relation12.Offset"
6134: relation12.Offset = 0.005
6135: stepName = "relation12.NormalsAligned"
6136: relation12.NormalsAligned = True
6137: stepName = "helpers.CheckJoint"
6138: CheckJoint(relation12, "planar", 0.005, 0.0, True)
6139: stepName = "helpers.CheckAssembly"
6140: CheckAssembly(doc, 2, 2, 1)
            Case "A04a"
6142: stepName = "helpers.Dependency"
6143: filename1 = Dependency("P01a")
6144: stepName = "doc.Occurrences.AddByFilename"
6145: occurrence2 = doc.Occurrences.AddByFilename(filename1)
6146: stepName = "helpers.ClearInitialRelations"
6147: ClearInitialRelations(occurrence2)
6148: stepName = "occurrence2.PutTransform"
6149: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
6150: stepName = "doc.Relations3d.AddGround"
6151: ground3 = doc.Relations3d.AddGround(occurrence2)
6152: stepName = "helpers.Dependency"
6153: filename4 = Dependency("P02a")
6154: stepName = "doc.Occurrences.AddByFilename"
6155: occurrence5 = doc.Occurrences.AddByFilename(filename4)
6156: stepName = "helpers.ClearInitialRelations"
6157: ClearInitialRelations(occurrence5)
6158: stepName = "occurrence5.PutTransform"
6159: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
6160: stepName = "occurrence2.OccurrenceDocument.Models.Item"
6161: componentmodel6 = occurrence2.OccurrenceDocument.Models.Item(1)
6162: stepName = "helpers.FaceAt"
6163: face7 = FaceAt(componentmodel6, 0.0, 0.0, 0.01, 0, 0, 1)
6164: stepName = "doc.CreateReference"
6165: reference8 = doc.CreateReference(occurrence2, face7)
6166: stepName = "occurrence5.OccurrenceDocument.Models.Item"
6167: componentmodel9 = occurrence5.OccurrenceDocument.Models.Item(1)
6168: stepName = "helpers.FaceAt"
6169: face10 = FaceAt(componentmodel9, 0.025, 0.0, 0.04, 0, 0, 1)
6170: stepName = "doc.CreateReference"
6171: reference11 = doc.CreateReference(occurrence5, face10)
6172: stepName = "doc.Relations3d.AddAngular"
6173: relation12 = doc.Relations3d.AddAngular(reference8, reference11, False, False, occurrence2, occurrence5, 0.5235987755982988, True, True, True)
6174: stepName = "helpers.CheckJoint"
6175: CheckJoint(relation12, "angular", 0.0, 0.5235987755982988, False)
6176: stepName = "helpers.CheckAssembly"
6177: CheckAssembly(doc, 2, 2, 1)
            Case "A04b"
6179: stepName = "helpers.Dependency"
6180: filename1 = Dependency("P01a")
6181: stepName = "doc.Occurrences.AddByFilename"
6182: occurrence2 = doc.Occurrences.AddByFilename(filename1)
6183: stepName = "helpers.ClearInitialRelations"
6184: ClearInitialRelations(occurrence2)
6185: stepName = "occurrence2.PutTransform"
6186: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
6187: stepName = "doc.Relations3d.AddGround"
6188: ground3 = doc.Relations3d.AddGround(occurrence2)
6189: stepName = "helpers.Dependency"
6190: filename4 = Dependency("P02a")
6191: stepName = "doc.Occurrences.AddByFilename"
6192: occurrence5 = doc.Occurrences.AddByFilename(filename4)
6193: stepName = "helpers.ClearInitialRelations"
6194: ClearInitialRelations(occurrence5)
6195: stepName = "occurrence5.PutTransform"
6196: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
6197: stepName = "occurrence2.OccurrenceDocument.Models.Item"
6198: componentmodel6 = occurrence2.OccurrenceDocument.Models.Item(1)
6199: stepName = "helpers.FaceAt"
6200: face7 = FaceAt(componentmodel6, 0.0, 0.0, 0.01, 0, 0, 1)
6201: stepName = "doc.CreateReference"
6202: reference8 = doc.CreateReference(occurrence2, face7)
6203: stepName = "occurrence5.OccurrenceDocument.Models.Item"
6204: componentmodel9 = occurrence5.OccurrenceDocument.Models.Item(1)
6205: stepName = "helpers.FaceAt"
6206: face10 = FaceAt(componentmodel9, 0.025, 0.0, 0.04, 0, 0, 1)
6207: stepName = "doc.CreateReference"
6208: reference11 = doc.CreateReference(occurrence5, face10)
6209: stepName = "doc.Relations3d.AddAngular"
6210: relation12 = doc.Relations3d.AddAngular(reference8, reference11, False, False, occurrence2, occurrence5, 0.7853981633974483, True, True, True)
6211: stepName = "helpers.CheckJoint"
6212: CheckJoint(relation12, "angular", 0.0, 0.7853981633974483, False)
6213: stepName = "helpers.CheckAssembly"
6214: CheckAssembly(doc, 2, 2, 1)
            Case "A05a"
6216: stepName = "helpers.Dependency"
6217: filename1 = Dependency("P03a")
6218: stepName = "doc.Occurrences.AddByFilename"
6219: occurrence2 = doc.Occurrences.AddByFilename(filename1)
6220: stepName = "helpers.ClearInitialRelations"
6221: ClearInitialRelations(occurrence2)
6222: stepName = "occurrence2.PutTransform"
6223: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
6224: stepName = "doc.Relations3d.AddGround"
6225: ground3 = doc.Relations3d.AddGround(occurrence2)
6226: stepName = "helpers.Dependency"
6227: filename4 = Dependency("P16a")
6228: stepName = "doc.Occurrences.AddByFilename"
6229: occurrence5 = doc.Occurrences.AddByFilename(filename4)
6230: stepName = "helpers.ClearInitialRelations"
6231: ClearInitialRelations(occurrence5)
6232: stepName = "occurrence5.PutTransform"
6233: occurrence5.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
6234: stepName = "occurrence5.OccurrenceDocument.Models.Item"
6235: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
6236: stepName = "helpers.CurvedEdgeAt"
6237: edge7 = CurvedEdgeAt(componentmodel6, 0.0025, 0.0, 0.0, 0, 1, 0)
6238: stepName = "doc.CreateReference"
6239: reference8 = doc.CreateReference(occurrence5, edge7)
6240: stepName = "occurrence2.OccurrenceDocument.Models.Item"
6241: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
6242: stepName = "helpers.CurvedEdgeAt"
6243: edge10 = CurvedEdgeAt(componentmodel9, 0.0025, 0.0, 0.01, 0, 1, 0)
6244: stepName = "doc.CreateReference"
6245: reference11 = doc.CreateReference(occurrence2, edge10)
6246: stepName = "occurrence5.OccurrenceDocument.Models.Item"
6247: componentmodel12 = occurrence5.OccurrenceDocument.Models.Item(1)
6248: stepName = "helpers.FaceAt"
6249: face13 = FaceAt(componentmodel12, 0.0025, 0.0, 0.0, 1, 0, 0)
6250: stepName = "doc.CreateReference"
6251: reference14 = doc.CreateReference(occurrence5, face13)
6252: stepName = "occurrence2.OccurrenceDocument.Models.Item"
6253: componentmodel15 = occurrence2.OccurrenceDocument.Models.Item(1)
6254: stepName = "helpers.FaceAt"
6255: face16 = FaceAt(componentmodel15, 0.0025, 0.0, 0.01, -1, 0, 0)
6256: stepName = "doc.CreateReference"
6257: reference17 = doc.CreateReference(occurrence2, face16)
6258: stepName = "doc.Relations3d.AddAxial"
6259: axial18 = doc.Relations3d.AddAxial(reference14, reference17, False)
6260: stepName = "occurrence5.OccurrenceDocument.Models.Item"
6261: componentmodel19 = occurrence5.OccurrenceDocument.Models.Item(1)
6262: stepName = "helpers.FaceAt"
6263: face20 = FaceAt(componentmodel19, 0.0025, 0.0, 0.0, 0, 0, -1)
6264: stepName = "doc.CreateReference"
6265: reference21 = doc.CreateReference(occurrence5, face20)
6266: stepName = "occurrence2.OccurrenceDocument.Models.Item"
6267: componentmodel22 = occurrence2.OccurrenceDocument.Models.Item(1)
6268: stepName = "helpers.FaceAt"
6269: face23 = FaceAt(componentmodel22, 0.0025, 0.0, 0.01, 0, 0, 1)
6270: stepName = "doc.CreateReference"
6271: reference24 = doc.CreateReference(occurrence2, face23)
6272: stepName = "doc.Relations3d.AddPlanar"
6273: array119 = TypedArray("Double", New Object() {0.0025, 0.0, 0.0})
6274: array120 = TypedArray("Double", New Object() {0.0025, 0.0, 0.01})
6275: relation25 = doc.Relations3d.AddPlanar(reference21, reference24, False, array119, array120)
6276: stepName = "relation25.FixedOffset"
6277: relation25.FixedOffset = True
6278: stepName = "relation25.Offset"
6279: relation25.Offset = 0.0
6280: stepName = "relation25.NormalsAligned"
6281: relation25.NormalsAligned = False
6282: stepName = "helpers.CheckJoint"
6283: CheckJoint(axial18, "axial", 0.0, 0.0, False)
6284: stepName = "helpers.CheckJoint"
6285: CheckJoint(relation25, "planar", 0.0, 0.0, False)
6286: stepName = "helpers.CheckAssembly"
6287: CheckAssembly(doc, 2, 3, 2)
            Case "A05b"
6289: stepName = "helpers.Dependency"
6290: filename1 = Dependency("P03a")
6291: stepName = "doc.Occurrences.AddByFilename"
6292: occurrence2 = doc.Occurrences.AddByFilename(filename1)
6293: stepName = "helpers.ClearInitialRelations"
6294: ClearInitialRelations(occurrence2)
6295: stepName = "occurrence2.PutTransform"
6296: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
6297: stepName = "doc.Relations3d.AddGround"
6298: ground3 = doc.Relations3d.AddGround(occurrence2)
6299: stepName = "helpers.Dependency"
6300: filename4 = Dependency("P16a")
6301: stepName = "doc.Occurrences.AddByFilename"
6302: occurrence5 = doc.Occurrences.AddByFilename(filename4)
6303: stepName = "helpers.ClearInitialRelations"
6304: ClearInitialRelations(occurrence5)
6305: stepName = "occurrence5.PutTransform"
6306: occurrence5.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
6307: stepName = "occurrence5.OccurrenceDocument.Models.Item"
6308: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
6309: stepName = "helpers.CurvedEdgeAt"
6310: edge7 = CurvedEdgeAt(componentmodel6, 0.0025, 0.0, 0.0, 0, 1, 0)
6311: stepName = "doc.CreateReference"
6312: reference8 = doc.CreateReference(occurrence5, edge7)
6313: stepName = "occurrence2.OccurrenceDocument.Models.Item"
6314: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
6315: stepName = "helpers.CurvedEdgeAt"
6316: edge10 = CurvedEdgeAt(componentmodel9, 0.0025, 0.0, 0.01, 0, 1, 0)
6317: stepName = "doc.CreateReference"
6318: reference11 = doc.CreateReference(occurrence2, edge10)
6319: stepName = "occurrence5.OccurrenceDocument.Models.Item"
6320: componentmodel12 = occurrence5.OccurrenceDocument.Models.Item(1)
6321: stepName = "helpers.FaceAt"
6322: face13 = FaceAt(componentmodel12, 0.0025, 0.0, 0.0, 1, 0, 0)
6323: stepName = "doc.CreateReference"
6324: reference14 = doc.CreateReference(occurrence5, face13)
6325: stepName = "occurrence2.OccurrenceDocument.Models.Item"
6326: componentmodel15 = occurrence2.OccurrenceDocument.Models.Item(1)
6327: stepName = "helpers.FaceAt"
6328: face16 = FaceAt(componentmodel15, 0.0025, 0.0, 0.01, -1, 0, 0)
6329: stepName = "doc.CreateReference"
6330: reference17 = doc.CreateReference(occurrence2, face16)
6331: stepName = "doc.Relations3d.AddAxial"
6332: axial18 = doc.Relations3d.AddAxial(reference14, reference17, False)
6333: stepName = "occurrence5.OccurrenceDocument.Models.Item"
6334: componentmodel19 = occurrence5.OccurrenceDocument.Models.Item(1)
6335: stepName = "helpers.FaceAt"
6336: face20 = FaceAt(componentmodel19, 0.0025, 0.0, 0.0, 0, 0, -1)
6337: stepName = "doc.CreateReference"
6338: reference21 = doc.CreateReference(occurrence5, face20)
6339: stepName = "occurrence2.OccurrenceDocument.Models.Item"
6340: componentmodel22 = occurrence2.OccurrenceDocument.Models.Item(1)
6341: stepName = "helpers.FaceAt"
6342: face23 = FaceAt(componentmodel22, 0.0025, 0.0, 0.01, 0, 0, 1)
6343: stepName = "doc.CreateReference"
6344: reference24 = doc.CreateReference(occurrence2, face23)
6345: stepName = "doc.Relations3d.AddPlanar"
6346: array121 = TypedArray("Double", New Object() {0.0025, 0.0, 0.0})
6347: array122 = TypedArray("Double", New Object() {0.0025, 0.0, 0.01})
6348: relation25 = doc.Relations3d.AddPlanar(reference21, reference24, False, array121, array122)
6349: stepName = "relation25.FixedOffset"
6350: relation25.FixedOffset = True
6351: stepName = "relation25.Offset"
6352: relation25.Offset = 0.002
6353: stepName = "relation25.NormalsAligned"
6354: relation25.NormalsAligned = False
6355: stepName = "helpers.CheckJoint"
6356: CheckJoint(axial18, "axial", 0.0, 0.0, False)
6357: stepName = "helpers.CheckJoint"
6358: CheckJoint(relation25, "planar", 0.002, 0.0, False)
6359: stepName = "helpers.CheckAssembly"
6360: CheckAssembly(doc, 2, 3, 2)
            Case "A06a"
6362: stepName = "helpers.Dependency"
6363: filename1 = Dependency("P01a")
6364: stepName = "doc.Occurrences.AddByFilename"
6365: occurrence2 = doc.Occurrences.AddByFilename(filename1)
6366: stepName = "helpers.ClearInitialRelations"
6367: ClearInitialRelations(occurrence2)
6368: stepName = "occurrence2.PutTransform"
6369: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
6370: stepName = "doc.Relations3d.AddGround"
6371: ground3 = doc.Relations3d.AddGround(occurrence2)
6372: stepName = "helpers.Dependency"
6373: filename4 = Dependency("P16a")
6374: stepName = "doc.Occurrences.AddByFilename"
6375: occurrence5 = doc.Occurrences.AddByFilename(filename4)
6376: stepName = "helpers.ClearInitialRelations"
6377: ClearInitialRelations(occurrence5)
6378: stepName = "occurrence5.PutTransform"
6379: occurrence5.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
6380: stepName = "occurrence5.OccurrenceDocument.Models.Item"
6381: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
6382: stepName = "helpers.FaceAt"
6383: face7 = FaceAt(componentmodel6, 0.0025, 0.0, 0.01, 1, 0, 0)
6384: stepName = "doc.CreateReference"
6385: reference8 = doc.CreateReference(occurrence5, face7)
6386: stepName = "occurrence2.OccurrenceDocument.Models.Item"
6387: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
6388: stepName = "helpers.FaceAt"
6389: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.01, 0, 0, 1)
6390: stepName = "doc.CreateReference"
6391: reference11 = doc.CreateReference(occurrence2, face10)
6392: stepName = "doc.Relations3d.AddTangent"
6393: array123 = TypedArray("Double", New Object() {0.0025, 0.0, 0.01})
6394: array124 = TypedArray("Double", New Object() {0.0, 0.0, 0.01})
6395: relation12 = doc.Relations3d.AddTangent(reference8, reference11, array123, array124, 0.0, True)
6396: stepName = "helpers.CheckJoint"
6397: CheckJoint(relation12, "tangent", 0.0, 0.0, False)
6398: stepName = "helpers.CheckAssembly"
6399: CheckAssembly(doc, 2, 2, 1)
            Case "A06b"
6401: stepName = "helpers.Dependency"
6402: filename1 = Dependency("P01a")
6403: stepName = "doc.Occurrences.AddByFilename"
6404: occurrence2 = doc.Occurrences.AddByFilename(filename1)
6405: stepName = "helpers.ClearInitialRelations"
6406: ClearInitialRelations(occurrence2)
6407: stepName = "occurrence2.PutTransform"
6408: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
6409: stepName = "doc.Relations3d.AddGround"
6410: ground3 = doc.Relations3d.AddGround(occurrence2)
6411: stepName = "helpers.Dependency"
6412: filename4 = Dependency("P16a")
6413: stepName = "doc.Occurrences.AddByFilename"
6414: occurrence5 = doc.Occurrences.AddByFilename(filename4)
6415: stepName = "helpers.ClearInitialRelations"
6416: ClearInitialRelations(occurrence5)
6417: stepName = "occurrence5.PutTransform"
6418: occurrence5.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
6419: stepName = "occurrence5.OccurrenceDocument.Models.Item"
6420: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
6421: stepName = "helpers.FaceAt"
6422: face7 = FaceAt(componentmodel6, 0.0025, 0.0, 0.01, 1, 0, 0)
6423: stepName = "doc.CreateReference"
6424: reference8 = doc.CreateReference(occurrence5, face7)
6425: stepName = "occurrence2.OccurrenceDocument.Models.Item"
6426: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
6427: stepName = "helpers.FaceAt"
6428: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.01, 0, 0, 1)
6429: stepName = "doc.CreateReference"
6430: reference11 = doc.CreateReference(occurrence2, face10)
6431: stepName = "doc.Relations3d.AddTangent"
6432: array125 = TypedArray("Double", New Object() {0.0025, 0.0, 0.01})
6433: array126 = TypedArray("Double", New Object() {0.0, 0.0, 0.01})
6434: relation12 = doc.Relations3d.AddTangent(reference8, reference11, array125, array126, 0.0, False)
6435: stepName = "helpers.CheckJoint"
6436: CheckJoint(relation12, "tangent", 0.0, 0.0, False)
6437: stepName = "helpers.CheckAssembly"
6438: CheckAssembly(doc, 2, 2, 1)
            Case "A07a"
6440: stepName = "helpers.Dependency"
6441: filename1 = Dependency("P01a")
6442: stepName = "doc.Occurrences.AddByFilename"
6443: occurrence2 = doc.Occurrences.AddByFilename(filename1)
6444: stepName = "helpers.ClearInitialRelations"
6445: ClearInitialRelations(occurrence2)
6446: stepName = "occurrence2.PutTransform"
6447: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
6448: stepName = "doc.Relations3d.AddGround"
6449: ground3 = doc.Relations3d.AddGround(occurrence2)
6450: stepName = "helpers.Dependency"
6451: filename4 = Dependency("P02a")
6452: stepName = "doc.Occurrences.AddByFilename"
6453: occurrence5 = doc.Occurrences.AddByFilename(filename4)
6454: stepName = "helpers.ClearInitialRelations"
6455: ClearInitialRelations(occurrence5)
6456: stepName = "occurrence5.PutTransform"
6457: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
6458: stepName = "helpers.CheckAssembly"
6459: CheckAssembly(doc, 2, 1, 0)
            Case "A07b"
6461: stepName = "helpers.Dependency"
6462: filename1 = Dependency("P01a")
6463: stepName = "doc.Occurrences.AddByFilename"
6464: occurrence2 = doc.Occurrences.AddByFilename(filename1)
6465: stepName = "helpers.ClearInitialRelations"
6466: ClearInitialRelations(occurrence2)
6467: stepName = "occurrence2.PutTransform"
6468: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
6469: stepName = "doc.Relations3d.AddGround"
6470: ground3 = doc.Relations3d.AddGround(occurrence2)
6471: stepName = "helpers.Dependency"
6472: filename4 = Dependency("P02a")
6473: stepName = "doc.Occurrences.AddByFilename"
6474: occurrence5 = doc.Occurrences.AddByFilename(filename4)
6475: stepName = "helpers.ClearInitialRelations"
6476: ClearInitialRelations(occurrence5)
6477: stepName = "occurrence5.PutTransform"
6478: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
6479: stepName = "helpers.CheckAssembly"
6480: CheckAssembly(doc, 2, 1, 0)
            Case "A08a"
6482: stepName = "helpers.Dependency"
6483: filename1 = Dependency("P01a")
6484: stepName = "doc.Occurrences.AddByFilename"
6485: occurrence2 = doc.Occurrences.AddByFilename(filename1)
6486: stepName = "helpers.ClearInitialRelations"
6487: ClearInitialRelations(occurrence2)
6488: stepName = "occurrence2.PutTransform"
6489: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
6490: stepName = "doc.Relations3d.AddGround"
6491: ground3 = doc.Relations3d.AddGround(occurrence2)
6492: stepName = "helpers.Dependency"
6493: filename4 = Dependency("P02a")
6494: stepName = "doc.Occurrences.AddByFilename"
6495: occurrence5 = doc.Occurrences.AddByFilename(filename4)
6496: stepName = "helpers.ClearInitialRelations"
6497: ClearInitialRelations(occurrence5)
6498: stepName = "occurrence5.PutTransform"
6499: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
6500: stepName = "helpers.AssemblyState"
6501: array127 = TypedArray("Occurrence", New Object() {occurrence5})
6502: AssemblyState(doc, array127, "second", "master", True)
6503: stepName = "helpers.CheckAssembly"
6504: CheckAssembly(doc, 2, 1, 0)
            Case "A08b"
6506: stepName = "helpers.Dependency"
6507: filename1 = Dependency("P01a")
6508: stepName = "doc.Occurrences.AddByFilename"
6509: occurrence2 = doc.Occurrences.AddByFilename(filename1)
6510: stepName = "helpers.ClearInitialRelations"
6511: ClearInitialRelations(occurrence2)
6512: stepName = "occurrence2.PutTransform"
6513: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
6514: stepName = "doc.Relations3d.AddGround"
6515: ground3 = doc.Relations3d.AddGround(occurrence2)
6516: stepName = "helpers.Dependency"
6517: filename4 = Dependency("P02a")
6518: stepName = "doc.Occurrences.AddByFilename"
6519: occurrence5 = doc.Occurrences.AddByFilename(filename4)
6520: stepName = "helpers.ClearInitialRelations"
6521: ClearInitialRelations(occurrence5)
6522: stepName = "occurrence5.PutTransform"
6523: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
6524: stepName = "helpers.AssemblyState"
6525: array128 = TypedArray("Occurrence", New Object() {occurrence5})
6526: AssemblyState(doc, array128, "second", "second", True)
6527: stepName = "helpers.CheckAssembly"
6528: CheckAssembly(doc, 1, 1, 0)
            Case "A09a"
6530: stepName = "helpers.Dependency"
6531: filename1 = Dependency("P01a")
6532: stepName = "doc.Occurrences.AddByFilename"
6533: occurrence2 = doc.Occurrences.AddByFilename(filename1)
6534: stepName = "helpers.ClearInitialRelations"
6535: ClearInitialRelations(occurrence2)
6536: stepName = "occurrence2.PutTransform"
6537: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
6538: stepName = "doc.Relations3d.AddGround"
6539: ground3 = doc.Relations3d.AddGround(occurrence2)
6540: stepName = "helpers.Dependency"
6541: filename4 = Dependency("P02a")
6542: stepName = "doc.Occurrences.AddByFilename"
6543: occurrence5 = doc.Occurrences.AddByFilename(filename4)
6544: stepName = "helpers.ClearInitialRelations"
6545: ClearInitialRelations(occurrence5)
6546: stepName = "occurrence5.PutTransform"
6547: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
6548: stepName = "helpers.AssemblyState"
6549: array129 = TypedArray("Occurrence", New Object() {occurrence5})
6550: AssemblyState(doc, array129, "View1", "Default", False)
6551: stepName = "helpers.CheckAssembly"
6552: CheckAssembly(doc, 2, 1, 0)
            Case "A09b"
6554: stepName = "helpers.Dependency"
6555: filename1 = Dependency("P01a")
6556: stepName = "doc.Occurrences.AddByFilename"
6557: occurrence2 = doc.Occurrences.AddByFilename(filename1)
6558: stepName = "helpers.ClearInitialRelations"
6559: ClearInitialRelations(occurrence2)
6560: stepName = "occurrence2.PutTransform"
6561: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
6562: stepName = "doc.Relations3d.AddGround"
6563: ground3 = doc.Relations3d.AddGround(occurrence2)
6564: stepName = "helpers.Dependency"
6565: filename4 = Dependency("P02a")
6566: stepName = "doc.Occurrences.AddByFilename"
6567: occurrence5 = doc.Occurrences.AddByFilename(filename4)
6568: stepName = "helpers.ClearInitialRelations"
6569: ClearInitialRelations(occurrence5)
6570: stepName = "occurrence5.PutTransform"
6571: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
6572: stepName = "helpers.AssemblyState"
6573: array130 = TypedArray("Occurrence", New Object() {occurrence5})
6574: AssemblyState(doc, array130, "View1", "View1", False)
6575: stepName = "helpers.CheckAssembly"
6576: CheckAssembly(doc, 2, 1, 0)
            Case "A10a"
6578: stepName = "helpers.Dependency"
6579: filename1 = Dependency("P01a")
6580: stepName = "doc.Occurrences.AddByFilename"
6581: occurrence2 = doc.Occurrences.AddByFilename(filename1)
6582: stepName = "helpers.ClearInitialRelations"
6583: ClearInitialRelations(occurrence2)
6584: stepName = "occurrence2.PutTransform"
6585: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
6586: stepName = "doc.Relations3d.AddGround"
6587: ground3 = doc.Relations3d.AddGround(occurrence2)
6588: stepName = "helpers.Dependency"
6589: filename4 = Dependency("P02a")
6590: stepName = "doc.Occurrences.AddByFilename"
6591: occurrence5 = doc.Occurrences.AddByFilename(filename4)
6592: stepName = "helpers.ClearInitialRelations"
6593: ClearInitialRelations(occurrence5)
6594: stepName = "occurrence5.PutTransform"
6595: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
6596: stepName = "helpers.ApplyAppearance"
6597: ApplyAppearance(doc, occurrence2, "blue", "occurrence")
6598: stepName = "helpers.CheckAssembly"
6599: CheckAssembly(doc, 2, 1, 0)
            Case "A10b"
6601: stepName = "helpers.Dependency"
6602: filename1 = Dependency("P01a")
6603: stepName = "doc.Occurrences.AddByFilename"
6604: occurrence2 = doc.Occurrences.AddByFilename(filename1)
6605: stepName = "helpers.ClearInitialRelations"
6606: ClearInitialRelations(occurrence2)
6607: stepName = "occurrence2.PutTransform"
6608: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
6609: stepName = "doc.Relations3d.AddGround"
6610: ground3 = doc.Relations3d.AddGround(occurrence2)
6611: stepName = "helpers.Dependency"
6612: filename4 = Dependency("P02a")
6613: stepName = "doc.Occurrences.AddByFilename"
6614: occurrence5 = doc.Occurrences.AddByFilename(filename4)
6615: stepName = "helpers.ClearInitialRelations"
6616: ClearInitialRelations(occurrence5)
6617: stepName = "occurrence5.PutTransform"
6618: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
6619: stepName = "helpers.ApplyAppearance"
6620: ApplyAppearance(doc, occurrence2, "green", "occurrence")
6621: stepName = "helpers.CheckAssembly"
6622: CheckAssembly(doc, 2, 1, 0)
            Case "S08a"
6624: stepName = "helpers.BasePlane"
6625: plane1 = BasePlane(doc, "XZ")
6626: stepName = "doc.ProfileSets.Add"
6627: ps2 = doc.ProfileSets.Add()
6628: stepName = "ps2.Profiles.Add"
6629: profile3 = ps2.Profiles.Add(plane1)
6630: stepName = "profile3.Lines2d.AddBy2Points"
6631: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.05, 0.0, 0.0, 0), Coordinate(profile3, 0.05, 0.0, 0.0, 1))
6632: stepName = "profile3.Dimensions.Constraint"
6633: profile3.Dimensions.Constraint = False
6634: stepName = "profile3.Dimensions.AddLength"
6635: dimension5 = profile3.Dimensions.AddLength(line4)
6636: stepName = "profile3.Lines2d.AddBy2Points"
6637: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.05, 0.0, 0.0, 0), Coordinate(profile3, 0.05, 0.0, 0.0, 1), Coordinate(profile3, 0.05, 0.0, 0.03, 0), Coordinate(profile3, 0.05, 0.0, 0.03, 1))
6638: stepName = "profile3.Dimensions.Constraint"
6639: profile3.Dimensions.Constraint = False
6640: stepName = "profile3.Dimensions.AddLength"
6641: dimension7 = profile3.Dimensions.AddLength(line6)
6642: stepName = "profile3.Relations2d.AddKeypoint"
6643: profile3.Relations2d.AddKeypoint(line4, 1, line6, 0)
6644: stepName = "profile3.Relations2d.AddFix"
6645: profile3.Relations2d.AddFix(line4)
6646: stepName = "profile3.End"
6647: validation8 = profile3.[End](12)
6648: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
6649: stepName = "profile3.Visible"
6650: profile3.Visible = False
6651: stepName = "doc.SetGlobalParameter"
6652: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
6653: stepName = "doc.SetGlobalParameter"
6654: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
6655: stepName = "doc.SetGlobalParameter"
6656: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
6657: stepName = "helpers.BodyVolume"
6658: volume9 = BodyVolume(doc)
6659: stepName = "doc.Models.AddBaseContourFlange"
6660: model = InvokeTyped(doc.Models, "Models", "AddBaseContourFlange", New Object() {profile3, ApiConstant("FeaturePropertyConstants", "igLeft"), ApiConstant("FeaturePropertyConstants", "igFinite"), ApiConstant("FeaturePropertyConstants", "igLeft"), 0.04, 0.001, 0.44, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
6661: stepName = "helpers.CheckFeature"
6662: CheckFeature(doc, model, volume9, "add", "doc.Models.AddBaseContourFlange", True)
6663: stepName = "doc.Models.Item"
6664: model = doc.Models.Item(1)
6665: stepName = "helpers.CheckContourBase"
6666: CheckContourBase(doc, model, 0.05, 0.03, 0.04, 0.002, 0.001)
            Case "S08b"
6668: stepName = "helpers.BasePlane"
6669: plane1 = BasePlane(doc, "XZ")
6670: stepName = "doc.ProfileSets.Add"
6671: ps2 = doc.ProfileSets.Add()
6672: stepName = "ps2.Profiles.Add"
6673: profile3 = ps2.Profiles.Add(plane1)
6674: stepName = "profile3.Lines2d.AddBy2Points"
6675: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.05, 0.0, 0.0, 0), Coordinate(profile3, 0.05, 0.0, 0.0, 1))
6676: stepName = "profile3.Dimensions.Constraint"
6677: profile3.Dimensions.Constraint = False
6678: stepName = "profile3.Dimensions.AddLength"
6679: dimension5 = profile3.Dimensions.AddLength(line4)
6680: stepName = "profile3.Lines2d.AddBy2Points"
6681: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.05, 0.0, 0.0, 0), Coordinate(profile3, 0.05, 0.0, 0.0, 1), Coordinate(profile3, 0.05, 0.0, 0.03, 0), Coordinate(profile3, 0.05, 0.0, 0.03, 1))
6682: stepName = "profile3.Dimensions.Constraint"
6683: profile3.Dimensions.Constraint = False
6684: stepName = "profile3.Dimensions.AddLength"
6685: dimension7 = profile3.Dimensions.AddLength(line6)
6686: stepName = "profile3.Relations2d.AddKeypoint"
6687: profile3.Relations2d.AddKeypoint(line4, 1, line6, 0)
6688: stepName = "profile3.Relations2d.AddFix"
6689: profile3.Relations2d.AddFix(line4)
6690: stepName = "profile3.End"
6691: validation8 = profile3.[End](12)
6692: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
6693: stepName = "profile3.Visible"
6694: profile3.Visible = False
6695: stepName = "doc.SetGlobalParameter"
6696: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
6697: stepName = "doc.SetGlobalParameter"
6698: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
6699: stepName = "doc.SetGlobalParameter"
6700: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
6701: stepName = "helpers.BodyVolume"
6702: volume9 = BodyVolume(doc)
6703: stepName = "doc.Models.AddBaseContourFlange"
6704: model = InvokeTyped(doc.Models, "Models", "AddBaseContourFlange", New Object() {profile3, ApiConstant("FeaturePropertyConstants", "igLeft"), ApiConstant("FeaturePropertyConstants", "igFinite"), ApiConstant("FeaturePropertyConstants", "igLeft"), 0.05, 0.001, 0.44, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
6705: stepName = "helpers.CheckFeature"
6706: CheckFeature(doc, model, volume9, "add", "doc.Models.AddBaseContourFlange", True)
6707: stepName = "doc.Models.Item"
6708: model = doc.Models.Item(1)
6709: stepName = "helpers.CheckContourBase"
6710: CheckContourBase(doc, model, 0.05, 0.03, 0.05, 0.002, 0.001)
            Case "S11a"
6712: stepName = "helpers.BasePlane"
6713: plane1 = BasePlane(doc, "XY")
6714: stepName = "doc.ProfileSets.Add"
6715: ps2 = doc.ProfileSets.Add()
6716: stepName = "ps2.Profiles.Add"
6717: profile3 = ps2.Profiles.Add(plane1)
6718: stepName = "profile3.Lines2d.AddBy2Points"
6719: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
6720: stepName = "profile3.Lines2d.AddBy2Points"
6721: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
6722: stepName = "profile3.Lines2d.AddBy2Points"
6723: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
6724: stepName = "profile3.Lines2d.AddBy2Points"
6725: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
6726: stepName = "profile3.Relations2d.AddKeypoint"
6727: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
6728: stepName = "profile3.Relations2d.AddKeypoint"
6729: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
6730: stepName = "profile3.Relations2d.AddKeypoint"
6731: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
6732: stepName = "profile3.Relations2d.AddKeypoint"
6733: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
6734: stepName = "profile3.Relations2d.AddFix"
6735: profile3.Relations2d.AddFix(line4)
6736: stepName = "profile3.Relations2d.AddFix"
6737: profile3.Relations2d.AddFix(line6)
6738: stepName = "profile3.Dimensions.Constraint"
6739: profile3.Dimensions.Constraint = False
6740: stepName = "profile3.Dimensions.AddLength"
6741: dimension8 = profile3.Dimensions.AddLength(line4)
6742: stepName = "profile3.Dimensions.AddLength"
6743: dimension9 = profile3.Dimensions.AddLength(line5)
6744: stepName = "profile3.End"
6745: validation10 = profile3.[End](12)
6746: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
6747: stepName = "profile3.Visible"
6748: profile3.Visible = False
6749: stepName = "doc.SetGlobalParameter"
6750: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
6751: stepName = "doc.SetGlobalParameter"
6752: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
6753: stepName = "doc.SetGlobalParameter"
6754: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
6755: stepName = "helpers.BodyVolume"
6756: volume11 = BodyVolume(doc)
6757: stepName = "doc.Models.AddBaseTab"
6758: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
6759: stepName = "helpers.CheckFeature"
6760: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
6761: stepName = "helpers.EdgeAt"
6762: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
6763: stepName = "helpers.FlangeDiagnostic"
6764: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
6765: stepName = "helpers.BodyVolume"
6766: volume15 = BodyVolume(doc)
6767: stepName = "model.MultiEdgeFlanges.Add"
6768: array131 = TypedArray("Object", New Object() {edge12})
6769: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array131, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
6770: stepName = "helpers.CheckFeature"
6771: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
6772: stepName = "helpers.FaceAt"
6773: face17 = FaceAt(model, 0.05, 0.03, 0.002, 0, 0, 1)
6774: stepName = "helpers.BendFace"
6775: bend18 = BendFace(model)
6776: stepName = "helpers.BodyVolume"
6777: volume19 = BodyVolume(doc)
6778: stepName = "model.Unbends.Add"
6779: unbend16 = InvokeTyped(model.Unbends, "Unbends", "Add", New Object() {face17, bend18})
6780: stepName = "helpers.CheckFeature"
6781: CheckFeature(doc, unbend16, volume19, "change", "model.Unbends.Add", False)
            Case "S14a"
6783: stepName = "helpers.BasePlane"
6784: plane1 = BasePlane(doc, "XY")
6785: stepName = "doc.ProfileSets.Add"
6786: ps2 = doc.ProfileSets.Add()
6787: stepName = "ps2.Profiles.Add"
6788: profile3 = ps2.Profiles.Add(plane1)
6789: stepName = "profile3.Lines2d.AddBy2Points"
6790: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
6791: stepName = "profile3.Lines2d.AddBy2Points"
6792: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
6793: stepName = "profile3.Lines2d.AddBy2Points"
6794: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
6795: stepName = "profile3.Lines2d.AddBy2Points"
6796: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
6797: stepName = "profile3.Relations2d.AddKeypoint"
6798: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
6799: stepName = "profile3.Relations2d.AddKeypoint"
6800: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
6801: stepName = "profile3.Relations2d.AddKeypoint"
6802: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
6803: stepName = "profile3.Relations2d.AddKeypoint"
6804: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
6805: stepName = "profile3.Relations2d.AddFix"
6806: profile3.Relations2d.AddFix(line4)
6807: stepName = "profile3.Relations2d.AddFix"
6808: profile3.Relations2d.AddFix(line6)
6809: stepName = "profile3.Dimensions.Constraint"
6810: profile3.Dimensions.Constraint = False
6811: stepName = "profile3.Dimensions.AddLength"
6812: dimension8 = profile3.Dimensions.AddLength(line4)
6813: stepName = "profile3.Dimensions.AddLength"
6814: dimension9 = profile3.Dimensions.AddLength(line5)
6815: stepName = "profile3.End"
6816: validation10 = profile3.[End](12)
6817: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
6818: stepName = "profile3.Visible"
6819: profile3.Visible = False
6820: stepName = "doc.SetGlobalParameter"
6821: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
6822: stepName = "doc.SetGlobalParameter"
6823: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
6824: stepName = "doc.SetGlobalParameter"
6825: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
6826: stepName = "helpers.BodyVolume"
6827: volume11 = BodyVolume(doc)
6828: stepName = "doc.Models.AddBaseTab"
6829: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
6830: stepName = "helpers.CheckFeature"
6831: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
6832: stepName = "helpers.EdgeAt"
6833: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
6834: stepName = "helpers.FlangeDiagnostic"
6835: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
6836: stepName = "helpers.BodyVolume"
6837: volume15 = BodyVolume(doc)
6838: stepName = "model.MultiEdgeFlanges.Add"
6839: array132 = TypedArray("Object", New Object() {edge12})
6840: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array132, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
6841: stepName = "helpers.CheckFeature"
6842: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
6843: stepName = "helpers.BasePlane"
6844: plane16 = BasePlane(doc, "XZ")
6845: stepName = "doc.RefPlanes.AddParallelByDistance"
6846: plane17 = doc.RefPlanes.AddParallelByDistance(plane16, 0.03, PlaneSide(plane16, 1, 2))
6847: stepName = "helpers.BasePlane"
6848: plane18 = BasePlane(doc, "XZ")
6849: stepName = "doc.RefPlanes.AddParallelByDistance"
6850: plane19 = doc.RefPlanes.AddParallelByDistance(plane18, 0.03, PlaneSide(plane18, 1, 2))
6851: stepName = "helpers.BodyVolume"
6852: volume21 = BodyVolume(doc)
6853: stepName = "model.MirrorCopies.Add"
6854: array133 = TypedArray("MultiEdgeFlange", New Object() {flange14})
6855: mirror20 = model.MirrorCopies.Add(plane19, 1, array133)
6856: stepName = "helpers.CheckFeature"
6857: CheckFeature(doc, mirror20, volume21, "change", "model.MirrorCopies.Add", False)
            Case "S15a"
6859: stepName = "helpers.BasePlane"
6860: plane1 = BasePlane(doc, "XY")
6861: stepName = "doc.ProfileSets.Add"
6862: ps2 = doc.ProfileSets.Add()
6863: stepName = "ps2.Profiles.Add"
6864: profile3 = ps2.Profiles.Add(plane1)
6865: stepName = "profile3.Lines2d.AddBy2Points"
6866: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
6867: stepName = "profile3.Lines2d.AddBy2Points"
6868: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
6869: stepName = "profile3.Lines2d.AddBy2Points"
6870: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
6871: stepName = "profile3.Lines2d.AddBy2Points"
6872: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
6873: stepName = "profile3.Relations2d.AddKeypoint"
6874: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
6875: stepName = "profile3.Relations2d.AddKeypoint"
6876: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
6877: stepName = "profile3.Relations2d.AddKeypoint"
6878: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
6879: stepName = "profile3.Relations2d.AddKeypoint"
6880: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
6881: stepName = "profile3.Relations2d.AddFix"
6882: profile3.Relations2d.AddFix(line4)
6883: stepName = "profile3.Relations2d.AddFix"
6884: profile3.Relations2d.AddFix(line6)
6885: stepName = "profile3.Dimensions.Constraint"
6886: profile3.Dimensions.Constraint = False
6887: stepName = "profile3.Dimensions.AddLength"
6888: dimension8 = profile3.Dimensions.AddLength(line4)
6889: stepName = "profile3.Dimensions.AddLength"
6890: dimension9 = profile3.Dimensions.AddLength(line5)
6891: stepName = "profile3.End"
6892: validation10 = profile3.[End](12)
6893: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
6894: stepName = "profile3.Visible"
6895: profile3.Visible = False
6896: stepName = "doc.SetGlobalParameter"
6897: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
6898: stepName = "doc.SetGlobalParameter"
6899: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
6900: stepName = "doc.SetGlobalParameter"
6901: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
6902: stepName = "helpers.BodyVolume"
6903: volume11 = BodyVolume(doc)
6904: stepName = "doc.Models.AddBaseTab"
6905: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
6906: stepName = "helpers.CheckFeature"
6907: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
6908: stepName = "helpers.EdgeAt"
6909: edge12 = EdgeAt(model, 0.1, 0.06, 0.001, 2)
6910: stepName = "helpers.EdgeAt"
6911: edge13 = EdgeAt(model, 0.0, 0.06, 0.001, 2)
6912: stepName = "helpers.BodyVolume"
6913: volume15 = BodyVolume(doc)
6914: stepName = "model.Rounds.Add"
6915: array134 = TypedArray("Edge", New Object() {edge12, edge13})
6916: array135 = TypedArray("Double", New Object() {0.003, 0.003})
6917: round14 = model.Rounds.Add(2, array134, array135)
6918: stepName = "helpers.CheckFeature"
6919: CheckFeature(doc, round14, volume15, "change", "model.Rounds.Add", False)
            Case "S15b"
6921: stepName = "helpers.BasePlane"
6922: plane1 = BasePlane(doc, "XY")
6923: stepName = "doc.ProfileSets.Add"
6924: ps2 = doc.ProfileSets.Add()
6925: stepName = "ps2.Profiles.Add"
6926: profile3 = ps2.Profiles.Add(plane1)
6927: stepName = "profile3.Lines2d.AddBy2Points"
6928: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
6929: stepName = "profile3.Lines2d.AddBy2Points"
6930: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
6931: stepName = "profile3.Lines2d.AddBy2Points"
6932: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
6933: stepName = "profile3.Lines2d.AddBy2Points"
6934: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
6935: stepName = "profile3.Relations2d.AddKeypoint"
6936: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
6937: stepName = "profile3.Relations2d.AddKeypoint"
6938: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
6939: stepName = "profile3.Relations2d.AddKeypoint"
6940: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
6941: stepName = "profile3.Relations2d.AddKeypoint"
6942: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
6943: stepName = "profile3.Relations2d.AddFix"
6944: profile3.Relations2d.AddFix(line4)
6945: stepName = "profile3.Relations2d.AddFix"
6946: profile3.Relations2d.AddFix(line6)
6947: stepName = "profile3.Dimensions.Constraint"
6948: profile3.Dimensions.Constraint = False
6949: stepName = "profile3.Dimensions.AddLength"
6950: dimension8 = profile3.Dimensions.AddLength(line4)
6951: stepName = "profile3.Dimensions.AddLength"
6952: dimension9 = profile3.Dimensions.AddLength(line5)
6953: stepName = "profile3.End"
6954: validation10 = profile3.[End](12)
6955: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
6956: stepName = "profile3.Visible"
6957: profile3.Visible = False
6958: stepName = "doc.SetGlobalParameter"
6959: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
6960: stepName = "doc.SetGlobalParameter"
6961: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
6962: stepName = "doc.SetGlobalParameter"
6963: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
6964: stepName = "helpers.BodyVolume"
6965: volume11 = BodyVolume(doc)
6966: stepName = "doc.Models.AddBaseTab"
6967: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
6968: stepName = "helpers.CheckFeature"
6969: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
6970: stepName = "helpers.EdgeAt"
6971: edge12 = EdgeAt(model, 0.1, 0.06, 0.001, 2)
6972: stepName = "helpers.EdgeAt"
6973: edge13 = EdgeAt(model, 0.0, 0.06, 0.001, 2)
6974: stepName = "helpers.BodyVolume"
6975: volume15 = BodyVolume(doc)
6976: stepName = "model.Rounds.Add"
6977: array136 = TypedArray("Edge", New Object() {edge12, edge13})
6978: array137 = TypedArray("Double", New Object() {0.003, 0.003})
6979: round14 = model.Rounds.Add(2, array136, array137)
6980: stepName = "helpers.CheckFeature"
6981: CheckFeature(doc, round14, volume15, "change", "model.Rounds.Add", False)
6982: stepName = "helpers.FaceAt"
6983: face16 = FaceAt(model, 0.05, 0.03, 0.002, 0, 0, 1)
6984: stepName = "doc.RefPlanes.AddParallelByDistance"
6985: plane17 = doc.RefPlanes.AddParallelByDistance(face16, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
6986: stepName = "doc.ProfileSets.Add"
6987: ps18 = doc.ProfileSets.Add()
6988: stepName = "ps18.Profiles.Add"
6989: profile19 = ps18.Profiles.Add(plane17)
6990: stepName = "profile19.Lines2d.AddBy2Points"
6991: line20 = profile19.Lines2d.AddBy2Points(Coordinate(profile19, -0.005, 0.05, 0.002, 0), Coordinate(profile19, -0.005, 0.05, 0.002, 1), Coordinate(profile19, 0.01, 0.05, 0.002, 0), Coordinate(profile19, 0.01, 0.05, 0.002, 1))
6992: stepName = "profile19.Lines2d.AddBy2Points"
6993: line21 = profile19.Lines2d.AddBy2Points(Coordinate(profile19, 0.01, 0.05, 0.002, 0), Coordinate(profile19, 0.01, 0.05, 0.002, 1), Coordinate(profile19, 0.01, 0.065, 0.002, 0), Coordinate(profile19, 0.01, 0.065, 0.002, 1))
6994: stepName = "profile19.Lines2d.AddBy2Points"
6995: line22 = profile19.Lines2d.AddBy2Points(Coordinate(profile19, 0.01, 0.065, 0.002, 0), Coordinate(profile19, 0.01, 0.065, 0.002, 1), Coordinate(profile19, -0.005, 0.065, 0.002, 0), Coordinate(profile19, -0.005, 0.065, 0.002, 1))
6996: stepName = "profile19.Lines2d.AddBy2Points"
6997: line23 = profile19.Lines2d.AddBy2Points(Coordinate(profile19, -0.005, 0.065, 0.002, 0), Coordinate(profile19, -0.005, 0.065, 0.002, 1), Coordinate(profile19, -0.005, 0.05, 0.002, 0), Coordinate(profile19, -0.005, 0.05, 0.002, 1))
6998: stepName = "profile19.Relations2d.AddKeypoint"
6999: profile19.Relations2d.AddKeypoint(line20, 1, line21, 0)
7000: stepName = "profile19.Relations2d.AddKeypoint"
7001: profile19.Relations2d.AddKeypoint(line21, 1, line22, 0)
7002: stepName = "profile19.Relations2d.AddKeypoint"
7003: profile19.Relations2d.AddKeypoint(line22, 1, line23, 0)
7004: stepName = "profile19.Relations2d.AddKeypoint"
7005: profile19.Relations2d.AddKeypoint(line23, 1, line20, 0)
7006: stepName = "profile19.Relations2d.AddFix"
7007: profile19.Relations2d.AddFix(line20)
7008: stepName = "profile19.Relations2d.AddFix"
7009: profile19.Relations2d.AddFix(line22)
7010: stepName = "profile19.Dimensions.Constraint"
7011: profile19.Dimensions.Constraint = False
7012: stepName = "profile19.Dimensions.AddLength"
7013: dimension24 = profile19.Dimensions.AddLength(line20)
7014: stepName = "profile19.Dimensions.AddLength"
7015: dimension25 = profile19.Dimensions.AddLength(line21)
7016: stepName = "profile19.End"
7017: validation26 = profile19.[End](12)
7018: If CInt(validation26) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation26))
7019: stepName = "profile19.Visible"
7020: profile19.Visible = False
7021: stepName = "helpers.BodyVolume"
7022: volume28 = BodyVolume(doc)
7023: stepName = "model.ExtrudedCutouts.AddThroughAll"
7024: feature27 = model.ExtrudedCutouts.AddThroughAll(profile19, 1, PlaneSide(plane17, 2, 1))
7025: stepName = "helpers.CheckFeature"
7026: CheckFeature(doc, feature27, volume28, "change", "model.ExtrudedCutouts.AddThroughAll", False)
            Case "X01a"
7028: stepName = "helpers.BasePlane"
7029: plane1 = BasePlane(doc, "XY")
7030: stepName = "doc.ProfileSets.Add"
7031: ps2 = doc.ProfileSets.Add()
7032: stepName = "ps2.Profiles.Add"
7033: profile3 = ps2.Profiles.Add(plane1)
7034: stepName = "profile3.Lines2d.AddBy2Points"
7035: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1))
7036: stepName = "profile3.Lines2d.AddBy2Points"
7037: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1), Coordinate(profile3, 0.02, 0.01, 0.0, 0), Coordinate(profile3, 0.02, 0.01, 0.0, 1))
7038: stepName = "profile3.Lines2d.AddBy2Points"
7039: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.01, 0.0, 0), Coordinate(profile3, 0.02, 0.01, 0.0, 1), Coordinate(profile3, 0.0, 0.01, 0.0, 0), Coordinate(profile3, 0.0, 0.01, 0.0, 1))
7040: stepName = "profile3.Lines2d.AddBy2Points"
7041: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.01, 0.0, 0), Coordinate(profile3, 0.0, 0.01, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
7042: stepName = "profile3.Relations2d.AddKeypoint"
7043: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
7044: stepName = "profile3.Relations2d.AddKeypoint"
7045: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
7046: stepName = "profile3.Relations2d.AddKeypoint"
7047: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
7048: stepName = "profile3.Relations2d.AddKeypoint"
7049: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
7050: stepName = "profile3.Relations2d.AddFix"
7051: profile3.Relations2d.AddFix(line4)
7052: stepName = "profile3.Relations2d.AddFix"
7053: profile3.Relations2d.AddFix(line6)
7054: stepName = "profile3.Dimensions.Constraint"
7055: profile3.Dimensions.Constraint = False
7056: stepName = "profile3.Dimensions.AddLength"
7057: dimension8 = profile3.Dimensions.AddLength(line4)
7058: stepName = "profile3.Dimensions.AddLength"
7059: dimension9 = profile3.Dimensions.AddLength(line5)
7060: stepName = "profile3.Lines2d.AddBy2Points"
7061: line10 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1), Coordinate(profile3, 0.05, 0.0, 0.0, 0), Coordinate(profile3, 0.05, 0.0, 0.0, 1))
7062: stepName = "profile3.Lines2d.AddBy2Points"
7063: line11 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.05, 0.0, 0.0, 0), Coordinate(profile3, 0.05, 0.0, 0.0, 1), Coordinate(profile3, 0.05, 0.01, 0.0, 0), Coordinate(profile3, 0.05, 0.01, 0.0, 1))
7064: stepName = "profile3.Lines2d.AddBy2Points"
7065: line12 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.05, 0.01, 0.0, 0), Coordinate(profile3, 0.05, 0.01, 0.0, 1), Coordinate(profile3, 0.03, 0.01, 0.0, 0), Coordinate(profile3, 0.03, 0.01, 0.0, 1))
7066: stepName = "profile3.Lines2d.AddBy2Points"
7067: line13 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.01, 0.0, 0), Coordinate(profile3, 0.03, 0.01, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1))
7068: stepName = "profile3.Relations2d.AddKeypoint"
7069: profile3.Relations2d.AddKeypoint(line10, 1, line11, 0)
7070: stepName = "profile3.Relations2d.AddKeypoint"
7071: profile3.Relations2d.AddKeypoint(line11, 1, line12, 0)
7072: stepName = "profile3.Relations2d.AddKeypoint"
7073: profile3.Relations2d.AddKeypoint(line12, 1, line13, 0)
7074: stepName = "profile3.Relations2d.AddKeypoint"
7075: profile3.Relations2d.AddKeypoint(line13, 1, line10, 0)
7076: stepName = "profile3.Relations2d.AddFix"
7077: profile3.Relations2d.AddFix(line10)
7078: stepName = "profile3.Relations2d.AddFix"
7079: profile3.Relations2d.AddFix(line12)
7080: stepName = "profile3.Dimensions.Constraint"
7081: profile3.Dimensions.Constraint = False
7082: stepName = "profile3.Dimensions.AddLength"
7083: dimension14 = profile3.Dimensions.AddLength(line10)
7084: stepName = "profile3.Dimensions.AddLength"
7085: dimension15 = profile3.Dimensions.AddLength(line11)
7086: stepName = "profile3.End"
7087: validation16 = profile3.[End](1)
7088: If CInt(validation16) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation16))
7089: stepName = "profile3.Visible"
7090: profile3.Visible = False
7091: stepName = "helpers.BodyVolume"
7092: volume17 = BodyVolume(doc)
7093: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
7094: array138 = TypedArray("Profile", New Object() {profile3})
7095: model = doc.Models.AddFiniteExtrudedProtrusion(1, array138, PlaneSide(plane1, 2, 2), 0.005)
7096: stepName = "helpers.CheckFeature"
7097: CheckFeature(doc, model, volume17, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
7098: stepName = "model.ExtrudedProtrusions.Item"
7099: feature18 = model.ExtrudedProtrusions.Item(1)
            Case "X01b"
7101: stepName = "helpers.BasePlane"
7102: plane1 = BasePlane(doc, "XY")
7103: stepName = "doc.ProfileSets.Add"
7104: ps2 = doc.ProfileSets.Add()
7105: stepName = "ps2.Profiles.Add"
7106: profile3 = ps2.Profiles.Add(plane1)
7107: stepName = "profile3.Lines2d.AddBy2Points"
7108: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1))
7109: stepName = "profile3.Lines2d.AddBy2Points"
7110: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1), Coordinate(profile3, 0.02, 0.01, 0.0, 0), Coordinate(profile3, 0.02, 0.01, 0.0, 1))
7111: stepName = "profile3.Lines2d.AddBy2Points"
7112: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.01, 0.0, 0), Coordinate(profile3, 0.02, 0.01, 0.0, 1), Coordinate(profile3, 0.0, 0.01, 0.0, 0), Coordinate(profile3, 0.0, 0.01, 0.0, 1))
7113: stepName = "profile3.Lines2d.AddBy2Points"
7114: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.01, 0.0, 0), Coordinate(profile3, 0.0, 0.01, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
7115: stepName = "profile3.Relations2d.AddKeypoint"
7116: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
7117: stepName = "profile3.Relations2d.AddKeypoint"
7118: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
7119: stepName = "profile3.Relations2d.AddKeypoint"
7120: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
7121: stepName = "profile3.Relations2d.AddKeypoint"
7122: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
7123: stepName = "profile3.Relations2d.AddFix"
7124: profile3.Relations2d.AddFix(line4)
7125: stepName = "profile3.Relations2d.AddFix"
7126: profile3.Relations2d.AddFix(line6)
7127: stepName = "profile3.Dimensions.Constraint"
7128: profile3.Dimensions.Constraint = False
7129: stepName = "profile3.Dimensions.AddLength"
7130: dimension8 = profile3.Dimensions.AddLength(line4)
7131: stepName = "profile3.Dimensions.AddLength"
7132: dimension9 = profile3.Dimensions.AddLength(line5)
7133: stepName = "profile3.Lines2d.AddBy2Points"
7134: line10 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1), Coordinate(profile3, 0.05, 0.0, 0.0, 0), Coordinate(profile3, 0.05, 0.0, 0.0, 1))
7135: stepName = "profile3.Lines2d.AddBy2Points"
7136: line11 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.05, 0.0, 0.0, 0), Coordinate(profile3, 0.05, 0.0, 0.0, 1), Coordinate(profile3, 0.05, 0.01, 0.0, 0), Coordinate(profile3, 0.05, 0.01, 0.0, 1))
7137: stepName = "profile3.Lines2d.AddBy2Points"
7138: line12 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.05, 0.01, 0.0, 0), Coordinate(profile3, 0.05, 0.01, 0.0, 1), Coordinate(profile3, 0.03, 0.01, 0.0, 0), Coordinate(profile3, 0.03, 0.01, 0.0, 1))
7139: stepName = "profile3.Lines2d.AddBy2Points"
7140: line13 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.01, 0.0, 0), Coordinate(profile3, 0.03, 0.01, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1))
7141: stepName = "profile3.Relations2d.AddKeypoint"
7142: profile3.Relations2d.AddKeypoint(line10, 1, line11, 0)
7143: stepName = "profile3.Relations2d.AddKeypoint"
7144: profile3.Relations2d.AddKeypoint(line11, 1, line12, 0)
7145: stepName = "profile3.Relations2d.AddKeypoint"
7146: profile3.Relations2d.AddKeypoint(line12, 1, line13, 0)
7147: stepName = "profile3.Relations2d.AddKeypoint"
7148: profile3.Relations2d.AddKeypoint(line13, 1, line10, 0)
7149: stepName = "profile3.Relations2d.AddFix"
7150: profile3.Relations2d.AddFix(line10)
7151: stepName = "profile3.Relations2d.AddFix"
7152: profile3.Relations2d.AddFix(line12)
7153: stepName = "profile3.Dimensions.Constraint"
7154: profile3.Dimensions.Constraint = False
7155: stepName = "profile3.Dimensions.AddLength"
7156: dimension14 = profile3.Dimensions.AddLength(line10)
7157: stepName = "profile3.Dimensions.AddLength"
7158: dimension15 = profile3.Dimensions.AddLength(line11)
7159: stepName = "profile3.End"
7160: validation16 = profile3.[End](1)
7161: If CInt(validation16) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation16))
7162: stepName = "profile3.Visible"
7163: profile3.Visible = False
7164: stepName = "helpers.BodyVolume"
7165: volume17 = BodyVolume(doc)
7166: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
7167: array139 = TypedArray("Profile", New Object() {profile3})
7168: model = doc.Models.AddFiniteExtrudedProtrusion(1, array139, PlaneSide(plane1, 2, 2), 0.005)
7169: stepName = "helpers.CheckFeature"
7170: CheckFeature(doc, model, volume17, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
7171: stepName = "model.ExtrudedProtrusions.Item"
7172: feature18 = model.ExtrudedProtrusions.Item(1)
            Case "X02a"
7174: stepName = "helpers.BasePlane"
7175: plane1 = BasePlane(doc, "XY")
7176: stepName = "doc.ProfileSets.Add"
7177: ps2 = doc.ProfileSets.Add()
7178: stepName = "ps2.Profiles.Add"
7179: profile3 = ps2.Profiles.Add(plane1)
7180: stepName = "profile3.Lines2d.AddBy2Points"
7181: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.02, -0.015, 0.0, 0), Coordinate(profile3, -0.02, -0.015, 0.0, 1), Coordinate(profile3, 0.02, -0.015, 0.0, 0), Coordinate(profile3, 0.02, -0.015, 0.0, 1))
7182: stepName = "profile3.Lines2d.AddBy2Points"
7183: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, -0.015, 0.0, 0), Coordinate(profile3, 0.02, -0.015, 0.0, 1), Coordinate(profile3, 0.02, 0.015, 0.0, 0), Coordinate(profile3, 0.02, 0.015, 0.0, 1))
7184: stepName = "profile3.Lines2d.AddBy2Points"
7185: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.015, 0.0, 0), Coordinate(profile3, 0.02, 0.015, 0.0, 1), Coordinate(profile3, -0.02, 0.015, 0.0, 0), Coordinate(profile3, -0.02, 0.015, 0.0, 1))
7186: stepName = "profile3.Lines2d.AddBy2Points"
7187: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.02, 0.015, 0.0, 0), Coordinate(profile3, -0.02, 0.015, 0.0, 1), Coordinate(profile3, -0.02, -0.015, 0.0, 0), Coordinate(profile3, -0.02, -0.015, 0.0, 1))
7188: stepName = "profile3.Relations2d.AddKeypoint"
7189: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
7190: stepName = "profile3.Relations2d.AddKeypoint"
7191: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
7192: stepName = "profile3.Relations2d.AddKeypoint"
7193: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
7194: stepName = "profile3.Relations2d.AddKeypoint"
7195: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
7196: stepName = "profile3.Relations2d.AddFix"
7197: profile3.Relations2d.AddFix(line4)
7198: stepName = "profile3.Relations2d.AddFix"
7199: profile3.Relations2d.AddFix(line6)
7200: stepName = "profile3.Dimensions.Constraint"
7201: profile3.Dimensions.Constraint = False
7202: stepName = "profile3.Dimensions.AddLength"
7203: dimension8 = profile3.Dimensions.AddLength(line4)
7204: stepName = "profile3.Dimensions.AddLength"
7205: dimension9 = profile3.Dimensions.AddLength(line5)
7206: stepName = "profile3.Circles2d.AddByCenterRadius"
7207: circle10 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), 0.005)
7208: stepName = "profile3.Relations2d.AddFix"
7209: profile3.Relations2d.AddFix(circle10)
7210: stepName = "profile3.Dimensions.Constraint"
7211: profile3.Dimensions.Constraint = False
7212: stepName = "profile3.Dimensions.AddCircularDiameter"
7213: dimension11 = profile3.Dimensions.AddCircularDiameter(circle10)
7214: stepName = "profile3.End"
7215: validation12 = profile3.[End](1)
7216: If CInt(validation12) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation12))
7217: stepName = "profile3.Visible"
7218: profile3.Visible = False
7219: stepName = "helpers.BodyVolume"
7220: volume13 = BodyVolume(doc)
7221: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
7222: array140 = TypedArray("Profile", New Object() {profile3})
7223: model = doc.Models.AddFiniteExtrudedProtrusion(1, array140, PlaneSide(plane1, 2, 2), 0.005)
7224: stepName = "helpers.CheckFeature"
7225: CheckFeature(doc, model, volume13, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
7226: stepName = "model.ExtrudedProtrusions.Item"
7227: feature14 = model.ExtrudedProtrusions.Item(1)
            Case "X06a"
7229: stepName = "helpers.BasePlane"
7230: plane1 = BasePlane(doc, "XY")
7231: stepName = "doc.ProfileSets.Add"
7232: ps2 = doc.ProfileSets.Add()
7233: stepName = "ps2.Profiles.Add"
7234: profile3 = ps2.Profiles.Add(plane1)
7235: stepName = "profile3.Lines2d.AddBy2Points"
7236: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.0, 0.0, 0), Coordinate(profile3, -0.01, 0.0, 0.0, 1), Coordinate(profile3, 0.01, 0.0, 0.0, 0), Coordinate(profile3, 0.01, 0.0, 0.0, 1))
7237: stepName = "profile3.Dimensions.Constraint"
7238: profile3.Dimensions.Constraint = False
7239: stepName = "profile3.Dimensions.AddLength"
7240: dimension5 = profile3.Dimensions.AddLength(line4)
7241: stepName = "profile3.Arcs2d.AddByCenterStartEnd"
7242: arc6 = profile3.Arcs2d.AddByCenterStartEnd(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.01, 0.0, 0.0, 0), Coordinate(profile3, 0.01, 0.0, 0.0, 1), Coordinate(profile3, -0.01, 0.0, 0.0, 0), Coordinate(profile3, -0.01, 0.0, 0.0, 1))
7243: stepName = "profile3.Dimensions.Constraint"
7244: profile3.Dimensions.Constraint = False
7245: stepName = "profile3.Dimensions.AddCircularDiameter"
7246: dimension7 = profile3.Dimensions.AddCircularDiameter(arc6)
7247: stepName = "profile3.Relations2d.AddKeypoint"
7248: profile3.Relations2d.AddKeypoint(line4, 1, arc6, 1)
7249: stepName = "profile3.Relations2d.AddFix"
7250: profile3.Relations2d.AddFix(line4)
7251: stepName = "profile3.End"
7252: validation8 = profile3.[End](12)
7253: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
7254: stepName = "profile3.Visible"
7255: profile3.Visible = False
7256: stepName = "helpers.BodyVolume"
7257: volume9 = BodyVolume(doc)
7258: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
7259: array141 = TypedArray("Profile", New Object() {profile3})
7260: model = doc.Models.AddFiniteExtrudedProtrusion(1, array141, PlaneSide(plane1, 2, 2), 0.005)
7261: stepName = "helpers.CheckFeature"
7262: CheckFeature(doc, model, volume9, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
7263: stepName = "model.ExtrudedProtrusions.Item"
7264: feature10 = model.ExtrudedProtrusions.Item(1)
            Case "X06b"
7266: stepName = "helpers.BasePlane"
7267: plane1 = BasePlane(doc, "XY")
7268: stepName = "doc.ProfileSets.Add"
7269: ps2 = doc.ProfileSets.Add()
7270: stepName = "ps2.Profiles.Add"
7271: profile3 = ps2.Profiles.Add(plane1)
7272: stepName = "profile3.Lines2d.AddBy2Points"
7273: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.0, 0.0, 0), Coordinate(profile3, -0.01, 0.0, 0.0, 1), Coordinate(profile3, 0.01, 0.0, 0.0, 0), Coordinate(profile3, 0.01, 0.0, 0.0, 1))
7274: stepName = "profile3.Dimensions.Constraint"
7275: profile3.Dimensions.Constraint = False
7276: stepName = "profile3.Dimensions.AddLength"
7277: dimension5 = profile3.Dimensions.AddLength(line4)
7278: stepName = "profile3.Arcs2d.AddByCenterStartEnd"
7279: arc6 = profile3.Arcs2d.AddByCenterStartEnd(Coordinate(profile3, -0.0, -0.0, 0.0, 0), Coordinate(profile3, -0.0, -0.0, 0.0, 1), Coordinate(profile3, 0.01, 0.0, 0.0, 0), Coordinate(profile3, 0.01, 0.0, 0.0, 1), Coordinate(profile3, -0.01, 0.0, 0.0, 0), Coordinate(profile3, -0.01, 0.0, 0.0, 1))
7280: stepName = "profile3.Dimensions.Constraint"
7281: profile3.Dimensions.Constraint = False
7282: stepName = "profile3.Dimensions.AddCircularDiameter"
7283: dimension7 = profile3.Dimensions.AddCircularDiameter(arc6)
7284: stepName = "profile3.Relations2d.AddKeypoint"
7285: profile3.Relations2d.AddKeypoint(line4, 1, arc6, 1)
7286: stepName = "profile3.Relations2d.AddFix"
7287: profile3.Relations2d.AddFix(line4)
7288: stepName = "profile3.End"
7289: validation8 = profile3.[End](12)
7290: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
7291: stepName = "profile3.Visible"
7292: profile3.Visible = False
7293: stepName = "helpers.BodyVolume"
7294: volume9 = BodyVolume(doc)
7295: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
7296: array142 = TypedArray("Profile", New Object() {profile3})
7297: model = doc.Models.AddFiniteExtrudedProtrusion(1, array142, PlaneSide(plane1, 2, 2), 0.005)
7298: stepName = "helpers.CheckFeature"
7299: CheckFeature(doc, model, volume9, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
7300: stepName = "model.ExtrudedProtrusions.Item"
7301: feature10 = model.ExtrudedProtrusions.Item(1)
            Case "X06c"
7303: stepName = "helpers.BasePlane"
7304: plane1 = BasePlane(doc, "XY")
7305: stepName = "doc.ProfileSets.Add"
7306: ps2 = doc.ProfileSets.Add()
7307: stepName = "ps2.Profiles.Add"
7308: profile3 = ps2.Profiles.Add(plane1)
7309: stepName = "profile3.Lines2d.AddBy2Points"
7310: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.005, 0.0, 0), Coordinate(profile3, -0.01, -0.005, 0.0, 1), Coordinate(profile3, 0.01, -0.005, 0.0, 0), Coordinate(profile3, 0.01, -0.005, 0.0, 1))
7311: stepName = "profile3.Dimensions.Constraint"
7312: profile3.Dimensions.Constraint = False
7313: stepName = "profile3.Dimensions.AddLength"
7314: dimension5 = profile3.Dimensions.AddLength(line4)
7315: stepName = "profile3.Arcs2d.AddByCenterStartEnd"
7316: arc6 = profile3.Arcs2d.AddByCenterStartEnd(Coordinate(profile3, 0.01, 0.0, 0.0, 0), Coordinate(profile3, 0.01, 0.0, 0.0, 1), Coordinate(profile3, 0.01, -0.005, 0.0, 0), Coordinate(profile3, 0.01, -0.005, 0.0, 1), Coordinate(profile3, 0.01, 0.005, 0.0, 0), Coordinate(profile3, 0.01, 0.005, 0.0, 1))
7317: stepName = "profile3.Dimensions.Constraint"
7318: profile3.Dimensions.Constraint = False
7319: stepName = "profile3.Dimensions.AddCircularDiameter"
7320: dimension7 = profile3.Dimensions.AddCircularDiameter(arc6)
7321: stepName = "profile3.Lines2d.AddBy2Points"
7322: line8 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.005, 0.0, 0), Coordinate(profile3, 0.01, 0.005, 0.0, 1), Coordinate(profile3, -0.01, 0.005, 0.0, 0), Coordinate(profile3, -0.01, 0.005, 0.0, 1))
7323: stepName = "profile3.Dimensions.Constraint"
7324: profile3.Dimensions.Constraint = False
7325: stepName = "profile3.Dimensions.AddLength"
7326: dimension9 = profile3.Dimensions.AddLength(line8)
7327: stepName = "profile3.Arcs2d.AddByCenterStartEnd"
7328: arc10 = profile3.Arcs2d.AddByCenterStartEnd(Coordinate(profile3, -0.01, 0.0, 0.0, 0), Coordinate(profile3, -0.01, 0.0, 0.0, 1), Coordinate(profile3, -0.01, 0.005, 0.0, 0), Coordinate(profile3, -0.01, 0.005, 0.0, 1), Coordinate(profile3, -0.01, -0.005, 0.0, 0), Coordinate(profile3, -0.01, -0.005, 0.0, 1))
7329: stepName = "profile3.Dimensions.Constraint"
7330: profile3.Dimensions.Constraint = False
7331: stepName = "profile3.Dimensions.AddCircularDiameter"
7332: dimension11 = profile3.Dimensions.AddCircularDiameter(arc10)
7333: stepName = "profile3.Relations2d.AddKeypoint"
7334: profile3.Relations2d.AddKeypoint(line4, 1, arc6, 1)
7335: stepName = "profile3.Relations2d.AddKeypoint"
7336: profile3.Relations2d.AddKeypoint(arc6, 2, line8, 0)
7337: stepName = "profile3.Relations2d.AddKeypoint"
7338: profile3.Relations2d.AddKeypoint(line8, 1, arc10, 1)
7339: stepName = "profile3.Relations2d.AddFix"
7340: profile3.Relations2d.AddFix(line4)
7341: stepName = "profile3.End"
7342: validation12 = profile3.[End](12)
7343: If CInt(validation12) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation12))
7344: stepName = "profile3.Visible"
7345: profile3.Visible = False
7346: stepName = "helpers.BodyVolume"
7347: volume13 = BodyVolume(doc)
7348: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
7349: array143 = TypedArray("Profile", New Object() {profile3})
7350: model = doc.Models.AddFiniteExtrudedProtrusion(1, array143, PlaneSide(plane1, 2, 2), 0.005)
7351: stepName = "helpers.CheckFeature"
7352: CheckFeature(doc, model, volume13, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
7353: stepName = "model.ExtrudedProtrusions.Item"
7354: feature14 = model.ExtrudedProtrusions.Item(1)
            Case "X07a"
7356: stepName = "helpers.BasePlane"
7357: plane1 = BasePlane(doc, "XY")
7358: stepName = "doc.ProfileSets.Add"
7359: ps2 = doc.ProfileSets.Add()
7360: stepName = "ps2.Profiles.Add"
7361: profile3 = ps2.Profiles.Add(plane1)
7362: stepName = "profile3.Lines2d.AddBy2Points"
7363: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
7364: stepName = "profile3.Lines2d.AddBy2Points"
7365: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
7366: stepName = "profile3.Lines2d.AddBy2Points"
7367: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
7368: stepName = "profile3.Lines2d.AddBy2Points"
7369: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
7370: stepName = "profile3.Relations2d.AddKeypoint"
7371: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
7372: stepName = "profile3.Relations2d.AddKeypoint"
7373: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
7374: stepName = "profile3.Relations2d.AddKeypoint"
7375: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
7376: stepName = "profile3.Relations2d.AddKeypoint"
7377: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
7378: stepName = "profile3.Relations2d.AddFix"
7379: profile3.Relations2d.AddFix(line4)
7380: stepName = "profile3.Relations2d.AddFix"
7381: profile3.Relations2d.AddFix(line6)
7382: stepName = "profile3.Dimensions.Constraint"
7383: profile3.Dimensions.Constraint = False
7384: stepName = "profile3.Dimensions.AddLength"
7385: dimension8 = profile3.Dimensions.AddLength(line4)
7386: stepName = "profile3.Dimensions.AddLength"
7387: dimension9 = profile3.Dimensions.AddLength(line5)
7388: stepName = "profile3.Lines2d.AddBy2Points"
7389: line10 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
7390: stepName = "line10.Construction"
7391: line10.Construction = True
7392: stepName = "profile3.Relations2d.AddFix"
7393: profile3.Relations2d.AddFix(line10)
7394: stepName = "profile3.Lines2d.AddBy2Points"
7395: line11 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
7396: stepName = "line11.Construction"
7397: line11.Construction = True
7398: stepName = "profile3.Relations2d.AddFix"
7399: profile3.Relations2d.AddFix(line11)
7400: stepName = "profile3.End"
7401: validation12 = profile3.[End](1)
7402: If CInt(validation12) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation12))
7403: stepName = "profile3.Visible"
7404: profile3.Visible = False
7405: stepName = "helpers.BodyVolume"
7406: volume13 = BodyVolume(doc)
7407: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
7408: array144 = TypedArray("Profile", New Object() {profile3})
7409: model = doc.Models.AddFiniteExtrudedProtrusion(1, array144, PlaneSide(plane1, 2, 2), 0.01)
7410: stepName = "helpers.CheckFeature"
7411: CheckFeature(doc, model, volume13, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
7412: stepName = "model.ExtrudedProtrusions.Item"
7413: feature14 = model.ExtrudedProtrusions.Item(1)
            Case "X08a"
7415: stepName = "helpers.BasePlane"
7416: plane1 = BasePlane(doc, "XY")
7417: stepName = "doc.ProfileSets.Add"
7418: ps2 = doc.ProfileSets.Add()
7419: stepName = "ps2.Profiles.Add"
7420: profile3 = ps2.Profiles.Add(plane1)
7421: stepName = "profile3.Lines2d.AddBy2Points"
7422: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
7423: stepName = "profile3.Dimensions.Constraint"
7424: profile3.Dimensions.Constraint = False
7425: stepName = "profile3.Dimensions.AddLength"
7426: dimension5 = profile3.Dimensions.AddLength(line4)
7427: stepName = "profile3.Lines2d.AddBy2Points"
7428: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.012, 0.0, 0), Coordinate(profile3, 0.01, 0.012, 0.0, 1))
7429: stepName = "profile3.Dimensions.Constraint"
7430: profile3.Dimensions.Constraint = False
7431: stepName = "profile3.Dimensions.AddLength"
7432: dimension7 = profile3.Dimensions.AddLength(line6)
7433: stepName = "profile3.Arcs2d.AddByCenterStartEnd"
7434: arc8 = profile3.Arcs2d.AddByCenterStartEnd(Coordinate(profile3, 0.007, 0.012, 0.0, 0), Coordinate(profile3, 0.007, 0.012, 0.0, 1), Coordinate(profile3, 0.01, 0.012, 0.0, 0), Coordinate(profile3, 0.01, 0.012, 0.0, 1), Coordinate(profile3, 0.007, 0.015, 0.0, 0), Coordinate(profile3, 0.007, 0.015, 0.0, 1))
7435: stepName = "profile3.Dimensions.Constraint"
7436: profile3.Dimensions.Constraint = False
7437: stepName = "profile3.Dimensions.AddCircularDiameter"
7438: dimension9 = profile3.Dimensions.AddCircularDiameter(arc8)
7439: stepName = "profile3.Lines2d.AddBy2Points"
7440: line10 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.007, 0.015, 0.0, 0), Coordinate(profile3, 0.007, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
7441: stepName = "profile3.Dimensions.Constraint"
7442: profile3.Dimensions.Constraint = False
7443: stepName = "profile3.Dimensions.AddLength"
7444: dimension11 = profile3.Dimensions.AddLength(line10)
7445: stepName = "profile3.Lines2d.AddBy2Points"
7446: line12 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
7447: stepName = "profile3.Dimensions.Constraint"
7448: profile3.Dimensions.Constraint = False
7449: stepName = "profile3.Dimensions.AddLength"
7450: dimension13 = profile3.Dimensions.AddLength(line12)
7451: stepName = "profile3.Relations2d.AddKeypoint"
7452: profile3.Relations2d.AddKeypoint(line4, 1, line6, 0)
7453: stepName = "profile3.Relations2d.AddKeypoint"
7454: profile3.Relations2d.AddKeypoint(line6, 1, arc8, 1)
7455: stepName = "profile3.Relations2d.AddKeypoint"
7456: profile3.Relations2d.AddKeypoint(arc8, 2, line10, 0)
7457: stepName = "profile3.Relations2d.AddKeypoint"
7458: profile3.Relations2d.AddKeypoint(line10, 1, line12, 0)
7459: stepName = "profile3.Relations2d.AddFix"
7460: profile3.Relations2d.AddFix(line4)
7461: stepName = "profile3.End"
7462: validation14 = profile3.[End](12)
7463: If CInt(validation14) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation14))
7464: stepName = "profile3.Visible"
7465: profile3.Visible = False
7466: stepName = "helpers.BodyVolume"
7467: volume15 = BodyVolume(doc)
7468: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
7469: array145 = TypedArray("Profile", New Object() {profile3})
7470: model = doc.Models.AddFiniteExtrudedProtrusion(1, array145, PlaneSide(plane1, 2, 2), 0.01)
7471: stepName = "helpers.CheckFeature"
7472: CheckFeature(doc, model, volume15, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
7473: stepName = "model.ExtrudedProtrusions.Item"
7474: feature16 = model.ExtrudedProtrusions.Item(1)
            Case "X08b"
7476: stepName = "helpers.BasePlane"
7477: plane1 = BasePlane(doc, "XY")
7478: stepName = "doc.ProfileSets.Add"
7479: ps2 = doc.ProfileSets.Add()
7480: stepName = "ps2.Profiles.Add"
7481: profile3 = ps2.Profiles.Add(plane1)
7482: stepName = "profile3.Lines2d.AddBy2Points"
7483: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
7484: stepName = "profile3.Dimensions.Constraint"
7485: profile3.Dimensions.Constraint = False
7486: stepName = "profile3.Dimensions.AddLength"
7487: dimension5 = profile3.Dimensions.AddLength(line4)
7488: stepName = "profile3.Lines2d.AddBy2Points"
7489: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.01, 0.0, 0), Coordinate(profile3, 0.01, 0.01, 0.0, 1))
7490: stepName = "profile3.Dimensions.Constraint"
7491: profile3.Dimensions.Constraint = False
7492: stepName = "profile3.Dimensions.AddLength"
7493: dimension7 = profile3.Dimensions.AddLength(line6)
7494: stepName = "profile3.Arcs2d.AddByCenterStartEnd"
7495: arc8 = profile3.Arcs2d.AddByCenterStartEnd(Coordinate(profile3, 0.005, 0.01, 0.0, 0), Coordinate(profile3, 0.005, 0.01, 0.0, 1), Coordinate(profile3, 0.01, 0.01, 0.0, 0), Coordinate(profile3, 0.01, 0.01, 0.0, 1), Coordinate(profile3, 0.005, 0.015, 0.0, 0), Coordinate(profile3, 0.005, 0.015, 0.0, 1))
7496: stepName = "profile3.Dimensions.Constraint"
7497: profile3.Dimensions.Constraint = False
7498: stepName = "profile3.Dimensions.AddCircularDiameter"
7499: dimension9 = profile3.Dimensions.AddCircularDiameter(arc8)
7500: stepName = "profile3.Lines2d.AddBy2Points"
7501: line10 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.005, 0.015, 0.0, 0), Coordinate(profile3, 0.005, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
7502: stepName = "profile3.Dimensions.Constraint"
7503: profile3.Dimensions.Constraint = False
7504: stepName = "profile3.Dimensions.AddLength"
7505: dimension11 = profile3.Dimensions.AddLength(line10)
7506: stepName = "profile3.Lines2d.AddBy2Points"
7507: line12 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
7508: stepName = "profile3.Dimensions.Constraint"
7509: profile3.Dimensions.Constraint = False
7510: stepName = "profile3.Dimensions.AddLength"
7511: dimension13 = profile3.Dimensions.AddLength(line12)
7512: stepName = "profile3.Relations2d.AddKeypoint"
7513: profile3.Relations2d.AddKeypoint(line4, 1, line6, 0)
7514: stepName = "profile3.Relations2d.AddKeypoint"
7515: profile3.Relations2d.AddKeypoint(line6, 1, arc8, 1)
7516: stepName = "profile3.Relations2d.AddKeypoint"
7517: profile3.Relations2d.AddKeypoint(arc8, 2, line10, 0)
7518: stepName = "profile3.Relations2d.AddKeypoint"
7519: profile3.Relations2d.AddKeypoint(line10, 1, line12, 0)
7520: stepName = "profile3.Relations2d.AddFix"
7521: profile3.Relations2d.AddFix(line4)
7522: stepName = "profile3.End"
7523: validation14 = profile3.[End](12)
7524: If CInt(validation14) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation14))
7525: stepName = "profile3.Visible"
7526: profile3.Visible = False
7527: stepName = "helpers.BodyVolume"
7528: volume15 = BodyVolume(doc)
7529: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
7530: array146 = TypedArray("Profile", New Object() {profile3})
7531: model = doc.Models.AddFiniteExtrudedProtrusion(1, array146, PlaneSide(plane1, 2, 2), 0.01)
7532: stepName = "helpers.CheckFeature"
7533: CheckFeature(doc, model, volume15, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
7534: stepName = "model.ExtrudedProtrusions.Item"
7535: feature16 = model.ExtrudedProtrusions.Item(1)
            Case "X11a"
7537: stepName = "helpers.BasePlane"
7538: plane1 = BasePlane(doc, "XY")
7539: stepName = "doc.ProfileSets.Add"
7540: ps2 = doc.ProfileSets.Add()
7541: stepName = "ps2.Profiles.Add"
7542: profile3 = ps2.Profiles.Add(plane1)
7543: stepName = "profile3.Lines2d.AddBy2Points"
7544: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.0, 0.0, 0), Coordinate(profile3, -0.01, 0.0, 0.0, 1), Coordinate(profile3, 0.01, 0.0, 0.0, 0), Coordinate(profile3, 0.01, 0.0, 0.0, 1))
7545: stepName = "profile3.Dimensions.Constraint"
7546: profile3.Dimensions.Constraint = False
7547: stepName = "profile3.Dimensions.AddLength"
7548: dimension5 = profile3.Dimensions.AddLength(line4)
7549: stepName = "profile3.Arcs2d.AddByCenterStartEnd"
7550: arc6 = profile3.Arcs2d.AddByCenterStartEnd(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.01, 0.0, 0.0, 0), Coordinate(profile3, 0.01, 0.0, 0.0, 1), Coordinate(profile3, -0.01, 0.0, 0.0, 0), Coordinate(profile3, -0.01, 0.0, 0.0, 1))
7551: stepName = "profile3.Dimensions.Constraint"
7552: profile3.Dimensions.Constraint = False
7553: stepName = "profile3.Dimensions.AddCircularDiameter"
7554: dimension7 = profile3.Dimensions.AddCircularDiameter(arc6)
7555: stepName = "profile3.Relations2d.AddKeypoint"
7556: profile3.Relations2d.AddKeypoint(line4, 1, arc6, 1)
7557: stepName = "profile3.Relations2d.AddFix"
7558: profile3.Relations2d.AddFix(line4)
7559: stepName = "profile3.End"
7560: validation8 = profile3.[End](12)
7561: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
7562: stepName = "profile3.Visible"
7563: profile3.Visible = False
7564: stepName = "helpers.BodyVolume"
7565: volume9 = BodyVolume(doc)
7566: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
7567: array147 = TypedArray("Profile", New Object() {profile3})
7568: model = doc.Models.AddFiniteExtrudedProtrusion(1, array147, PlaneSide(plane1, 2, 2), 0.03)
7569: stepName = "helpers.CheckFeature"
7570: CheckFeature(doc, model, volume9, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
7571: stepName = "model.ExtrudedProtrusions.Item"
7572: feature10 = model.ExtrudedProtrusions.Item(1)
7573: stepName = "helpers.BasePlane"
7574: plane11 = BasePlane(doc, "XZ")
7575: stepName = "doc.RefPlanes.AddParallelByDistance"
7576: plane12 = doc.RefPlanes.AddParallelByDistance(plane11, 0.03, PlaneSide(plane11, 1, 2))
7577: stepName = "doc.ProfileSets.Add"
7578: ps13 = doc.ProfileSets.Add()
7579: stepName = "ps13.Profiles.Add"
7580: profile14 = ps13.Profiles.Add(plane12)
7581: stepName = "profile14.Lines2d.AddBy2Points"
7582: line15 = profile14.Lines2d.AddBy2Points(Coordinate(profile14, -0.003, 0.03, 0.012, 0), Coordinate(profile14, -0.003, 0.03, 0.012, 1), Coordinate(profile14, 0.003, 0.03, 0.012, 0), Coordinate(profile14, 0.003, 0.03, 0.012, 1))
7583: stepName = "profile14.Lines2d.AddBy2Points"
7584: line16 = profile14.Lines2d.AddBy2Points(Coordinate(profile14, 0.003, 0.03, 0.012, 0), Coordinate(profile14, 0.003, 0.03, 0.012, 1), Coordinate(profile14, 0.003, 0.03, 0.018, 0), Coordinate(profile14, 0.003, 0.03, 0.018, 1))
7585: stepName = "profile14.Lines2d.AddBy2Points"
7586: line17 = profile14.Lines2d.AddBy2Points(Coordinate(profile14, 0.003, 0.03, 0.018, 0), Coordinate(profile14, 0.003, 0.03, 0.018, 1), Coordinate(profile14, -0.003, 0.03, 0.018, 0), Coordinate(profile14, -0.003, 0.03, 0.018, 1))
7587: stepName = "profile14.Lines2d.AddBy2Points"
7588: line18 = profile14.Lines2d.AddBy2Points(Coordinate(profile14, -0.003, 0.03, 0.018, 0), Coordinate(profile14, -0.003, 0.03, 0.018, 1), Coordinate(profile14, -0.003, 0.03, 0.012, 0), Coordinate(profile14, -0.003, 0.03, 0.012, 1))
7589: stepName = "profile14.Relations2d.AddKeypoint"
7590: profile14.Relations2d.AddKeypoint(line15, 1, line16, 0)
7591: stepName = "profile14.Relations2d.AddKeypoint"
7592: profile14.Relations2d.AddKeypoint(line16, 1, line17, 0)
7593: stepName = "profile14.Relations2d.AddKeypoint"
7594: profile14.Relations2d.AddKeypoint(line17, 1, line18, 0)
7595: stepName = "profile14.Relations2d.AddKeypoint"
7596: profile14.Relations2d.AddKeypoint(line18, 1, line15, 0)
7597: stepName = "profile14.Relations2d.AddFix"
7598: profile14.Relations2d.AddFix(line15)
7599: stepName = "profile14.Relations2d.AddFix"
7600: profile14.Relations2d.AddFix(line17)
7601: stepName = "profile14.Dimensions.Constraint"
7602: profile14.Dimensions.Constraint = False
7603: stepName = "profile14.Dimensions.AddLength"
7604: dimension19 = profile14.Dimensions.AddLength(line15)
7605: stepName = "profile14.Dimensions.AddLength"
7606: dimension20 = profile14.Dimensions.AddLength(line16)
7607: stepName = "profile14.End"
7608: validation21 = profile14.[End](12)
7609: If CInt(validation21) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation21))
7610: stepName = "profile14.Visible"
7611: profile14.Visible = False
7612: stepName = "helpers.FaceAt"
7613: face23 = FaceAt(model, 0.0, 0.01, 0.015, 0, 1, 0)
7614: stepName = "helpers.BodyVolume"
7615: volume24 = BodyVolume(doc)
7616: stepName = "model.ExtrudedProtrusions.AddFromTo"
7617: feature22 = model.ExtrudedProtrusions.AddFromTo(profile14, 1, plane12, face23)
7618: stepName = "helpers.CheckFeature"
7619: CheckFeature(doc, feature22, volume24, "add", "model.ExtrudedProtrusions.AddFromTo", False)
            Case "X11b"
7621: stepName = "helpers.BasePlane"
7622: plane1 = BasePlane(doc, "XY")
7623: stepName = "doc.ProfileSets.Add"
7624: ps2 = doc.ProfileSets.Add()
7625: stepName = "ps2.Profiles.Add"
7626: profile3 = ps2.Profiles.Add(plane1)
7627: stepName = "profile3.Lines2d.AddBy2Points"
7628: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.0, 0.0, 0), Coordinate(profile3, -0.01, 0.0, 0.0, 1), Coordinate(profile3, 0.01, 0.0, 0.0, 0), Coordinate(profile3, 0.01, 0.0, 0.0, 1))
7629: stepName = "profile3.Dimensions.Constraint"
7630: profile3.Dimensions.Constraint = False
7631: stepName = "profile3.Dimensions.AddLength"
7632: dimension5 = profile3.Dimensions.AddLength(line4)
7633: stepName = "profile3.Arcs2d.AddByCenterStartEnd"
7634: arc6 = profile3.Arcs2d.AddByCenterStartEnd(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.01, 0.0, 0.0, 0), Coordinate(profile3, 0.01, 0.0, 0.0, 1), Coordinate(profile3, -0.01, 0.0, 0.0, 0), Coordinate(profile3, -0.01, 0.0, 0.0, 1))
7635: stepName = "profile3.Dimensions.Constraint"
7636: profile3.Dimensions.Constraint = False
7637: stepName = "profile3.Dimensions.AddCircularDiameter"
7638: dimension7 = profile3.Dimensions.AddCircularDiameter(arc6)
7639: stepName = "profile3.Relations2d.AddKeypoint"
7640: profile3.Relations2d.AddKeypoint(line4, 1, arc6, 1)
7641: stepName = "profile3.Relations2d.AddFix"
7642: profile3.Relations2d.AddFix(line4)
7643: stepName = "profile3.End"
7644: validation8 = profile3.[End](12)
7645: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
7646: stepName = "profile3.Visible"
7647: profile3.Visible = False
7648: stepName = "helpers.BodyVolume"
7649: volume9 = BodyVolume(doc)
7650: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
7651: array148 = TypedArray("Profile", New Object() {profile3})
7652: model = doc.Models.AddFiniteExtrudedProtrusion(1, array148, PlaneSide(plane1, 2, 2), 0.03)
7653: stepName = "helpers.CheckFeature"
7654: CheckFeature(doc, model, volume9, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
7655: stepName = "model.ExtrudedProtrusions.Item"
7656: feature10 = model.ExtrudedProtrusions.Item(1)
7657: stepName = "helpers.BasePlane"
7658: plane11 = BasePlane(doc, "XZ")
7659: stepName = "doc.RefPlanes.AddParallelByDistance"
7660: plane12 = doc.RefPlanes.AddParallelByDistance(plane11, 0.03, PlaneSide(plane11, 1, 2))
7661: stepName = "doc.ProfileSets.Add"
7662: ps13 = doc.ProfileSets.Add()
7663: stepName = "ps13.Profiles.Add"
7664: profile14 = ps13.Profiles.Add(plane12)
7665: stepName = "profile14.Lines2d.AddBy2Points"
7666: line15 = profile14.Lines2d.AddBy2Points(Coordinate(profile14, -0.003, 0.03, 0.012, 0), Coordinate(profile14, -0.003, 0.03, 0.012, 1), Coordinate(profile14, 0.003, 0.03, 0.012, 0), Coordinate(profile14, 0.003, 0.03, 0.012, 1))
7667: stepName = "profile14.Lines2d.AddBy2Points"
7668: line16 = profile14.Lines2d.AddBy2Points(Coordinate(profile14, 0.003, 0.03, 0.012, 0), Coordinate(profile14, 0.003, 0.03, 0.012, 1), Coordinate(profile14, 0.003, 0.03, 0.018, 0), Coordinate(profile14, 0.003, 0.03, 0.018, 1))
7669: stepName = "profile14.Lines2d.AddBy2Points"
7670: line17 = profile14.Lines2d.AddBy2Points(Coordinate(profile14, 0.003, 0.03, 0.018, 0), Coordinate(profile14, 0.003, 0.03, 0.018, 1), Coordinate(profile14, -0.003, 0.03, 0.018, 0), Coordinate(profile14, -0.003, 0.03, 0.018, 1))
7671: stepName = "profile14.Lines2d.AddBy2Points"
7672: line18 = profile14.Lines2d.AddBy2Points(Coordinate(profile14, -0.003, 0.03, 0.018, 0), Coordinate(profile14, -0.003, 0.03, 0.018, 1), Coordinate(profile14, -0.003, 0.03, 0.012, 0), Coordinate(profile14, -0.003, 0.03, 0.012, 1))
7673: stepName = "profile14.Relations2d.AddKeypoint"
7674: profile14.Relations2d.AddKeypoint(line15, 1, line16, 0)
7675: stepName = "profile14.Relations2d.AddKeypoint"
7676: profile14.Relations2d.AddKeypoint(line16, 1, line17, 0)
7677: stepName = "profile14.Relations2d.AddKeypoint"
7678: profile14.Relations2d.AddKeypoint(line17, 1, line18, 0)
7679: stepName = "profile14.Relations2d.AddKeypoint"
7680: profile14.Relations2d.AddKeypoint(line18, 1, line15, 0)
7681: stepName = "profile14.Relations2d.AddFix"
7682: profile14.Relations2d.AddFix(line15)
7683: stepName = "profile14.Relations2d.AddFix"
7684: profile14.Relations2d.AddFix(line17)
7685: stepName = "profile14.Dimensions.Constraint"
7686: profile14.Dimensions.Constraint = False
7687: stepName = "profile14.Dimensions.AddLength"
7688: dimension19 = profile14.Dimensions.AddLength(line15)
7689: stepName = "profile14.Dimensions.AddLength"
7690: dimension20 = profile14.Dimensions.AddLength(line16)
7691: stepName = "profile14.End"
7692: validation21 = profile14.[End](12)
7693: If CInt(validation21) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation21))
7694: stepName = "profile14.Visible"
7695: profile14.Visible = False
7696: stepName = "helpers.FaceAt"
7697: face23 = FaceAt(model, 0.0, 0.0, 0.015, 0, -1, 0)
7698: stepName = "helpers.BodyVolume"
7699: volume24 = BodyVolume(doc)
7700: stepName = "model.ExtrudedProtrusions.AddFromTo"
7701: feature22 = model.ExtrudedProtrusions.AddFromTo(profile14, 1, plane12, face23)
7702: stepName = "helpers.CheckFeature"
7703: CheckFeature(doc, feature22, volume24, "add", "model.ExtrudedProtrusions.AddFromTo", False)
            Case "X12a"
7705: stepName = "helpers.BasePlane"
7706: plane1 = BasePlane(doc, "XY")
7707: stepName = "doc.ProfileSets.Add"
7708: ps2 = doc.ProfileSets.Add()
7709: stepName = "ps2.Profiles.Add"
7710: profile3 = ps2.Profiles.Add(plane1)
7711: stepName = "profile3.Lines2d.AddBy2Points"
7712: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.03, -0.02, 0.0, 0), Coordinate(profile3, -0.03, -0.02, 0.0, 1), Coordinate(profile3, 0.03, -0.02, 0.0, 0), Coordinate(profile3, 0.03, -0.02, 0.0, 1))
7713: stepName = "profile3.Lines2d.AddBy2Points"
7714: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, -0.02, 0.0, 0), Coordinate(profile3, 0.03, -0.02, 0.0, 1), Coordinate(profile3, 0.03, 0.02, 0.0, 0), Coordinate(profile3, 0.03, 0.02, 0.0, 1))
7715: stepName = "profile3.Lines2d.AddBy2Points"
7716: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.02, 0.0, 0), Coordinate(profile3, 0.03, 0.02, 0.0, 1), Coordinate(profile3, -0.03, 0.02, 0.0, 0), Coordinate(profile3, -0.03, 0.02, 0.0, 1))
7717: stepName = "profile3.Lines2d.AddBy2Points"
7718: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.03, 0.02, 0.0, 0), Coordinate(profile3, -0.03, 0.02, 0.0, 1), Coordinate(profile3, -0.03, -0.02, 0.0, 0), Coordinate(profile3, -0.03, -0.02, 0.0, 1))
7719: stepName = "profile3.Relations2d.AddKeypoint"
7720: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
7721: stepName = "profile3.Relations2d.AddKeypoint"
7722: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
7723: stepName = "profile3.Relations2d.AddKeypoint"
7724: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
7725: stepName = "profile3.Relations2d.AddKeypoint"
7726: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
7727: stepName = "profile3.Relations2d.AddFix"
7728: profile3.Relations2d.AddFix(line4)
7729: stepName = "profile3.Relations2d.AddFix"
7730: profile3.Relations2d.AddFix(line6)
7731: stepName = "profile3.Dimensions.Constraint"
7732: profile3.Dimensions.Constraint = False
7733: stepName = "profile3.Dimensions.AddLength"
7734: dimension8 = profile3.Dimensions.AddLength(line4)
7735: stepName = "profile3.Dimensions.AddLength"
7736: dimension9 = profile3.Dimensions.AddLength(line5)
7737: stepName = "profile3.End"
7738: validation10 = profile3.[End](12)
7739: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
7740: stepName = "profile3.Visible"
7741: profile3.Visible = False
7742: stepName = "helpers.BodyVolume"
7743: volume11 = BodyVolume(doc)
7744: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
7745: array149 = TypedArray("Profile", New Object() {profile3})
7746: model = doc.Models.AddFiniteExtrudedProtrusion(1, array149, PlaneSide(plane1, 2, 2), 0.005)
7747: stepName = "helpers.CheckFeature"
7748: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
7749: stepName = "model.ExtrudedProtrusions.Item"
7750: feature12 = model.ExtrudedProtrusions.Item(1)
7751: stepName = "helpers.FaceAt"
7752: face13 = FaceAt(model, 0.0, 0.0, 0.005, 0, 0, 1)
7753: stepName = "doc.RefPlanes.AddParallelByDistance"
7754: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
7755: stepName = "doc.ProfileSets.Add"
7756: ps15 = doc.ProfileSets.Add()
7757: stepName = "ps15.Profiles.Add"
7758: profile16 = ps15.Profiles.Add(plane14)
7759: stepName = "profile16.Holes2d.Add"
7760: point17 = profile16.Holes2d.Add(Coordinate(profile16, 0.0, 0.0, 0.005, 0), Coordinate(profile16, 0.0, 0.0, 0.005, 1))
7761: stepName = "profile16.End"
7762: validation18 = profile16.[End](1)
7763: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
7764: stepName = "profile16.Visible"
7765: profile16.Visible = False
7766: stepName = "doc.HoleDataCollection.Add"
7767: holedata19 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.004, 0.0, 0.0, 0.0, 0.0, 0)
7768: stepName = "helpers.BodyVolume"
7769: volume21 = BodyVolume(doc)
7770: stepName = "model.Holes.AddThroughAll"
7771: hole20 = model.Holes.AddThroughAll(profile16, 1, holedata19)
7772: stepName = "helpers.CheckFeature"
7773: CheckFeature(doc, hole20, volume21, "change", "model.Holes.AddThroughAll", False)
7774: stepName = "helpers.BasePlane"
7775: plane22 = BasePlane(doc, "XY")
7776: stepName = "helpers.BodyVolume"
7777: volume24 = BodyVolume(doc)
7778: stepName = "model.Patterns.AddByRectangular"
7779: array150 = TypedArray("Hole", New Object() {hole20})
7780: pattern23 = model.Patterns.AddByRectangular(1, array150, plane22, 3, 2, 0.01, 0.01, 0, ApiConstant("PatternOffsetTypeConstants", "sePatternFixedOffset"), 0)
7781: stepName = "helpers.CheckFeature"
7782: CheckFeature(doc, pattern23, volume24, "change", "model.Patterns.AddByRectangular", False)
            Case "X13a"
7784: stepName = "helpers.BasePlane"
7785: plane1 = BasePlane(doc, "XZ")
7786: stepName = "doc.ProfileSets.Add"
7787: ps2 = doc.ProfileSets.Add()
7788: stepName = "ps2.Profiles.Add"
7789: profile3 = ps2.Profiles.Add(plane1)
7790: stepName = "profile3.Lines2d.AddBy2Points"
7791: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1))
7792: stepName = "profile3.Lines2d.AddBy2Points"
7793: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.04, 0), Coordinate(profile3, 0.03, 0.0, 0.04, 1))
7794: stepName = "profile3.Lines2d.AddBy2Points"
7795: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.0, 0.04, 0), Coordinate(profile3, 0.03, 0.0, 0.04, 1), Coordinate(profile3, 0.02, 0.0, 0.04, 0), Coordinate(profile3, 0.02, 0.0, 0.04, 1))
7796: stepName = "profile3.Lines2d.AddBy2Points"
7797: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.0, 0.04, 0), Coordinate(profile3, 0.02, 0.0, 0.04, 1), Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1))
7798: stepName = "profile3.Relations2d.AddKeypoint"
7799: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
7800: stepName = "profile3.Relations2d.AddKeypoint"
7801: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
7802: stepName = "profile3.Relations2d.AddKeypoint"
7803: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
7804: stepName = "profile3.Relations2d.AddKeypoint"
7805: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
7806: stepName = "profile3.Relations2d.AddFix"
7807: profile3.Relations2d.AddFix(line4)
7808: stepName = "profile3.Relations2d.AddFix"
7809: profile3.Relations2d.AddFix(line6)
7810: stepName = "profile3.Dimensions.Constraint"
7811: profile3.Dimensions.Constraint = False
7812: stepName = "profile3.Dimensions.AddLength"
7813: dimension8 = profile3.Dimensions.AddLength(line4)
7814: stepName = "profile3.Dimensions.AddLength"
7815: dimension9 = profile3.Dimensions.AddLength(line5)
7816: stepName = "profile3.End"
7817: validation10 = profile3.[End](12)
7818: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
7819: stepName = "profile3.Visible"
7820: profile3.Visible = False
7821: stepName = "profile3.Lines2d.AddBy2Points"
7822: axisline11 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.1, 0), Coordinate(profile3, 0.0, 0.0, 0.1, 1))
7823: stepName = "profile3.SetAxisOfRevolution"
7824: axis12 = profile3.SetAxisOfRevolution(axisline11)
7825: stepName = "helpers.BodyVolume"
7826: volume13 = BodyVolume(doc)
7827: stepName = "doc.Models.AddFiniteRevolvedProtrusion"
7828: array151 = TypedArray("Profile", New Object() {profile3})
7829: model = doc.Models.AddFiniteRevolvedProtrusion(1, array151, axis12, 2, 4.71238898038469)
7830: stepName = "helpers.CheckFeature"
7831: CheckFeature(doc, model, volume13, "add", "doc.Models.AddFiniteRevolvedProtrusion", True)
7832: stepName = "model.RevolvedProtrusions.Item"
7833: feature14 = model.RevolvedProtrusions.Item(1)
            Case "X13b"
7835: stepName = "helpers.BasePlane"
7836: plane1 = BasePlane(doc, "XZ")
7837: stepName = "doc.ProfileSets.Add"
7838: ps2 = doc.ProfileSets.Add()
7839: stepName = "ps2.Profiles.Add"
7840: profile3 = ps2.Profiles.Add(plane1)
7841: stepName = "profile3.Lines2d.AddBy2Points"
7842: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1))
7843: stepName = "profile3.Lines2d.AddBy2Points"
7844: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.04, 0), Coordinate(profile3, 0.03, 0.0, 0.04, 1))
7845: stepName = "profile3.Lines2d.AddBy2Points"
7846: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.0, 0.04, 0), Coordinate(profile3, 0.03, 0.0, 0.04, 1), Coordinate(profile3, 0.02, 0.0, 0.04, 0), Coordinate(profile3, 0.02, 0.0, 0.04, 1))
7847: stepName = "profile3.Lines2d.AddBy2Points"
7848: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.0, 0.04, 0), Coordinate(profile3, 0.02, 0.0, 0.04, 1), Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1))
7849: stepName = "profile3.Relations2d.AddKeypoint"
7850: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
7851: stepName = "profile3.Relations2d.AddKeypoint"
7852: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
7853: stepName = "profile3.Relations2d.AddKeypoint"
7854: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
7855: stepName = "profile3.Relations2d.AddKeypoint"
7856: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
7857: stepName = "profile3.Relations2d.AddFix"
7858: profile3.Relations2d.AddFix(line4)
7859: stepName = "profile3.Relations2d.AddFix"
7860: profile3.Relations2d.AddFix(line6)
7861: stepName = "profile3.Dimensions.Constraint"
7862: profile3.Dimensions.Constraint = False
7863: stepName = "profile3.Dimensions.AddLength"
7864: dimension8 = profile3.Dimensions.AddLength(line4)
7865: stepName = "profile3.Dimensions.AddLength"
7866: dimension9 = profile3.Dimensions.AddLength(line5)
7867: stepName = "profile3.End"
7868: validation10 = profile3.[End](12)
7869: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
7870: stepName = "profile3.Visible"
7871: profile3.Visible = False
7872: stepName = "profile3.Lines2d.AddBy2Points"
7873: axisline11 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.1, 0), Coordinate(profile3, 0.0, 0.0, 0.1, 1))
7874: stepName = "profile3.SetAxisOfRevolution"
7875: axis12 = profile3.SetAxisOfRevolution(axisline11)
7876: stepName = "helpers.BodyVolume"
7877: volume13 = BodyVolume(doc)
7878: stepName = "doc.Models.AddFiniteRevolvedProtrusion"
7879: array152 = TypedArray("Profile", New Object() {profile3})
7880: model = doc.Models.AddFiniteRevolvedProtrusion(1, array152, axis12, 1, 4.71238898038469)
7881: stepName = "helpers.CheckFeature"
7882: CheckFeature(doc, model, volume13, "add", "doc.Models.AddFiniteRevolvedProtrusion", True)
7883: stepName = "model.RevolvedProtrusions.Item"
7884: feature14 = model.RevolvedProtrusions.Item(1)
            Case "X14a"
7886: stepName = "helpers.BasePlane"
7887: plane1 = BasePlane(doc, "XY")
7888: stepName = "doc.ProfileSets.Add"
7889: ps2 = doc.ProfileSets.Add()
7890: stepName = "ps2.Profiles.Add"
7891: profile3 = ps2.Profiles.Add(plane1)
7892: stepName = "profile3.Lines2d.AddBy2Points"
7893: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
7894: stepName = "profile3.Lines2d.AddBy2Points"
7895: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
7896: stepName = "profile3.Lines2d.AddBy2Points"
7897: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
7898: stepName = "profile3.Lines2d.AddBy2Points"
7899: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
7900: stepName = "profile3.Relations2d.AddKeypoint"
7901: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
7902: stepName = "profile3.Relations2d.AddKeypoint"
7903: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
7904: stepName = "profile3.Relations2d.AddKeypoint"
7905: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
7906: stepName = "profile3.Relations2d.AddKeypoint"
7907: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
7908: stepName = "profile3.Relations2d.AddFix"
7909: profile3.Relations2d.AddFix(line4)
7910: stepName = "profile3.Relations2d.AddFix"
7911: profile3.Relations2d.AddFix(line6)
7912: stepName = "profile3.Dimensions.Constraint"
7913: profile3.Dimensions.Constraint = False
7914: stepName = "profile3.Dimensions.AddLength"
7915: dimension8 = profile3.Dimensions.AddLength(line4)
7916: stepName = "profile3.Dimensions.AddLength"
7917: dimension9 = profile3.Dimensions.AddLength(line5)
7918: stepName = "profile3.End"
7919: validation10 = profile3.[End](12)
7920: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
7921: stepName = "profile3.Visible"
7922: profile3.Visible = False
7923: stepName = "helpers.BodyVolume"
7924: volume11 = BodyVolume(doc)
7925: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
7926: array153 = TypedArray("Profile", New Object() {profile3})
7927: model = doc.Models.AddFiniteExtrudedProtrusion(1, array153, PlaneSide(plane1, 2, 2), 0.01)
7928: stepName = "helpers.CheckFeature"
7929: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
7930: stepName = "model.ExtrudedProtrusions.Item"
7931: feature12 = model.ExtrudedProtrusions.Item(1)
7932: stepName = "helpers.FaceAt"
7933: face13 = FaceAt(model, 0.0, 0.015, 0.005, 0, 1, 0)
7934: stepName = "doc.RefPlanes.AddParallelByDistance"
7935: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
7936: stepName = "doc.ProfileSets.Add"
7937: ps15 = doc.ProfileSets.Add()
7938: stepName = "ps15.Profiles.Add"
7939: profile16 = ps15.Profiles.Add(plane14)
7940: stepName = "profile16.Lines2d.AddBy2Points"
7941: line17 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, -0.0025, 0.015, 0.0025, 0), Coordinate(profile16, -0.0025, 0.015, 0.0025, 1), Coordinate(profile16, 0.0025, 0.015, 0.0025, 0), Coordinate(profile16, 0.0025, 0.015, 0.0025, 1))
7942: stepName = "profile16.Lines2d.AddBy2Points"
7943: line18 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, 0.0025, 0.015, 0.0025, 0), Coordinate(profile16, 0.0025, 0.015, 0.0025, 1), Coordinate(profile16, 0.0025, 0.015, 0.0075, 0), Coordinate(profile16, 0.0025, 0.015, 0.0075, 1))
7944: stepName = "profile16.Lines2d.AddBy2Points"
7945: line19 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, 0.0025, 0.015, 0.0075, 0), Coordinate(profile16, 0.0025, 0.015, 0.0075, 1), Coordinate(profile16, -0.0025, 0.015, 0.0075, 0), Coordinate(profile16, -0.0025, 0.015, 0.0075, 1))
7946: stepName = "profile16.Lines2d.AddBy2Points"
7947: line20 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, -0.0025, 0.015, 0.0075, 0), Coordinate(profile16, -0.0025, 0.015, 0.0075, 1), Coordinate(profile16, -0.0025, 0.015, 0.0025, 0), Coordinate(profile16, -0.0025, 0.015, 0.0025, 1))
7948: stepName = "profile16.Relations2d.AddKeypoint"
7949: profile16.Relations2d.AddKeypoint(line17, 1, line18, 0)
7950: stepName = "profile16.Relations2d.AddKeypoint"
7951: profile16.Relations2d.AddKeypoint(line18, 1, line19, 0)
7952: stepName = "profile16.Relations2d.AddKeypoint"
7953: profile16.Relations2d.AddKeypoint(line19, 1, line20, 0)
7954: stepName = "profile16.Relations2d.AddKeypoint"
7955: profile16.Relations2d.AddKeypoint(line20, 1, line17, 0)
7956: stepName = "profile16.Relations2d.AddFix"
7957: profile16.Relations2d.AddFix(line17)
7958: stepName = "profile16.Relations2d.AddFix"
7959: profile16.Relations2d.AddFix(line19)
7960: stepName = "profile16.Dimensions.Constraint"
7961: profile16.Dimensions.Constraint = False
7962: stepName = "profile16.Dimensions.AddLength"
7963: dimension21 = profile16.Dimensions.AddLength(line17)
7964: stepName = "profile16.Dimensions.AddLength"
7965: dimension22 = profile16.Dimensions.AddLength(line18)
7966: stepName = "profile16.End"
7967: validation23 = profile16.[End](1)
7968: If CInt(validation23) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation23))
7969: stepName = "profile16.Visible"
7970: profile16.Visible = False
7971: stepName = "helpers.BodyVolume"
7972: volume25 = BodyVolume(doc)
7973: stepName = "model.ExtrudedProtrusions.AddFinite"
7974: feature24 = model.ExtrudedProtrusions.AddFinite(profile16, 1, PlaneSide(plane14, 1, 2), 0.005)
7975: stepName = "helpers.CheckFeature"
7976: CheckFeature(doc, feature24, volume25, "add", "model.ExtrudedProtrusions.AddFinite", False)
7977: stepName = "helpers.EdgeAt"
7978: edge26 = EdgeAt(model, -0.0025, 0.0175, 0.0025, 1)
7979: stepName = "helpers.EdgeAt"
7980: edge27 = EdgeAt(model, -0.0025, 0.0175, 0.0075, 1)
7981: stepName = "helpers.EdgeAt"
7982: edge28 = EdgeAt(model, 0.0025, 0.0175, 0.0025, 1)
7983: stepName = "helpers.EdgeAt"
7984: edge29 = EdgeAt(model, 0.0025, 0.0175, 0.0075, 1)
7985: stepName = "helpers.BodyVolume"
7986: volume31 = BodyVolume(doc)
7987: stepName = "model.Rounds.Add"
7988: array154 = TypedArray("Edge", New Object() {edge26, edge27, edge28, edge29})
7989: array155 = TypedArray("Double", New Object() {0.001, 0.001, 0.001, 0.001})
7990: round30 = model.Rounds.Add(4, array154, array155)
7991: stepName = "helpers.CheckFeature"
7992: CheckFeature(doc, round30, volume31, "change", "model.Rounds.Add", False)
7993: stepName = "helpers.BasePlane"
7994: plane32 = BasePlane(doc, "XZ")
7995: stepName = "helpers.BodyVolume"
7996: volume34 = BodyVolume(doc)
7997: stepName = "model.MirrorCopies.Add"
7998: array156 = TypedArray("Object", New Object() {feature24, round30})
7999: mirror33 = model.MirrorCopies.Add(plane32, 2, array156)
8000: stepName = "helpers.CheckFeature"
8001: CheckFeature(doc, mirror33, volume34, "change", "model.MirrorCopies.Add", False)
            Case "X14b"
8003: stepName = "helpers.BasePlane"
8004: plane1 = BasePlane(doc, "XY")
8005: stepName = "doc.ProfileSets.Add"
8006: ps2 = doc.ProfileSets.Add()
8007: stepName = "ps2.Profiles.Add"
8008: profile3 = ps2.Profiles.Add(plane1)
8009: stepName = "profile3.Lines2d.AddBy2Points"
8010: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
8011: stepName = "profile3.Lines2d.AddBy2Points"
8012: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
8013: stepName = "profile3.Lines2d.AddBy2Points"
8014: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
8015: stepName = "profile3.Lines2d.AddBy2Points"
8016: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
8017: stepName = "profile3.Relations2d.AddKeypoint"
8018: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
8019: stepName = "profile3.Relations2d.AddKeypoint"
8020: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
8021: stepName = "profile3.Relations2d.AddKeypoint"
8022: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
8023: stepName = "profile3.Relations2d.AddKeypoint"
8024: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
8025: stepName = "profile3.Relations2d.AddFix"
8026: profile3.Relations2d.AddFix(line4)
8027: stepName = "profile3.Relations2d.AddFix"
8028: profile3.Relations2d.AddFix(line6)
8029: stepName = "profile3.Dimensions.Constraint"
8030: profile3.Dimensions.Constraint = False
8031: stepName = "profile3.Dimensions.AddLength"
8032: dimension8 = profile3.Dimensions.AddLength(line4)
8033: stepName = "profile3.Dimensions.AddLength"
8034: dimension9 = profile3.Dimensions.AddLength(line5)
8035: stepName = "profile3.End"
8036: validation10 = profile3.[End](12)
8037: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
8038: stepName = "profile3.Visible"
8039: profile3.Visible = False
8040: stepName = "helpers.BodyVolume"
8041: volume11 = BodyVolume(doc)
8042: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
8043: array157 = TypedArray("Profile", New Object() {profile3})
8044: model = doc.Models.AddFiniteExtrudedProtrusion(1, array157, PlaneSide(plane1, 2, 2), 0.01)
8045: stepName = "helpers.CheckFeature"
8046: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
8047: stepName = "model.ExtrudedProtrusions.Item"
8048: feature12 = model.ExtrudedProtrusions.Item(1)
8049: stepName = "helpers.FaceAt"
8050: face13 = FaceAt(model, 0.0, 0.015, 0.005, 0, 1, 0)
8051: stepName = "doc.RefPlanes.AddParallelByDistance"
8052: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
8053: stepName = "doc.ProfileSets.Add"
8054: ps15 = doc.ProfileSets.Add()
8055: stepName = "ps15.Profiles.Add"
8056: profile16 = ps15.Profiles.Add(plane14)
8057: stepName = "profile16.Lines2d.AddBy2Points"
8058: line17 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, -0.0025, 0.015, 0.0025, 0), Coordinate(profile16, -0.0025, 0.015, 0.0025, 1), Coordinate(profile16, 0.0025, 0.015, 0.0025, 0), Coordinate(profile16, 0.0025, 0.015, 0.0025, 1))
8059: stepName = "profile16.Lines2d.AddBy2Points"
8060: line18 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, 0.0025, 0.015, 0.0025, 0), Coordinate(profile16, 0.0025, 0.015, 0.0025, 1), Coordinate(profile16, 0.0025, 0.015, 0.0075, 0), Coordinate(profile16, 0.0025, 0.015, 0.0075, 1))
8061: stepName = "profile16.Lines2d.AddBy2Points"
8062: line19 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, 0.0025, 0.015, 0.0075, 0), Coordinate(profile16, 0.0025, 0.015, 0.0075, 1), Coordinate(profile16, -0.0025, 0.015, 0.0075, 0), Coordinate(profile16, -0.0025, 0.015, 0.0075, 1))
8063: stepName = "profile16.Lines2d.AddBy2Points"
8064: line20 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, -0.0025, 0.015, 0.0075, 0), Coordinate(profile16, -0.0025, 0.015, 0.0075, 1), Coordinate(profile16, -0.0025, 0.015, 0.0025, 0), Coordinate(profile16, -0.0025, 0.015, 0.0025, 1))
8065: stepName = "profile16.Relations2d.AddKeypoint"
8066: profile16.Relations2d.AddKeypoint(line17, 1, line18, 0)
8067: stepName = "profile16.Relations2d.AddKeypoint"
8068: profile16.Relations2d.AddKeypoint(line18, 1, line19, 0)
8069: stepName = "profile16.Relations2d.AddKeypoint"
8070: profile16.Relations2d.AddKeypoint(line19, 1, line20, 0)
8071: stepName = "profile16.Relations2d.AddKeypoint"
8072: profile16.Relations2d.AddKeypoint(line20, 1, line17, 0)
8073: stepName = "profile16.Relations2d.AddFix"
8074: profile16.Relations2d.AddFix(line17)
8075: stepName = "profile16.Relations2d.AddFix"
8076: profile16.Relations2d.AddFix(line19)
8077: stepName = "profile16.Dimensions.Constraint"
8078: profile16.Dimensions.Constraint = False
8079: stepName = "profile16.Dimensions.AddLength"
8080: dimension21 = profile16.Dimensions.AddLength(line17)
8081: stepName = "profile16.Dimensions.AddLength"
8082: dimension22 = profile16.Dimensions.AddLength(line18)
8083: stepName = "profile16.End"
8084: validation23 = profile16.[End](1)
8085: If CInt(validation23) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation23))
8086: stepName = "profile16.Visible"
8087: profile16.Visible = False
8088: stepName = "helpers.BodyVolume"
8089: volume25 = BodyVolume(doc)
8090: stepName = "model.ExtrudedProtrusions.AddFinite"
8091: feature24 = model.ExtrudedProtrusions.AddFinite(profile16, 1, PlaneSide(plane14, 1, 2), 0.005)
8092: stepName = "helpers.CheckFeature"
8093: CheckFeature(doc, feature24, volume25, "add", "model.ExtrudedProtrusions.AddFinite", False)
8094: stepName = "helpers.EdgeAt"
8095: edge26 = EdgeAt(model, -0.0025, 0.0175, 0.0025, 1)
8096: stepName = "helpers.EdgeAt"
8097: edge27 = EdgeAt(model, -0.0025, 0.0175, 0.0075, 1)
8098: stepName = "helpers.EdgeAt"
8099: edge28 = EdgeAt(model, 0.0025, 0.0175, 0.0025, 1)
8100: stepName = "helpers.EdgeAt"
8101: edge29 = EdgeAt(model, 0.0025, 0.0175, 0.0075, 1)
8102: stepName = "helpers.BodyVolume"
8103: volume31 = BodyVolume(doc)
8104: stepName = "model.Rounds.Add"
8105: array158 = TypedArray("Edge", New Object() {edge26, edge27, edge28, edge29})
8106: array159 = TypedArray("Double", New Object() {0.001, 0.001, 0.001, 0.001})
8107: round30 = model.Rounds.Add(4, array158, array159)
8108: stepName = "helpers.CheckFeature"
8109: CheckFeature(doc, round30, volume31, "change", "model.Rounds.Add", False)
8110: stepName = "helpers.BasePlane"
8111: plane32 = BasePlane(doc, "XZ")
8112: stepName = "helpers.BodyVolume"
8113: volume34 = BodyVolume(doc)
8114: stepName = "model.MirrorCopies.Add"
8115: array160 = TypedArray("ExtrudedProtrusion", New Object() {feature24})
8116: mirror33 = model.MirrorCopies.Add(plane32, 1, array160)
8117: stepName = "helpers.CheckFeature"
8118: CheckFeature(doc, mirror33, volume34, "add", "model.MirrorCopies.Add", False)
            Case "X15a"
8120: stepName = "helpers.BasePlane"
8121: plane1 = BasePlane(doc, "XY")
8122: stepName = "doc.ProfileSets.Add"
8123: ps2 = doc.ProfileSets.Add()
8124: stepName = "ps2.Profiles.Add"
8125: profile3 = ps2.Profiles.Add(plane1)
8126: stepName = "profile3.Lines2d.AddBy2Points"
8127: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
8128: stepName = "profile3.Lines2d.AddBy2Points"
8129: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
8130: stepName = "profile3.Lines2d.AddBy2Points"
8131: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
8132: stepName = "profile3.Lines2d.AddBy2Points"
8133: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
8134: stepName = "profile3.Relations2d.AddKeypoint"
8135: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
8136: stepName = "profile3.Relations2d.AddKeypoint"
8137: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
8138: stepName = "profile3.Relations2d.AddKeypoint"
8139: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
8140: stepName = "profile3.Relations2d.AddKeypoint"
8141: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
8142: stepName = "profile3.Relations2d.AddFix"
8143: profile3.Relations2d.AddFix(line4)
8144: stepName = "profile3.Relations2d.AddFix"
8145: profile3.Relations2d.AddFix(line6)
8146: stepName = "profile3.Dimensions.Constraint"
8147: profile3.Dimensions.Constraint = False
8148: stepName = "profile3.Dimensions.AddLength"
8149: dimension8 = profile3.Dimensions.AddLength(line4)
8150: stepName = "profile3.Dimensions.AddLength"
8151: dimension9 = profile3.Dimensions.AddLength(line5)
8152: stepName = "profile3.End"
8153: validation10 = profile3.[End](12)
8154: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
8155: stepName = "profile3.Visible"
8156: profile3.Visible = False
8157: stepName = "helpers.BodyVolume"
8158: volume11 = BodyVolume(doc)
8159: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
8160: array161 = TypedArray("Profile", New Object() {profile3})
8161: model = doc.Models.AddFiniteExtrudedProtrusion(1, array161, PlaneSide(plane1, 2, 2), 0.01)
8162: stepName = "helpers.CheckFeature"
8163: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
8164: stepName = "model.ExtrudedProtrusions.Item"
8165: feature12 = model.ExtrudedProtrusions.Item(1)
8166: stepName = "helpers.EdgeAt"
8167: edge13 = EdgeAt(model, 0.01, 0.0, 0.01, 1)
8168: stepName = "helpers.BodyVolume"
8169: volume15 = BodyVolume(doc)
8170: stepName = "model.Chamfers.AddEqualSetback"
8171: array162 = TypedArray("Edge", New Object() {edge13})
8172: chamfer14 = model.Chamfers.AddEqualSetback(1, array162, 0.001)
8173: stepName = "helpers.CheckFeature"
8174: CheckFeature(doc, chamfer14, volume15, "change", "model.Chamfers.AddEqualSetback", False)
8175: stepName = "helpers.EdgeAt"
8176: edge16 = EdgeAt(model, 0.01, 0.015, 0.005, 2)
8177: stepName = "helpers.BodyVolume"
8178: volume18 = BodyVolume(doc)
8179: stepName = "model.Rounds.Add"
8180: array163 = TypedArray("Edge", New Object() {edge16})
8181: array164 = TypedArray("Double", New Object() {0.002})
8182: round17 = model.Rounds.Add(1, array163, array164)
8183: stepName = "helpers.CheckFeature"
8184: CheckFeature(doc, round17, volume18, "change", "model.Rounds.Add", False)
            Case "X15b"
8186: stepName = "helpers.BasePlane"
8187: plane1 = BasePlane(doc, "XY")
8188: stepName = "doc.ProfileSets.Add"
8189: ps2 = doc.ProfileSets.Add()
8190: stepName = "ps2.Profiles.Add"
8191: profile3 = ps2.Profiles.Add(plane1)
8192: stepName = "profile3.Lines2d.AddBy2Points"
8193: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
8194: stepName = "profile3.Lines2d.AddBy2Points"
8195: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
8196: stepName = "profile3.Lines2d.AddBy2Points"
8197: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
8198: stepName = "profile3.Lines2d.AddBy2Points"
8199: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
8200: stepName = "profile3.Relations2d.AddKeypoint"
8201: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
8202: stepName = "profile3.Relations2d.AddKeypoint"
8203: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
8204: stepName = "profile3.Relations2d.AddKeypoint"
8205: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
8206: stepName = "profile3.Relations2d.AddKeypoint"
8207: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
8208: stepName = "profile3.Relations2d.AddFix"
8209: profile3.Relations2d.AddFix(line4)
8210: stepName = "profile3.Relations2d.AddFix"
8211: profile3.Relations2d.AddFix(line6)
8212: stepName = "profile3.Dimensions.Constraint"
8213: profile3.Dimensions.Constraint = False
8214: stepName = "profile3.Dimensions.AddLength"
8215: dimension8 = profile3.Dimensions.AddLength(line4)
8216: stepName = "profile3.Dimensions.AddLength"
8217: dimension9 = profile3.Dimensions.AddLength(line5)
8218: stepName = "profile3.End"
8219: validation10 = profile3.[End](12)
8220: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
8221: stepName = "profile3.Visible"
8222: profile3.Visible = False
8223: stepName = "helpers.BodyVolume"
8224: volume11 = BodyVolume(doc)
8225: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
8226: array165 = TypedArray("Profile", New Object() {profile3})
8227: model = doc.Models.AddFiniteExtrudedProtrusion(1, array165, PlaneSide(plane1, 2, 2), 0.01)
8228: stepName = "helpers.CheckFeature"
8229: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
8230: stepName = "model.ExtrudedProtrusions.Item"
8231: feature12 = model.ExtrudedProtrusions.Item(1)
8232: stepName = "helpers.EdgeAt"
8233: edge13 = EdgeAt(model, 0.01, 0.015, 0.005, 2)
8234: stepName = "helpers.BodyVolume"
8235: volume15 = BodyVolume(doc)
8236: stepName = "model.Rounds.Add"
8237: array166 = TypedArray("Edge", New Object() {edge13})
8238: array167 = TypedArray("Double", New Object() {0.002})
8239: round14 = model.Rounds.Add(1, array166, array167)
8240: stepName = "helpers.CheckFeature"
8241: CheckFeature(doc, round14, volume15, "change", "model.Rounds.Add", False)
            Case "E01a"
8243: stepName = "helpers.BasePlane"
8244: plane1 = BasePlane(doc, "XY")
8245: stepName = "doc.RefPlanes.AddParallelByDistance"
8246: plane2 = doc.RefPlanes.AddParallelByDistance(plane1, 0.012, PlaneSide(plane1, 2, 2))
8247: stepName = "helpers.BasePlane"
8248: plane3 = BasePlane(doc, "XY")
8249: stepName = "doc.RefPlanes.AddParallelByDistance"
8250: plane4 = doc.RefPlanes.AddParallelByDistance(plane3, 0.003, PlaneSide(plane3, 2, 1))
8251: stepName = "helpers.BasePlane"
8252: plane5 = BasePlane(doc, "XY")
8253: stepName = "doc.ProfileSets.Add"
8254: ps6 = doc.ProfileSets.Add()
8255: stepName = "ps6.Profiles.Add"
8256: profile7 = ps6.Profiles.Add(plane5)
8257: stepName = "profile7.Lines2d.AddBy2Points"
8258: line8 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, -0.01, -0.015, 0.0, 0), Coordinate(profile7, -0.01, -0.015, 0.0, 1), Coordinate(profile7, 0.01, -0.015, 0.0, 0), Coordinate(profile7, 0.01, -0.015, 0.0, 1))
8259: stepName = "profile7.Lines2d.AddBy2Points"
8260: line9 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, 0.01, -0.015, 0.0, 0), Coordinate(profile7, 0.01, -0.015, 0.0, 1), Coordinate(profile7, 0.01, 0.015, 0.0, 0), Coordinate(profile7, 0.01, 0.015, 0.0, 1))
8261: stepName = "profile7.Lines2d.AddBy2Points"
8262: line10 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, 0.01, 0.015, 0.0, 0), Coordinate(profile7, 0.01, 0.015, 0.0, 1), Coordinate(profile7, -0.01, 0.015, 0.0, 0), Coordinate(profile7, -0.01, 0.015, 0.0, 1))
8263: stepName = "profile7.Lines2d.AddBy2Points"
8264: line11 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, -0.01, 0.015, 0.0, 0), Coordinate(profile7, -0.01, 0.015, 0.0, 1), Coordinate(profile7, -0.01, -0.015, 0.0, 0), Coordinate(profile7, -0.01, -0.015, 0.0, 1))
8265: stepName = "profile7.Relations2d.AddKeypoint"
8266: profile7.Relations2d.AddKeypoint(line8, 1, line9, 0)
8267: stepName = "profile7.Relations2d.AddKeypoint"
8268: profile7.Relations2d.AddKeypoint(line9, 1, line10, 0)
8269: stepName = "profile7.Relations2d.AddKeypoint"
8270: profile7.Relations2d.AddKeypoint(line10, 1, line11, 0)
8271: stepName = "profile7.Relations2d.AddKeypoint"
8272: profile7.Relations2d.AddKeypoint(line11, 1, line8, 0)
8273: stepName = "profile7.Relations2d.AddFix"
8274: profile7.Relations2d.AddFix(line8)
8275: stepName = "profile7.Relations2d.AddFix"
8276: profile7.Relations2d.AddFix(line10)
8277: stepName = "profile7.Dimensions.Constraint"
8278: profile7.Dimensions.Constraint = False
8279: stepName = "profile7.Dimensions.AddLength"
8280: dimension12 = profile7.Dimensions.AddLength(line8)
8281: stepName = "profile7.Dimensions.AddLength"
8282: dimension13 = profile7.Dimensions.AddLength(line9)
8283: stepName = "profile7.End"
8284: validation14 = profile7.[End](12)
8285: If CInt(validation14) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation14))
8286: stepName = "profile7.Visible"
8287: profile7.Visible = False
8288: stepName = "helpers.BodyVolume"
8289: volume15 = BodyVolume(doc)
8290: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
8291: array168 = TypedArray("Profile", New Object() {profile7})
8292: model = doc.Models.AddFiniteExtrudedProtrusion(1, array168, PlaneSide(plane5, 2, 2), 0.01)
8293: stepName = "helpers.CheckFeature"
8294: CheckFeature(doc, model, volume15, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
8295: stepName = "model.ExtrudedProtrusions.Item"
8296: feature16 = model.ExtrudedProtrusions.Item(1)
            Case "E01b"
8298: stepName = "helpers.BasePlane"
8299: plane1 = BasePlane(doc, "XY")
8300: stepName = "doc.RefPlanes.AddParallelByDistance"
8301: plane2 = doc.RefPlanes.AddParallelByDistance(plane1, 0.012, PlaneSide(plane1, 2, 2))
8302: stepName = "helpers.BasePlane"
8303: plane3 = BasePlane(doc, "XY")
8304: stepName = "doc.RefPlanes.AddParallelByDistance"
8305: plane4 = doc.RefPlanes.AddParallelByDistance(plane3, 0.003, PlaneSide(plane3, 2, 1))
8306: stepName = "helpers.BasePlane"
8307: plane5 = BasePlane(doc, "XY")
8308: stepName = "doc.ProfileSets.Add"
8309: ps6 = doc.ProfileSets.Add()
8310: stepName = "ps6.Profiles.Add"
8311: profile7 = ps6.Profiles.Add(plane5)
8312: stepName = "profile7.Lines2d.AddBy2Points"
8313: line8 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, -0.01, -0.015, 0.0, 0), Coordinate(profile7, -0.01, -0.015, 0.0, 1), Coordinate(profile7, 0.01, -0.015, 0.0, 0), Coordinate(profile7, 0.01, -0.015, 0.0, 1))
8314: stepName = "profile7.Lines2d.AddBy2Points"
8315: line9 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, 0.01, -0.015, 0.0, 0), Coordinate(profile7, 0.01, -0.015, 0.0, 1), Coordinate(profile7, 0.01, 0.015, 0.0, 0), Coordinate(profile7, 0.01, 0.015, 0.0, 1))
8316: stepName = "profile7.Lines2d.AddBy2Points"
8317: line10 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, 0.01, 0.015, 0.0, 0), Coordinate(profile7, 0.01, 0.015, 0.0, 1), Coordinate(profile7, -0.01, 0.015, 0.0, 0), Coordinate(profile7, -0.01, 0.015, 0.0, 1))
8318: stepName = "profile7.Lines2d.AddBy2Points"
8319: line11 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, -0.01, 0.015, 0.0, 0), Coordinate(profile7, -0.01, 0.015, 0.0, 1), Coordinate(profile7, -0.01, -0.015, 0.0, 0), Coordinate(profile7, -0.01, -0.015, 0.0, 1))
8320: stepName = "profile7.Relations2d.AddKeypoint"
8321: profile7.Relations2d.AddKeypoint(line8, 1, line9, 0)
8322: stepName = "profile7.Relations2d.AddKeypoint"
8323: profile7.Relations2d.AddKeypoint(line9, 1, line10, 0)
8324: stepName = "profile7.Relations2d.AddKeypoint"
8325: profile7.Relations2d.AddKeypoint(line10, 1, line11, 0)
8326: stepName = "profile7.Relations2d.AddKeypoint"
8327: profile7.Relations2d.AddKeypoint(line11, 1, line8, 0)
8328: stepName = "profile7.Relations2d.AddFix"
8329: profile7.Relations2d.AddFix(line8)
8330: stepName = "profile7.Relations2d.AddFix"
8331: profile7.Relations2d.AddFix(line10)
8332: stepName = "profile7.Dimensions.Constraint"
8333: profile7.Dimensions.Constraint = False
8334: stepName = "profile7.Dimensions.AddLength"
8335: dimension12 = profile7.Dimensions.AddLength(line8)
8336: stepName = "profile7.Dimensions.AddLength"
8337: dimension13 = profile7.Dimensions.AddLength(line9)
8338: stepName = "profile7.End"
8339: validation14 = profile7.[End](12)
8340: If CInt(validation14) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation14))
8341: stepName = "profile7.Visible"
8342: profile7.Visible = False
8343: stepName = "helpers.BodyVolume"
8344: volume15 = BodyVolume(doc)
8345: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
8346: array169 = TypedArray("Profile", New Object() {profile7})
8347: model = doc.Models.AddFiniteExtrudedProtrusion(1, array169, PlaneSide(plane5, 2, 3), 0.01)
8348: stepName = "helpers.CheckFeature"
8349: CheckFeature(doc, model, volume15, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
8350: stepName = "model.ExtrudedProtrusions.Item"
8351: feature16 = model.ExtrudedProtrusions.Item(1)
            Case "E02b"
8353: stepName = "helpers.BasePlane"
8354: plane1 = BasePlane(doc, "XY")
8355: stepName = "doc.ProfileSets.Add"
8356: ps2 = doc.ProfileSets.Add()
8357: stepName = "ps2.Profiles.Add"
8358: profile3 = ps2.Profiles.Add(plane1)
8359: stepName = "profile3.Lines2d.AddBy2Points"
8360: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
8361: stepName = "profile3.Lines2d.AddBy2Points"
8362: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
8363: stepName = "profile3.Lines2d.AddBy2Points"
8364: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
8365: stepName = "profile3.Lines2d.AddBy2Points"
8366: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
8367: stepName = "profile3.Relations2d.AddKeypoint"
8368: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
8369: stepName = "profile3.Relations2d.AddKeypoint"
8370: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
8371: stepName = "profile3.Relations2d.AddKeypoint"
8372: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
8373: stepName = "profile3.Relations2d.AddKeypoint"
8374: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
8375: stepName = "profile3.Relations2d.AddFix"
8376: profile3.Relations2d.AddFix(line4)
8377: stepName = "profile3.Relations2d.AddFix"
8378: profile3.Relations2d.AddFix(line6)
8379: stepName = "profile3.Dimensions.Constraint"
8380: profile3.Dimensions.Constraint = False
8381: stepName = "profile3.Dimensions.AddLength"
8382: dimension8 = profile3.Dimensions.AddLength(line4)
8383: stepName = "profile3.Dimensions.AddLength"
8384: dimension9 = profile3.Dimensions.AddLength(line5)
8385: stepName = "profile3.End"
8386: validation10 = profile3.[End](12)
8387: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
8388: stepName = "profile3.Visible"
8389: profile3.Visible = False
8390: stepName = "helpers.BodyVolume"
8391: volume11 = BodyVolume(doc)
8392: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
8393: array170 = TypedArray("Profile", New Object() {profile3})
8394: model = doc.Models.AddFiniteExtrudedProtrusion(1, array170, PlaneSide(plane1, 2, 2), 0.01)
8395: stepName = "helpers.CheckFeature"
8396: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
8397: stepName = "model.ExtrudedProtrusions.Item"
8398: feature12 = model.ExtrudedProtrusions.Item(1)
8399: stepName = "helpers.BasePlane"
8400: plane13 = BasePlane(doc, "XY")
8401: stepName = "doc.ProfileSets.Add"
8402: ps14 = doc.ProfileSets.Add()
8403: stepName = "ps14.Profiles.Add"
8404: profile15 = ps14.Profiles.Add(plane13)
8405: stepName = "profile15.Circles2d.AddByCenterRadius"
8406: circle16 = profile15.Circles2d.AddByCenterRadius(Coordinate(profile15, 0.0, 0.0, 0.0, 0), Coordinate(profile15, 0.0, 0.0, 0.0, 1), 0.008)
8407: stepName = "profile15.Relations2d.AddFix"
8408: profile15.Relations2d.AddFix(circle16)
8409: stepName = "profile15.Dimensions.Constraint"
8410: profile15.Dimensions.Constraint = False
8411: stepName = "profile15.Dimensions.AddCircularDiameter"
8412: dimension17 = profile15.Dimensions.AddCircularDiameter(circle16)
8413: stepName = "profile15.End"
8414: validation18 = profile15.[End](12)
8415: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
8416: stepName = "profile15.Visible"
8417: profile15.Visible = False
8418: stepName = "helpers.BodyVolume"
8419: volume20 = BodyVolume(doc)
8420: stepName = "model.ExtrudedProtrusions.AddFinite"
8421: feature19 = model.ExtrudedProtrusions.AddFinite(profile15, 1, PlaneSide(plane13, 2, 2), 0.015)
8422: stepName = "helpers.CheckFeature"
8423: CheckFeature(doc, feature19, volume20, "add", "model.ExtrudedProtrusions.AddFinite", False)
            Case "E02c"
8425: stepName = "helpers.BasePlane"
8426: plane1 = BasePlane(doc, "XY")
8427: stepName = "doc.ProfileSets.Add"
8428: ps2 = doc.ProfileSets.Add()
8429: stepName = "ps2.Profiles.Add"
8430: profile3 = ps2.Profiles.Add(plane1)
8431: stepName = "profile3.Lines2d.AddBy2Points"
8432: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
8433: stepName = "profile3.Lines2d.AddBy2Points"
8434: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
8435: stepName = "profile3.Lines2d.AddBy2Points"
8436: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
8437: stepName = "profile3.Lines2d.AddBy2Points"
8438: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
8439: stepName = "profile3.Relations2d.AddKeypoint"
8440: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
8441: stepName = "profile3.Relations2d.AddKeypoint"
8442: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
8443: stepName = "profile3.Relations2d.AddKeypoint"
8444: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
8445: stepName = "profile3.Relations2d.AddKeypoint"
8446: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
8447: stepName = "profile3.Relations2d.AddFix"
8448: profile3.Relations2d.AddFix(line4)
8449: stepName = "profile3.Relations2d.AddFix"
8450: profile3.Relations2d.AddFix(line6)
8451: stepName = "profile3.Dimensions.Constraint"
8452: profile3.Dimensions.Constraint = False
8453: stepName = "profile3.Dimensions.AddLength"
8454: dimension8 = profile3.Dimensions.AddLength(line4)
8455: stepName = "profile3.Dimensions.AddLength"
8456: dimension9 = profile3.Dimensions.AddLength(line5)
8457: stepName = "profile3.End"
8458: validation10 = profile3.[End](12)
8459: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
8460: stepName = "profile3.Visible"
8461: profile3.Visible = False
8462: stepName = "helpers.BodyVolume"
8463: volume11 = BodyVolume(doc)
8464: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
8465: array171 = TypedArray("Profile", New Object() {profile3})
8466: model = doc.Models.AddFiniteExtrudedProtrusion(1, array171, PlaneSide(plane1, 2, 2), 0.01)
8467: stepName = "helpers.CheckFeature"
8468: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
8469: stepName = "model.ExtrudedProtrusions.Item"
8470: feature12 = model.ExtrudedProtrusions.Item(1)
8471: stepName = "helpers.BasePlane"
8472: plane13 = BasePlane(doc, "XY")
8473: stepName = "doc.ProfileSets.Add"
8474: ps14 = doc.ProfileSets.Add()
8475: stepName = "ps14.Profiles.Add"
8476: profile15 = ps14.Profiles.Add(plane13)
8477: stepName = "profile15.Circles2d.AddByCenterRadius"
8478: circle16 = profile15.Circles2d.AddByCenterRadius(Coordinate(profile15, 0.0, 0.0, 0.0, 0), Coordinate(profile15, 0.0, 0.0, 0.0, 1), 0.008)
8479: stepName = "profile15.Relations2d.AddFix"
8480: profile15.Relations2d.AddFix(circle16)
8481: stepName = "profile15.Dimensions.Constraint"
8482: profile15.Dimensions.Constraint = False
8483: stepName = "profile15.Dimensions.AddCircularDiameter"
8484: dimension17 = profile15.Dimensions.AddCircularDiameter(circle16)
8485: stepName = "profile15.End"
8486: validation18 = profile15.[End](12)
8487: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
8488: stepName = "profile15.Visible"
8489: profile15.Visible = False
8490: stepName = "helpers.BodyVolume"
8491: volume20 = BodyVolume(doc)
8492: stepName = "model.ExtrudedCutouts.AddFinite"
8493: feature19 = model.ExtrudedCutouts.AddFinite(profile15, 1, PlaneSide(plane13, 2, 2), 0.015)
8494: stepName = "helpers.CheckFeature"
8495: CheckFeature(doc, feature19, volume20, "change", "model.ExtrudedCutouts.AddFinite", False)
            Case "E02e"
8497: stepName = "helpers.BasePlane"
8498: plane1 = BasePlane(doc, "XY")
8499: stepName = "doc.ProfileSets.Add"
8500: ps2 = doc.ProfileSets.Add()
8501: stepName = "ps2.Profiles.Add"
8502: profile3 = ps2.Profiles.Add(plane1)
8503: stepName = "profile3.Lines2d.AddBy2Points"
8504: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
8505: stepName = "profile3.Lines2d.AddBy2Points"
8506: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
8507: stepName = "profile3.Lines2d.AddBy2Points"
8508: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
8509: stepName = "profile3.Lines2d.AddBy2Points"
8510: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
8511: stepName = "profile3.Relations2d.AddKeypoint"
8512: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
8513: stepName = "profile3.Relations2d.AddKeypoint"
8514: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
8515: stepName = "profile3.Relations2d.AddKeypoint"
8516: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
8517: stepName = "profile3.Relations2d.AddKeypoint"
8518: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
8519: stepName = "profile3.Relations2d.AddFix"
8520: profile3.Relations2d.AddFix(line4)
8521: stepName = "profile3.Relations2d.AddFix"
8522: profile3.Relations2d.AddFix(line6)
8523: stepName = "profile3.Dimensions.Constraint"
8524: profile3.Dimensions.Constraint = False
8525: stepName = "profile3.Dimensions.AddLength"
8526: dimension8 = profile3.Dimensions.AddLength(line4)
8527: stepName = "profile3.Dimensions.AddLength"
8528: dimension9 = profile3.Dimensions.AddLength(line5)
8529: stepName = "profile3.End"
8530: validation10 = profile3.[End](12)
8531: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
8532: stepName = "profile3.Visible"
8533: profile3.Visible = False
8534: stepName = "helpers.BodyVolume"
8535: volume11 = BodyVolume(doc)
8536: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
8537: array172 = TypedArray("Profile", New Object() {profile3})
8538: model = doc.Models.AddFiniteExtrudedProtrusion(1, array172, PlaneSide(plane1, 2, 2), 0.01)
8539: stepName = "helpers.CheckFeature"
8540: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
8541: stepName = "model.ExtrudedProtrusions.Item"
8542: feature12 = model.ExtrudedProtrusions.Item(1)
8543: stepName = "helpers.BasePlane"
8544: plane13 = BasePlane(doc, "XY")
8545: stepName = "doc.ProfileSets.Add"
8546: ps14 = doc.ProfileSets.Add()
8547: stepName = "ps14.Profiles.Add"
8548: profile15 = ps14.Profiles.Add(plane13)
8549: stepName = "profile15.Circles2d.AddByCenterRadius"
8550: circle16 = profile15.Circles2d.AddByCenterRadius(Coordinate(profile15, 0.0, 0.0, 0.0, 0), Coordinate(profile15, 0.0, 0.0, 0.0, 1), 0.008)
8551: stepName = "profile15.Relations2d.AddFix"
8552: profile15.Relations2d.AddFix(circle16)
8553: stepName = "profile15.Dimensions.Constraint"
8554: profile15.Dimensions.Constraint = False
8555: stepName = "profile15.Dimensions.AddCircularDiameter"
8556: dimension17 = profile15.Dimensions.AddCircularDiameter(circle16)
8557: stepName = "profile15.End"
8558: validation18 = profile15.[End](12)
8559: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
8560: stepName = "profile15.Visible"
8561: profile15.Visible = False
8562: stepName = "helpers.BodyVolume"
8563: volume20 = BodyVolume(doc)
8564: stepName = "model.ExtrudedCutouts.AddThroughAll"
8565: feature19 = model.ExtrudedCutouts.AddThroughAll(profile15, 1, PlaneSide(plane13, 2, 2))
8566: stepName = "helpers.CheckFeature"
8567: CheckFeature(doc, feature19, volume20, "change", "model.ExtrudedCutouts.AddThroughAll", False)
            Case "D04a"
8569: stepName = "helpers.BasePlane"
8570: plane1 = BasePlane(doc, "XZ")
8571: stepName = "doc.ProfileSets.Add"
8572: ps2 = doc.ProfileSets.Add()
8573: stepName = "ps2.Profiles.Add"
8574: profile3 = ps2.Profiles.Add(plane1)
8575: stepName = "profile3.Lines2d.AddBy2Points"
8576: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.04, 0.0, 0.0, 0), Coordinate(profile3, 0.04, 0.0, 0.0, 1))
8577: stepName = "profile3.Dimensions.Constraint"
8578: profile3.Dimensions.Constraint = False
8579: stepName = "profile3.Dimensions.AddLength"
8580: dimension5 = profile3.Dimensions.AddLength(line4)
8581: stepName = "profile3.Lines2d.AddBy2Points"
8582: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.04, 0.0, 0.0, 0), Coordinate(profile3, 0.04, 0.0, 0.0, 1), Coordinate(profile3, 0.04, 0.0, 0.005, 0), Coordinate(profile3, 0.04, 0.0, 0.005, 1))
8583: stepName = "profile3.Dimensions.Constraint"
8584: profile3.Dimensions.Constraint = False
8585: stepName = "profile3.Dimensions.AddLength"
8586: dimension7 = profile3.Dimensions.AddLength(line6)
8587: stepName = "profile3.Lines2d.AddBy2Points"
8588: line8 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.04, 0.0, 0.005, 0), Coordinate(profile3, 0.04, 0.0, 0.005, 1), Coordinate(profile3, 0.005, 0.0, 0.005, 0), Coordinate(profile3, 0.005, 0.0, 0.005, 1))
8589: stepName = "profile3.Dimensions.Constraint"
8590: profile3.Dimensions.Constraint = False
8591: stepName = "profile3.Dimensions.AddLength"
8592: dimension9 = profile3.Dimensions.AddLength(line8)
8593: stepName = "profile3.Lines2d.AddBy2Points"
8594: line10 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.005, 0.0, 0.005, 0), Coordinate(profile3, 0.005, 0.0, 0.005, 1), Coordinate(profile3, 0.005, 0.0, 0.03, 0), Coordinate(profile3, 0.005, 0.0, 0.03, 1))
8595: stepName = "profile3.Dimensions.Constraint"
8596: profile3.Dimensions.Constraint = False
8597: stepName = "profile3.Dimensions.AddLength"
8598: dimension11 = profile3.Dimensions.AddLength(line10)
8599: stepName = "profile3.Lines2d.AddBy2Points"
8600: line12 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.005, 0.0, 0.03, 0), Coordinate(profile3, 0.005, 0.0, 0.03, 1), Coordinate(profile3, 0.0, 0.0, 0.03, 0), Coordinate(profile3, 0.0, 0.0, 0.03, 1))
8601: stepName = "profile3.Dimensions.Constraint"
8602: profile3.Dimensions.Constraint = False
8603: stepName = "profile3.Dimensions.AddLength"
8604: dimension13 = profile3.Dimensions.AddLength(line12)
8605: stepName = "profile3.Lines2d.AddBy2Points"
8606: line14 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.03, 0), Coordinate(profile3, 0.0, 0.0, 0.03, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
8607: stepName = "profile3.Dimensions.Constraint"
8608: profile3.Dimensions.Constraint = False
8609: stepName = "profile3.Dimensions.AddLength"
8610: dimension15 = profile3.Dimensions.AddLength(line14)
8611: stepName = "profile3.Relations2d.AddKeypoint"
8612: profile3.Relations2d.AddKeypoint(line4, 1, line6, 0)
8613: stepName = "profile3.Relations2d.AddKeypoint"
8614: profile3.Relations2d.AddKeypoint(line6, 1, line8, 0)
8615: stepName = "profile3.Relations2d.AddKeypoint"
8616: profile3.Relations2d.AddKeypoint(line8, 1, line10, 0)
8617: stepName = "profile3.Relations2d.AddKeypoint"
8618: profile3.Relations2d.AddKeypoint(line10, 1, line12, 0)
8619: stepName = "profile3.Relations2d.AddKeypoint"
8620: profile3.Relations2d.AddKeypoint(line12, 1, line14, 0)
8621: stepName = "profile3.Relations2d.AddFix"
8622: profile3.Relations2d.AddFix(line4)
8623: stepName = "profile3.End"
8624: validation16 = profile3.[End](12)
8625: If CInt(validation16) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation16))
8626: stepName = "profile3.Visible"
8627: profile3.Visible = False
8628: stepName = "helpers.BodyVolume"
8629: volume17 = BodyVolume(doc)
8630: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
8631: array173 = TypedArray("Profile", New Object() {profile3})
8632: model = doc.Models.AddFiniteExtrudedProtrusion(1, array173, PlaneSide(plane1, 1, 2), 0.03)
8633: stepName = "helpers.CheckFeature"
8634: CheckFeature(doc, model, volume17, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
8635: stepName = "model.ExtrudedProtrusions.Item"
8636: feature18 = model.ExtrudedProtrusions.Item(1)
8637: stepName = "helpers.FaceAt"
8638: face19 = FaceAt(model, 0.025, 0.015, 0.005, 0, 0, 1)
8639: stepName = "doc.RefPlanes.AddParallelByDistance"
8640: plane20 = doc.RefPlanes.AddParallelByDistance(face19, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
8641: stepName = "doc.ProfileSets.Add"
8642: ps21 = doc.ProfileSets.Add()
8643: stepName = "ps21.Profiles.Add"
8644: profile22 = ps21.Profiles.Add(plane20)
8645: stepName = "profile22.Holes2d.Add"
8646: point23 = profile22.Holes2d.Add(Coordinate(profile22, 0.025, 0.015, 0.005, 0), Coordinate(profile22, 0.025, 0.015, 0.005, 1))
8647: stepName = "profile22.End"
8648: validation24 = profile22.[End](1)
8649: If CInt(validation24) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation24))
8650: stepName = "profile22.Visible"
8651: profile22.Visible = False
8652: stepName = "doc.HoleDataCollection.Add"
8653: holedata25 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.006, 0.0, 0.0, 0.0, 0.0, 0)
8654: stepName = "helpers.BodyVolume"
8655: volume27 = BodyVolume(doc)
8656: stepName = "model.Holes.AddThroughAll"
8657: hole26 = model.Holes.AddThroughAll(profile22, 1, holedata25)
8658: stepName = "helpers.CheckFeature"
8659: CheckFeature(doc, hole26, volume27, "change", "model.Holes.AddThroughAll", False)
            Case "D06a"
8661: stepName = "helpers.BasePlane"
8662: plane1 = BasePlane(doc, "XY")
8663: stepName = "doc.ProfileSets.Add"
8664: ps2 = doc.ProfileSets.Add()
8665: stepName = "ps2.Profiles.Add"
8666: profile3 = ps2.Profiles.Add(plane1)
8667: stepName = "profile3.Lines2d.AddBy2Points"
8668: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.06, 0.0, 0.0, 0), Coordinate(profile3, 0.06, 0.0, 0.0, 1))
8669: stepName = "profile3.Dimensions.Constraint"
8670: profile3.Dimensions.Constraint = False
8671: stepName = "profile3.Dimensions.AddLength"
8672: dimension5 = profile3.Dimensions.AddLength(line4)
8673: stepName = "profile3.Lines2d.AddBy2Points"
8674: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.06, 0.0, 0.0, 0), Coordinate(profile3, 0.06, 0.0, 0.0, 1), Coordinate(profile3, 0.06, 0.02, 0.0, 0), Coordinate(profile3, 0.06, 0.02, 0.0, 1))
8675: stepName = "profile3.Dimensions.Constraint"
8676: profile3.Dimensions.Constraint = False
8677: stepName = "profile3.Dimensions.AddLength"
8678: dimension7 = profile3.Dimensions.AddLength(line6)
8679: stepName = "profile3.Lines2d.AddBy2Points"
8680: line8 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.06, 0.02, 0.0, 0), Coordinate(profile3, 0.06, 0.02, 0.0, 1), Coordinate(profile3, 0.04, 0.04, 0.0, 0), Coordinate(profile3, 0.04, 0.04, 0.0, 1))
8681: stepName = "profile3.Dimensions.Constraint"
8682: profile3.Dimensions.Constraint = False
8683: stepName = "profile3.Dimensions.AddLength"
8684: dimension9 = profile3.Dimensions.AddLength(line8)
8685: stepName = "profile3.Lines2d.AddBy2Points"
8686: line10 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.04, 0.04, 0.0, 0), Coordinate(profile3, 0.04, 0.04, 0.0, 1), Coordinate(profile3, 0.0, 0.04, 0.0, 0), Coordinate(profile3, 0.0, 0.04, 0.0, 1))
8687: stepName = "profile3.Dimensions.Constraint"
8688: profile3.Dimensions.Constraint = False
8689: stepName = "profile3.Dimensions.AddLength"
8690: dimension11 = profile3.Dimensions.AddLength(line10)
8691: stepName = "profile3.Lines2d.AddBy2Points"
8692: line12 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.04, 0.0, 0), Coordinate(profile3, 0.0, 0.04, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
8693: stepName = "profile3.Dimensions.Constraint"
8694: profile3.Dimensions.Constraint = False
8695: stepName = "profile3.Dimensions.AddLength"
8696: dimension13 = profile3.Dimensions.AddLength(line12)
8697: stepName = "profile3.Relations2d.AddKeypoint"
8698: profile3.Relations2d.AddKeypoint(line4, 1, line6, 0)
8699: stepName = "profile3.Relations2d.AddKeypoint"
8700: profile3.Relations2d.AddKeypoint(line6, 1, line8, 0)
8701: stepName = "profile3.Relations2d.AddKeypoint"
8702: profile3.Relations2d.AddKeypoint(line8, 1, line10, 0)
8703: stepName = "profile3.Relations2d.AddKeypoint"
8704: profile3.Relations2d.AddKeypoint(line10, 1, line12, 0)
8705: stepName = "profile3.Relations2d.AddFix"
8706: profile3.Relations2d.AddFix(line4)
8707: stepName = "profile3.End"
8708: validation14 = profile3.[End](12)
8709: If CInt(validation14) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation14))
8710: stepName = "profile3.Visible"
8711: profile3.Visible = False
8712: stepName = "helpers.BodyVolume"
8713: volume15 = BodyVolume(doc)
8714: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
8715: array174 = TypedArray("Profile", New Object() {profile3})
8716: model = doc.Models.AddFiniteExtrudedProtrusion(1, array174, PlaneSide(plane1, 2, 2), 0.01)
8717: stepName = "helpers.CheckFeature"
8718: CheckFeature(doc, model, volume15, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
8719: stepName = "model.ExtrudedProtrusions.Item"
8720: feature16 = model.ExtrudedProtrusions.Item(1)
8721: stepName = "helpers.FaceAt"
8722: face17 = FaceAt(model, 0.02, 0.02, 0.01, 0, 0, 1)
8723: stepName = "doc.RefPlanes.AddParallelByDistance"
8724: plane18 = doc.RefPlanes.AddParallelByDistance(face17, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
8725: stepName = "doc.ProfileSets.Add"
8726: ps19 = doc.ProfileSets.Add()
8727: stepName = "ps19.Profiles.Add"
8728: profile20 = ps19.Profiles.Add(plane18)
8729: stepName = "profile20.Holes2d.Add"
8730: point21 = profile20.Holes2d.Add(Coordinate(profile20, 0.02, 0.02, 0.01, 0), Coordinate(profile20, 0.02, 0.02, 0.01, 1))
8731: stepName = "profile20.End"
8732: validation22 = profile20.[End](1)
8733: If CInt(validation22) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation22))
8734: stepName = "profile20.Visible"
8735: profile20.Visible = False
8736: stepName = "doc.HoleDataCollection.Add"
8737: holedata23 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.01, 0.0, 0.0, 0.0, 0.0, 0)
8738: stepName = "helpers.BodyVolume"
8739: volume25 = BodyVolume(doc)
8740: stepName = "model.Holes.AddThroughAll"
8741: hole24 = model.Holes.AddThroughAll(profile20, 1, holedata23)
8742: stepName = "helpers.CheckFeature"
8743: CheckFeature(doc, hole24, volume25, "change", "model.Holes.AddThroughAll", False)
            Case Else
8745: Throw New Exception("No emitted design: " & id)
        End Select
        Catch ex As Exception
8748: If flangeDiagnosticText <> "" Then LogMessage(id & ": " & flangeDiagnosticText)
8749: If Not ex.Data.Contains("FixtureLine") Then ex.Data("FixtureLine") = Erl()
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
8760: Return ConvertLibrary(DirectCast(library, System.Runtime.InteropServices.ComTypes.ITypeLib))
    End Function
    Public Shared Function ConvertLibrary(ByVal library As System.Runtime.InteropServices.ComTypes.ITypeLib) As System.Reflection.Assembly
8763: Dim name As String = System.Runtime.InteropServices.Marshal.GetTypeLibName(library)
8764: If Cache.ContainsKey(name) Then Return Cache(name)
8765: Dim converter As New System.Runtime.InteropServices.TypeLibConverter()
8766: Dim result As System.Reflection.Assembly = converter.ConvertTypeLibToAssembly(library, "Interop." & name & ".dll", System.Runtime.InteropServices.TypeLibImporterFlags.None, New InteropSink(), Nothing, Nothing, "Interop." & name, Nothing)
        Cache.Add(name, result)
8768: Return result
    End Function
End Class

'@
Add-Type -TypeDefinition $source -Language VisualBasic -ReferencedAssemblies 'System.dll','System.Core.dll','Microsoft.VisualBasic.dll','System.Web.Extensions.dll'
$designs = @'
[{"id":"P01a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":6000,"bbox":[[-10,-15,0],[10,15,10]]}},{"id":"P01b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":7200,"bbox":[[-10,-15,0],[10,15,12]]}},{"id":"P02a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":62831.85,"bbox":[[-30,-30,0],[30,30,40]]}},{"id":"P02b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":47123.89,"bbox":[[null,null,0],[null,null,40]],"hints":[{"bbox":[[null,null,-40],[null,null,0]],"text":"It sits below the XY plane (upside down). Fig. 2 shows how to keep it above."}]}},{"id":"P03a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":5803.65,"bbox":[[-10,-15,0],[10,15,10]]}},{"id":"P03b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":5671.7,"bbox":[[-10,-15,0],[10,15,10]]}},{"id":"P04a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":5991.42,"bbox":[[-10,-15,0],[10,15,10]]}},{"id":"P04b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":5980.69,"bbox":[[-10,-15,0],[10,15,10]]}},{"id":"P04c","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":5982.83,"bbox":[[-10,-15,0],[10,15,10]],"hints":[{"volume":5961.36,"text":"Both edges look like R3, so it was probably made from P04b. Open P04a (R2), add the second edge to the same fillet, and Save As P04c."}]}},{"id":"P04d","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":null,"bbox":[[-10,-15,0],[10,15,10]],"manual":"How the radius changes between the two ends is up to the app, so we compare the volume by hand (about 5990.7 mm\u00b3 if the radius grows evenly from R1 at the bottom to R3 at the top)."}},{"id":"P04e","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":null,"bbox":[[-10,-15,0],[10,15,10]],"manual":"By symmetry, the evenly varying fillet has the same volume as P04d (about 5990.7 mm\u00b3), so we compare the volume by hand."}},{"id":"P05a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":5990,"bbox":[[-10,-15,0],[10,15,10]]}},{"id":"P05b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":5977.5,"bbox":[[-10,-15,0],[10,15,10]]}},{"id":"P05c","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":5980,"bbox":[[-10,-15,0],[10,15,10]],"hints":[{"volume":5960,"text":"Both distances look like 2. Distance 1 is 1, Distance 2 is 2."}]}},{"id":"P05d","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":5980,"bbox":[[-10,-15,0],[10,15,10]],"manual":"Flip swaps the 1 and the 2 between the faces, so its numbers match your P05c on purpose; we check by hand that the 2 is on the other face. P05d must not be the same as P05c.","hints":[{"volume":5960,"text":"Both distances look like 2. Distance 1 is 1, Distance 2 is 2."}]}},{"id":"P05e","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":5976.91,"bbox":[[-10,-15,0],[10,15,10]],"hints":[{"volume":5930.72,"text":"The cut is 2 \u00d7 3.46, not 2 \u00d7 1.15: the angle looks like 60\u00b0, or it was measured from the other face. Check the Angle is 30; if it is, write on the card that the app measured it from the other face."},{"volume":5960,"text":"Both sides of the cut look like 2: the angle may still be 45\u00b0. Set the Angle to 30."}]}},{"id":"P05f","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":5976.91,"bbox":[[-10,-15,0],[10,15,10]],"manual":"Flip moves the 2 to the other face, so its numbers match your P05e on purpose; we check by hand that the 2 runs along the other face. P05f must not be the same as P05e.","hints":[{"volume":5930.72,"text":"The cut is 2 \u00d7 3.46, not 2 \u00d7 1.15: the angle looks like 60\u00b0, or it was measured from the other face. Check the Angle is 30; if it is, write on the card that the app measured it from the other face."},{"volume":5960,"text":"Both sides of the cut look like 2: the angle may still be 45\u00b0. Set the Angle to 30."}]}},{"id":"P06a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":2098.5,"bbox":[[-10,-15,0],[10,15,10]]}},{"id":"P06b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":2672,"bbox":[[-10,-15,0],[10,15,10]]}},{"id":"P07a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":11623.01,"bbox":[[0,0,0],[60,40,5]]}},{"id":"P07b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":11497.35,"bbox":[[0,0,0],[60,40,5]]}},{"id":"P08a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":13288.94,"bbox":[[-30,-30,0],[30,30,5]]}},{"id":"P08b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":13006.19,"bbox":[[-30,-30,0],[30,30,5]]}},{"id":"P09a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":6250,"bbox":[[-10,-20,0],[10,20,10]]}},{"id":"P09b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":6300,"bbox":[[-10,-20,0],[10,20,10]]}},{"id":"P10a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":825.71}},{"id":"P10b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":1290.17}},{"id":"P11a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"bbox":[[-10,-10,0],[10,10,30]]}},{"id":"P11b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"bbox":[[-10,-10,0],[10,10,40]]}},{"id":"P12a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":6000,"size":[20,30,10]}},{"id":"P12b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":9375,"size":[25,30,12.5]}},{"id":"P13a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":392.7,"bbox":[[-5,-5,15],[5,5,20]]}},{"id":"P13b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":392.7,"bbox":[[-5,-5,20],[5,5,25]]}},{"id":"P14a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":299.43}},{"id":"P14b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":318.09}},{"id":"P15a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":6000,"bbox":[[-10,-15,0],[10,15,10]]}},{"id":"P15b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":6000,"bbox":[[-10,-15,0],[10,15,10]]}},{"id":"P16a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":392.7,"size":[5,5,20]}},{"id":"S01a","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"volume":12000,"bbox":[[0,0,0],[100,60,2]]}},{"id":"S01b","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2.5,"bend_radius":1,"k_factor":0.44},"volume":15000,"bbox":[[0,0,0],[100,60,2.5]]}},{"id":"S02a","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"volume":15428.32,"bbox":[[0,0,0],[100,null,20]]}},{"id":"S02b","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"volume":16428.32,"bbox":[[0,0,0],[100,null,25]]}},{"id":"S02c","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"manual":"The volume depends on the option you picked; we compare it by hand."}},{"id":"S02d","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"manual":"The volume depends on the option you picked; we compare it by hand."}},{"id":"S02e","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"manual":"The volume depends on the option you picked; we compare it by hand."}},{"id":"S02f","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"bbox":[[0,0,0],[100,null,20]],"manual":"A part-width flange adds bend reliefs at its ends; we compare it by hand."}},{"id":"S02g","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"bbox":[[0,0,0],[100,null,20]],"manual":"A part-width flange adds bend reliefs at its ends; we compare it by hand."}},{"id":"S02h","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"volume":15428.32,"bbox":[[0,0,0],[100,null,20]],"manual":"The relief depth doesn't change this part's shape, so we check the setting in the file by hand."}},{"id":"S02i","scripted":false,"why_not":"Installed ordered Solid Edge 2026 has no bend-transition choice for a flange: probed on a real install (2026-11-22) the members of Flange (50), MultiEdgeFlange (59) and ContourFlange (64), the 26 arguments of MultiEdgeFlanges.Add and Flanges.Add, and the 26 sheet-metal rules of the document; none selects how the bends of a flange meet (the only member with Transition in its name on the sheet-metal document switches the solution manager), and a COM setter probe of a BendTransition member was rejected","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"manual":"We check the bend transition by hand."}},{"id":"S03a","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"bbox":[[0,0,0],[null,null,20]],"hints":[{"bbox":[[null,null,null],[null,null,25]],"text":"The flanges are 25 tall; the recipe says 20. Also check the bend radius is 1: a new rule can default it to the thickness (2)."}]}},{"id":"S03b","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"bbox":[[0,0,0],[null,null,20]],"differs_from":"a","hints":[{"bbox":[[null,null,null],[null,null,25]],"text":"The flanges are 25 tall; the recipe says 20. Also check the bend radius is 1: a new rule can default it to the thickness (2)."}]}},{"id":"S03c","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"bbox":[[0,0,0],[null,null,20]],"differs_from":"a","hints":[{"bbox":[[null,null,null],[null,null,25]],"text":"The flanges are 25 tall; the recipe says 20. Also check the bend radius is 1: a new rule can default it to the thickness (2)."}]}},{"id":"S03d","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"bbox":[[0,0,0],[null,null,20]],"differs_from":"a","hints":[{"bbox":[[null,null,null],[null,null,25]],"text":"The flanges are 25 tall; the recipe says 20. Also check the bend radius is 1: a new rule can default it to the thickness (2)."}]}},{"id":"S03e","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"bbox":[[0,0,0],[null,null,20]],"differs_from":"a","hints":[{"bbox":[[null,null,null],[null,null,25]],"text":"The flanges are 25 tall; the recipe says 20. Also check the bend radius is 1: a new rule can default it to the thickness (2)."}]}},{"id":"S03f","scripted":false,"why_not":"Probed 2026 CE full-width/default round bend relief with the specified circular corner relief leaves this twin identical to S03a (volume, faces, bounds and vertex fingerprint); cannot satisfy differs_from while preserving the requested defaults","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"bbox":[[0,0,0],[null,null,20]],"differs_from":"a","hints":[{"bbox":[[null,null,null],[null,null,25]],"text":"The flanges are 25 tall; the recipe says 20. Also check the bend radius is 1: a new rule can default it to the thickness (2)."}]}},{"id":"S04a","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"volume":16970.8}},{"id":"S04b","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"volume":17027.88}},{"id":"S04c","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"manual":"A double hem has values the recipe leaves as they come; we check it by hand.","differs_from":"a"}},{"id":"S04d","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"manual":"A teardrop hem has values the recipe leaves as they come; we check it by hand.","differs_from":"a"}},{"id":"S04e","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"manual":"A rolled hem has values the recipe leaves as they come; we check it by hand.","differs_from":"a"}},{"id":"S04f","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"volume":16970.8,"manual":"Folding the hem the other way keeps the same size and volume, so we check the direction in the file by hand."}},{"id":"S04g","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"manual":"A longer hem has values the recipe leaves as they come; we check it by hand.","differs_from":"a"}},{"id":"S05a","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"bbox":[[0,0,0],[null,null,20]],"hints":[{"bbox":[[null,null,null],[null,null,25]],"text":"The flanges are 25 tall; the recipe says 20. Also check the bend radius is 1: a new rule can default it to the thickness (2)."}],"flat":[116.95,76.95]}},{"id":"S06a","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"volume":15428.32}},{"id":"S06b","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"volume":15428.32}},{"id":"S06c","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"volume":15428.32,"manual":"The relief width doesn't change this part's size or volume, so we check the setting in the file by hand."}},{"id":"S06d","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"volume":15428.32,"manual":"The relief shape doesn't change this part's size or volume, so we check the setting in the file by hand."}},{"id":"S07a","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"volume":11996.14,"bbox":[[0,0,0],[100,60,2]]}},{"id":"S07b","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"volume":11989.27,"bbox":[[0,0,0],[100,60,2]]}},{"id":"S07c","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"volume":11984.55,"bbox":[[0,0,0],[100,60,2]]}},{"id":"S13a","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"volume":11943.45,"bbox":[[0,0,0],[100,60,2]]}},{"id":"S13b","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"volume":11830.35,"bbox":[[0,0,0],[100,60,2]]}},{"id":"S13c","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"volume":11660.71,"bbox":[[0,0,0],[100,60,2]]}},{"id":"S13d","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"volume":11660.71,"bbox":[[0,0,0],[100,60,2]],"flat":[100,60]}},{"id":"A01a","scripted":true,"why_not":"","progid":"SolidEdge.AssemblyDocument","suffix":".asm","expect":{}},{"id":"A01b","scripted":true,"why_not":"","progid":"SolidEdge.AssemblyDocument","suffix":".asm","expect":{}},{"id":"A01c","scripted":true,"why_not":"","progid":"SolidEdge.AssemblyDocument","suffix":".asm","expect":{}},{"id":"A01d","scripted":true,"why_not":"","progid":"SolidEdge.AssemblyDocument","suffix":".asm","expect":{}},{"id":"A01e","scripted":true,"why_not":"","progid":"SolidEdge.AssemblyDocument","suffix":".asm","expect":{}},{"id":"A02a","scripted":true,"why_not":"","progid":"SolidEdge.AssemblyDocument","suffix":".asm","expect":{}},{"id":"A02b","scripted":true,"why_not":"","progid":"SolidEdge.AssemblyDocument","suffix":".asm","expect":{}},{"id":"A03a","scripted":true,"why_not":"","progid":"SolidEdge.AssemblyDocument","suffix":".asm","expect":{}},{"id":"A03b","scripted":true,"why_not":"","progid":"SolidEdge.AssemblyDocument","suffix":".asm","expect":{}},{"id":"A04a","scripted":true,"why_not":"","progid":"SolidEdge.AssemblyDocument","suffix":".asm","expect":{}},{"id":"A04b","scripted":true,"why_not":"","progid":"SolidEdge.AssemblyDocument","suffix":".asm","expect":{}},{"id":"A05a","scripted":true,"why_not":"","progid":"SolidEdge.AssemblyDocument","suffix":".asm","expect":{}},{"id":"A05b","scripted":true,"why_not":"","progid":"SolidEdge.AssemblyDocument","suffix":".asm","expect":{}},{"id":"A06a","scripted":true,"why_not":"","progid":"SolidEdge.AssemblyDocument","suffix":".asm","expect":{}},{"id":"A06b","scripted":true,"why_not":"","progid":"SolidEdge.AssemblyDocument","suffix":".asm","expect":{}},{"id":"A07a","scripted":true,"why_not":"","progid":"SolidEdge.AssemblyDocument","suffix":".asm","expect":{}},{"id":"A07b","scripted":true,"why_not":"","progid":"SolidEdge.AssemblyDocument","suffix":".asm","expect":{}},{"id":"A08a","scripted":true,"why_not":"","progid":"SolidEdge.AssemblyDocument","suffix":".asm","expect":{}},{"id":"A08b","scripted":true,"why_not":"","progid":"SolidEdge.AssemblyDocument","suffix":".asm","expect":{}},{"id":"A09a","scripted":true,"why_not":"","progid":"SolidEdge.AssemblyDocument","suffix":".asm","expect":{}},{"id":"A09b","scripted":true,"why_not":"","progid":"SolidEdge.AssemblyDocument","suffix":".asm","expect":{}},{"id":"A10a","scripted":true,"why_not":"","progid":"SolidEdge.AssemblyDocument","suffix":".asm","expect":{}},{"id":"A10b","scripted":true,"why_not":"","progid":"SolidEdge.AssemblyDocument","suffix":".asm","expect":{}},{"id":"S08a","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"manual":"The size depends on which side the thickness went; we compare it by hand."}},{"id":"S08b","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"manual":"The size depends on which side the thickness went; we compare it by hand."}},{"id":"S09a","scripted":false,"why_not":"Contour flange on an existing edge: ContourFlanges.Add (22 arguments, the last is the chained edge set) was probed on Solid Edge 2026 with the open profile, the edge and the end-of-edge or finite extent, but the first five arguments are required and the call was not accepted with the values tried (ContourFlanges.Add flags: nine required, then optional; the last probe failed on the relief enum name), so no working call is confirmed; the base contour flange (Models.AddBaseContourFlange) is confirmed and used for S08","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"bbox":[[0,null,0],[100,null,null]],"manual":"The flange shape depends on the edge options; we compare it by hand."}},{"id":"S09b","scripted":false,"why_not":"Contour flange on an existing edge: ContourFlanges.Add (22 arguments, the last is the chained edge set) was probed on Solid Edge 2026 with the open profile, the edge and the end-of-edge or finite extent, but the first five arguments are required and the call was not accepted with the values tried (ContourFlanges.Add flags: nine required, then optional; the last probe failed on the relief enum name), so no working call is confirmed; the base contour flange (Models.AddBaseContourFlange) is confirmed and used for S08","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"bbox":[[0,null,0],[100,null,null]],"manual":"The flange shape depends on the edge options; we compare it by hand."}},{"id":"S10a","scripted":false,"why_not":"Probed on Solid Edge 2026: Bends.Add takes one bend-line profile sketched on a flat face, an angle, a fixed side, a moving side and a direction, and folds that one sheet about the line (a 100 x 60 plate with a line at y 30 folded 90 degrees gave bounds y 28.477 to 60, z 0 to 31.523); Tabs has only AddTab (one more flat face), and no member of Bends, Tabs, Flanges, ContourFlanges or Unbends takes two separate faces and joins them with a bend","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"bbox":[[0,0,0],[100,null,30]],"manual":"The bend depends on its options; we compare it by hand."}},{"id":"S11a","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"volume":15390.62,"bbox":[[0,0,0],[100,76.95,2]]}},{"id":"S11b","scripted":false,"why_not":"Refold: Unbends.Add works (S11a measured 15390.619 mm3, flat to y 76.953) but Rebends.Add(pBends) on Solid Edge 2026 rejected the unbend feature, its array, the flange and an array of the flange (invalid cast or no such interface), and accepted one face of the unbend feature without refolding (volume stayed 15390.619 mm3, flat), so no confirmed call refolds the bend","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"volume":15428.32,"bbox":[[0,0,0],[100,null,20]]}},{"id":"S12a","scripted":false,"why_not":"Refold: Unbends.Add works (S11a measured 15390.619 mm3, flat to y 76.953) but Rebends.Add(pBends) on Solid Edge 2026 rejected the unbend feature, its array, the flange and an array of the flange (invalid cast or no such interface), and accepted one face of the unbend feature without refolding (volume stayed 15390.619 mm3, flat), so no confirmed call refolds the bend","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"volume":14780.78,"bbox":[[0,0,0],[100,null,20]]}},{"id":"S14a","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{}},{"id":"S15a","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{}},{"id":"S15b","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{}},{"id":"X01a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":2000,"bbox":[[0,0,0],[50,10,5]]}},{"id":"X01b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":2000,"bbox":[[0,0,0],[50,10,5]]}},{"id":"X01c","scripted":false,"why_not":"Solid Edge extrudes every closed region of the profile it is given and has no call to pick some regions of one sketch, so this region selection cannot be made","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":1000,"bbox":[[30,0,0],[50,10,5]]}},{"id":"X02a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":5607.3,"bbox":[[-20,-15,0],[20,15,5]],"hints":[{"volume":6000,"text":"The block is solid: the extrude took the disc too. Take only the region between the circle and the rectangle."}]}},{"id":"X02b","scripted":false,"why_not":"Solid Edge extrudes every closed region of the profile it is given and has no call to pick some regions of one sketch, so this region selection cannot be made","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":392.7,"bbox":[[-5,-5,0],[5,5,5]]}},{"id":"X02c","scripted":false,"why_not":"Solid Edge extrudes every closed region of the profile it is given and has no call to pick some regions of one sketch, so this region selection cannot be made","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":6000,"bbox":[[-20,-15,0],[20,15,5]]}},{"id":"X03a","scripted":false,"why_not":"Solid Edge extrudes every closed region of the profile it is given and has no call to pick some regions of one sketch, so this region selection cannot be made","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":500,"bbox":[[20,10,0],[30,20,5]]}},{"id":"X03b","scripted":false,"why_not":"Solid Edge extrudes every closed region of the profile it is given and has no call to pick some regions of one sketch, so this region selection cannot be made","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":3000,"bbox":[[0,0,0],[30,20,5]]}},{"id":"X03c","scripted":false,"why_not":"Solid Edge extrudes every closed region of the profile it is given and has no call to pick some regions of one sketch, so this region selection cannot be made","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":5500,"bbox":[[0,0,0],[50,30,5]]}},{"id":"X04a","scripted":false,"why_not":"The profile has to be closed by a projected (associative) edge of the model; Solid Edge would need an included edge in the sketch, and drawing a line over the edge instead is a different sketch","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":6500,"bbox":[[-10,-15,0],[10,15,15]]}},{"id":"X04b","scripted":false,"why_not":"The profile has to be closed by a projected (associative) edge of the model; Solid Edge would need an included edge in the sketch, and drawing a line over the edge instead is a different sketch","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":5700,"bbox":[[-10,-15,0],[10,15,10]]}},{"id":"X05a","scripted":false,"why_not":"Solid Edge extrudes every closed region of the profile it is given and has no call to pick some regions of one sketch, so this region selection cannot be made","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":6000,"bbox":[[0,0,0],[50,20,10]]}},{"id":"X05b","scripted":false,"why_not":"Solid Edge extrudes every closed region of the profile it is given and has no call to pick some regions of one sketch, so this region selection cannot be made","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":8000,"bbox":[[0,0,0],[50,20,15]]}},{"id":"X06a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":785.4,"bbox":[[-10,0,0],[10,10,5]]}},{"id":"X06b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":785.4,"bbox":[[-10,0,0],[10,10,5]]}},{"id":"X06c","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":1392.7,"bbox":[[-15,-5,0],[15,5,5]]}},{"id":"X07a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":6000,"bbox":[[-10,-15,0],[10,15,10]]}},{"id":"X07b","scripted":false,"why_not":"Solid Edge extrudes every closed region of the profile it is given and has no call to pick some regions of one sketch, so this region selection cannot be made","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":6000,"bbox":[[-10,-15,0],[10,15,10]]}},{"id":"X08a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":5980.69,"bbox":[[-10,-15,0],[10,15,10]]}},{"id":"X08b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":5946.35,"bbox":[[-10,-15,0],[10,15,10]]}},{"id":"X09a","scripted":false,"why_not":"A closed, smooth interpolation spline through points has no confirmed Solid Edge call; a spline closed by repeating its first point makes a corner at the join, so the shape would differ","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"bbox":[[null,null,0],[null,null,5]]}},{"id":"X10a","scripted":false,"why_not":"Solid Edge has no Coil feature with pitch/revolution/height sizing, taper and spiral types from one circle; its helical tools take different inputs, so this feature cannot be reproduced exactly","progid":"SolidEdge.PartDocument","suffix":".par","expect":{}},{"id":"X10b","scripted":false,"why_not":"Solid Edge has no Coil feature with pitch/revolution/height sizing, taper and spiral types from one circle; its helical tools take different inputs, so this feature cannot be reproduced exactly","progid":"SolidEdge.PartDocument","suffix":".par","expect":{}},{"id":"X10c","scripted":false,"why_not":"Solid Edge has no Coil feature with pitch/revolution/height sizing, taper and spiral types from one circle; its helical tools take different inputs, so this feature cannot be reproduced exactly","progid":"SolidEdge.PartDocument","suffix":".par","expect":{}},{"id":"X10d","scripted":false,"why_not":"Solid Edge has no Coil feature with pitch/revolution/height sizing, taper and spiral types from one circle; its helical tools take different inputs, so this feature cannot be reproduced exactly","progid":"SolidEdge.PartDocument","suffix":".par","expect":{}},{"id":"X10e","scripted":false,"why_not":"Solid Edge has no Coil feature with pitch/revolution/height sizing, taper and spiral types from one circle; its helical tools take different inputs, so this feature cannot be reproduced exactly","progid":"SolidEdge.PartDocument","suffix":".par","expect":{}},{"id":"X10f","scripted":false,"why_not":"Solid Edge has no Coil feature with pitch/revolution/height sizing, taper and spiral types from one circle; its helical tools take different inputs, so this feature cannot be reproduced exactly","progid":"SolidEdge.PartDocument","suffix":".par","expect":{}},{"id":"X10g","scripted":false,"why_not":"Solid Edge has no Coil feature with pitch/revolution/height sizing, taper and spiral types from one circle; its helical tools take different inputs, so this feature cannot be reproduced exactly","progid":"SolidEdge.PartDocument","suffix":".par","expect":{}},{"id":"X11a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{}},{"id":"X11b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{}},{"id":"X12a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{}},{"id":"X12b","scripted":false,"why_not":"Solid Edge takes a pattern direction from the reference plane axes and has no confirmed way to flip one direction on its own","progid":"SolidEdge.PartDocument","suffix":".par","expect":{}},{"id":"X12c","scripted":false,"why_not":"Solid Edge takes a pattern direction from the reference plane axes and has no confirmed way to flip one direction on its own","progid":"SolidEdge.PartDocument","suffix":".par","expect":{}},{"id":"X13a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{}},{"id":"X13b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{}},{"id":"X14a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{}},{"id":"X14b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{}},{"id":"X15a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{}},{"id":"X15b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{}},{"id":"E01a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":6000,"bbox":[[-10,-15,0],[10,15,10]]}},{"id":"E01b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":6000,"bbox":[[-10,-15,-5],[10,15,5]]}},{"id":"E01c","scripted":false,"why_not":"The finite extrusion call takes one distance and a side or a symmetric pair; two independent distances (10 up, 4 down) are not exposed","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":8400,"bbox":[[-10,-15,-4],[10,15,10]]}},{"id":"E01d","scripted":false,"why_not":"The first feature of a part has to be a finite extrusion; between-plane and to-plane extents exist only for later features, so this base feature cannot be made","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":7200,"bbox":[[-10,-15,0],[10,15,12]]}},{"id":"E01e","scripted":false,"why_not":"The first feature of a part has to be a finite extrusion; between-plane and to-plane extents exist only for later features, so this base feature cannot be made","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":9000,"bbox":[[-10,-15,-3],[10,15,12]]}},{"id":"E01f","scripted":false,"why_not":"The finite extrusion call has no draft angle, so the tapered extent cannot be set","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":5572.76,"bbox":[[-10,-15,0],[10,15,10]],"hints":[{"volume":6447.65,"text":"The taper went outward, so the block widens as it rises. Use \u22125\u00b0 (or flip the taper) so it narrows."}]}},{"id":"E02a","scripted":false,"why_not":"An ordered Solid Edge part joins an overlapping protrusion into its one body, so a second separate solid body is not made","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":9015.93,"bbox":[[-10,-15,0],[10,15,15]],"hints":[{"volume":7005.31,"text":"The cylinder joined the block. For a, the operation is New Solid, so it stays a second body."}]}},{"id":"E02b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":7005.31,"bbox":[[-10,-15,0],[10,15,15]]}},{"id":"E02c","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":3989.38,"bbox":[[-10,-15,0],[10,15,10]]}},{"id":"E02d","scripted":false,"why_not":"Solid Edge has no Intersect operation for an extruded protrusion that keeps only the overlap with the existing body","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":2010.62,"bbox":[[-8,-8,0],[8,8,10]]}},{"id":"E02e","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":3989.38,"bbox":[[-10,-15,0],[10,15,10]]}},{"id":"E03a","scripted":false,"why_not":"Solid Edge has no confirmed scripting call that splits one ordered solid into two bodies, trims it, or splits its face with a plane or surface tool","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":60000,"bbox":[[0,0,0],[100,60,10]],"hints":[{"volume":18000,"text":"Only the x 0\u202630 side is left. For a, the method is Split Solid, so both bodies stay."},{"volume":42000,"text":"Only the x 30\u2026100 side is left. For a, the method is Split Solid, so both bodies stay."}]}},{"id":"E03b","scripted":false,"why_not":"Solid Edge has no confirmed scripting call that splits one ordered solid into two bodies, trims it, or splits its face with a plane or surface tool","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":18000,"bbox":[[0,0,0],[30,60,10]],"hints":[{"volume":42000,"text":"The wrong side was removed: b keeps x 0\u202630 and removes the +X side."}]}},{"id":"E03c","scripted":false,"why_not":"Solid Edge has no confirmed scripting call that splits one ordered solid into two bodies, trims it, or splits its face with a plane or surface tool","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":42000,"bbox":[[30,0,0],[100,60,10]],"hints":[{"volume":18000,"text":"The wrong side was removed: c keeps x 30\u2026100 and removes the \u2212X side."}]}},{"id":"E03d","scripted":false,"why_not":"Solid Edge has no confirmed scripting call that splits one ordered solid into two bodies, trims it, or splits its face with a plane or surface tool","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":60000,"bbox":[[0,0,0],[100,60,10]],"manual":"Splitting with a surface gives the same bodies as the work plane, so we check the method in the file by hand."}},{"id":"E03e","scripted":false,"why_not":"Solid Edge has no confirmed scripting call that splits one ordered solid into two bodies, trims it, or splits its face with a plane or surface tool","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":60000,"differs_from":"a"}},{"id":"D01a","scripted":false,"why_not":"Drawings (Solid Edge Draft documents) are not built yet: the sheet, view and saved-drawing calls have not been checked against an installed Solid Edge, and the Fusion-only drawings also need model recipes (F01a, F04a, F10a) that this program does not have","progid":"SolidEdge.PartDocument","suffix":".par","expect":{}},{"id":"D01b","scripted":false,"why_not":"Drawings (Solid Edge Draft documents) are not built yet: the sheet, view and saved-drawing calls have not been checked against an installed Solid Edge, and the Fusion-only drawings also need model recipes (F01a, F04a, F10a) that this program does not have","progid":"SolidEdge.PartDocument","suffix":".par","expect":{}},{"id":"D01c","scripted":false,"why_not":"Drawings (Solid Edge Draft documents) are not built yet: the sheet, view and saved-drawing calls have not been checked against an installed Solid Edge, and the Fusion-only drawings also need model recipes (F01a, F04a, F10a) that this program does not have","progid":"SolidEdge.PartDocument","suffix":".par","expect":{}},{"id":"D01d","scripted":false,"why_not":"Drawings (Solid Edge Draft documents) are not built yet: the sheet, view and saved-drawing calls have not been checked against an installed Solid Edge, and the Fusion-only drawings also need model recipes (F01a, F04a, F10a) that this program does not have","progid":"SolidEdge.PartDocument","suffix":".par","expect":{}},{"id":"D01e","scripted":false,"why_not":"Drawings (Solid Edge Draft documents) are not built yet: the sheet, view and saved-drawing calls have not been checked against an installed Solid Edge, and the Fusion-only drawings also need model recipes (F01a, F04a, F10a) that this program does not have","progid":"SolidEdge.PartDocument","suffix":".par","expect":{}},{"id":"D01f","scripted":false,"why_not":"Drawings (Solid Edge Draft documents) are not built yet: the sheet, view and saved-drawing calls have not been checked against an installed Solid Edge, and the Fusion-only drawings also need model recipes (F01a, F04a, F10a) that this program does not have","progid":"SolidEdge.PartDocument","suffix":".par","expect":{}},{"id":"D01g","scripted":false,"why_not":"Drawings (Solid Edge Draft documents) are not built yet: the sheet, view and saved-drawing calls have not been checked against an installed Solid Edge, and the Fusion-only drawings also need model recipes (F01a, F04a, F10a) that this program does not have","progid":"SolidEdge.PartDocument","suffix":".par","expect":{}},{"id":"D01h","scripted":false,"why_not":"Drawings (Solid Edge Draft documents) are not built yet: the sheet, view and saved-drawing calls have not been checked against an installed Solid Edge, and the Fusion-only drawings also need model recipes (F01a, F04a, F10a) that this program does not have","progid":"SolidEdge.PartDocument","suffix":".par","expect":{}},{"id":"D02a","scripted":false,"why_not":"Drawings (Solid Edge Draft documents) are not built yet: the sheet, view and saved-drawing calls have not been checked against an installed Solid Edge, and the Fusion-only drawings also need model recipes (F01a, F04a, F10a) that this program does not have","progid":"SolidEdge.PartDocument","suffix":".par","expect":{}},{"id":"D03a","scripted":false,"why_not":"Drawings (Solid Edge Draft documents) are not built yet: the sheet, view and saved-drawing calls have not been checked against an installed Solid Edge, and the Fusion-only drawings also need model recipes (F01a, F04a, F10a) that this program does not have","progid":"SolidEdge.PartDocument","suffix":".par","expect":{}},{"id":"D03b","scripted":false,"why_not":"Drawings (Solid Edge Draft documents) are not built yet: the sheet, view and saved-drawing calls have not been checked against an installed Solid Edge, and the Fusion-only drawings also need model recipes (F01a, F04a, F10a) that this program does not have","progid":"SolidEdge.PartDocument","suffix":".par","expect":{}},{"id":"D03c","scripted":false,"why_not":"Drawings (Solid Edge Draft documents) are not built yet: the sheet, view and saved-drawing calls have not been checked against an installed Solid Edge, and the Fusion-only drawings also need model recipes (F01a, F04a, F10a) that this program does not have","progid":"SolidEdge.PartDocument","suffix":".par","expect":{}},{"id":"D04a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":9608.63,"bbox":[[0,0,0],[40,30,30]]}},{"id":"D05a","scripted":false,"why_not":"Drawings (Solid Edge Draft documents) are not built yet: the sheet, view and saved-drawing calls have not been checked against an installed Solid Edge, and the Fusion-only drawings also need model recipes (F01a, F04a, F10a) that this program does not have","progid":"SolidEdge.PartDocument","suffix":".par","expect":{}},{"id":"D06a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":21214.6,"bbox":[[0,0,0],[60,40,10]]}},{"id":"D07a","scripted":false,"why_not":"Drawings (Solid Edge Draft documents) are not built yet: the sheet, view and saved-drawing calls have not been checked against an installed Solid Edge, and the Fusion-only drawings also need model recipes (F01a, F04a, F10a) that this program does not have","progid":"SolidEdge.PartDocument","suffix":".par","expect":{}},{"id":"D08a","scripted":false,"why_not":"Drawings (Solid Edge Draft documents) are not built yet: the sheet, view and saved-drawing calls have not been checked against an installed Solid Edge, and the Fusion-only drawings also need model recipes (F01a, F04a, F10a) that this program does not have","progid":"SolidEdge.PartDocument","suffix":".par","expect":{}},{"id":"D08b","scripted":false,"why_not":"Drawings (Solid Edge Draft documents) are not built yet: the sheet, view and saved-drawing calls have not been checked against an installed Solid Edge, and the Fusion-only drawings also need model recipes (F01a, F04a, F10a) that this program does not have","progid":"SolidEdge.PartDocument","suffix":".par","expect":{}},{"id":"D09a","scripted":false,"why_not":"Drawings (Solid Edge Draft documents) are not built yet: the sheet, view and saved-drawing calls have not been checked against an installed Solid Edge, and the Fusion-only drawings also need model recipes (F01a, F04a, F10a) that this program does not have","progid":"SolidEdge.PartDocument","suffix":".par","expect":{}},{"id":"D09b","scripted":false,"why_not":"Drawings (Solid Edge Draft documents) are not built yet: the sheet, view and saved-drawing calls have not been checked against an installed Solid Edge, and the Fusion-only drawings also need model recipes (F01a, F04a, F10a) that this program does not have","progid":"SolidEdge.PartDocument","suffix":".par","expect":{}}]
'@
[SolidEdgeFixtureBuilder]::Run($OutputFolder, $designs)
Add-Type -AssemblyName System.IO.Compression.FileSystem
$run = [SolidEdgeFixtureBuilder]::RunFolder
[IO.Compression.ZipFile]::CreateFromDirectory($run, ($run + '.zip'), [IO.Compression.CompressionLevel]::Optimal, $true)
$zip = $run + '.zip'
$rows = @()
try { $rows = @(Get-Content -Raw -Path (Join-Path $run 'results.json') | ConvertFrom-Json) } catch { }
$built = @($rows | Where-Object { $_.status -eq 'ok' }).Count
$notScripted = @($rows | Where-Object { $_.status -eq 'not_scripted' }).Count
$failed = $rows.Count - $built - $notScripted
$plural = if ($rows.Count -eq 1) { '' } else { 's' }
Write-Output ('Output folder: ' + $run)
Write-Output ([string]$rows.Count + ' recipe' + $plural + ': ' + $built + ' built, ' + $failed + ' failed, ' + $notScripted + ' not scripted (details in FixtureBuilder.log).')
Write-Output 'Next: send this zip to Dutchy in a Discord direct message:'
Write-Output $zip
# A person at a console gets the zip selected in Explorer; FIXTURE_UNATTENDED=1, a redirected or a scheduled run never opens a window.
# This script attaches to the Solid Edge you started; it never starts, shows or hides it.
if ($env:FIXTURE_UNATTENDED -ne '1' -and [Environment]::UserInteractive -and -not [Console]::IsOutputRedirected -and -not [Console]::IsInputRedirected) {
    try { Start-Process -FilePath 'explorer.exe' -ArgumentList ('/select,"' + $zip + '"') } catch { }
}
