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
    Private currentRecipe As String
    Private currentStep As String
    Private Property stepName As String
        Get
15: Return currentStep
        End Get
        Set(ByVal value As String)
            currentStep=value
19: If RunFolder IsNot Nothing AndAlso Directory.Exists(RunFolder) Then
20: Dim serializer As New JavaScriptSerializer()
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
32: Dim library As System.Runtime.InteropServices.ComTypes.ITypeLib = Nothing
33: LoadTypeLibEx(filename, 2, library)
34: Dim assembly As System.Reflection.Assembly = InteropSink.ConvertLibrary(library)
        For Each loaded As System.Reflection.Assembly In InteropSink.Cache.Values
            For Each item As Type In loaded.GetTypes()
37: If Not apiTypes.ContainsKey(item.Name) Then apiTypes.Add(item.Name, item)
            Next
        Next
        Catch ex As Exception
41: If Not ex.Data.Contains("FixtureLine") Then ex.Data("FixtureLine") = Erl()
            Throw
        End Try
    End Sub
    Private Sub InitializeInterop(ByVal app As Object)
        Try
47: If programFolder IsNot Nothing Then Return
48: Dim processId As Integer = CInt(app.ProcessID)
49: If processId = 0 Then Throw New Exception("Cannot find running Solid Edge process")
50: Dim folder As String = Path.GetDirectoryName(System.Diagnostics.Process.GetProcessById(processId).MainModule.FileName)
51: ImportLibrary(Path.Combine(folder, "Part.tlb"))
52: ImportLibrary(Path.Combine(folder, "constant.tlb"))
        programFolder = folder
        Catch ex As Exception
55: If Not ex.Data.Contains("FixtureLine") Then ex.Data("FixtureLine") = Erl()
            Throw
        End Try
    End Sub
    Private Function ApiType(ByVal name As String) As Type
        Try
61: If apiTypes.ContainsKey(name) Then Return apiTypes(name)
        ' Additional Solid Edge libraries are discovered under this running install.
        For Each filename As String In Directory.GetFiles(programFolder, "*.tlb")
64: ImportLibrary(filename)
65: If apiTypes.ContainsKey(name) Then Return apiTypes(name)
        Next
67: Throw New Exception("Installed type libraries have no type " & name)
        Catch ex As Exception
69: If Not ex.Data.Contains("FixtureLine") Then ex.Data("FixtureLine") = Erl()
            Throw
        End Try
    End Function
    Private Function ApiConstant(ByVal group As String, ByVal name As String) As Object
        Try
75: Return [Enum].Parse(ApiType(group), name, False)
        Catch ex As Exception
77: If Not ex.Data.Contains("FixtureLine") Then ex.Data("FixtureLine") = Erl()
            Throw
        End Try
    End Function
    Private Function TypedArray(ByVal name As String, ByVal items As Object()) As Array
        Try
83: Dim element As Type
        Select Case name
            Case "Double" : element = GetType(Double)
            Case "Int32" : element = GetType(Integer)
            Case "Object" : element = GetType(Object)
            Case Else : element = ApiType(name)
        End Select
90: If element IsNot GetType(Object) AndAlso Not element.IsInterface AndAlso Not element.IsPrimitive AndAlso Not element.IsEnum Then Throw New Exception("Expected an interface, numeric or Object array: " & name)
91: Dim result As Array = Array.CreateInstance(element, items.Length)
        For i As Integer = 0 To items.Length - 1
93: result.SetValue(If(element Is GetType(Integer), CType(Convert.ToInt32(items(i)), Object), items(i)), i)
        Next
95: Return result
        Catch ex As Exception
97: If Not ex.Data.Contains("FixtureLine") Then ex.Data("FixtureLine") = Erl()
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
109: Return ex.HResult = -2147352571 OrElse ex.HResult = -2147024809
    End Function
    Private Sub LogDispatchFailure(ByVal ex As Exception, ByVal operation As String)
112: If Not DispatchError(ex) Then Return
        Try
114: Dim parts As String() = operation.Split("."c)
115: Dim owner As Type = ApiType(parts(parts.Length - 2))
            For Each method As System.Reflection.MethodInfo In owner.GetMethods()
117: If method.Name <> parts(parts.Length - 1) Then Continue For
118: Dim parameters As New List(Of String)()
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
129: Dim items(source.Length - 1) As Object
        source.CopyTo(items, 0)
131: If values AndAlso kind = 2 Then
            For i As Integer = 0 To items.Length - 1
                items(i) = [Enum].ToObject(ApiType("FeaturePropertyConstants"), Convert.ToInt32(items(i)))
            Next
        End If
136: Return TypedArray(If(values, If(kind = 0, "Int32", If(kind = 1, "Object", "FeaturePropertyConstants")), If(kind = 0, "Profile", "Object")), items)
    End Function
    Private Function InvokeModels(ByVal models As Object, ByVal member As String, ByVal args As Object()) As Object
        ' Invoke the imported signature directly so Object parameters retain their VARIANT shape.
140: Dim method As System.Reflection.MethodInfo = ApiType("Models").GetMethod(member)
141: Dim parameters As System.Reflection.ParameterInfo() = method.GetParameters()
142: Dim actual(parameters.Length - 1) As Object
        For i As Integer = 0 To actual.Length - 1
            actual(i) = If(i < args.Length, args(Math.Min(i, args.Length - 1)), System.Reflection.Missing.Value)
        Next
146: Return method.Invoke(models, actual)
    End Function
    Private Function TrySectionShapes(ByVal models As Object, ByVal member As String, ByVal original As Object()) As Object
149: Dim section As Integer = If(member = "AddSweptProtrusion", 4, 1)
150: Dim origin As Integer = section + 2
151: Dim lastFailure As Exception = Nothing
152: Dim signatureLogged As Boolean = False
        LogMessage(member & " shapes: profiles 0=Profile[] 1=Object[]; types 0=Int32[] 1=Object[] of Int32 2=FeaturePropertyConstants[]; origins 0=Object[] of Double[2] 1=Double[n,2] 2=Nothing; maps 0=Nothing 1=empty Object[]")
        For profileKind As Integer = 0 To 1
        For typeKind As Integer = 0 To 2
        For originKind As Integer = 0 To 2
        For mapKind As Integer = 0 To 1
        For traceProfileKind As Integer = 0 To If(section = 4, 1, 0)
        For traceTypeKind As Integer = 0 To If(section = 4, 2, 0)
160: Dim args As Object() = DirectCast(original.Clone(), Object())
            args(section) = ArrayShape(DirectCast(original(section), Array), profileKind, False)
            args(section + 1) = ArrayShape(DirectCast(original(section + 1), Array), typeKind, True)
163: If section = 4 Then
                args(1) = ArrayShape(DirectCast(original(1), Array), traceProfileKind, False)
                args(2) = ArrayShape(DirectCast(original(2), Array), traceTypeKind, True)
            End If
167: If originKind = 1 Then
168: Dim pairs As Array = DirectCast(original(origin), Array)
169: Dim matrix(pairs.Length - 1, 1) As Double
                For i As Integer = 0 To pairs.Length - 1
171: Dim pair As Array = DirectCast(pairs.GetValue(i), Array)
                    matrix(i, 0) = CDbl(pair.GetValue(0))
                    matrix(i, 1) = CDbl(pair.GetValue(1))
                Next
                args(origin) = matrix
            ElseIf originKind = 2 Then
                args(origin) = Nothing
            End If
            args(origin + 1) = If(mapKind = 0, Nothing, New Object() {})
180: Dim shape As String = "profiles=" & profileKind & " types=" & typeKind & " origins=" & originKind & " maps=" & mapKind & " traceProfiles=" & traceProfileKind & " traceTypes=" & traceTypeKind
            Try
182: Dim result As Object = InvokeModels(models, member, args)
183: If result Is Nothing Then Throw New Exception(member & " returned Nothing")
                LogMessage(stepName & " accepted " & shape)
185: Return result
            Catch ex As Exception
187: If Not DispatchError(ex) Then Throw
188: If Not signatureLogged Then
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
201: Throw New Exception(member & " exhausted argument shapes", lastFailure)
    End Function
    Public Sub DiagnoseLoft(ByVal output As String)
204: Dim app As Object = System.Runtime.InteropServices.Marshal.GetActiveObject("SolidEdge.Application")
        Directory.CreateDirectory(output)
        RunFolder = output
207: Dim doc As Object = Nothing
208: Dim alerts As Boolean = CBool(app.DisplayAlerts)
        Try
            app.DisplayAlerts = False
211: doc = app.Documents.Add("SolidEdge.PartDocument")
212: doc.ModelingMode = 2
            InitializeInterop(app)
214: Dim first As Object = BasePlane(doc, "XY")
215: Dim second As Object = doc.RefPlanes.AddParallelByDistance(first, 0.02, ApiConstant("ReferenceElementConstants", "igNormalSide"))
216: Dim profiles As New List(Of Object)()
            For Each plane As Object In New Object() {first, second}
218: Dim profile As Object = doc.ProfileSets.Add().Profiles.Add(plane)
                profile.Circles2d.AddByCenterRadius(0.0, 0.0, 0.005)
220: If CInt(profile.End(1)) <> 0 Then Throw New Exception("Diagnostic circle validation failed")
                profiles.Add(profile)
            Next
223: stepName = "diagnose Models.AddLoftedProtrusion"
224: Dim none As Object = ApiConstant("FeaturePropertyConstants", "igNone")
225: Dim kinds As Array = TypedArray("Int32", New Object() {ApiConstant("FeaturePropertyConstants", "igProfileBasedCrossSection"), ApiConstant("FeaturePropertyConstants", "igProfileBasedCrossSection")})
226: Dim origins As Object() = {New Double() {0, 0}, New Double() {0, 0}}
227: Dim result As Object = TrySectionShapes(doc.Models, "AddLoftedProtrusion", New Object() {2, TypedArray("Profile", profiles.ToArray()), kinds, origins, Nothing, ApiConstant("FeaturePropertyConstants", "igLeft"), none, 0.0, Nothing, none, 0.0, Nothing, none, 0.0, none, 0.0})
            CheckFeature(doc, result, 0, "add", "diagnose Models.AddLoftedProtrusion", True)
            LogMessage("Diagnostic loft succeeded; volume=" & CStr(result.Body.Volume))
        Finally
            Try
232: If doc IsNot Nothing Then doc.Close(False, System.Reflection.Missing.Value, False)
            Finally
                app.DisplayAlerts = alerts
            End Try
        End Try
    End Sub

    Private Function DiagnosticBaseTab(ByVal app As Object, ByRef doc As Object) As Object
240: doc = app.Documents.Add("SolidEdge.SheetMetalDocument")
241: doc.ModelingMode = 2
        doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
        doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
        doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
245: Dim plane As Object = BasePlane(doc, "XY")
246: Dim profile As Object = doc.ProfileSets.Add().Profiles.Add(plane)
247: Dim points As Double(,) = {{0, 0}, {0.1, 0}, {0.1, 0.06}, {0, 0.06}}
        For i As Integer = 0 To 3
249: Dim j As Integer = (i + 1) Mod 4
            profile.Lines2d.AddBy2Points(Coordinate(profile, points(i, 0), points(i, 1), 0, 0), Coordinate(profile, points(i, 0), points(i, 1), 0, 1), Coordinate(profile, points(j, 0), points(j, 1), 0, 0), Coordinate(profile, points(j, 0), points(j, 1), 0, 1))
        Next
        ' Join the corners like the builder's own profiles (line end = 1 to the next line's start = 0).
        For i As Integer = 1 To 4
            profile.Relations2d.AddKeypoint(profile.Lines2d.Item(i), 1, profile.Lines2d.Item((i Mod 4) + 1), 0)
        Next
256: If CInt(profile.End(1)) <> 0 Then Throw New Exception("Diagnostic tab profile invalid")
257: Dim model As Object = doc.Models.AddBaseTab(profile, PlaneSide(plane, 2, 2))
        CheckFeature(doc, model, 0, "add", "diagnostic base tab", True)
259: Return model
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
278: Dim x1, y1, z1, x2, y2, z2 As Double
            flange.Range(x1, y1, z1, x2, y2, z2)
            LogMessage(phase & " returned.Range(m)=" & String.Join(",", New String() {CStr(x1), CStr(y1), CStr(z1), CStr(x2), CStr(y2), CStr(z2)}))
        Catch ex As Exception
            LogMessage(phase & " returned.Range unavailable: " & SafeError(ex))
        End Try
    End Sub
    Private Function DiagnosticArguments(ByVal method As System.Reflection.MethodInfo, ByVal edge As Object, ByVal face As Object, ByVal matchPlane As Object, ByVal side As String, ByVal thickness As String) As Object()
286: Dim parameters As System.Reflection.ParameterInfo() = method.GetParameters()
287: Dim args(parameters.Length - 1) As Object
        For i As Integer = 0 To parameters.Length - 1
289: Dim p As System.Reflection.ParameterInfo = parameters(i)
290: Dim key As String = p.Name.ToLowerInvariant()
291: Dim v As Object = System.Reflection.Missing.Value
            Select Case key
                Case "plocatededge", "locatededge", "edge", "pedges", "edgearray" : v = edge
                Case "prefface", "referenceface", "matchface" : v = If(key = "matchface", matchPlane, face)
                Case "flangeside" : v = ApiConstant("FeaturePropertyConstants", side)
                Case "flangelength" : v = 0.02
                Case "thicknessside"
298: If thickness <> "missing" Then v = ApiConstant("FeaturePropertyConstants", thickness)
                Case "insideradius" : v = 0.001
                Case "neutralfactor" : v = 0.44
                Case "bendangle" : v = Math.PI / 2
                Case "flangetype" : v = ApiConstant("FeaturePropertyConstants", If(method.Name = "AddByMatchFace", "igFlangeMatchFace", "igFlangeFullEdge"))
                Case "offsettype", "matchfaceoffsettype" : v = ApiConstant("FeaturePropertyConstants", "igNone")
                Case "offsetvalue", "matchfaceoffsetvalue" : v = 0.0
                Case Else
306: If Not p.IsOptional Then
                        ' Deliberately log unmatched required inputs rather than inventing geometry.
                        LogMessage("UNBOUND required " & p.Name & ":" & p.ParameterType.ToString() & " supplied Nothing")
                        v = Nothing
                    End If
            End Select
            args(i) = v
313: Dim rendered As String = If(v Is System.Reflection.Missing.Value, "Missing", If(v Is Nothing, "Nothing", If(System.Runtime.InteropServices.Marshal.IsComObject(v), "COM geometry", Convert.ToString(v, Globalization.CultureInfo.InvariantCulture))))
            LogMessage("  " & p.Name & "=" & rendered)
        Next
316: Return BindFlangeArguments(method, args)
    End Function
    Private Function BindFlangeArguments(ByVal method As System.Reflection.MethodInfo, ByVal values As Object()) As Object()
319: Dim parameters As System.Reflection.ParameterInfo() = method.GetParameters()
320: If values.Length <> parameters.Length Then Throw New Exception("Flange argument count differs from installed signature")
321: Dim args(parameters.Length - 1) As Object
        For i As Integer = 0 To parameters.Length - 1
323: Dim p As System.Reflection.ParameterInfo = parameters(i)
324: Dim v As Object = values(i)
325: Dim target As Type = p.ParameterType
326: If target.IsByRef Then target = target.GetElementType()
327: If v IsNot Nothing AndAlso v IsNot System.Reflection.Missing.Value AndAlso target.IsEnum Then v = [Enum].ToObject(target, Convert.ToInt32(v))
            args(i) = v
        Next
330: Return args
    End Function
    Private Function InvokeFlange(ByVal flanges As Object, ByVal values As Object()) As Object
333: Dim method As System.Reflection.MethodInfo = ApiType("Flanges").GetMethod("Add")
334: Return method.Invoke(flanges, BindFlangeArguments(method, values))
    End Function
    Public Sub DiagnoseFlange(ByVal output As String)
        Directory.CreateDirectory(output)
        RunFolder = output
339: Dim app As Object = System.Runtime.InteropServices.Marshal.GetActiveObject("SolidEdge.Application")
        InitializeInterop(app)
341: Dim alerts As Boolean = CBool(app.DisplayAlerts)
342: Dim methods As New List(Of System.Reflection.MethodInfo)()
        Try
            app.DisplayAlerts = False
            LogMessage("BEGIN flange diagnostic; volumes m^3; endpoints and ranges m; fresh document per attempt")
            ' Inventory first, including all creation members on Flanges and any flange member on Models.
            For Each owner As String In New String() {"Flanges", "Models", "EdgebarFeatures"}
                Try
349: Dim found As Integer = 0
                    For Each method As System.Reflection.MethodInfo In ApiType(owner).GetMethods()
351: If method.Name.IndexOf("Flange", StringComparison.OrdinalIgnoreCase) < 0 AndAlso Not (owner = "Flanges" AndAlso method.Name.StartsWith("Add")) Then Continue For
                        found += 1
353: Dim parameters As New List(Of String)()
                        For Each p As System.Reflection.ParameterInfo In method.GetParameters()
                            parameters.Add(p.Name & ":" & p.ParameterType.ToString() & If(p.IsOptional, " optional", " required"))
                        Next
                        LogMessage("INSTALLED " & owner & "." & method.Name & "(" & String.Join(", ", parameters.ToArray()) & ") -> " & method.ReturnType.ToString())
358: If method.Name.StartsWith("Add") Then methods.Add(method)
                    Next
                    LogMessage(owner & " matching methods=" & CStr(found))
                Catch ex As Exception
                    LogMessage(owner & " inventory unavailable: " & SafeError(ex))
                End Try
            Next
            ' Eight straight perimeter edges: four at z=.002 and four at z=0.
366: Dim corners As Double(,) = {{0, 0}, {0.1, 0}, {0.1, 0.06}, {0, 0.06}}
367: Dim attempt As Integer = 0
            For Each method As System.Reflection.MethodInfo In methods
            For Each z As Double In New Double() {0.002, 0.0}
            For edgeIndex As Integer = 0 To 3
            For Each side As String In New String() {"igLeft", "igRight"}
            For Each thickness As String In New String() {"igLeft", "igRight", "missing"}
            For Each recompute As Boolean In New Boolean() {False, True}
                attempt += 1
375: Dim doc As Object = Nothing, model As Object = Nothing, flange As Object = Nothing
376: Dim label As String = "case=" & CStr(attempt) & " " & method.DeclaringType.Name & "." & method.Name & " edge=" & CStr(edgeIndex) & " z=" & CStr(z) & " side=" & side & " thickness=" & thickness & " recompute=" & CStr(recompute)
                LogMessage(label)
                Try
                    model = DiagnosticBaseTab(app, doc)
                    DiagnosticReadings(doc, model, Nothing, "before")
381: Dim j As Integer = (edgeIndex + 1) Mod 4
382: Dim x As Double = (corners(edgeIndex, 0) + corners(j, 0)) / 2
383: Dim y As Double = (corners(edgeIndex, 1) + corners(j, 1)) / 2
384: Dim edge As Object = EdgeAt(model, x, y, z, If(edgeIndex Mod 2 = 0, 0, 1))
385: Dim a(2), b(2) As Double
                    edge.StartVertex.GetPointData(a)
                    edge.EndVertex.GetPointData(b)
                    LogMessage("selected endpoints(m)=" & String.Join(",", Array.ConvertAll(a, Function(v) CStr(v))) & " -> " & String.Join(",", Array.ConvertAll(b, Function(v) CStr(v))))
389: Dim face As Object = FaceAt(model, x, y, z, 0, 0, If(z > 0, 1, -1))
390: Dim matchPlane As Object = Nothing
391: If method.Name = "AddByMatchFace" Then
392: Dim axis As Integer = If(edgeIndex Mod 2 = 0, 1, 0)
393: Dim base As Object = BasePlane(doc, If(axis = 1, "XZ", "YZ"))
394: Dim location As Double = If(axis = 1, y, x)
395: Dim sign As Integer = If(edgeIndex = 0 OrElse edgeIndex = 3, -1, 1)
396: Dim offset As Double = location + sign * 0.02
                        matchPlane = doc.RefPlanes.AddParallelByDistance(base, Math.Abs(offset), PlaneSide(base, axis, If(offset >= 0, 2, 1)))
                        LogMessage("MatchFace reference plane offset(m)=" & CStr(offset))
                    End If
400: Dim owner As Object = Nothing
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
412: Dim args As Object() = DiagnosticArguments(method, edge, face, matchPlane, side, thickness)
                    Try
                        flange = method.Invoke(owner, args)
                        LogMessage("creation returned " & If(flange Is Nothing, "Nothing", "object"))
                    Catch ex As Exception
                        LogMessage("creation failed: " & SafeError(ex))
                    End Try
419: If recompute Then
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
431: If doc IsNot Nothing Then
                        Try
433: doc.Close(False, System.Reflection.Missing.Value, False)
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
453: Dim normal(2), root(2) As Double
454: Dim plane As Object = planes.GetValue(i)
455: plane.GetNormal(normal)
456: plane.GetRootPoint(root)
            LogMessage("Loft section " & CStr(i) & " root(m)=" & String.Join(",", Array.ConvertAll(root, Function(v) CStr(v))) & " normal=" & String.Join(",", Array.ConvertAll(normal, Function(v) CStr(v))))
            For j As Integer = 0 To i - 1
459: Dim otherNormal(2), otherRoot(2) As Double
460: Dim other As Object = planes.GetValue(j)
                other.GetNormal(otherNormal)
                other.GetRootPoint(otherRoot)
463: Dim dot As Double = 0, distance As Double = 0
                For k As Integer = 0 To 2
                    dot += normal(k) * otherNormal(k)
                    distance += normal(k) * (root(k) - otherRoot(k))
                Next
468: If Math.Abs(dot) > 0.999999 AndAlso Math.Abs(distance) < 0.0000001 Then Throw New Exception("Coincident loft section planes")
            Next
        Next
    End Sub

    Private Function BodyVolume(ByVal doc As Object) As Double
474: Dim total As Double = 0
        For i As Integer = 1 To doc.Models.Count
476: Dim volume As Double = CDbl(doc.Models.Item(i).Body.Volume)
477: If Double.IsNaN(volume) OrElse Double.IsInfinity(volume) OrElse volume <= 0 Then Throw New Exception("Invalid body volume")
            total += volume
        Next
480: Return total
    End Function
    Private Sub CheckFeature(ByVal doc As Object, ByVal feature As Object, ByVal before As Double, ByVal effect As String, ByVal label As String, ByVal isModel As Boolean)
        ' Real Solid Edge 2026: reading Status (or a Model's Features) on a good feature can raise E_FAIL, and
        ' Status codes vary by feature type. The volume change is the dependable signal: a feature that leaves
        ' the body unchanged (or an additive one that does not add) is a silent failure.
486: If feature Is Nothing Then Throw New Exception(label & ": returned no feature")
487: Dim after As Double = BodyVolume(doc)
488: Dim tolerance As Double = Math.Max(0.000000000000001, Math.Abs(before) * 0.000000001)
489: If Math.Abs(after - before) <= tolerance OrElse (effect = "add" AndAlso after <= before + tolerance) Then Throw New Exception(label & ": feature changed nothing or did not add material; volume before=" & CStr(before) & " after=" & CStr(after) & " m^3")
490: If label = "model.Flanges.Add" Then
491: Dim low(2), high(2) As Double
            doc.Models.Item(1).Body.GetRange(low, high)
493: If (flangeDirection = "+Z" AndAlso high(2) <= flangeBeforeHigh(2) + 0.0000001) OrElse (flangeDirection = "-Z" AndAlso low(2) >= flangeBeforeLow(2) - 0.0000001) Then Throw New Exception(label & ": flange did not grow in requested direction " & flangeDirection)
        End If
    End Sub
    Private flangeBeforeLow(2), flangeBeforeHigh(2) As Double
    Private flangeDirection As String
    Private Function FlangeDiagnostic(ByVal model As Object, ByVal direction As String, ByVal edge As Object, ByVal side As Object, ByVal height As Double, ByVal radius As Double, ByVal neutral As Double, ByVal angle As Double) As Object
499: Dim start(2), finish(2) As Double
        flangeDirection = direction
        model.Body.GetRange(flangeBeforeLow, flangeBeforeHigh)
        edge.StartVertex.GetPointData(start)
        edge.EndVertex.GetPointData(finish)
        flangeDiagnosticText = "Flanges.Add endpoints(m)=(" & String.Join(",", Array.ConvertAll(Of Double, String)(start, Function(v As Double) v.ToString("R", Globalization.CultureInfo.InvariantCulture))) & ") -> (" & String.Join(",", Array.ConvertAll(Of Double, String)(finish, Function(v As Double) v.ToString("R", Globalization.CultureInfo.InvariantCulture))) & "); args=[pLocatedEdge=chosen edge, FlangeSide=" & CStr(side) & ", FlangeLength(m)=" & CStr(height) & ", ThicknessSide=Missing, InsideRadius(m)=" & CStr(radius) & ", DimSide=Missing, BRType=Missing, BRWidth=Missing, BRLength=Missing, CRType=Missing, NeutralFactor=" & CStr(neutral) & ", BnParamType=Missing, BendAngle(rad)=" & CStr(angle) & ", FlangeType=igFlangeFullEdge, OffsetType=igNone, OffsetValue=0]"
505: Dim method As System.Reflection.MethodInfo = ApiType("Flanges").GetMethod("Add")
506: If method Is Nothing Then Throw New Exception("Installed Flanges.Add signature missing")
507: Dim parameters As System.Reflection.ParameterInfo() = method.GetParameters()
508: Dim expected As String() = {"pLocatedEdge", "FlangeSide", "FlangeLength", "ThicknessSide", "InsideRadius", "DimSide", "BRType", "BRWidth", "BRLength", "CRType", "NeutralFactor", "BnParamType", "BendAngle", "FlangeType", "OffsetType", "OffsetValue"}
509: If parameters.Length < expected.Length Then Throw New Exception("Installed Flanges.Add signature too short")
        For i As Integer = 0 To expected.Length - 1
511: If parameters(i).Name <> expected(i) Then Throw New Exception("Installed Flanges.Add parameter " & CStr(i + 1) & " is " & parameters(i).Name & "; expected " & expected(i))
        Next
513: If parameters(1).ParameterType.Name <> "FeaturePropertyConstants" OrElse parameters(2).ParameterType IsNot GetType(Double) Then Throw New Exception("Installed Flanges.Add side/length types differ from audited signature")
514: If height <= 0 Then Throw New Exception("FlangeLength must be positive metres")
515: Return Nothing
    End Function
    Private Function PlaneSide(ByVal plane As Object, ByVal axis As Integer, ByVal side As Integer) As Integer
        Try
519: If side = 3 Then Return side
520: Dim normal(2) As Double
521: plane.GetNormal(normal)
522: If Math.Abs(normal(axis)) < 0.999999 Then Throw New Exception("Extrusion/offset axis is not normal to sketch plane")
523: Return If(normal(axis) < 0, 3-side, side)
        Catch ex As Exception
525: If Not ex.Data.Contains("FixtureLine") Then ex.Data("FixtureLine") = Erl()
            Throw
        End Try
    End Function
    Private Function Coordinate(ByVal profile As Object, ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal index As Integer) As Double
        Try
531: Dim u, v As Double
532: profile.Convert3DCoordinate(x, y, z, u, v)
533: Return If(index = 0, u, v)
        Catch ex As Exception
535: If Not ex.Data.Contains("FixtureLine") Then ex.Data("FixtureLine") = Erl()
            Throw
        End Try
    End Function
    Private Function BasePlane(ByVal doc As Object, ByVal name As String) As Object
        Try
        ' Identify defaults by measured normals, independent of template plane order.
542: Dim axis As Integer = If(name = "XY", 2, If(name = "XZ", 1, 0))
543: Dim matches As New List(Of Object)()
        For i As Integer = 1 To doc.RefPlanes.Count
545: Dim candidate As Object = doc.RefPlanes.Item(i)
546: Dim normal(2), root(2) As Double
547: candidate.GetNormal(normal)
548: candidate.GetRootPoint(root)
549: If Math.Abs(normal(axis)) > 0.999999 AndAlso Math.Abs(root(axis)) < 0.0000001 Then matches.Add(candidate)
        Next
551: If matches.Count <> 1 Then Throw New Exception("Expected one origin reference plane " & name & "; found " & matches.Count)
552: Return matches(0)
        Catch ex As Exception
554: If Not ex.Data.Contains("FixtureLine") Then ex.Data("FixtureLine") = Erl()
            Throw
        End Try
    End Function
    Private Function Unique(ByVal matches As List(Of Object), ByVal label As String) As Object
        Try
560: If matches.Count <> 1 Then Throw New Exception(label & " selector expected one match; found " & matches.Count)
561: Return matches(0)
        Catch ex As Exception
563: If Not ex.Data.Contains("FixtureLine") Then ex.Data("FixtureLine") = Erl()
            Throw
        End Try
    End Function
    Private Function FaceAt(ByVal model As Object, ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal nx As Double, ByVal ny As Double, ByVal nz As Double) As Object
        Try
569: Dim matches As New List(Of Object)()
570: Dim faces As Object = model.Body.Faces(ApiConstant("FeatureTopologyQueryTypeConstants", "igQueryAll"))
        For i As Integer = 1 To faces.Count
572: Dim face As Object = faces.Item(i)
573: Dim low(2), high(2) As Double
574: Dim points() As Double = {x, y, z}
575: face.GetRange(low, high)
576: Dim inside As Boolean = True
            For k As Integer = 0 To 2
578: If points(k) < low(k) - 0.0000001 OrElse points(k) > high(k) + 0.0000001 Then inside = False
            Next
580: If inside Then
581: Dim guess(1), deviations(0), parameters(1), normal(2), evaluated(2) As Double
                deviations(0) = 0.0000001
583: Dim flags(0) As Integer
584: Dim onFace(0) As Boolean
585: face.GetParamAtPoint(1, points, guess, deviations, parameters, flags)
586: face.GetNormal(1, parameters, normal)
587: face.GetPointAtParam(1, parameters, evaluated)
588: face.GetParamOnFace(1, parameters, onFace)
589: Dim distance As Double = Math.Sqrt((evaluated(0)-x)^2 + (evaluated(1)-y)^2 + (evaluated(2)-z)^2)
590: If onFace(0) AndAlso flags(0) = 0 AndAlso distance < 0.0000001 AndAlso normal(0) * nx + normal(1) * ny + normal(2) * nz > 0.999999 Then matches.Add(face)
            End If
        Next
593: Return Unique(matches, "face")
        Catch ex As Exception
595: If Not ex.Data.Contains("FixtureLine") Then ex.Data("FixtureLine") = Erl()
            Throw
        End Try
    End Function
    Private Function EdgeAt(ByVal model As Object, ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal axis As Integer) As Object
        Try
601: Dim matches As New List(Of Object)()
602: Dim edges As Object = model.Body.Edges(ApiConstant("FeatureTopologyQueryTypeConstants", "igQueryAll"))
        For i As Integer = 1 To edges.Count
604: Dim edge As Object = edges.Item(i)
605: Dim low(2), high(2) As Double
606: Dim point() As Double = {x, y, z}
607: edge.GetRange(low, high)
608: Dim fits As Boolean = high(axis) - low(axis) > 0.0000001
            For k As Integer = 0 To 2
610: If point(k) < low(k) - 0.0000001 OrElse point(k) > high(k) + 0.0000001 Then fits = False
611: If k <> axis AndAlso high(k) - low(k) > 0.0000001 Then fits = False
            Next
613: If fits Then matches.Add(edge)
        Next
615: Return Unique(matches, "straight edge")
        Catch ex As Exception
617: If Not ex.Data.Contains("FixtureLine") Then ex.Data("FixtureLine") = Erl()
            Throw
        End Try
    End Function
    Private Function VertexAt(ByVal edge As Object, ByVal x As Double, ByVal y As Double, ByVal z As Double) As Object
        Try
623: Dim matches As New List(Of Object)()
        For Each vertex As Object In New Object() {edge.StartVertex, edge.EndVertex}
625: Dim p(2) As Double
626: vertex.GetPointData(p)
627: If Math.Abs(p(0)-x) + Math.Abs(p(1)-y) + Math.Abs(p(2)-z) < 0.0000001 Then matches.Add(vertex)
        Next
629: Return Unique(matches, "vertex")
        Catch ex As Exception
631: If Not ex.Data.Contains("FixtureLine") Then ex.Data("FixtureLine") = Erl()
            Throw
        End Try
    End Function
    Private Function AdjacentFaces(ByVal model As Object, ByVal edge As Object) As List(Of Object)
636: Dim matches As New List(Of Object)()
637: Dim faces As Object = model.Body.Faces(ApiConstant("FeatureTopologyQueryTypeConstants", "igQueryAll"))
        For i As Integer = 1 To faces.Count
639: Dim face As Object = faces.Item(i)
640: Dim edges As Object = face.Edges
            For j As Integer = 1 To edges.Count
642: If CStr(edges.Item(j).ID) = CStr(edge.ID) Then
                    matches.Add(face)
                    Exit For
                End If
            Next
        Next
648: Return matches
    End Function

    Private Function ChamferFace(ByVal model As Object, ByVal edge As Object, ByVal flip As Boolean) As Object
        Try
        ' Canonical order by world-space bounds, rather than transient face indices.
654: Dim faces As List(Of Object) = AdjacentFaces(model, edge)
655: If faces.Count <> 2 Then Throw New Exception("Chamfer edge must have two adjacent faces")
656: Dim a As Object = faces.Item(0), b As Object = faces.Item(1)
657: Dim sa As String = FaceKey(a), sb As String = FaceKey(b)
658: If sa = sb Then Throw New Exception("Cannot order adjacent chamfer faces")
659: Return If((String.CompareOrdinal(sa, sb) < 0) Xor flip, a, b)
        Catch ex As Exception
661: If Not ex.Data.Contains("FixtureLine") Then ex.Data("FixtureLine") = Erl()
            Throw
        End Try
    End Function
    Private Function FaceKey(ByVal face As Object) As String
        Try
667: Dim low(2), high(2) As Double
668: face.GetRange(low, high)
669: Return String.Join(",", Array.ConvertAll(low, Function(v) v.ToString("R", Globalization.CultureInfo.InvariantCulture))) & ";" & String.Join(",", Array.ConvertAll(high, Function(v) v.ToString("R", Globalization.CultureInfo.InvariantCulture)))
        Catch ex As Exception
671: If Not ex.Data.Contains("FixtureLine") Then ex.Data("FixtureLine") = Erl()
            Throw
        End Try
    End Function
    Private Function OtherFace(ByVal model As Object, ByVal edge As Object, ByVal face As Object) As Object
        Try
677: Dim faces As List(Of Object) = AdjacentFaces(model, edge)
678: If faces.Count <> 2 Then Throw New Exception("Chamfer edge must have two adjacent faces")
679: If CStr(faces.Item(0).ID) <> CStr(face.ID) AndAlso CStr(faces.Item(1).ID) <> CStr(face.ID) Then Throw New Exception("Reference face is not adjacent to chamfer edge")
        For i As Integer = 0 To 1
681: If CStr(faces.Item(i).ID) <> CStr(face.ID) Then Return faces.Item(i)
        Next
683: Throw New Exception("No opposite chamfer face")
        Catch ex As Exception
685: If Not ex.Data.Contains("FixtureLine") Then ex.Data("FixtureLine") = Erl()
            Throw
        End Try
    End Function

    Private jointRecords As New List(Of Object)()
    Private Sub CheckJoint(ByVal relation As Object, ByVal kind As String, ByVal offset As Double, ByVal angle As Double, ByVal aligned As Boolean)
692: Dim status As Integer=CInt(relation.Status), detailed As Integer=CInt(relation.DetailedStatus)
693: Dim record As New Dictionary(Of String,Object) From {{"kind",kind},{"status",status},{"detailed_status",detailed}}
        jointRecords.Add(record)
695: Dim misses As New List(Of String)()
        CompareNumber(misses,"joint status",status,ApiConstant("Relation3dStatusConstants","igRelation3dStatusSolved"),0)
        CompareNumber(misses,"joint detailed status",detailed,ApiConstant("Relation3dDetailedStatusConstants","igRelation3dDetailedStatusSolved"),0)
698: Dim topology1 As Boolean=False,topology2 As Boolean=False
699: Dim element1 As Object=relation.GetElement1(topology1),element2 As Object=relation.GetElement2(topology2)
        record("references")=New Boolean(){element1 IsNot Nothing,element2 IsNot Nothing}
701: If element1 Is Nothing OrElse element2 Is Nothing OrElse relation.Occurrence1 Is Nothing OrElse relation.Occurrence2 Is Nothing Then misses.Add("joint must retain two occurrence geometry references")
702: If kind="planar" Then
            record("offset_mm")=CDbl(relation.Offset)*1000
            record("normals_aligned")=CBool(relation.NormalsAligned)
            CompareNumber(misses,"joint offset mm",record("offset_mm"),offset*1000,LengthTolerance)
706: If CBool(record("normals_aligned"))<>aligned Then misses.Add("joint normal alignment: measured " & CStr(record("normals_aligned")) & ", expected " & CStr(aligned))
        ElseIf kind="angular" Then
            record("angle_deg")=CDbl(relation.Angle)*180/Math.PI
            CompareNumber(misses,"joint angle deg",record("angle_deg"),angle*180/Math.PI,0.01)
        End If
711: If misses.Count>0 Then
712: Dim ex As New Exception(String.Join("; ",misses.ToArray()))
            ex.Data("ExpectationMismatch")=True
            Throw ex
        End If
    End Sub
    Private Sub CheckAssembly(ByVal doc As Object, ByVal components As Integer, ByVal relations As Integer, ByVal joints As Integer)
718: Dim misses As New List(Of String)()
        CompareNumber(misses,"assembly components",doc.Occurrences.Count,components,0)
        CompareNumber(misses,"assembly relationships",doc.Relations3d.Count,relations,0)
        CompareNumber(misses,"assembly joints",jointRecords.Count,joints,0)
722: If misses.Count>0 Then
723: Dim ex As New Exception(String.Join("; ",misses.ToArray()))
            ex.Data("ExpectationMismatch")=True
            Throw ex
        End If
    End Sub

    Private Function CurvedEdgeAt(ByVal model As Object, ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal tx As Double, ByVal ty As Double, ByVal tz As Double) As Object
730: Dim matches As New List(Of Object)()
731: Dim edges As Object=model.Body.Edges(ApiConstant("FeatureTopologyQueryTypeConstants","igQueryAll"))
        For i As Integer=1 To CInt(edges.Count)
733: Dim edge As Object=edges.Item(i)
734: If Not CBool(edge.IsClosed) Then Continue For
735: Dim points() As Double={x,y,z}, guess(0), deviations(0), parameters(0), evaluated(2), tangent(2) As Double
736: Dim flags(0) As Integer
            deviations(0)=0.0000001
738: edge.GetParamAtPoint(1,points,guess,deviations,parameters,flags)
739: edge.GetPointAtParam(1,parameters,evaluated)
740: edge.GetTangent(1,parameters,tangent)
741: Dim distance As Double=Math.Sqrt((evaluated(0)-x)^2+(evaluated(1)-y)^2+(evaluated(2)-z)^2)
742: Dim norm As Double=Math.Sqrt(tangent(0)^2+tangent(1)^2+tangent(2)^2)*Math.Sqrt(tx^2+ty^2+tz^2)
743: If flags(0)=0 AndAlso distance<0.0000001 AndAlso norm>0 AndAlso Math.Abs(tangent(0)*tx+tangent(1)*ty+tangent(2)*tz)/norm>0.999999 Then matches.Add(edge)
        Next
745: Return Unique(matches,"closed curved edge")
    End Function
    Private Sub SuppressOccurrence(ByVal occurrence As Object, ByVal suppress As Boolean)
748: Dim variable As Object=If(CBool(occurrence.HasSuppressionVariable()),occurrence.GetSuppressionVariable(),occurrence.AddSuppressionVariable())
        variable.Suppress=suppress
750: If CBool(variable.Suppress)<>suppress Then Throw New Exception("Occurrence suppression did not persist")
    End Sub
    Private Sub AssemblyState(ByVal doc As Object, ByVal occurrences As Array, ByVal name As String, ByVal active As String, ByVal modelState As Boolean)
753: BlankProperties(doc)
        doc.Save()
755: If modelState Then
            stepName="CreateFamilyFile"
            doc.CreateFamilyFile("master",name,False)
758: Dim members As Object=doc.AssemblyFamilyMembers
            stepName="Family.ActivateMember/second"
            members.ActivateMember(name)
            For Each occurrence As Object In occurrences
                stepName="Family.ExcludeObject"
                members.Item(name).ExcludeObject(occurrence)
            Next
            stepName="Family.ActivateMember/final"
            members.ActivateMember(active)
767: If CStr(members.ActiveMember)<>active Then Throw New Exception("Assembly member activation did not persist")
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
781: If CBool(occurrence.Visible)<>(active="Default") Then Throw New Exception("View representation visibility did not persist")
            Next
        End If
    End Sub

    Private Function MultiFlange(ByVal doc As Object, ByVal model As Object, ByVal payload As String, ByVal thickness As Double, ByVal radius As Double, ByVal neutral As Double) As Object
787: Dim serializer As New JavaScriptSerializer(),settings As Object=serializer.DeserializeObject(payload)
788: Dim originalLow(2),originalHigh(2) As Double:model.Body.GetExactRange(originalLow,originalHigh)
789: If settings.ContainsKey("bend_radius") Then radius=CDbl(settings("bend_radius"))/1000
        For Each selector As Object In settings("edges")
            stepName="multi-edge Flanges.Add"
792: Dim geometry As Object=selector("edge"),point As Object=geometry("through")
793: Dim edge As Object=EdgeAt(model,CDbl(point(0))/1000,CDbl(point(1))/1000,CDbl(point(2))/1000,"XYZ".IndexOf(CStr(geometry("dir"))))
794: Dim before As Double=BodyVolume(doc),m As Object=System.Reflection.Missing.Value
795: Dim feature As Object=InvokeFlange(model.Flanges,New Object(){edge,If(CStr(settings("direction"))="+Z",1,2),CDbl(settings("height"))/1000,m,radius,m,m,m,m,m,neutral,m,CDbl(settings("angle"))*Math.PI/180,134,44,0.0})
796: If CInt(feature.Status)<>ApiConstant("FeatureStatusConstants","igFeatureOK") Then Throw New Exception("Multi-edge flange Status=" & feature.Status)
            CheckFeature(doc,feature,before,"add","multi flange edge",False)
798: Dim x1,y1,z1,x2,y2,z2 As Double
            feature.Range(x1,y1,z1,x2,y2,z2)
800: If CStr(settings("direction"))="+Z" AndAlso (z2<=originalHigh(2)+0.0000001 OrElse z1<originalLow(2)-0.0000001) Then Throw New Exception("Multi-edge flange direction differs from +Z")
801: Dim relief As String=If(settings.ContainsKey("bend_relief"),CStr(settings("bend_relief")),"default")
802: Dim width As Double=-1
803: If settings.ContainsKey("bend_relief_width") AndAlso Not TypeOf settings("bend_relief_width") Is String Then width=CDbl(settings("bend_relief_width"))/1000
804: If relief<>"default" OrElse width>=0 Then FlangeRelief(feature,relief,width,-1)
        Next
        stepName="CloseCorners.Add/base thickness edge"
807: Dim input As Object=EdgeAt(model,originalHigh(0)-radius-thickness,originalHigh(1)-radius-thickness,(originalLow(2)+originalHigh(2))/2,2)
808: Dim treatment As Integer
        Select Case CStr(settings("corner_relief"))
        Case "round":treatment=5
        Case "square":treatment=8
        Case "tear":treatment=4
        Case Else:Throw New Exception("Unknown corner relief shape")
        End Select
815: Dim size As Double=CDbl(settings("corner_relief_size"))/1000,gap As Double=CDbl(settings("corner_gap"))/1000
816: Dim previous As Double=BodyVolume(doc)
817: Dim corner As Object=ApiType("CloseCorners").GetMethod("Add").Invoke(model.CloseCorners,New Object(){input,1,treatment,size,gap,0.5,0.0,size,Math.PI/4})
818: If CInt(corner.Status)<>ApiConstant("FeatureStatusConstants","igFeatureOK") Then Throw New Exception("Corner relief Status=" & corner.Status)
        CheckFeature(doc,corner,previous,"change","corner relief",False)
820: If CInt(corner.TreatmentType)<>treatment OrElse Math.Abs(CDbl(corner.CornerGap)-gap)>0.000000001 Then Throw New Exception("Corner relief type/gap differs from recipe")
821: If treatment=5 AndAlso Math.Abs(CDbl(corner.TreatmentDiameter)-size)>0.000000001 Then Throw New Exception("Corner relief diameter differs from recipe")
822: If treatment=8 AndAlso Math.Abs(CDbl(corner.SquareSize)-size)>0.000000001 Then Throw New Exception("Square corner relief size differs from recipe")
823: Return corner
    End Function

    Private Function MakeHem(ByVal doc As Object, ByVal model As Object, ByVal kind As String, ByVal direction As String, ByVal gap As Double, ByVal length As Double, ByVal thickness As Double, ByVal neutral As Double) As Object
        stepName="Hems.Add"
828: Dim low(2),high(2) As Double:model.Body.GetExactRange(low,high)
829: Dim y As Double=If(direction="-Y",high(1)-thickness,high(1))
830: Dim edge As Object=EdgeAt(model,(low(0)+high(0))/2,y,high(2),0)
831: Dim radius As Double,straight As Double,hemType As Integer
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
843: Throw New Exception("Unknown hem type " & kind)
        End Select
845: If radius<=0 OrElse straight<=0 Then Throw New Exception("Invalid hem radius or straight length")
846: Dim method As System.Reflection.MethodInfo=ApiType("Hems").GetMethod("Add")
847: Dim args As Object()={edge,hemType,radius,straight,9,11,14,thickness/2,4*thickness,1.5*Math.PI,0.0,thickness,thickness,neutral}
848: Dim feature As Object=method.Invoke(model.Hems,BindFlangeArguments(method,args))
849: If CInt(feature.Status)<>ApiConstant("FeatureStatusConstants","igFeatureOK") Then Throw New Exception("Hem feature Status=" & feature.Status & "; type=" & hemType & ", radius=" & radius & ", straight=" & straight)
850: Dim afterLow(2),afterHigh(2) As Double:model.Body.GetExactRange(afterLow,afterHigh)
851: If direction="-Y" AndAlso afterHigh(1)>high(1)+0.0000001 Then Throw New Exception("Hem grew in +Y; expected -Y")
852: If direction="+Y" AndAlso afterHigh(1)<=high(1)+0.0000001 Then Throw New Exception("Hem did not grow in +Y")
853: Return feature
    End Function

    Private Sub SetFlangeVariable(ByVal doc As Object, ByVal suffix As String, ByVal value As Double)
857: Dim variables As Object=doc.Variables.Query("*"),matches As New List(Of Object)()
        For i As Integer=1 To CInt(variables.Count)
859: Dim variable As Object=variables.Item(i)
860: If CStr(doc.Variables.GetName(variable)).EndsWith(suffix,StringComparison.OrdinalIgnoreCase) Then matches.Add(variable)
        Next
862: If matches.Count<>1 Then Throw New Exception("Flange parameter " & suffix & " expected one match; measured " & matches.Count)
863: Dim selected As Object=matches(0)
        selected.Value=value
865: If Math.Abs(CDbl(selected.Value)-value)>0.000000001 Then Throw New Exception("Flange parameter " & suffix & " did not retain " & value)
    End Sub
    Private Function UpperFlangeBounds(ByVal model As Object) As Double()
868: Dim bodyLow(2),bodyHigh(2) As Double
        model.Body.GetExactRange(bodyLow,bodyHigh)
870: Dim matches As New List(Of Double())(),faces As Object=model.Body.Faces(ApiConstant("FeatureTopologyQueryTypeConstants","igQueryAll"))
        For i As Integer=1 To CInt(faces.Count)
872: Dim low(2),high(2) As Double
            faces.Item(i).GetRange(low,high)
874: If Math.Abs(low(1)-bodyHigh(1))<0.0000001 AndAlso Math.Abs(high(1)-bodyHigh(1))<0.0000001 AndAlso high(2)>0.01 AndAlso high(0)-low(0)>0.0000001 Then matches.Add(New Double(){low(0),high(0)})
        Next
876: If matches.Count<>1 Then Throw New Exception("Partial flange outer face expected one match; measured " & matches.Count)
877: Return matches(0)
    End Function
    Private Sub PartialFlange(ByVal doc As Object, ByVal model As Object, ByVal firstOffset As Double, ByVal width As Double, ByVal secondOffset As Double)
        stepName="partial flange dimensions"
881: Dim low(2),high(2) As Double:model.Body.GetExactRange(low,high)
882: Dim span As Double=high(0)-low(0)
883: If width>=0 Then SetFlangeVariable(doc,"_FlangeWidth",width)
        SetFlangeVariable(doc,"_FlangeOffset1",firstOffset)
885: If secondOffset>=0 Then SetFlangeVariable(doc,"_FlangeOffset2",secondOffset)
886: Dim wantedHigh As Double=If(width>=0,firstOffset+width,span-secondOffset)
887: Dim actual() As Double=UpperFlangeBounds(model)
888: If Math.Abs(actual(0)-(low(0)+firstOffset))>0.0000001 OrElse Math.Abs(actual(1)-(low(0)+wantedHigh))>0.0000001 Then
            ' The kernel may reference the opposite end of the selected edge.
            SetFlangeVariable(doc,"_FlangeOffset1",If(width>=0,span-firstOffset-width,secondOffset))
891: If width<0 Then SetFlangeVariable(doc,"_FlangeOffset2",firstOffset)
            actual=UpperFlangeBounds(model)
        End If
894: If Math.Abs(actual(0)-(low(0)+firstOffset))>0.0000001 OrElse Math.Abs(actual(1)-(low(0)+wantedHigh))>0.0000001 Then Throw New Exception("Partial flange X bounds: measured " & actual(0)*1000 & "," & actual(1)*1000 & "; expected " & (low(0)+firstOffset)*1000 & "," & (low(0)+wantedHigh)*1000 & " mm")
895: If CInt(model.Flanges.Item(model.Flanges.Count).Status)<>ApiConstant("FeatureStatusConstants","igFeatureOK") Then Throw New Exception("Partial flange edit left an unhealthy feature")
    End Sub
    Private Sub MakeFlatPattern(ByVal doc As Object, ByVal model As Object)
        stepName="FlatPatternModels.Add"
899: Dim flat As Object=doc.FlatPatternModels.Add(model)
900: Dim edge As Object=EdgeAt(model,0.05,0,0,0)
901: Dim face As Object=FaceAt(model,0.05,0.03,0.002,0,0,1)
902: Dim method As System.Reflection.MethodInfo=ApiType("FlatPatterns").GetMethod("Add")
        stepName="FlatPatterns.Add"
904: Dim feature As Object=method.Invoke(flat.FlatPatterns,New Object(){edge,face,edge.StartVertex,0})
905: If CInt(feature.Status)<>ApiConstant("FeatureStatusConstants","igFeatureOK") Then Throw New Exception("Flat pattern feature Status=" & feature.Status)
906: Dim low(2),high(2) As Double
        flat.Body.GetExactRange(low,high)
908: If (high(0)-low(0))*(high(1)-low(1))*(high(2)-low(2))<=0 Then Throw New Exception("Flat pattern has no solid bounds")
        model.MakeActive()
910: If Not CBool(model.IsModelActive) Then Throw New Exception("Folded model did not reactivate")
    End Sub

    Private Function ParametricPlate(ByVal doc As Object, ByVal name As String, ByVal width As Double, ByVal height As Double, ByVal distance As Double, ByVal expression As String) As Object
        stepName="Variables.Add/plate_w"
915: Dim variable As Object=doc.Variables.Add(name,width.ToString("R",Globalization.CultureInfo.InvariantCulture) & " mm",1)
916: Dim profile As Object=doc.ProfileSets.Add().Profiles.Add(BasePlane(doc,"XY"))
917: Dim points As Double(,)={{-width/2000,-height/2000},{width/2000,-height/2000},{width/2000,height/2000},{-width/2000,height/2000}}
918: Dim lines(3) As Object
        For i As Integer=0 To 3
920: Dim j As Integer=(i+1) Mod 4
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
932: Dim dimension As Object=profile.Dimensions.AddLength(lines(0))
        dimension.Value=width/1000
        dimension.Formula=name
935: If CInt(profile.End(1))<>0 Then Throw New Exception("Parametric rectangle invalid")
936: Dim profiles As Array=TypedArray("Profile",New Object(){profile})
937: Dim model As Object=doc.Models.AddFiniteExtrudedProtrusion(1,profiles,PlaneSide(profile.Plane,2,2),distance/1000)
        stepName="depth variable query"
939: Dim variables As Object=doc.Variables.Query("*")
940: Dim bound As Integer=0
        For i As Integer=1 To CInt(variables.Count)
942: Dim candidate As Object=variables.Item(i)
            Try
944: Dim variableName As String=CStr(doc.Variables.GetName(candidate))
945: If variableName<>name AndAlso Math.Abs(CDbl(candidate.Value)-distance/1000)<0.000000001 Then
946: candidate.Formula=expression
947: If CStr(candidate.Formula).Replace(" ","").ToLowerInvariant()<>expression.Replace(" ","").ToLowerInvariant() Then Throw New Exception("Depth formula did not persist")
                    bound+=1
                End If
            Catch ex As System.MissingMemberException
                ' Query can include non-numeric table rows; those cannot be depth dimensions.
            End Try
        Next
954: If bound<>1 Then Throw New Exception("Depth expression expected one dimension; bound " & bound)
955: If Math.Abs(CDbl(variable.Value)-width/1000)>0.000000001 OrElse CStr(dimension.Formula).ToLowerInvariant()<>name.ToLowerInvariant() Then Throw New Exception("Native width parameter binding differs from recipe")
956: Return model
    End Function

    Private Sub FlangeRelief(ByVal feature As Object, ByVal relief As String, ByVal width As Double, ByVal depth As Double)
960: If relief<>"default" Then
961: Dim value As Integer=ApiConstant("FlangeFeatureConstants",If(relief="round","seFlangeBendReliefRound","seFlangeBendReliefSquare"))
            stepName="FlangeRelief/Type"
            feature.BendReliefType=value
964: If CInt(feature.BendReliefType)<>value Then Throw New Exception("Flange relief type did not persist")
        End If
966: If width>=0 Then
            stepName="FlangeRelief/UseGlobalWidth"
            feature.UseGlobalBendReliefWidth=False
            stepName="FlangeRelief/Width"
            feature.BendReliefWidth=width
971: If Math.Abs(CDbl(feature.BendReliefWidth)-width)>0.00000001 Then Throw New Exception("Flange relief width did not persist")
        End If
973: If depth>=0 Then
            feature.UseGlobalBendReliefDepth=False
            stepName="FlangeRelief/Depth"
            feature.BendReliefDepth=depth
977: If Math.Abs(CDbl(feature.BendReliefDepth)-depth)>0.00000001 Then Throw New Exception("Flange relief depth did not persist")
        End If
979: If CInt(feature.Status)<>ApiConstant("FeatureStatusConstants","igFeatureOK") Then Throw New Exception("Flange relief edit left unhealthy feature Status=" & feature.Status)
    End Sub

    Private Sub ApplyAppearance(ByVal doc As Object, ByVal target As Object, ByVal color As String, ByVal kind As String)
        stepName="FaceStyles.Add"
984: Dim parent As String = ""
985: Dim style As Object=Nothing
        Try
            style=doc.FaceStyles.Item("FixtureBuilderSE_" & color)
        Catch ex As Exception
            style=doc.FaceStyles.Add("FixtureBuilderSE_" & color,parent)
        End Try
991: Dim red As Single = If(color = "red", CSng(1), CSng(0)), blue As Single = If(color = "blue", CSng(1), CSng(0))
992: Dim green As Single = If(color = "green", CSng(1), CSng(0))
        stepName="FaceStyle.SetDiffuse"
        style.SetDiffuse(red, green, blue)
        stepName="ApplyAppearance/" & kind
996: If kind = "model" Then
            ApiType("Body").GetProperty("Style").SetValue(target.Body, style, Nothing)
        ElseIf kind = "occurrence" Then
            ApiType("Occurrence").GetProperty("FaceStyle").SetValue(target, style, Nothing)
        Else
            ApiType("Face").GetProperty("Style").SetValue(target, style, Nothing)
        End If
1003: Dim assigned As Object
1004: If kind="model" Then
            assigned=ApiType("Body").GetProperty("Style").GetValue(target.Body,Nothing)
        ElseIf kind="occurrence" Then
            assigned=ApiType("Occurrence").GetProperty("FaceStyle").GetValue(target,Nothing)
        Else
            assigned=ApiType("Face").GetProperty("Style").GetValue(target,Nothing)
        End If
1011: Dim r, g, b As Single
        assigned.GetDiffuse(r,g,b)
1013: If Math.Abs(r-red) > 0.00001 OrElse Math.Abs(g-green) > 0.00001 OrElse Math.Abs(b-blue) > 0.00001 Then Throw New Exception("Appearance did not retain requested RGB")
    End Sub

    Private Function Dependency(ByVal id As String) As String
        Try
1018: Dim filename As String = Path.Combine(RunFolder, id & ".par")
1019: If Not File.Exists(filename) Then Throw New Exception("Missing successful native dependency " & id)
1020: Return filename
        Catch ex As Exception
1022: If Not ex.Data.Contains("FixtureLine") Then ex.Data("FixtureLine") = Erl()
            Throw
        End Try
    End Function
    Private Sub ClearInitialRelations(ByVal occurrence As Object)
        Try
        ' Newly inserted occurrence has no user relations; remove automatic ground.
        For i As Integer = occurrence.Relations3d.Count To 1 Step -1
1030: occurrence.Relations3d.Item(i).Delete()
        Next
        Catch ex As Exception
1033: If Not ex.Data.Contains("FixtureLine") Then ex.Data("FixtureLine") = Erl()
            Throw
        End Try
    End Sub
    Private Function SafeError(ByVal ex As Exception) As String
        While ex.InnerException IsNot Nothing
            ex = ex.InnerException
        End While
1041: Dim message As String = ex.Message
        message = System.Text.RegularExpressions.Regex.Replace(message, "(?i)[A-Z]:\\[^\r\n""<>|]*|\\\\[^\r\n""<>|]+", "<path>")
        message = System.Text.RegularExpressions.Regex.Replace(message, "/(?:[^\s/]+/)+[^\s]*", "<path>")
        For Each value As String In New String() {Environment.UserName, Environment.MachineName}
1045: If value.Length > 0 Then message = System.Text.RegularExpressions.Regex.Replace(message, "(?i)\b" & System.Text.RegularExpressions.Regex.Escape(value) & "\b", "<private>")
        Next
1047: Return message
    End Function

    Private Sub BlankProperties(ByVal doc As Object)
1051: Dim sets As Object = doc.Properties
1052: Dim summary As Object = doc.SummaryInfo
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
1067: If prop Is Nothing Then Continue For
                Try
1069: Dim key As String = CStr(prop.Name).Replace(" ", "").Replace("-", "").ToLowerInvariant()
1070: If New List(Of String)(New String() {"author", "company", "lastauthor", "lastsavedby", "manager", "username", "hardware"}).Contains(key) Then prop.Value = ""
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
1082: Dim low() As Double = {Double.PositiveInfinity, Double.PositiveInfinity, Double.PositiveInfinity}
1083: Dim high() As Double = {Double.NegativeInfinity, Double.NegativeInfinity, Double.NegativeInfinity}
1084: Dim volume As Double = 0, bodies As Integer = 0, faces As Integer = 0, edges As Integer = 0
1085: Dim vertices As New SortedSet(Of String)()
        For i As Integer = 1 To CInt(doc.Models.Count)
1087: Dim body As Object = doc.Models.Item(i).Body
1088: Dim a(2), b(2) As Double
            body.GetExactRange(a, b)
            volume += CDbl(body.Volume) * 1000000000.0
            bodies += 1
            faces += CInt(body.Faces(ApiConstant("FeatureTopologyQueryTypeConstants", "igQueryAll")).Count)
            edges += CInt(body.Edges(ApiConstant("FeatureTopologyQueryTypeConstants", "igQueryAll")).Count)
            For j As Integer=1 To CInt(body.Vertices.Count)
1095: Dim point(2) As Double
                body.Vertices.Item(j).GetPointData(point)
                vertices.Add(String.Join(",",Array.ConvertAll(point,Function(v) Math.Round(v*1000,6).ToString("F6",Globalization.CultureInfo.InvariantCulture))))
            Next
            For k As Integer = 0 To 2
                low(k) = Math.Min(low(k), a(k) * 1000.0)
                high(k) = Math.Max(high(k), b(k) * 1000.0)
            Next
        Next
1104: If bodies = 0 OrElse Double.IsNaN(volume) OrElse Double.IsInfinity(volume) OrElse volume <= 0 Then Throw New Exception("Invalid measured solid volume")
        For k As Integer = 0 To 2
1106: If Double.IsNaN(low(k)) OrElse Double.IsInfinity(low(k)) OrElse Double.IsNaN(high(k)) OrElse Double.IsInfinity(high(k)) OrElse low(k) > high(k) Then Throw New Exception("Invalid measured bounds")
        Next
1108: Dim fingerprint As String
        Using hash As System.Security.Cryptography.SHA256=System.Security.Cryptography.SHA256.Create()
            fingerprint=Convert.ToBase64String(hash.ComputeHash(System.Text.Encoding.UTF8.GetBytes(String.Join(";",vertices))))
        End Using
1112: Return New Dictionary(Of String, Object) From {{"vertex_fingerprint",fingerprint},{"volume", volume}, {"bbox", New Object() {low, high}}, {"size", New Double() {high(0)-low(0), high(1)-low(1), high(2)-low(2)}}, {"bodies", bodies}, {"faces", faces}, {"edges", edges}}
    End Function
    Private acceptedMeasurements As New Dictionary(Of String,Dictionary(Of String,Object))()
    Private Sub MeasureSheet(ByVal doc As Object, ByVal measured As Dictionary(Of String,Object))
1116: Dim settings As New Dictionary(Of String,Object)()
        For Each entry As String() In New String()(){New String(){"thickness","seSheetMetalGlobalMaterialThickness"},New String(){"bend_radius","seSheetMetalGlobalBendRadius"},New String(){"k_factor","seSheetMetalGlobalNeutralFactor"}}
1118: Dim value As Object=Nothing
            doc.GetGlobalParameter(ApiConstant("SheetMetalGlobalConstants",entry(1)),value)
            settings(entry(0))=CDbl(value)*If(entry(0)="k_factor",1,1000)
        Next
        measured("solidworks_sheet")=settings
1123: If CInt(doc.FlatPatternModels.Count)>0 Then
1124: Dim low(2),high(2) As Double
            doc.FlatPatternModels.Item(1).Body.GetExactRange(low,high)
1126: Dim sizes() As Double={(high(0)-low(0))*1000,(high(1)-low(1))*1000,(high(2)-low(2))*1000}
            Array.Sort(sizes)
            measured("flat")=New Double(){sizes(2),sizes(1)}
        End If
    End Sub
    Private Sub CompareTwin(ByVal id As String, ByVal measured As Dictionary(Of String,Object), ByVal expected As Object, ByVal misses As List(Of String))
1132: Dim baseId As String=Nothing
1133: If expected.ContainsKey("differs_from") Then baseId=id.Substring(0,id.Length-1) & CStr(expected("differs_from"))
1134: If expected.ContainsKey("manual") AndAlso (id="P05d" OrElse id="P05f") Then baseId=If(id="P05d","P05c","P05e")
1135: If baseId Is Nothing Then Return
1136: If Not acceptedMeasurements.ContainsKey(baseId) Then
            misses.Add("differs_from: measured missing successful " & baseId & ", expected own base measurement")
            Return
        End If
1140: Dim previous As Dictionary(Of String,Object)=acceptedMeasurements(baseId)
1141: Dim same As Boolean=CDbl(previous("faces"))=CDbl(measured("faces")) AndAlso Math.Abs(CDbl(previous("volume"))-CDbl(measured("volume")))<=Math.Abs(CDbl(previous("volume")))*VolumeTolerance
        For i As Integer=0 To 1
            For k As Integer=0 To 2
1144: If Math.Abs(CDbl(previous("bbox")(i)(k))-CDbl(measured("bbox")(i)(k)))>LengthTolerance Then same=False
            Next
        Next
1147: If CStr(previous("vertex_fingerprint"))<>CStr(measured("vertex_fingerprint")) Then same=False
1148: If same Then misses.Add("differs_from " & baseId & ": measured identical volume=" & measured("volume") & ", faces=" & measured("faces") & " and bounds/vertices; expected changed geometry")
    End Sub

    Private Sub CompareNumber(ByVal misses As List(Of String), ByVal label As String, ByVal actual As Object, ByVal expected As Object, ByVal tolerance As Double)
1152: If expected Is Nothing Then Return
1153: Dim a As Double = CDbl(actual), b As Double = CDbl(expected)
1154: If Double.IsNaN(a) OrElse Double.IsInfinity(a) OrElse Math.Abs(a-b) > tolerance Then misses.Add(label & ": measured " & a.ToString("R", Globalization.CultureInfo.InvariantCulture) & ", expected " & b.ToString("R", Globalization.CultureInfo.InvariantCulture))
    End Sub
    Private Function CompareExpected(ByVal measured As Dictionary(Of String, Object), ByVal expected As Object) As List(Of String)
1157: Dim misses As New List(Of String)()
1158: If expected.ContainsKey("volume") AndAlso expected("volume") IsNot Nothing Then CompareNumber(misses, "volume", measured("volume"), expected("volume"), Math.Abs(CDbl(expected("volume"))) * VolumeTolerance)
1159: If expected.ContainsKey("bbox") AndAlso expected("bbox") IsNot Nothing Then
            For i As Integer = 0 To 1
                For k As Integer = 0 To 2
                    CompareNumber(misses, "bbox[" & i & "][" & k & "]", measured("bbox")(i)(k), expected("bbox")(i)(k), LengthTolerance)
                Next
            Next
        End If
1166: If expected.ContainsKey("size") AndAlso expected("size") IsNot Nothing Then
            For k As Integer = 0 To 2
                CompareNumber(misses, "size[" & k & "]", measured("size")(k), expected("size")(k), LengthTolerance)
            Next
        End If
        For Each key As String In New String() {"bodies", "faces", "edges"}
1172: If expected.ContainsKey(key) Then CompareNumber(misses, key, measured(key), expected(key), 0)
        Next
1174: If expected.ContainsKey("solidworks_sheet") Then
1175: If Not measured.ContainsKey("solidworks_sheet") Then
                misses.Add("sheet settings: measured missing, expected native sheet settings")
            Else
                For Each key As String In New String(){"thickness","bend_radius","k_factor"}
1179: If expected("solidworks_sheet").ContainsKey(key) Then CompareNumber(misses,"sheet." & key,measured("solidworks_sheet")(key),expected("solidworks_sheet")(key),If(key="k_factor",0.00000001,LengthTolerance))
                Next
            End If
        End If
1183: If expected.ContainsKey("flat") AndAlso expected("flat") IsNot Nothing Then
1184: If Not measured.ContainsKey("flat") Then
                misses.Add("flat: measured missing, expected flat dimensions")
            Else
                For k As Integer=0 To 1
                    CompareNumber(misses,"flat[" & k & "]",measured("flat")(k),expected("flat")(k),LengthTolerance)
                Next
            End If
        End If
1192: Return misses
    End Function

    Public Sub Run(ByVal output As String, ByVal payload As String)
1196: Dim app As Object = System.Runtime.InteropServices.Marshal.GetActiveObject("SolidEdge.Application")
1197: Dim oldAlerts As Boolean = CBool(app.DisplayAlerts)
1198: Dim serializer As New JavaScriptSerializer()
        serializer.MaxJsonLength = Integer.MaxValue
1200: Dim rows As New List(Of Object)()
        acceptedMeasurements.Clear()
        Try
            app.DisplayAlerts = False
1204: Dim version As String = CStr(app.Version)
1205: Dim parts As String() = version.Split("."c)
1206: If parts.Length <> 4 Then Throw New Exception("Expected Solid Edge aa.bb.cc.dd version")
1207: Dim build As String = parts(2) & "." & parts(3)
1208: Dim label As String = "SolidEdge-" & version & "-Build-" & build
            label = System.Text.RegularExpressions.Regex.Replace(label, "[^A-Za-z0-9_.-]", "-")
            RunFolder = Path.Combine(output, label)
1211: If Directory.Exists(RunFolder) OrElse File.Exists(RunFolder & ".zip") Then Throw New Exception("Choose a fresh output folder")
            Directory.CreateDirectory(RunFolder)
            For Each design As Object In CType(serializer.DeserializeObject(payload), Object())
1214: Dim id As String = CStr(design("id"))
                currentRecipe=id
1216: Dim row As New Dictionary(Of String, Object) From {{"id", id}, {"app", "SolidEdge"}, {"version", version}, {"build", build}, {"status", "not_scripted"}, {"error", CStr(design("why_not"))}, {"files", New String() {}}, {"seconds", 0.0}}
1217: Dim nativeSuffix As String = CStr(design("suffix"))
1218: Dim clock As System.Diagnostics.Stopwatch = System.Diagnostics.Stopwatch.StartNew()
1219: Dim doc As Object = Nothing
                Try
1221: If CBool(design("scripted")) Then
1222: stepName = "Documents.Add"
1223: doc = app.Documents.Add(CStr(design("progid")))
1224: stepName = "ModelingMode"
1225: If CStr(design("suffix")) <> ".asm" Then doc.ModelingMode = 2
1226: stepName = "runtime interop"
                        InitializeInterop(app)
1228: If nativeSuffix=".asm" Then
                            stepName="privacy/initial assembly save"
1230: BlankProperties(doc)
1231: doc.SaveAs(Path.Combine(RunFolder,id & nativeSuffix))
                        End If
1233: BuildDesign(doc, id)
1234: If nativeSuffix=".asm" Then row("measured")=New Dictionary(Of String,Object) From {{"components",CInt(doc.Occurrences.Count)},{"relationships",CInt(doc.Relations3d.Count)},{"joints",jointRecords.ToArray()}}
1235: stepName = "measure/expect"
1236: If nativeSuffix <> ".asm" Then
1237: Dim measured As Dictionary(Of String, Object) = MeasurePart(doc)
1238: If nativeSuffix=".psm" Then MeasureSheet(doc,measured)
                            row("measured") = measured
1240: Dim misses As List(Of String) = CompareExpected(measured, design("expect"))
                            CompareTwin(id,measured,design("expect"),misses)
                            row("mismatches") = misses
1243: If misses.Count > 0 Then
                                row("status") = "fail"
1245: Throw New Exception(String.Join("; ", misses.ToArray()))
                            End If
                        End If
1248: stepName = "privacy/native"
1249: BlankProperties(doc)
1250: stepName = "SaveAs/native"
1251: doc.SaveAs(Path.Combine(RunFolder, id & nativeSuffix))
1252: stepName = "privacy/STEP"
1253: BlankProperties(doc)
1254: stepName = "SaveAs/STEP"
1255: doc.SaveAs(Path.Combine(RunFolder, id & ".step"))
                        For Each suffix As String In New String() {nativeSuffix, ".step"}
1257: Dim saved As New FileInfo(Path.Combine(RunFolder, id & suffix))
1258: If Not saved.Exists OrElse saved.Length = 0 Then Throw New Exception("Save did not produce " & id & suffix)
                        Next
                        row("status") = "ok"
                        row("error") = ""
                        row("files") = New String() {id & nativeSuffix, id & ".step"}
1263: If nativeSuffix<>".asm" Then acceptedMeasurements(id)=CType(row("measured"),Dictionary(Of String,Object))
                    End If
                Catch ex As Exception
                    LogDispatchFailure(ex, stepName)
1267: Dim location As Integer = Erl()
1268: If ex.Data.Contains("FixtureLine") Then location = CInt(ex.Data("FixtureLine"))
1269: Dim errorText As String = id & ": " & stepName & ": line " & CStr(location) & ": " & SafeError(ex)
                    File.AppendAllText(Path.Combine(RunFolder, "FixtureBuilder.log"), errorText & Environment.NewLine)
1271: If CStr(row("status")) <> "fail" Then row("status") = If(ex.Data.Contains("ExpectationMismatch"),"fail","failed")
1272: If nativeSuffix=".asm" Then row("joints")=jointRecords.ToArray()
                    row("error") = errorText
                Finally
1275: If doc IsNot Nothing Then
                        Try
1277: stepName = "Close"
1278: doc.Close(False, System.Reflection.Missing.Value, False)
                        Catch ex As Exception
1280: Dim errorText As String = id & ": Close: line " & CStr(Erl()) & ": " & SafeError(ex)
                            File.AppendAllText(Path.Combine(RunFolder, "FixtureBuilder.log"), errorText & Environment.NewLine)
                            row("status") = "failed"
                            row("error") = If(CStr(row("error")) = "", errorText, CStr(row("error")) & "; " & errorText)
                        End Try
                    End If
1286: If CStr(row("status")) = "failed" OrElse CStr(row("status")) = "fail" Then
                        ' Close first: Windows may lock a partially saved document.
                        For Each suffix As String In New String() {nativeSuffix, ".step"}
                            Try
                                File.Delete(Path.Combine(RunFolder, id & suffix))
                            Catch ex As Exception
1292: Dim errorText As String = id & ": cleanup: line " & CStr(Erl()) & ": " & SafeError(ex)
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
1314: Dim arc6, axial18, axis12, axisline11, chamfer14, chamfer15, chamfer16, circle14, circle15, circle4, circle5, componentmodel12, componentmodel15, componentmodel19, componentmodel22, componentmodel6, componentmodel9, corner13, diagnostic13, dimension15, dimension16, dimension21, dimension22, dimension5, dimension6, dimension7, dimension8, dimension9, edge10, edge12, edge13, edge14, edge15, edge7, face10, face12, face13, face14, face15, face16, face20, face23, face7, face9, feature12, feature14, feature18, feature19, feature24, feature8, feature9, filename1, filename4, flange14, ground3, ground6, hem17, hole16, hole19, hole20, holedata15, holedata18, holedata19, line17, line18, line19, line20, line4, line5, line6, line7, line8, mirror27, mirror28, model, occurrence2, occurrence5, pattern19, pattern22, pattern23, plane1, plane10, plane11, plane12, plane13, plane14, plane18, plane2, plane21, plane22, plane24, plane25, plane26, plane27, point13, point16, point17, profile12, profile13, profile14, profile15, profile16, profile3, profile4, ps11, ps12, ps13, ps14, ps15, ps2, ps3, reference11, reference14, reference17, reference21, reference24, reference8, relation12, relation25, round13, round14, round15, round16, thinwall13, validation10, validation14, validation16, validation17, validation18, validation23, validation6, validation7, vertex14, vertex15, volume11, volume12, volume13, volume14, volume15, volume16, volume17, volume18, volume20, volume21, volume23, volume24, volume25, volume28, volume29, volume7, volume8 As Object
1315: Dim array1, array10, array100, array101, array102, array103, array104, array105, array106, array107, array108, array109, array11, array12, array13, array14, array15, array16, array17, array18, array19, array2, array20, array21, array22, array23, array24, array25, array26, array27, array28, array29, array3, array30, array31, array32, array33, array34, array35, array36, array37, array38, array39, array4, array40, array41, array42, array43, array44, array45, array46, array47, array48, array49, array5, array50, array51, array52, array53, array54, array55, array56, array57, array58, array59, array6, array60, array61, array62, array63, array64, array65, array66, array67, array68, array69, array7, array70, array71, array72, array73, array74, array75, array76, array77, array78, array79, array8, array80, array81, array82, array83, array84, array85, array86, array87, array88, array89, array9, array90, array91, array92, array93, array94, array95, array96, array97, array98, array99 As Array
        Try
        flangeDiagnosticText = ""
        jointRecords.Clear()
        Select Case id
            Case "P01a"
1321: stepName = "helpers.BasePlane"
1322: plane1 = BasePlane(doc, "XY")
1323: stepName = "doc.ProfileSets.Add"
1324: ps2 = doc.ProfileSets.Add()
1325: stepName = "ps2.Profiles.Add"
1326: profile3 = ps2.Profiles.Add(plane1)
1327: stepName = "profile3.Lines2d.AddBy2Points"
1328: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
1329: stepName = "profile3.Lines2d.AddBy2Points"
1330: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
1331: stepName = "profile3.Lines2d.AddBy2Points"
1332: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
1333: stepName = "profile3.Lines2d.AddBy2Points"
1334: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
1335: stepName = "profile3.Relations2d.AddKeypoint"
1336: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
1337: stepName = "profile3.Relations2d.AddKeypoint"
1338: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
1339: stepName = "profile3.Relations2d.AddKeypoint"
1340: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
1341: stepName = "profile3.Relations2d.AddKeypoint"
1342: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
1343: stepName = "profile3.Relations2d.AddFix"
1344: profile3.Relations2d.AddFix(line4)
1345: stepName = "profile3.Relations2d.AddFix"
1346: profile3.Relations2d.AddFix(line6)
1347: stepName = "profile3.Dimensions.Constraint"
1348: profile3.Dimensions.Constraint = False
1349: stepName = "profile3.Dimensions.AddLength"
1350: dimension8 = profile3.Dimensions.AddLength(line4)
1351: stepName = "profile3.Dimensions.AddLength"
1352: dimension9 = profile3.Dimensions.AddLength(line5)
1353: stepName = "profile3.End"
1354: validation10 = profile3.[End](12)
1355: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
1356: stepName = "profile3.Visible"
1357: profile3.Visible = False
1358: stepName = "helpers.BodyVolume"
1359: volume11 = BodyVolume(doc)
1360: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
1361: array1 = TypedArray("Profile", New Object() {profile3})
1362: model = doc.Models.AddFiniteExtrudedProtrusion(1, array1, PlaneSide(plane1, 2, 2), 0.01)
1363: stepName = "helpers.CheckFeature"
1364: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
1365: stepName = "model.ExtrudedProtrusions.Item"
1366: feature12 = model.ExtrudedProtrusions.Item(1)
            Case "P01b"
1368: stepName = "helpers.BasePlane"
1369: plane1 = BasePlane(doc, "XY")
1370: stepName = "doc.ProfileSets.Add"
1371: ps2 = doc.ProfileSets.Add()
1372: stepName = "ps2.Profiles.Add"
1373: profile3 = ps2.Profiles.Add(plane1)
1374: stepName = "profile3.Lines2d.AddBy2Points"
1375: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
1376: stepName = "profile3.Lines2d.AddBy2Points"
1377: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
1378: stepName = "profile3.Lines2d.AddBy2Points"
1379: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
1380: stepName = "profile3.Lines2d.AddBy2Points"
1381: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
1382: stepName = "profile3.Relations2d.AddKeypoint"
1383: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
1384: stepName = "profile3.Relations2d.AddKeypoint"
1385: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
1386: stepName = "profile3.Relations2d.AddKeypoint"
1387: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
1388: stepName = "profile3.Relations2d.AddKeypoint"
1389: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
1390: stepName = "profile3.Relations2d.AddFix"
1391: profile3.Relations2d.AddFix(line4)
1392: stepName = "profile3.Relations2d.AddFix"
1393: profile3.Relations2d.AddFix(line6)
1394: stepName = "profile3.Dimensions.Constraint"
1395: profile3.Dimensions.Constraint = False
1396: stepName = "profile3.Dimensions.AddLength"
1397: dimension8 = profile3.Dimensions.AddLength(line4)
1398: stepName = "profile3.Dimensions.AddLength"
1399: dimension9 = profile3.Dimensions.AddLength(line5)
1400: stepName = "profile3.End"
1401: validation10 = profile3.[End](12)
1402: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
1403: stepName = "profile3.Visible"
1404: profile3.Visible = False
1405: stepName = "helpers.BodyVolume"
1406: volume11 = BodyVolume(doc)
1407: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
1408: array2 = TypedArray("Profile", New Object() {profile3})
1409: model = doc.Models.AddFiniteExtrudedProtrusion(1, array2, PlaneSide(plane1, 2, 2), 0.012)
1410: stepName = "helpers.CheckFeature"
1411: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
1412: stepName = "model.ExtrudedProtrusions.Item"
1413: feature12 = model.ExtrudedProtrusions.Item(1)
            Case "P02a"
1415: stepName = "helpers.BasePlane"
1416: plane1 = BasePlane(doc, "XZ")
1417: stepName = "doc.ProfileSets.Add"
1418: ps2 = doc.ProfileSets.Add()
1419: stepName = "ps2.Profiles.Add"
1420: profile3 = ps2.Profiles.Add(plane1)
1421: stepName = "profile3.Lines2d.AddBy2Points"
1422: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1))
1423: stepName = "profile3.Lines2d.AddBy2Points"
1424: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.04, 0), Coordinate(profile3, 0.03, 0.0, 0.04, 1))
1425: stepName = "profile3.Lines2d.AddBy2Points"
1426: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.0, 0.04, 0), Coordinate(profile3, 0.03, 0.0, 0.04, 1), Coordinate(profile3, 0.02, 0.0, 0.04, 0), Coordinate(profile3, 0.02, 0.0, 0.04, 1))
1427: stepName = "profile3.Lines2d.AddBy2Points"
1428: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.0, 0.04, 0), Coordinate(profile3, 0.02, 0.0, 0.04, 1), Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1))
1429: stepName = "profile3.Relations2d.AddKeypoint"
1430: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
1431: stepName = "profile3.Relations2d.AddKeypoint"
1432: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
1433: stepName = "profile3.Relations2d.AddKeypoint"
1434: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
1435: stepName = "profile3.Relations2d.AddKeypoint"
1436: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
1437: stepName = "profile3.Relations2d.AddFix"
1438: profile3.Relations2d.AddFix(line4)
1439: stepName = "profile3.Relations2d.AddFix"
1440: profile3.Relations2d.AddFix(line6)
1441: stepName = "profile3.Dimensions.Constraint"
1442: profile3.Dimensions.Constraint = False
1443: stepName = "profile3.Dimensions.AddLength"
1444: dimension8 = profile3.Dimensions.AddLength(line4)
1445: stepName = "profile3.Dimensions.AddLength"
1446: dimension9 = profile3.Dimensions.AddLength(line5)
1447: stepName = "profile3.End"
1448: validation10 = profile3.[End](12)
1449: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
1450: stepName = "profile3.Visible"
1451: profile3.Visible = False
1452: stepName = "profile3.Lines2d.AddBy2Points"
1453: axisline11 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.1, 0), Coordinate(profile3, 0.0, 0.0, 0.1, 1))
1454: stepName = "profile3.SetAxisOfRevolution"
1455: axis12 = profile3.SetAxisOfRevolution(axisline11)
1456: stepName = "helpers.BodyVolume"
1457: volume13 = BodyVolume(doc)
1458: stepName = "doc.Models.AddFiniteRevolvedProtrusion"
1459: array3 = TypedArray("Profile", New Object() {profile3})
1460: model = doc.Models.AddFiniteRevolvedProtrusion(1, array3, axis12, 2, 6.283185307179586)
1461: stepName = "helpers.CheckFeature"
1462: CheckFeature(doc, model, volume13, "add", "doc.Models.AddFiniteRevolvedProtrusion", True)
1463: stepName = "model.RevolvedProtrusions.Item"
1464: feature14 = model.RevolvedProtrusions.Item(1)
            Case "P02b"
1466: stepName = "helpers.BasePlane"
1467: plane1 = BasePlane(doc, "XZ")
1468: stepName = "doc.ProfileSets.Add"
1469: ps2 = doc.ProfileSets.Add()
1470: stepName = "ps2.Profiles.Add"
1471: profile3 = ps2.Profiles.Add(plane1)
1472: stepName = "profile3.Lines2d.AddBy2Points"
1473: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1))
1474: stepName = "profile3.Lines2d.AddBy2Points"
1475: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.04, 0), Coordinate(profile3, 0.03, 0.0, 0.04, 1))
1476: stepName = "profile3.Lines2d.AddBy2Points"
1477: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.0, 0.04, 0), Coordinate(profile3, 0.03, 0.0, 0.04, 1), Coordinate(profile3, 0.02, 0.0, 0.04, 0), Coordinate(profile3, 0.02, 0.0, 0.04, 1))
1478: stepName = "profile3.Lines2d.AddBy2Points"
1479: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.0, 0.04, 0), Coordinate(profile3, 0.02, 0.0, 0.04, 1), Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1))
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
1503: stepName = "profile3.Lines2d.AddBy2Points"
1504: axisline11 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.1, 0), Coordinate(profile3, 0.0, 0.0, 0.1, 1))
1505: stepName = "profile3.SetAxisOfRevolution"
1506: axis12 = profile3.SetAxisOfRevolution(axisline11)
1507: stepName = "helpers.BodyVolume"
1508: volume13 = BodyVolume(doc)
1509: stepName = "doc.Models.AddFiniteRevolvedProtrusion"
1510: array4 = TypedArray("Profile", New Object() {profile3})
1511: model = doc.Models.AddFiniteRevolvedProtrusion(1, array4, axis12, 2, 4.71238898038469)
1512: stepName = "helpers.CheckFeature"
1513: CheckFeature(doc, model, volume13, "add", "doc.Models.AddFiniteRevolvedProtrusion", True)
1514: stepName = "model.RevolvedProtrusions.Item"
1515: feature14 = model.RevolvedProtrusions.Item(1)
            Case "P03a"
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
1557: array5 = TypedArray("Profile", New Object() {profile3})
1558: model = doc.Models.AddFiniteExtrudedProtrusion(1, array5, PlaneSide(plane1, 2, 2), 0.01)
1559: stepName = "helpers.CheckFeature"
1560: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
1561: stepName = "model.ExtrudedProtrusions.Item"
1562: feature12 = model.ExtrudedProtrusions.Item(1)
1563: stepName = "helpers.FaceAt"
1564: face13 = FaceAt(model, 0.0, 0.0, 0.01, 0, 0, 1)
1565: stepName = "doc.RefPlanes.AddParallelByDistance"
1566: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
1567: stepName = "doc.ProfileSets.Add"
1568: ps15 = doc.ProfileSets.Add()
1569: stepName = "ps15.Profiles.Add"
1570: profile16 = ps15.Profiles.Add(plane14)
1571: stepName = "profile16.Holes2d.Add"
1572: point17 = profile16.Holes2d.Add(Coordinate(profile16, 0.0, 0.0, 0.01, 0), Coordinate(profile16, 0.0, 0.0, 0.01, 1))
1573: stepName = "profile16.End"
1574: validation18 = profile16.[End](1)
1575: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
1576: stepName = "profile16.Visible"
1577: profile16.Visible = False
1578: stepName = "doc.HoleDataCollection.Add"
1579: holedata19 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.005, 0.0, 0.0, 0.0, 0.0, 0)
1580: stepName = "helpers.BodyVolume"
1581: volume21 = BodyVolume(doc)
1582: stepName = "model.Holes.AddThroughAll"
1583: hole20 = model.Holes.AddThroughAll(profile16, 1, holedata19)
1584: stepName = "helpers.CheckFeature"
1585: CheckFeature(doc, hole20, volume21, "change", "model.Holes.AddThroughAll", False)
            Case "P03b"
1587: stepName = "helpers.BasePlane"
1588: plane1 = BasePlane(doc, "XY")
1589: stepName = "doc.ProfileSets.Add"
1590: ps2 = doc.ProfileSets.Add()
1591: stepName = "ps2.Profiles.Add"
1592: profile3 = ps2.Profiles.Add(plane1)
1593: stepName = "profile3.Lines2d.AddBy2Points"
1594: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
1595: stepName = "profile3.Lines2d.AddBy2Points"
1596: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
1597: stepName = "profile3.Lines2d.AddBy2Points"
1598: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
1599: stepName = "profile3.Lines2d.AddBy2Points"
1600: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
1601: stepName = "profile3.Relations2d.AddKeypoint"
1602: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
1603: stepName = "profile3.Relations2d.AddKeypoint"
1604: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
1605: stepName = "profile3.Relations2d.AddKeypoint"
1606: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
1607: stepName = "profile3.Relations2d.AddKeypoint"
1608: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
1609: stepName = "profile3.Relations2d.AddFix"
1610: profile3.Relations2d.AddFix(line4)
1611: stepName = "profile3.Relations2d.AddFix"
1612: profile3.Relations2d.AddFix(line6)
1613: stepName = "profile3.Dimensions.Constraint"
1614: profile3.Dimensions.Constraint = False
1615: stepName = "profile3.Dimensions.AddLength"
1616: dimension8 = profile3.Dimensions.AddLength(line4)
1617: stepName = "profile3.Dimensions.AddLength"
1618: dimension9 = profile3.Dimensions.AddLength(line5)
1619: stepName = "profile3.End"
1620: validation10 = profile3.[End](12)
1621: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
1622: stepName = "profile3.Visible"
1623: profile3.Visible = False
1624: stepName = "helpers.BodyVolume"
1625: volume11 = BodyVolume(doc)
1626: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
1627: array6 = TypedArray("Profile", New Object() {profile3})
1628: model = doc.Models.AddFiniteExtrudedProtrusion(1, array6, PlaneSide(plane1, 2, 2), 0.01)
1629: stepName = "helpers.CheckFeature"
1630: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
1631: stepName = "model.ExtrudedProtrusions.Item"
1632: feature12 = model.ExtrudedProtrusions.Item(1)
1633: stepName = "helpers.FaceAt"
1634: face13 = FaceAt(model, 0.0, 0.0, 0.01, 0, 0, 1)
1635: stepName = "doc.RefPlanes.AddParallelByDistance"
1636: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
1637: stepName = "doc.ProfileSets.Add"
1638: ps15 = doc.ProfileSets.Add()
1639: stepName = "ps15.Profiles.Add"
1640: profile16 = ps15.Profiles.Add(plane14)
1641: stepName = "profile16.Holes2d.Add"
1642: point17 = profile16.Holes2d.Add(Coordinate(profile16, 0.0, 0.0, 0.01, 0), Coordinate(profile16, 0.0, 0.0, 0.01, 1))
1643: stepName = "profile16.End"
1644: validation18 = profile16.[End](1)
1645: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
1646: stepName = "profile16.Visible"
1647: profile16.Visible = False
1648: stepName = "doc.HoleDataCollection.Add"
1649: holedata19 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igCounterboreHole"), 0.005, 0.009, 0.003, 0.0, 0.0, 0)
1650: stepName = "helpers.BodyVolume"
1651: volume21 = BodyVolume(doc)
1652: stepName = "model.Holes.AddThroughAll"
1653: hole20 = model.Holes.AddThroughAll(profile16, 1, holedata19)
1654: stepName = "helpers.CheckFeature"
1655: CheckFeature(doc, hole20, volume21, "change", "model.Holes.AddThroughAll", False)
            Case "P04a"
1657: stepName = "helpers.BasePlane"
1658: plane1 = BasePlane(doc, "XY")
1659: stepName = "doc.ProfileSets.Add"
1660: ps2 = doc.ProfileSets.Add()
1661: stepName = "ps2.Profiles.Add"
1662: profile3 = ps2.Profiles.Add(plane1)
1663: stepName = "profile3.Lines2d.AddBy2Points"
1664: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
1665: stepName = "profile3.Lines2d.AddBy2Points"
1666: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
1667: stepName = "profile3.Lines2d.AddBy2Points"
1668: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
1669: stepName = "profile3.Lines2d.AddBy2Points"
1670: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
1671: stepName = "profile3.Relations2d.AddKeypoint"
1672: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
1673: stepName = "profile3.Relations2d.AddKeypoint"
1674: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
1675: stepName = "profile3.Relations2d.AddKeypoint"
1676: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
1677: stepName = "profile3.Relations2d.AddKeypoint"
1678: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
1679: stepName = "profile3.Relations2d.AddFix"
1680: profile3.Relations2d.AddFix(line4)
1681: stepName = "profile3.Relations2d.AddFix"
1682: profile3.Relations2d.AddFix(line6)
1683: stepName = "profile3.Dimensions.Constraint"
1684: profile3.Dimensions.Constraint = False
1685: stepName = "profile3.Dimensions.AddLength"
1686: dimension8 = profile3.Dimensions.AddLength(line4)
1687: stepName = "profile3.Dimensions.AddLength"
1688: dimension9 = profile3.Dimensions.AddLength(line5)
1689: stepName = "profile3.End"
1690: validation10 = profile3.[End](12)
1691: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
1692: stepName = "profile3.Visible"
1693: profile3.Visible = False
1694: stepName = "helpers.BodyVolume"
1695: volume11 = BodyVolume(doc)
1696: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
1697: array7 = TypedArray("Profile", New Object() {profile3})
1698: model = doc.Models.AddFiniteExtrudedProtrusion(1, array7, PlaneSide(plane1, 2, 2), 0.01)
1699: stepName = "helpers.CheckFeature"
1700: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
1701: stepName = "model.ExtrudedProtrusions.Item"
1702: feature12 = model.ExtrudedProtrusions.Item(1)
1703: stepName = "helpers.EdgeAt"
1704: edge13 = EdgeAt(model, 0.01, 0.015, 0.005, 2)
1705: stepName = "helpers.BodyVolume"
1706: volume15 = BodyVolume(doc)
1707: stepName = "model.Rounds.Add"
1708: array8 = TypedArray("Edge", New Object() {edge13})
1709: array9 = TypedArray("Double", New Object() {0.002})
1710: round14 = model.Rounds.Add(1, array8, array9)
1711: stepName = "helpers.CheckFeature"
1712: CheckFeature(doc, round14, volume15, "change", "model.Rounds.Add", False)
            Case "P04b"
1714: stepName = "helpers.BasePlane"
1715: plane1 = BasePlane(doc, "XY")
1716: stepName = "doc.ProfileSets.Add"
1717: ps2 = doc.ProfileSets.Add()
1718: stepName = "ps2.Profiles.Add"
1719: profile3 = ps2.Profiles.Add(plane1)
1720: stepName = "profile3.Lines2d.AddBy2Points"
1721: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
1722: stepName = "profile3.Lines2d.AddBy2Points"
1723: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
1724: stepName = "profile3.Lines2d.AddBy2Points"
1725: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
1726: stepName = "profile3.Lines2d.AddBy2Points"
1727: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
1728: stepName = "profile3.Relations2d.AddKeypoint"
1729: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
1730: stepName = "profile3.Relations2d.AddKeypoint"
1731: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
1732: stepName = "profile3.Relations2d.AddKeypoint"
1733: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
1734: stepName = "profile3.Relations2d.AddKeypoint"
1735: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
1736: stepName = "profile3.Relations2d.AddFix"
1737: profile3.Relations2d.AddFix(line4)
1738: stepName = "profile3.Relations2d.AddFix"
1739: profile3.Relations2d.AddFix(line6)
1740: stepName = "profile3.Dimensions.Constraint"
1741: profile3.Dimensions.Constraint = False
1742: stepName = "profile3.Dimensions.AddLength"
1743: dimension8 = profile3.Dimensions.AddLength(line4)
1744: stepName = "profile3.Dimensions.AddLength"
1745: dimension9 = profile3.Dimensions.AddLength(line5)
1746: stepName = "profile3.End"
1747: validation10 = profile3.[End](12)
1748: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
1749: stepName = "profile3.Visible"
1750: profile3.Visible = False
1751: stepName = "helpers.BodyVolume"
1752: volume11 = BodyVolume(doc)
1753: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
1754: array10 = TypedArray("Profile", New Object() {profile3})
1755: model = doc.Models.AddFiniteExtrudedProtrusion(1, array10, PlaneSide(plane1, 2, 2), 0.01)
1756: stepName = "helpers.CheckFeature"
1757: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
1758: stepName = "model.ExtrudedProtrusions.Item"
1759: feature12 = model.ExtrudedProtrusions.Item(1)
1760: stepName = "helpers.EdgeAt"
1761: edge13 = EdgeAt(model, 0.01, 0.015, 0.005, 2)
1762: stepName = "helpers.BodyVolume"
1763: volume15 = BodyVolume(doc)
1764: stepName = "model.Rounds.Add"
1765: array11 = TypedArray("Edge", New Object() {edge13})
1766: array12 = TypedArray("Double", New Object() {0.003})
1767: round14 = model.Rounds.Add(1, array11, array12)
1768: stepName = "helpers.CheckFeature"
1769: CheckFeature(doc, round14, volume15, "change", "model.Rounds.Add", False)
            Case "P04c"
1771: stepName = "helpers.BasePlane"
1772: plane1 = BasePlane(doc, "XY")
1773: stepName = "doc.ProfileSets.Add"
1774: ps2 = doc.ProfileSets.Add()
1775: stepName = "ps2.Profiles.Add"
1776: profile3 = ps2.Profiles.Add(plane1)
1777: stepName = "profile3.Lines2d.AddBy2Points"
1778: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
1779: stepName = "profile3.Lines2d.AddBy2Points"
1780: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
1781: stepName = "profile3.Lines2d.AddBy2Points"
1782: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
1783: stepName = "profile3.Lines2d.AddBy2Points"
1784: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
1785: stepName = "profile3.Relations2d.AddKeypoint"
1786: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
1787: stepName = "profile3.Relations2d.AddKeypoint"
1788: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
1789: stepName = "profile3.Relations2d.AddKeypoint"
1790: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
1791: stepName = "profile3.Relations2d.AddKeypoint"
1792: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
1793: stepName = "profile3.Relations2d.AddFix"
1794: profile3.Relations2d.AddFix(line4)
1795: stepName = "profile3.Relations2d.AddFix"
1796: profile3.Relations2d.AddFix(line6)
1797: stepName = "profile3.Dimensions.Constraint"
1798: profile3.Dimensions.Constraint = False
1799: stepName = "profile3.Dimensions.AddLength"
1800: dimension8 = profile3.Dimensions.AddLength(line4)
1801: stepName = "profile3.Dimensions.AddLength"
1802: dimension9 = profile3.Dimensions.AddLength(line5)
1803: stepName = "profile3.End"
1804: validation10 = profile3.[End](12)
1805: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
1806: stepName = "profile3.Visible"
1807: profile3.Visible = False
1808: stepName = "helpers.BodyVolume"
1809: volume11 = BodyVolume(doc)
1810: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
1811: array13 = TypedArray("Profile", New Object() {profile3})
1812: model = doc.Models.AddFiniteExtrudedProtrusion(1, array13, PlaneSide(plane1, 2, 2), 0.01)
1813: stepName = "helpers.CheckFeature"
1814: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
1815: stepName = "model.ExtrudedProtrusions.Item"
1816: feature12 = model.ExtrudedProtrusions.Item(1)
1817: stepName = "helpers.EdgeAt"
1818: edge13 = EdgeAt(model, 0.01, 0.015, 0.005, 2)
1819: stepName = "helpers.EdgeAt"
1820: edge14 = EdgeAt(model, -0.01, 0.015, 0.005, 2)
1821: stepName = "helpers.BodyVolume"
1822: volume16 = BodyVolume(doc)
1823: stepName = "model.Rounds.Add"
1824: array14 = TypedArray("Edge", New Object() {edge13, edge14})
1825: array15 = TypedArray("Double", New Object() {0.002, 0.002})
1826: round15 = model.Rounds.Add(2, array14, array15)
1827: stepName = "helpers.CheckFeature"
1828: CheckFeature(doc, round15, volume16, "change", "model.Rounds.Add", False)
            Case "P04d"
1830: stepName = "helpers.BasePlane"
1831: plane1 = BasePlane(doc, "XY")
1832: stepName = "doc.ProfileSets.Add"
1833: ps2 = doc.ProfileSets.Add()
1834: stepName = "ps2.Profiles.Add"
1835: profile3 = ps2.Profiles.Add(plane1)
1836: stepName = "profile3.Lines2d.AddBy2Points"
1837: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
1838: stepName = "profile3.Lines2d.AddBy2Points"
1839: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
1840: stepName = "profile3.Lines2d.AddBy2Points"
1841: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
1842: stepName = "profile3.Lines2d.AddBy2Points"
1843: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
1844: stepName = "profile3.Relations2d.AddKeypoint"
1845: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
1846: stepName = "profile3.Relations2d.AddKeypoint"
1847: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
1848: stepName = "profile3.Relations2d.AddKeypoint"
1849: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
1850: stepName = "profile3.Relations2d.AddKeypoint"
1851: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
1852: stepName = "profile3.Relations2d.AddFix"
1853: profile3.Relations2d.AddFix(line4)
1854: stepName = "profile3.Relations2d.AddFix"
1855: profile3.Relations2d.AddFix(line6)
1856: stepName = "profile3.Dimensions.Constraint"
1857: profile3.Dimensions.Constraint = False
1858: stepName = "profile3.Dimensions.AddLength"
1859: dimension8 = profile3.Dimensions.AddLength(line4)
1860: stepName = "profile3.Dimensions.AddLength"
1861: dimension9 = profile3.Dimensions.AddLength(line5)
1862: stepName = "profile3.End"
1863: validation10 = profile3.[End](12)
1864: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
1865: stepName = "profile3.Visible"
1866: profile3.Visible = False
1867: stepName = "helpers.BodyVolume"
1868: volume11 = BodyVolume(doc)
1869: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
1870: array16 = TypedArray("Profile", New Object() {profile3})
1871: model = doc.Models.AddFiniteExtrudedProtrusion(1, array16, PlaneSide(plane1, 2, 2), 0.01)
1872: stepName = "helpers.CheckFeature"
1873: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
1874: stepName = "model.ExtrudedProtrusions.Item"
1875: feature12 = model.ExtrudedProtrusions.Item(1)
1876: stepName = "helpers.EdgeAt"
1877: edge13 = EdgeAt(model, 0.01, 0.015, 0.005, 2)
1878: stepName = "helpers.VertexAt"
1879: vertex14 = VertexAt(edge13, 0.01, 0.015, 0.0)
1880: stepName = "helpers.VertexAt"
1881: vertex15 = VertexAt(edge13, 0.01, 0.015, 0.01)
1882: stepName = "helpers.BodyVolume"
1883: volume17 = BodyVolume(doc)
1884: stepName = "model.Rounds.AddVariable"
1885: array17 = TypedArray("Edge", New Object() {edge13})
1886: array18 = TypedArray("Vertex", New Object() {vertex14, vertex15})
1887: array19 = TypedArray("Double", New Object() {0.001, 0.003})
1888: round16 = model.Rounds.AddVariable(1, array17, 2, array18, array19)
1889: stepName = "helpers.CheckFeature"
1890: CheckFeature(doc, round16, volume17, "change", "model.Rounds.AddVariable", False)
            Case "P04e"
1892: stepName = "helpers.BasePlane"
1893: plane1 = BasePlane(doc, "XY")
1894: stepName = "doc.ProfileSets.Add"
1895: ps2 = doc.ProfileSets.Add()
1896: stepName = "ps2.Profiles.Add"
1897: profile3 = ps2.Profiles.Add(plane1)
1898: stepName = "profile3.Lines2d.AddBy2Points"
1899: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
1900: stepName = "profile3.Lines2d.AddBy2Points"
1901: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
1902: stepName = "profile3.Lines2d.AddBy2Points"
1903: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
1904: stepName = "profile3.Lines2d.AddBy2Points"
1905: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
1906: stepName = "profile3.Relations2d.AddKeypoint"
1907: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
1908: stepName = "profile3.Relations2d.AddKeypoint"
1909: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
1910: stepName = "profile3.Relations2d.AddKeypoint"
1911: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
1912: stepName = "profile3.Relations2d.AddKeypoint"
1913: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
1914: stepName = "profile3.Relations2d.AddFix"
1915: profile3.Relations2d.AddFix(line4)
1916: stepName = "profile3.Relations2d.AddFix"
1917: profile3.Relations2d.AddFix(line6)
1918: stepName = "profile3.Dimensions.Constraint"
1919: profile3.Dimensions.Constraint = False
1920: stepName = "profile3.Dimensions.AddLength"
1921: dimension8 = profile3.Dimensions.AddLength(line4)
1922: stepName = "profile3.Dimensions.AddLength"
1923: dimension9 = profile3.Dimensions.AddLength(line5)
1924: stepName = "profile3.End"
1925: validation10 = profile3.[End](12)
1926: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
1927: stepName = "profile3.Visible"
1928: profile3.Visible = False
1929: stepName = "helpers.BodyVolume"
1930: volume11 = BodyVolume(doc)
1931: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
1932: array20 = TypedArray("Profile", New Object() {profile3})
1933: model = doc.Models.AddFiniteExtrudedProtrusion(1, array20, PlaneSide(plane1, 2, 2), 0.01)
1934: stepName = "helpers.CheckFeature"
1935: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
1936: stepName = "model.ExtrudedProtrusions.Item"
1937: feature12 = model.ExtrudedProtrusions.Item(1)
1938: stepName = "helpers.EdgeAt"
1939: edge13 = EdgeAt(model, 0.01, 0.015, 0.005, 2)
1940: stepName = "helpers.VertexAt"
1941: vertex14 = VertexAt(edge13, 0.01, 0.015, 0.0)
1942: stepName = "helpers.VertexAt"
1943: vertex15 = VertexAt(edge13, 0.01, 0.015, 0.01)
1944: stepName = "helpers.BodyVolume"
1945: volume17 = BodyVolume(doc)
1946: stepName = "model.Rounds.AddVariable"
1947: array21 = TypedArray("Edge", New Object() {edge13})
1948: array22 = TypedArray("Vertex", New Object() {vertex14, vertex15})
1949: array23 = TypedArray("Double", New Object() {0.003, 0.001})
1950: round16 = model.Rounds.AddVariable(1, array21, 2, array22, array23)
1951: stepName = "helpers.CheckFeature"
1952: CheckFeature(doc, round16, volume17, "change", "model.Rounds.AddVariable", False)
            Case "P05a"
1954: stepName = "helpers.BasePlane"
1955: plane1 = BasePlane(doc, "XY")
1956: stepName = "doc.ProfileSets.Add"
1957: ps2 = doc.ProfileSets.Add()
1958: stepName = "ps2.Profiles.Add"
1959: profile3 = ps2.Profiles.Add(plane1)
1960: stepName = "profile3.Lines2d.AddBy2Points"
1961: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
1962: stepName = "profile3.Lines2d.AddBy2Points"
1963: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
1964: stepName = "profile3.Lines2d.AddBy2Points"
1965: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
1966: stepName = "profile3.Lines2d.AddBy2Points"
1967: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
1968: stepName = "profile3.Relations2d.AddKeypoint"
1969: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
1970: stepName = "profile3.Relations2d.AddKeypoint"
1971: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
1972: stepName = "profile3.Relations2d.AddKeypoint"
1973: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
1974: stepName = "profile3.Relations2d.AddKeypoint"
1975: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
1976: stepName = "profile3.Relations2d.AddFix"
1977: profile3.Relations2d.AddFix(line4)
1978: stepName = "profile3.Relations2d.AddFix"
1979: profile3.Relations2d.AddFix(line6)
1980: stepName = "profile3.Dimensions.Constraint"
1981: profile3.Dimensions.Constraint = False
1982: stepName = "profile3.Dimensions.AddLength"
1983: dimension8 = profile3.Dimensions.AddLength(line4)
1984: stepName = "profile3.Dimensions.AddLength"
1985: dimension9 = profile3.Dimensions.AddLength(line5)
1986: stepName = "profile3.End"
1987: validation10 = profile3.[End](12)
1988: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
1989: stepName = "profile3.Visible"
1990: profile3.Visible = False
1991: stepName = "helpers.BodyVolume"
1992: volume11 = BodyVolume(doc)
1993: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
1994: array24 = TypedArray("Profile", New Object() {profile3})
1995: model = doc.Models.AddFiniteExtrudedProtrusion(1, array24, PlaneSide(plane1, 2, 2), 0.01)
1996: stepName = "helpers.CheckFeature"
1997: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
1998: stepName = "model.ExtrudedProtrusions.Item"
1999: feature12 = model.ExtrudedProtrusions.Item(1)
2000: stepName = "helpers.EdgeAt"
2001: edge13 = EdgeAt(model, 0.0, 0.015, 0.01, 0)
2002: stepName = "helpers.BodyVolume"
2003: volume15 = BodyVolume(doc)
2004: stepName = "model.Chamfers.AddEqualSetback"
2005: array25 = TypedArray("Edge", New Object() {edge13})
2006: chamfer14 = model.Chamfers.AddEqualSetback(1, array25, 0.001)
2007: stepName = "helpers.CheckFeature"
2008: CheckFeature(doc, chamfer14, volume15, "change", "model.Chamfers.AddEqualSetback", False)
            Case "P05b"
2010: stepName = "helpers.BasePlane"
2011: plane1 = BasePlane(doc, "XY")
2012: stepName = "doc.ProfileSets.Add"
2013: ps2 = doc.ProfileSets.Add()
2014: stepName = "ps2.Profiles.Add"
2015: profile3 = ps2.Profiles.Add(plane1)
2016: stepName = "profile3.Lines2d.AddBy2Points"
2017: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
2018: stepName = "profile3.Lines2d.AddBy2Points"
2019: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
2020: stepName = "profile3.Lines2d.AddBy2Points"
2021: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
2022: stepName = "profile3.Lines2d.AddBy2Points"
2023: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
2024: stepName = "profile3.Relations2d.AddKeypoint"
2025: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
2026: stepName = "profile3.Relations2d.AddKeypoint"
2027: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
2028: stepName = "profile3.Relations2d.AddKeypoint"
2029: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
2030: stepName = "profile3.Relations2d.AddKeypoint"
2031: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
2032: stepName = "profile3.Relations2d.AddFix"
2033: profile3.Relations2d.AddFix(line4)
2034: stepName = "profile3.Relations2d.AddFix"
2035: profile3.Relations2d.AddFix(line6)
2036: stepName = "profile3.Dimensions.Constraint"
2037: profile3.Dimensions.Constraint = False
2038: stepName = "profile3.Dimensions.AddLength"
2039: dimension8 = profile3.Dimensions.AddLength(line4)
2040: stepName = "profile3.Dimensions.AddLength"
2041: dimension9 = profile3.Dimensions.AddLength(line5)
2042: stepName = "profile3.End"
2043: validation10 = profile3.[End](12)
2044: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
2045: stepName = "profile3.Visible"
2046: profile3.Visible = False
2047: stepName = "helpers.BodyVolume"
2048: volume11 = BodyVolume(doc)
2049: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
2050: array26 = TypedArray("Profile", New Object() {profile3})
2051: model = doc.Models.AddFiniteExtrudedProtrusion(1, array26, PlaneSide(plane1, 2, 2), 0.01)
2052: stepName = "helpers.CheckFeature"
2053: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
2054: stepName = "model.ExtrudedProtrusions.Item"
2055: feature12 = model.ExtrudedProtrusions.Item(1)
2056: stepName = "helpers.EdgeAt"
2057: edge13 = EdgeAt(model, 0.0, 0.015, 0.01, 0)
2058: stepName = "helpers.BodyVolume"
2059: volume15 = BodyVolume(doc)
2060: stepName = "model.Chamfers.AddEqualSetback"
2061: array27 = TypedArray("Edge", New Object() {edge13})
2062: chamfer14 = model.Chamfers.AddEqualSetback(1, array27, 0.0015)
2063: stepName = "helpers.CheckFeature"
2064: CheckFeature(doc, chamfer14, volume15, "change", "model.Chamfers.AddEqualSetback", False)
            Case "P05c"
2066: stepName = "helpers.BasePlane"
2067: plane1 = BasePlane(doc, "XY")
2068: stepName = "doc.ProfileSets.Add"
2069: ps2 = doc.ProfileSets.Add()
2070: stepName = "ps2.Profiles.Add"
2071: profile3 = ps2.Profiles.Add(plane1)
2072: stepName = "profile3.Lines2d.AddBy2Points"
2073: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
2074: stepName = "profile3.Lines2d.AddBy2Points"
2075: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
2076: stepName = "profile3.Lines2d.AddBy2Points"
2077: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
2078: stepName = "profile3.Lines2d.AddBy2Points"
2079: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
2080: stepName = "profile3.Relations2d.AddKeypoint"
2081: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
2082: stepName = "profile3.Relations2d.AddKeypoint"
2083: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
2084: stepName = "profile3.Relations2d.AddKeypoint"
2085: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
2086: stepName = "profile3.Relations2d.AddKeypoint"
2087: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
2088: stepName = "profile3.Relations2d.AddFix"
2089: profile3.Relations2d.AddFix(line4)
2090: stepName = "profile3.Relations2d.AddFix"
2091: profile3.Relations2d.AddFix(line6)
2092: stepName = "profile3.Dimensions.Constraint"
2093: profile3.Dimensions.Constraint = False
2094: stepName = "profile3.Dimensions.AddLength"
2095: dimension8 = profile3.Dimensions.AddLength(line4)
2096: stepName = "profile3.Dimensions.AddLength"
2097: dimension9 = profile3.Dimensions.AddLength(line5)
2098: stepName = "profile3.End"
2099: validation10 = profile3.[End](12)
2100: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
2101: stepName = "profile3.Visible"
2102: profile3.Visible = False
2103: stepName = "helpers.BodyVolume"
2104: volume11 = BodyVolume(doc)
2105: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
2106: array28 = TypedArray("Profile", New Object() {profile3})
2107: model = doc.Models.AddFiniteExtrudedProtrusion(1, array28, PlaneSide(plane1, 2, 2), 0.01)
2108: stepName = "helpers.CheckFeature"
2109: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
2110: stepName = "model.ExtrudedProtrusions.Item"
2111: feature12 = model.ExtrudedProtrusions.Item(1)
2112: stepName = "helpers.EdgeAt"
2113: edge13 = EdgeAt(model, 0.0, 0.015, 0.01, 0)
2114: stepName = "helpers.ChamferFace"
2115: face14 = ChamferFace(model, edge13, False)
2116: stepName = "helpers.BodyVolume"
2117: volume16 = BodyVolume(doc)
2118: stepName = "model.Chamfers.AddUnequalSetback"
2119: array29 = TypedArray("Edge", New Object() {edge13})
2120: chamfer15 = model.Chamfers.AddUnequalSetback(face14, 1, array29, 0.001, 0.002)
2121: stepName = "helpers.CheckFeature"
2122: CheckFeature(doc, chamfer15, volume16, "change", "model.Chamfers.AddUnequalSetback", False)
            Case "P05d"
2124: stepName = "helpers.BasePlane"
2125: plane1 = BasePlane(doc, "XY")
2126: stepName = "doc.ProfileSets.Add"
2127: ps2 = doc.ProfileSets.Add()
2128: stepName = "ps2.Profiles.Add"
2129: profile3 = ps2.Profiles.Add(plane1)
2130: stepName = "profile3.Lines2d.AddBy2Points"
2131: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
2132: stepName = "profile3.Lines2d.AddBy2Points"
2133: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
2134: stepName = "profile3.Lines2d.AddBy2Points"
2135: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
2136: stepName = "profile3.Lines2d.AddBy2Points"
2137: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
2138: stepName = "profile3.Relations2d.AddKeypoint"
2139: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
2140: stepName = "profile3.Relations2d.AddKeypoint"
2141: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
2142: stepName = "profile3.Relations2d.AddKeypoint"
2143: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
2144: stepName = "profile3.Relations2d.AddKeypoint"
2145: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
2146: stepName = "profile3.Relations2d.AddFix"
2147: profile3.Relations2d.AddFix(line4)
2148: stepName = "profile3.Relations2d.AddFix"
2149: profile3.Relations2d.AddFix(line6)
2150: stepName = "profile3.Dimensions.Constraint"
2151: profile3.Dimensions.Constraint = False
2152: stepName = "profile3.Dimensions.AddLength"
2153: dimension8 = profile3.Dimensions.AddLength(line4)
2154: stepName = "profile3.Dimensions.AddLength"
2155: dimension9 = profile3.Dimensions.AddLength(line5)
2156: stepName = "profile3.End"
2157: validation10 = profile3.[End](12)
2158: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
2159: stepName = "profile3.Visible"
2160: profile3.Visible = False
2161: stepName = "helpers.BodyVolume"
2162: volume11 = BodyVolume(doc)
2163: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
2164: array30 = TypedArray("Profile", New Object() {profile3})
2165: model = doc.Models.AddFiniteExtrudedProtrusion(1, array30, PlaneSide(plane1, 2, 2), 0.01)
2166: stepName = "helpers.CheckFeature"
2167: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
2168: stepName = "model.ExtrudedProtrusions.Item"
2169: feature12 = model.ExtrudedProtrusions.Item(1)
2170: stepName = "helpers.EdgeAt"
2171: edge13 = EdgeAt(model, 0.0, 0.015, 0.01, 0)
2172: stepName = "helpers.ChamferFace"
2173: face14 = ChamferFace(model, edge13, True)
2174: stepName = "helpers.BodyVolume"
2175: volume16 = BodyVolume(doc)
2176: stepName = "model.Chamfers.AddUnequalSetback"
2177: array31 = TypedArray("Edge", New Object() {edge13})
2178: chamfer15 = model.Chamfers.AddUnequalSetback(face14, 1, array31, 0.001, 0.002)
2179: stepName = "helpers.CheckFeature"
2180: CheckFeature(doc, chamfer15, volume16, "change", "model.Chamfers.AddUnequalSetback", False)
            Case "P05e"
2182: stepName = "helpers.BasePlane"
2183: plane1 = BasePlane(doc, "XY")
2184: stepName = "doc.ProfileSets.Add"
2185: ps2 = doc.ProfileSets.Add()
2186: stepName = "ps2.Profiles.Add"
2187: profile3 = ps2.Profiles.Add(plane1)
2188: stepName = "profile3.Lines2d.AddBy2Points"
2189: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
2190: stepName = "profile3.Lines2d.AddBy2Points"
2191: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
2192: stepName = "profile3.Lines2d.AddBy2Points"
2193: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
2194: stepName = "profile3.Lines2d.AddBy2Points"
2195: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
2196: stepName = "profile3.Relations2d.AddKeypoint"
2197: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
2198: stepName = "profile3.Relations2d.AddKeypoint"
2199: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
2200: stepName = "profile3.Relations2d.AddKeypoint"
2201: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
2202: stepName = "profile3.Relations2d.AddKeypoint"
2203: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
2204: stepName = "profile3.Relations2d.AddFix"
2205: profile3.Relations2d.AddFix(line4)
2206: stepName = "profile3.Relations2d.AddFix"
2207: profile3.Relations2d.AddFix(line6)
2208: stepName = "profile3.Dimensions.Constraint"
2209: profile3.Dimensions.Constraint = False
2210: stepName = "profile3.Dimensions.AddLength"
2211: dimension8 = profile3.Dimensions.AddLength(line4)
2212: stepName = "profile3.Dimensions.AddLength"
2213: dimension9 = profile3.Dimensions.AddLength(line5)
2214: stepName = "profile3.End"
2215: validation10 = profile3.[End](12)
2216: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
2217: stepName = "profile3.Visible"
2218: profile3.Visible = False
2219: stepName = "helpers.BodyVolume"
2220: volume11 = BodyVolume(doc)
2221: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
2222: array32 = TypedArray("Profile", New Object() {profile3})
2223: model = doc.Models.AddFiniteExtrudedProtrusion(1, array32, PlaneSide(plane1, 2, 2), 0.01)
2224: stepName = "helpers.CheckFeature"
2225: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
2226: stepName = "model.ExtrudedProtrusions.Item"
2227: feature12 = model.ExtrudedProtrusions.Item(1)
2228: stepName = "helpers.EdgeAt"
2229: edge13 = EdgeAt(model, 0.0, 0.015, 0.01, 0)
2230: stepName = "helpers.FaceAt"
2231: face14 = FaceAt(model, 0.0, 0.0, 0.01, 0, 0, 1)
2232: stepName = "helpers.BodyVolume"
2233: volume16 = BodyVolume(doc)
2234: stepName = "model.Chamfers.AddSetbackAngle"
2235: array33 = TypedArray("Edge", New Object() {edge13})
2236: chamfer15 = model.Chamfers.AddSetbackAngle(face14, 1, array33, 0.002, 0.5235987755982988)
2237: stepName = "helpers.CheckFeature"
2238: CheckFeature(doc, chamfer15, volume16, "change", "model.Chamfers.AddSetbackAngle", False)
            Case "P05f"
2240: stepName = "helpers.BasePlane"
2241: plane1 = BasePlane(doc, "XY")
2242: stepName = "doc.ProfileSets.Add"
2243: ps2 = doc.ProfileSets.Add()
2244: stepName = "ps2.Profiles.Add"
2245: profile3 = ps2.Profiles.Add(plane1)
2246: stepName = "profile3.Lines2d.AddBy2Points"
2247: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
2248: stepName = "profile3.Lines2d.AddBy2Points"
2249: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
2250: stepName = "profile3.Lines2d.AddBy2Points"
2251: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
2252: stepName = "profile3.Lines2d.AddBy2Points"
2253: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
2254: stepName = "profile3.Relations2d.AddKeypoint"
2255: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
2256: stepName = "profile3.Relations2d.AddKeypoint"
2257: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
2258: stepName = "profile3.Relations2d.AddKeypoint"
2259: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
2260: stepName = "profile3.Relations2d.AddKeypoint"
2261: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
2262: stepName = "profile3.Relations2d.AddFix"
2263: profile3.Relations2d.AddFix(line4)
2264: stepName = "profile3.Relations2d.AddFix"
2265: profile3.Relations2d.AddFix(line6)
2266: stepName = "profile3.Dimensions.Constraint"
2267: profile3.Dimensions.Constraint = False
2268: stepName = "profile3.Dimensions.AddLength"
2269: dimension8 = profile3.Dimensions.AddLength(line4)
2270: stepName = "profile3.Dimensions.AddLength"
2271: dimension9 = profile3.Dimensions.AddLength(line5)
2272: stepName = "profile3.End"
2273: validation10 = profile3.[End](12)
2274: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
2275: stepName = "profile3.Visible"
2276: profile3.Visible = False
2277: stepName = "helpers.BodyVolume"
2278: volume11 = BodyVolume(doc)
2279: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
2280: array34 = TypedArray("Profile", New Object() {profile3})
2281: model = doc.Models.AddFiniteExtrudedProtrusion(1, array34, PlaneSide(plane1, 2, 2), 0.01)
2282: stepName = "helpers.CheckFeature"
2283: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
2284: stepName = "model.ExtrudedProtrusions.Item"
2285: feature12 = model.ExtrudedProtrusions.Item(1)
2286: stepName = "helpers.EdgeAt"
2287: edge13 = EdgeAt(model, 0.0, 0.015, 0.01, 0)
2288: stepName = "helpers.FaceAt"
2289: face14 = FaceAt(model, 0.0, 0.0, 0.01, 0, 0, 1)
2290: stepName = "helpers.OtherFace"
2291: face15 = OtherFace(model, edge13, face14)
2292: stepName = "helpers.BodyVolume"
2293: volume17 = BodyVolume(doc)
2294: stepName = "model.Chamfers.AddSetbackAngle"
2295: array35 = TypedArray("Edge", New Object() {edge13})
2296: chamfer16 = model.Chamfers.AddSetbackAngle(face15, 1, array35, 0.002, 0.5235987755982988)
2297: stepName = "helpers.CheckFeature"
2298: CheckFeature(doc, chamfer16, volume17, "change", "model.Chamfers.AddSetbackAngle", False)
            Case "P06a"
2300: stepName = "helpers.BasePlane"
2301: plane1 = BasePlane(doc, "XY")
2302: stepName = "doc.ProfileSets.Add"
2303: ps2 = doc.ProfileSets.Add()
2304: stepName = "ps2.Profiles.Add"
2305: profile3 = ps2.Profiles.Add(plane1)
2306: stepName = "profile3.Lines2d.AddBy2Points"
2307: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
2308: stepName = "profile3.Lines2d.AddBy2Points"
2309: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
2310: stepName = "profile3.Lines2d.AddBy2Points"
2311: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
2312: stepName = "profile3.Lines2d.AddBy2Points"
2313: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
2314: stepName = "profile3.Relations2d.AddKeypoint"
2315: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
2316: stepName = "profile3.Relations2d.AddKeypoint"
2317: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
2318: stepName = "profile3.Relations2d.AddKeypoint"
2319: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
2320: stepName = "profile3.Relations2d.AddKeypoint"
2321: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
2322: stepName = "profile3.Relations2d.AddFix"
2323: profile3.Relations2d.AddFix(line4)
2324: stepName = "profile3.Relations2d.AddFix"
2325: profile3.Relations2d.AddFix(line6)
2326: stepName = "profile3.Dimensions.Constraint"
2327: profile3.Dimensions.Constraint = False
2328: stepName = "profile3.Dimensions.AddLength"
2329: dimension8 = profile3.Dimensions.AddLength(line4)
2330: stepName = "profile3.Dimensions.AddLength"
2331: dimension9 = profile3.Dimensions.AddLength(line5)
2332: stepName = "profile3.End"
2333: validation10 = profile3.[End](12)
2334: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
2335: stepName = "profile3.Visible"
2336: profile3.Visible = False
2337: stepName = "helpers.BodyVolume"
2338: volume11 = BodyVolume(doc)
2339: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
2340: array36 = TypedArray("Profile", New Object() {profile3})
2341: model = doc.Models.AddFiniteExtrudedProtrusion(1, array36, PlaneSide(plane1, 2, 2), 0.01)
2342: stepName = "helpers.CheckFeature"
2343: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
2344: stepName = "model.ExtrudedProtrusions.Item"
2345: feature12 = model.ExtrudedProtrusions.Item(1)
2346: stepName = "helpers.FaceAt"
2347: face14 = FaceAt(model, 0.0, 0.0, 0.01, 0, 0, 1)
2348: stepName = "helpers.BodyVolume"
2349: volume15 = BodyVolume(doc)
2350: stepName = "model.Thinwalls.Add"
2351: array37 = TypedArray("Face", New Object() {face14})
2352: thinwall13 = model.Thinwalls.Add(ApiConstant("FeaturePropertyConstants", "igInside"), 0.0015, array37)
2353: stepName = "helpers.CheckFeature"
2354: CheckFeature(doc, thinwall13, volume15, "change", "model.Thinwalls.Add", False)
            Case "P06b"
2356: stepName = "helpers.BasePlane"
2357: plane1 = BasePlane(doc, "XY")
2358: stepName = "doc.ProfileSets.Add"
2359: ps2 = doc.ProfileSets.Add()
2360: stepName = "ps2.Profiles.Add"
2361: profile3 = ps2.Profiles.Add(plane1)
2362: stepName = "profile3.Lines2d.AddBy2Points"
2363: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
2364: stepName = "profile3.Lines2d.AddBy2Points"
2365: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
2366: stepName = "profile3.Lines2d.AddBy2Points"
2367: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
2368: stepName = "profile3.Lines2d.AddBy2Points"
2369: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
2370: stepName = "profile3.Relations2d.AddKeypoint"
2371: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
2372: stepName = "profile3.Relations2d.AddKeypoint"
2373: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
2374: stepName = "profile3.Relations2d.AddKeypoint"
2375: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
2376: stepName = "profile3.Relations2d.AddKeypoint"
2377: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
2378: stepName = "profile3.Relations2d.AddFix"
2379: profile3.Relations2d.AddFix(line4)
2380: stepName = "profile3.Relations2d.AddFix"
2381: profile3.Relations2d.AddFix(line6)
2382: stepName = "profile3.Dimensions.Constraint"
2383: profile3.Dimensions.Constraint = False
2384: stepName = "profile3.Dimensions.AddLength"
2385: dimension8 = profile3.Dimensions.AddLength(line4)
2386: stepName = "profile3.Dimensions.AddLength"
2387: dimension9 = profile3.Dimensions.AddLength(line5)
2388: stepName = "profile3.End"
2389: validation10 = profile3.[End](12)
2390: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
2391: stepName = "profile3.Visible"
2392: profile3.Visible = False
2393: stepName = "helpers.BodyVolume"
2394: volume11 = BodyVolume(doc)
2395: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
2396: array38 = TypedArray("Profile", New Object() {profile3})
2397: model = doc.Models.AddFiniteExtrudedProtrusion(1, array38, PlaneSide(plane1, 2, 2), 0.01)
2398: stepName = "helpers.CheckFeature"
2399: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
2400: stepName = "model.ExtrudedProtrusions.Item"
2401: feature12 = model.ExtrudedProtrusions.Item(1)
2402: stepName = "helpers.FaceAt"
2403: face14 = FaceAt(model, 0.0, 0.0, 0.01, 0, 0, 1)
2404: stepName = "helpers.BodyVolume"
2405: volume15 = BodyVolume(doc)
2406: stepName = "model.Thinwalls.Add"
2407: array39 = TypedArray("Face", New Object() {face14})
2408: thinwall13 = model.Thinwalls.Add(ApiConstant("FeaturePropertyConstants", "igInside"), 0.002, array39)
2409: stepName = "helpers.CheckFeature"
2410: CheckFeature(doc, thinwall13, volume15, "change", "model.Thinwalls.Add", False)
            Case "P07a"
2412: stepName = "helpers.BasePlane"
2413: plane1 = BasePlane(doc, "XY")
2414: stepName = "doc.ProfileSets.Add"
2415: ps2 = doc.ProfileSets.Add()
2416: stepName = "ps2.Profiles.Add"
2417: profile3 = ps2.Profiles.Add(plane1)
2418: stepName = "profile3.Lines2d.AddBy2Points"
2419: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.06, 0.0, 0.0, 0), Coordinate(profile3, 0.06, 0.0, 0.0, 1))
2420: stepName = "profile3.Lines2d.AddBy2Points"
2421: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.06, 0.0, 0.0, 0), Coordinate(profile3, 0.06, 0.0, 0.0, 1), Coordinate(profile3, 0.06, 0.04, 0.0, 0), Coordinate(profile3, 0.06, 0.04, 0.0, 1))
2422: stepName = "profile3.Lines2d.AddBy2Points"
2423: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.06, 0.04, 0.0, 0), Coordinate(profile3, 0.06, 0.04, 0.0, 1), Coordinate(profile3, 0.0, 0.04, 0.0, 0), Coordinate(profile3, 0.0, 0.04, 0.0, 1))
2424: stepName = "profile3.Lines2d.AddBy2Points"
2425: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.04, 0.0, 0), Coordinate(profile3, 0.0, 0.04, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
2426: stepName = "profile3.Relations2d.AddKeypoint"
2427: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
2428: stepName = "profile3.Relations2d.AddKeypoint"
2429: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
2430: stepName = "profile3.Relations2d.AddKeypoint"
2431: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
2432: stepName = "profile3.Relations2d.AddKeypoint"
2433: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
2434: stepName = "profile3.Relations2d.AddFix"
2435: profile3.Relations2d.AddFix(line4)
2436: stepName = "profile3.Relations2d.AddFix"
2437: profile3.Relations2d.AddFix(line6)
2438: stepName = "profile3.Dimensions.Constraint"
2439: profile3.Dimensions.Constraint = False
2440: stepName = "profile3.Dimensions.AddLength"
2441: dimension8 = profile3.Dimensions.AddLength(line4)
2442: stepName = "profile3.Dimensions.AddLength"
2443: dimension9 = profile3.Dimensions.AddLength(line5)
2444: stepName = "profile3.End"
2445: validation10 = profile3.[End](12)
2446: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
2447: stepName = "profile3.Visible"
2448: profile3.Visible = False
2449: stepName = "helpers.BodyVolume"
2450: volume11 = BodyVolume(doc)
2451: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
2452: array40 = TypedArray("Profile", New Object() {profile3})
2453: model = doc.Models.AddFiniteExtrudedProtrusion(1, array40, PlaneSide(plane1, 2, 2), 0.005)
2454: stepName = "helpers.CheckFeature"
2455: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
2456: stepName = "model.ExtrudedProtrusions.Item"
2457: feature12 = model.ExtrudedProtrusions.Item(1)
2458: stepName = "helpers.FaceAt"
2459: face13 = FaceAt(model, 0.005, 0.005, 0.005, 0, 0, 1)
2460: stepName = "doc.RefPlanes.AddParallelByDistance"
2461: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
2462: stepName = "doc.ProfileSets.Add"
2463: ps15 = doc.ProfileSets.Add()
2464: stepName = "ps15.Profiles.Add"
2465: profile16 = ps15.Profiles.Add(plane14)
2466: stepName = "profile16.Holes2d.Add"
2467: point17 = profile16.Holes2d.Add(Coordinate(profile16, 0.005, 0.005, 0.005, 0), Coordinate(profile16, 0.005, 0.005, 0.005, 1))
2468: stepName = "profile16.End"
2469: validation18 = profile16.[End](1)
2470: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
2471: stepName = "profile16.Visible"
2472: profile16.Visible = False
2473: stepName = "doc.HoleDataCollection.Add"
2474: holedata19 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.004, 0.0, 0.0, 0.0, 0.0, 0)
2475: stepName = "helpers.BodyVolume"
2476: volume21 = BodyVolume(doc)
2477: stepName = "model.Holes.AddThroughAll"
2478: hole20 = model.Holes.AddThroughAll(profile16, 1, holedata19)
2479: stepName = "helpers.CheckFeature"
2480: CheckFeature(doc, hole20, volume21, "change", "model.Holes.AddThroughAll", False)
2481: stepName = "helpers.BasePlane"
2482: plane22 = BasePlane(doc, "XY")
2483: stepName = "helpers.BodyVolume"
2484: volume24 = BodyVolume(doc)
2485: stepName = "model.Patterns.AddByRectangular"
2486: array41 = TypedArray("Hole", New Object() {hole20})
2487: pattern23 = model.Patterns.AddByRectangular(1, array41, plane22, 3, 2, 0.01, 0.01, 0, ApiConstant("PatternOffsetTypeConstants", "sePatternFixedOffset"), 0)
2488: stepName = "helpers.CheckFeature"
2489: CheckFeature(doc, pattern23, volume24, "change", "model.Patterns.AddByRectangular", False)
            Case "P07b"
2491: stepName = "helpers.BasePlane"
2492: plane1 = BasePlane(doc, "XY")
2493: stepName = "doc.ProfileSets.Add"
2494: ps2 = doc.ProfileSets.Add()
2495: stepName = "ps2.Profiles.Add"
2496: profile3 = ps2.Profiles.Add(plane1)
2497: stepName = "profile3.Lines2d.AddBy2Points"
2498: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.06, 0.0, 0.0, 0), Coordinate(profile3, 0.06, 0.0, 0.0, 1))
2499: stepName = "profile3.Lines2d.AddBy2Points"
2500: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.06, 0.0, 0.0, 0), Coordinate(profile3, 0.06, 0.0, 0.0, 1), Coordinate(profile3, 0.06, 0.04, 0.0, 0), Coordinate(profile3, 0.06, 0.04, 0.0, 1))
2501: stepName = "profile3.Lines2d.AddBy2Points"
2502: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.06, 0.04, 0.0, 0), Coordinate(profile3, 0.06, 0.04, 0.0, 1), Coordinate(profile3, 0.0, 0.04, 0.0, 0), Coordinate(profile3, 0.0, 0.04, 0.0, 1))
2503: stepName = "profile3.Lines2d.AddBy2Points"
2504: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.04, 0.0, 0), Coordinate(profile3, 0.0, 0.04, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
2505: stepName = "profile3.Relations2d.AddKeypoint"
2506: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
2507: stepName = "profile3.Relations2d.AddKeypoint"
2508: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
2509: stepName = "profile3.Relations2d.AddKeypoint"
2510: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
2511: stepName = "profile3.Relations2d.AddKeypoint"
2512: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
2513: stepName = "profile3.Relations2d.AddFix"
2514: profile3.Relations2d.AddFix(line4)
2515: stepName = "profile3.Relations2d.AddFix"
2516: profile3.Relations2d.AddFix(line6)
2517: stepName = "profile3.Dimensions.Constraint"
2518: profile3.Dimensions.Constraint = False
2519: stepName = "profile3.Dimensions.AddLength"
2520: dimension8 = profile3.Dimensions.AddLength(line4)
2521: stepName = "profile3.Dimensions.AddLength"
2522: dimension9 = profile3.Dimensions.AddLength(line5)
2523: stepName = "profile3.End"
2524: validation10 = profile3.[End](12)
2525: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
2526: stepName = "profile3.Visible"
2527: profile3.Visible = False
2528: stepName = "helpers.BodyVolume"
2529: volume11 = BodyVolume(doc)
2530: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
2531: array42 = TypedArray("Profile", New Object() {profile3})
2532: model = doc.Models.AddFiniteExtrudedProtrusion(1, array42, PlaneSide(plane1, 2, 2), 0.005)
2533: stepName = "helpers.CheckFeature"
2534: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
2535: stepName = "model.ExtrudedProtrusions.Item"
2536: feature12 = model.ExtrudedProtrusions.Item(1)
2537: stepName = "helpers.FaceAt"
2538: face13 = FaceAt(model, 0.005, 0.005, 0.005, 0, 0, 1)
2539: stepName = "doc.RefPlanes.AddParallelByDistance"
2540: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
2541: stepName = "doc.ProfileSets.Add"
2542: ps15 = doc.ProfileSets.Add()
2543: stepName = "ps15.Profiles.Add"
2544: profile16 = ps15.Profiles.Add(plane14)
2545: stepName = "profile16.Holes2d.Add"
2546: point17 = profile16.Holes2d.Add(Coordinate(profile16, 0.005, 0.005, 0.005, 0), Coordinate(profile16, 0.005, 0.005, 0.005, 1))
2547: stepName = "profile16.End"
2548: validation18 = profile16.[End](1)
2549: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
2550: stepName = "profile16.Visible"
2551: profile16.Visible = False
2552: stepName = "doc.HoleDataCollection.Add"
2553: holedata19 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.004, 0.0, 0.0, 0.0, 0.0, 0)
2554: stepName = "helpers.BodyVolume"
2555: volume21 = BodyVolume(doc)
2556: stepName = "model.Holes.AddThroughAll"
2557: hole20 = model.Holes.AddThroughAll(profile16, 1, holedata19)
2558: stepName = "helpers.CheckFeature"
2559: CheckFeature(doc, hole20, volume21, "change", "model.Holes.AddThroughAll", False)
2560: stepName = "helpers.BasePlane"
2561: plane22 = BasePlane(doc, "XY")
2562: stepName = "helpers.BodyVolume"
2563: volume24 = BodyVolume(doc)
2564: stepName = "model.Patterns.AddByRectangular"
2565: array43 = TypedArray("Hole", New Object() {hole20})
2566: pattern23 = model.Patterns.AddByRectangular(1, array43, plane22, 4, 2, 0.01, 0.01, 0, ApiConstant("PatternOffsetTypeConstants", "sePatternFixedOffset"), 0)
2567: stepName = "helpers.CheckFeature"
2568: CheckFeature(doc, pattern23, volume24, "change", "model.Patterns.AddByRectangular", False)
            Case "P08a"
2570: stepName = "helpers.BasePlane"
2571: plane1 = BasePlane(doc, "XY")
2572: stepName = "doc.ProfileSets.Add"
2573: ps2 = doc.ProfileSets.Add()
2574: stepName = "ps2.Profiles.Add"
2575: profile3 = ps2.Profiles.Add(plane1)
2576: stepName = "profile3.Circles2d.AddByCenterRadius"
2577: circle4 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), 0.03)
2578: stepName = "profile3.Relations2d.AddFix"
2579: profile3.Relations2d.AddFix(circle4)
2580: stepName = "profile3.Dimensions.Constraint"
2581: profile3.Dimensions.Constraint = False
2582: stepName = "profile3.Dimensions.AddCircularDiameter"
2583: dimension5 = profile3.Dimensions.AddCircularDiameter(circle4)
2584: stepName = "profile3.End"
2585: validation6 = profile3.[End](12)
2586: If CInt(validation6) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation6))
2587: stepName = "profile3.Visible"
2588: profile3.Visible = False
2589: stepName = "helpers.BodyVolume"
2590: volume7 = BodyVolume(doc)
2591: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
2592: array44 = TypedArray("Profile", New Object() {profile3})
2593: model = doc.Models.AddFiniteExtrudedProtrusion(1, array44, PlaneSide(plane1, 2, 2), 0.005)
2594: stepName = "helpers.CheckFeature"
2595: CheckFeature(doc, model, volume7, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
2596: stepName = "model.ExtrudedProtrusions.Item"
2597: feature8 = model.ExtrudedProtrusions.Item(1)
2598: stepName = "helpers.FaceAt"
2599: face9 = FaceAt(model, 0.02, 0.0, 0.005, 0, 0, 1)
2600: stepName = "doc.RefPlanes.AddParallelByDistance"
2601: plane10 = doc.RefPlanes.AddParallelByDistance(face9, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
2602: stepName = "doc.ProfileSets.Add"
2603: ps11 = doc.ProfileSets.Add()
2604: stepName = "ps11.Profiles.Add"
2605: profile12 = ps11.Profiles.Add(plane10)
2606: stepName = "profile12.Holes2d.Add"
2607: point13 = profile12.Holes2d.Add(Coordinate(profile12, 0.02, 0.0, 0.005, 0), Coordinate(profile12, 0.02, 0.0, 0.005, 1))
2608: stepName = "profile12.End"
2609: validation14 = profile12.[End](1)
2610: If CInt(validation14) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation14))
2611: stepName = "profile12.Visible"
2612: profile12.Visible = False
2613: stepName = "doc.HoleDataCollection.Add"
2614: holedata15 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.006, 0.0, 0.0, 0.0, 0.0, 0)
2615: stepName = "helpers.BodyVolume"
2616: volume17 = BodyVolume(doc)
2617: stepName = "model.Holes.AddThroughAll"
2618: hole16 = model.Holes.AddThroughAll(profile12, 1, holedata15)
2619: stepName = "helpers.CheckFeature"
2620: CheckFeature(doc, hole16, volume17, "change", "model.Holes.AddThroughAll", False)
2621: stepName = "helpers.BasePlane"
2622: plane18 = BasePlane(doc, "XY")
2623: stepName = "helpers.BodyVolume"
2624: volume20 = BodyVolume(doc)
2625: stepName = "model.Patterns.AddByCircular"
2626: array45 = TypedArray("Hole", New Object() {hole16})
2627: array46 = TypedArray("Double", New Object() {0, 0, 0})
2628: pattern19 = model.Patterns.AddByCircular(1, array45, plane18, 6, 1.0471975511965976, array46, ApiConstant("PatternOffsetTypeConstants", "sePatternFixedOffset"), ApiConstant("PatternCurveAnchorSideConstants", "sePatternCurveLeftSide"), False)
2629: stepName = "helpers.CheckFeature"
2630: CheckFeature(doc, pattern19, volume20, "change", "model.Patterns.AddByCircular", False)
            Case "P08b"
2632: stepName = "helpers.BasePlane"
2633: plane1 = BasePlane(doc, "XY")
2634: stepName = "doc.ProfileSets.Add"
2635: ps2 = doc.ProfileSets.Add()
2636: stepName = "ps2.Profiles.Add"
2637: profile3 = ps2.Profiles.Add(plane1)
2638: stepName = "profile3.Circles2d.AddByCenterRadius"
2639: circle4 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), 0.03)
2640: stepName = "profile3.Relations2d.AddFix"
2641: profile3.Relations2d.AddFix(circle4)
2642: stepName = "profile3.Dimensions.Constraint"
2643: profile3.Dimensions.Constraint = False
2644: stepName = "profile3.Dimensions.AddCircularDiameter"
2645: dimension5 = profile3.Dimensions.AddCircularDiameter(circle4)
2646: stepName = "profile3.End"
2647: validation6 = profile3.[End](12)
2648: If CInt(validation6) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation6))
2649: stepName = "profile3.Visible"
2650: profile3.Visible = False
2651: stepName = "helpers.BodyVolume"
2652: volume7 = BodyVolume(doc)
2653: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
2654: array47 = TypedArray("Profile", New Object() {profile3})
2655: model = doc.Models.AddFiniteExtrudedProtrusion(1, array47, PlaneSide(plane1, 2, 2), 0.005)
2656: stepName = "helpers.CheckFeature"
2657: CheckFeature(doc, model, volume7, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
2658: stepName = "model.ExtrudedProtrusions.Item"
2659: feature8 = model.ExtrudedProtrusions.Item(1)
2660: stepName = "helpers.FaceAt"
2661: face9 = FaceAt(model, 0.02, 0.0, 0.005, 0, 0, 1)
2662: stepName = "doc.RefPlanes.AddParallelByDistance"
2663: plane10 = doc.RefPlanes.AddParallelByDistance(face9, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
2664: stepName = "doc.ProfileSets.Add"
2665: ps11 = doc.ProfileSets.Add()
2666: stepName = "ps11.Profiles.Add"
2667: profile12 = ps11.Profiles.Add(plane10)
2668: stepName = "profile12.Holes2d.Add"
2669: point13 = profile12.Holes2d.Add(Coordinate(profile12, 0.02, 0.0, 0.005, 0), Coordinate(profile12, 0.02, 0.0, 0.005, 1))
2670: stepName = "profile12.End"
2671: validation14 = profile12.[End](1)
2672: If CInt(validation14) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation14))
2673: stepName = "profile12.Visible"
2674: profile12.Visible = False
2675: stepName = "doc.HoleDataCollection.Add"
2676: holedata15 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.006, 0.0, 0.0, 0.0, 0.0, 0)
2677: stepName = "helpers.BodyVolume"
2678: volume17 = BodyVolume(doc)
2679: stepName = "model.Holes.AddThroughAll"
2680: hole16 = model.Holes.AddThroughAll(profile12, 1, holedata15)
2681: stepName = "helpers.CheckFeature"
2682: CheckFeature(doc, hole16, volume17, "change", "model.Holes.AddThroughAll", False)
2683: stepName = "helpers.BasePlane"
2684: plane18 = BasePlane(doc, "XY")
2685: stepName = "helpers.BodyVolume"
2686: volume20 = BodyVolume(doc)
2687: stepName = "model.Patterns.AddByCircular"
2688: array48 = TypedArray("Hole", New Object() {hole16})
2689: array49 = TypedArray("Double", New Object() {0, 0, 0})
2690: pattern19 = model.Patterns.AddByCircular(1, array48, plane18, 8, 0.7853981633974483, array49, ApiConstant("PatternOffsetTypeConstants", "sePatternFixedOffset"), ApiConstant("PatternCurveAnchorSideConstants", "sePatternCurveLeftSide"), False)
2691: stepName = "helpers.CheckFeature"
2692: CheckFeature(doc, pattern19, volume20, "change", "model.Patterns.AddByCircular", False)
            Case "P09a"
2694: stepName = "helpers.BasePlane"
2695: plane1 = BasePlane(doc, "XY")
2696: stepName = "doc.ProfileSets.Add"
2697: ps2 = doc.ProfileSets.Add()
2698: stepName = "ps2.Profiles.Add"
2699: profile3 = ps2.Profiles.Add(plane1)
2700: stepName = "profile3.Lines2d.AddBy2Points"
2701: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
2702: stepName = "profile3.Lines2d.AddBy2Points"
2703: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
2704: stepName = "profile3.Lines2d.AddBy2Points"
2705: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
2706: stepName = "profile3.Lines2d.AddBy2Points"
2707: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
2708: stepName = "profile3.Relations2d.AddKeypoint"
2709: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
2710: stepName = "profile3.Relations2d.AddKeypoint"
2711: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
2712: stepName = "profile3.Relations2d.AddKeypoint"
2713: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
2714: stepName = "profile3.Relations2d.AddKeypoint"
2715: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
2716: stepName = "profile3.Relations2d.AddFix"
2717: profile3.Relations2d.AddFix(line4)
2718: stepName = "profile3.Relations2d.AddFix"
2719: profile3.Relations2d.AddFix(line6)
2720: stepName = "profile3.Dimensions.Constraint"
2721: profile3.Dimensions.Constraint = False
2722: stepName = "profile3.Dimensions.AddLength"
2723: dimension8 = profile3.Dimensions.AddLength(line4)
2724: stepName = "profile3.Dimensions.AddLength"
2725: dimension9 = profile3.Dimensions.AddLength(line5)
2726: stepName = "profile3.End"
2727: validation10 = profile3.[End](12)
2728: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
2729: stepName = "profile3.Visible"
2730: profile3.Visible = False
2731: stepName = "helpers.BodyVolume"
2732: volume11 = BodyVolume(doc)
2733: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
2734: array50 = TypedArray("Profile", New Object() {profile3})
2735: model = doc.Models.AddFiniteExtrudedProtrusion(1, array50, PlaneSide(plane1, 2, 2), 0.01)
2736: stepName = "helpers.CheckFeature"
2737: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
2738: stepName = "model.ExtrudedProtrusions.Item"
2739: feature12 = model.ExtrudedProtrusions.Item(1)
2740: stepName = "helpers.FaceAt"
2741: face13 = FaceAt(model, 0.0, 0.015, 0.005, 0, 1, 0)
2742: stepName = "doc.RefPlanes.AddParallelByDistance"
2743: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
2744: stepName = "doc.ProfileSets.Add"
2745: ps15 = doc.ProfileSets.Add()
2746: stepName = "ps15.Profiles.Add"
2747: profile16 = ps15.Profiles.Add(plane14)
2748: stepName = "profile16.Lines2d.AddBy2Points"
2749: line17 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, -0.0025, 0.015, 0.0025, 0), Coordinate(profile16, -0.0025, 0.015, 0.0025, 1), Coordinate(profile16, 0.0025, 0.015, 0.0025, 0), Coordinate(profile16, 0.0025, 0.015, 0.0025, 1))
2750: stepName = "profile16.Lines2d.AddBy2Points"
2751: line18 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, 0.0025, 0.015, 0.0025, 0), Coordinate(profile16, 0.0025, 0.015, 0.0025, 1), Coordinate(profile16, 0.0025, 0.015, 0.0075, 0), Coordinate(profile16, 0.0025, 0.015, 0.0075, 1))
2752: stepName = "profile16.Lines2d.AddBy2Points"
2753: line19 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, 0.0025, 0.015, 0.0075, 0), Coordinate(profile16, 0.0025, 0.015, 0.0075, 1), Coordinate(profile16, -0.0025, 0.015, 0.0075, 0), Coordinate(profile16, -0.0025, 0.015, 0.0075, 1))
2754: stepName = "profile16.Lines2d.AddBy2Points"
2755: line20 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, -0.0025, 0.015, 0.0075, 0), Coordinate(profile16, -0.0025, 0.015, 0.0075, 1), Coordinate(profile16, -0.0025, 0.015, 0.0025, 0), Coordinate(profile16, -0.0025, 0.015, 0.0025, 1))
2756: stepName = "profile16.Relations2d.AddKeypoint"
2757: profile16.Relations2d.AddKeypoint(line17, 1, line18, 0)
2758: stepName = "profile16.Relations2d.AddKeypoint"
2759: profile16.Relations2d.AddKeypoint(line18, 1, line19, 0)
2760: stepName = "profile16.Relations2d.AddKeypoint"
2761: profile16.Relations2d.AddKeypoint(line19, 1, line20, 0)
2762: stepName = "profile16.Relations2d.AddKeypoint"
2763: profile16.Relations2d.AddKeypoint(line20, 1, line17, 0)
2764: stepName = "profile16.Relations2d.AddFix"
2765: profile16.Relations2d.AddFix(line17)
2766: stepName = "profile16.Relations2d.AddFix"
2767: profile16.Relations2d.AddFix(line19)
2768: stepName = "profile16.Dimensions.Constraint"
2769: profile16.Dimensions.Constraint = False
2770: stepName = "profile16.Dimensions.AddLength"
2771: dimension21 = profile16.Dimensions.AddLength(line17)
2772: stepName = "profile16.Dimensions.AddLength"
2773: dimension22 = profile16.Dimensions.AddLength(line18)
2774: stepName = "profile16.End"
2775: validation23 = profile16.[End](1)
2776: If CInt(validation23) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation23))
2777: stepName = "profile16.Visible"
2778: profile16.Visible = False
2779: stepName = "helpers.BodyVolume"
2780: volume25 = BodyVolume(doc)
2781: stepName = "model.ExtrudedProtrusions.AddFinite"
2782: feature24 = model.ExtrudedProtrusions.AddFinite(profile16, 1, PlaneSide(plane14, 1, 2), 0.005)
2783: stepName = "helpers.CheckFeature"
2784: CheckFeature(doc, feature24, volume25, "add", "model.ExtrudedProtrusions.AddFinite", False)
2785: stepName = "helpers.BasePlane"
2786: plane26 = BasePlane(doc, "XZ")
2787: stepName = "helpers.BodyVolume"
2788: volume28 = BodyVolume(doc)
2789: stepName = "model.MirrorCopies.Add"
2790: array51 = TypedArray("ExtrudedProtrusion", New Object() {feature24})
2791: mirror27 = model.MirrorCopies.Add(plane26, 1, array51)
2792: stepName = "helpers.CheckFeature"
2793: CheckFeature(doc, mirror27, volume28, "add", "model.MirrorCopies.Add", False)
            Case "P09b"
2795: stepName = "helpers.BasePlane"
2796: plane1 = BasePlane(doc, "XY")
2797: stepName = "doc.ProfileSets.Add"
2798: ps2 = doc.ProfileSets.Add()
2799: stepName = "ps2.Profiles.Add"
2800: profile3 = ps2.Profiles.Add(plane1)
2801: stepName = "profile3.Lines2d.AddBy2Points"
2802: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
2803: stepName = "profile3.Lines2d.AddBy2Points"
2804: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
2805: stepName = "profile3.Lines2d.AddBy2Points"
2806: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
2807: stepName = "profile3.Lines2d.AddBy2Points"
2808: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
2809: stepName = "profile3.Relations2d.AddKeypoint"
2810: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
2811: stepName = "profile3.Relations2d.AddKeypoint"
2812: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
2813: stepName = "profile3.Relations2d.AddKeypoint"
2814: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
2815: stepName = "profile3.Relations2d.AddKeypoint"
2816: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
2817: stepName = "profile3.Relations2d.AddFix"
2818: profile3.Relations2d.AddFix(line4)
2819: stepName = "profile3.Relations2d.AddFix"
2820: profile3.Relations2d.AddFix(line6)
2821: stepName = "profile3.Dimensions.Constraint"
2822: profile3.Dimensions.Constraint = False
2823: stepName = "profile3.Dimensions.AddLength"
2824: dimension8 = profile3.Dimensions.AddLength(line4)
2825: stepName = "profile3.Dimensions.AddLength"
2826: dimension9 = profile3.Dimensions.AddLength(line5)
2827: stepName = "profile3.End"
2828: validation10 = profile3.[End](12)
2829: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
2830: stepName = "profile3.Visible"
2831: profile3.Visible = False
2832: stepName = "helpers.BodyVolume"
2833: volume11 = BodyVolume(doc)
2834: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
2835: array52 = TypedArray("Profile", New Object() {profile3})
2836: model = doc.Models.AddFiniteExtrudedProtrusion(1, array52, PlaneSide(plane1, 2, 2), 0.01)
2837: stepName = "helpers.CheckFeature"
2838: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
2839: stepName = "model.ExtrudedProtrusions.Item"
2840: feature12 = model.ExtrudedProtrusions.Item(1)
2841: stepName = "helpers.FaceAt"
2842: face13 = FaceAt(model, 0.0, 0.015, 0.005, 0, 1, 0)
2843: stepName = "doc.RefPlanes.AddParallelByDistance"
2844: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
2845: stepName = "doc.ProfileSets.Add"
2846: ps15 = doc.ProfileSets.Add()
2847: stepName = "ps15.Profiles.Add"
2848: profile16 = ps15.Profiles.Add(plane14)
2849: stepName = "profile16.Lines2d.AddBy2Points"
2850: line17 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, -0.003, 0.015, 0.0025, 0), Coordinate(profile16, -0.003, 0.015, 0.0025, 1), Coordinate(profile16, 0.003, 0.015, 0.0025, 0), Coordinate(profile16, 0.003, 0.015, 0.0025, 1))
2851: stepName = "profile16.Lines2d.AddBy2Points"
2852: line18 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, 0.003, 0.015, 0.0025, 0), Coordinate(profile16, 0.003, 0.015, 0.0025, 1), Coordinate(profile16, 0.003, 0.015, 0.0075, 0), Coordinate(profile16, 0.003, 0.015, 0.0075, 1))
2853: stepName = "profile16.Lines2d.AddBy2Points"
2854: line19 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, 0.003, 0.015, 0.0075, 0), Coordinate(profile16, 0.003, 0.015, 0.0075, 1), Coordinate(profile16, -0.003, 0.015, 0.0075, 0), Coordinate(profile16, -0.003, 0.015, 0.0075, 1))
2855: stepName = "profile16.Lines2d.AddBy2Points"
2856: line20 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, -0.003, 0.015, 0.0075, 0), Coordinate(profile16, -0.003, 0.015, 0.0075, 1), Coordinate(profile16, -0.003, 0.015, 0.0025, 0), Coordinate(profile16, -0.003, 0.015, 0.0025, 1))
2857: stepName = "profile16.Relations2d.AddKeypoint"
2858: profile16.Relations2d.AddKeypoint(line17, 1, line18, 0)
2859: stepName = "profile16.Relations2d.AddKeypoint"
2860: profile16.Relations2d.AddKeypoint(line18, 1, line19, 0)
2861: stepName = "profile16.Relations2d.AddKeypoint"
2862: profile16.Relations2d.AddKeypoint(line19, 1, line20, 0)
2863: stepName = "profile16.Relations2d.AddKeypoint"
2864: profile16.Relations2d.AddKeypoint(line20, 1, line17, 0)
2865: stepName = "profile16.Relations2d.AddFix"
2866: profile16.Relations2d.AddFix(line17)
2867: stepName = "profile16.Relations2d.AddFix"
2868: profile16.Relations2d.AddFix(line19)
2869: stepName = "profile16.Dimensions.Constraint"
2870: profile16.Dimensions.Constraint = False
2871: stepName = "profile16.Dimensions.AddLength"
2872: dimension21 = profile16.Dimensions.AddLength(line17)
2873: stepName = "profile16.Dimensions.AddLength"
2874: dimension22 = profile16.Dimensions.AddLength(line18)
2875: stepName = "profile16.End"
2876: validation23 = profile16.[End](1)
2877: If CInt(validation23) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation23))
2878: stepName = "profile16.Visible"
2879: profile16.Visible = False
2880: stepName = "helpers.BodyVolume"
2881: volume25 = BodyVolume(doc)
2882: stepName = "model.ExtrudedProtrusions.AddFinite"
2883: feature24 = model.ExtrudedProtrusions.AddFinite(profile16, 1, PlaneSide(plane14, 1, 2), 0.005)
2884: stepName = "helpers.CheckFeature"
2885: CheckFeature(doc, feature24, volume25, "add", "model.ExtrudedProtrusions.AddFinite", False)
2886: stepName = "helpers.BasePlane"
2887: plane26 = BasePlane(doc, "XZ")
2888: stepName = "helpers.BodyVolume"
2889: volume28 = BodyVolume(doc)
2890: stepName = "model.MirrorCopies.Add"
2891: array53 = TypedArray("ExtrudedProtrusion", New Object() {feature24})
2892: mirror27 = model.MirrorCopies.Add(plane26, 1, array53)
2893: stepName = "helpers.CheckFeature"
2894: CheckFeature(doc, mirror27, volume28, "add", "model.MirrorCopies.Add", False)
            Case "P10a"
2896: stepName = "helpers.BasePlane"
2897: plane1 = BasePlane(doc, "XY")
2898: stepName = "doc.ProfileSets.Add"
2899: ps2 = doc.ProfileSets.Add()
2900: stepName = "ps2.Profiles.Add"
2901: profile3 = ps2.Profiles.Add(plane1)
2902: stepName = "profile3.Lines2d.AddBy2Points"
2903: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1))
2904: stepName = "profile3.Dimensions.Constraint"
2905: profile3.Dimensions.Constraint = False
2906: stepName = "profile3.Dimensions.AddLength"
2907: dimension5 = profile3.Dimensions.AddLength(line4)
2908: stepName = "profile3.Arcs2d.AddByCenterStartEnd"
2909: arc6 = profile3.Arcs2d.AddByCenterStartEnd(Coordinate(profile3, 0.03, 0.01, 0.0, 0), Coordinate(profile3, 0.03, 0.01, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1), Coordinate(profile3, 0.04, 0.01, 0.0, 0), Coordinate(profile3, 0.04, 0.01, 0.0, 1))
2910: stepName = "profile3.Dimensions.Constraint"
2911: profile3.Dimensions.Constraint = False
2912: stepName = "profile3.Dimensions.AddCircularDiameter"
2913: dimension7 = profile3.Dimensions.AddCircularDiameter(arc6)
2914: stepName = "profile3.Lines2d.AddBy2Points"
2915: line8 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.04, 0.01, 0.0, 0), Coordinate(profile3, 0.04, 0.01, 0.0, 1), Coordinate(profile3, 0.04, 0.03, 0.0, 0), Coordinate(profile3, 0.04, 0.03, 0.0, 1))
2916: stepName = "profile3.Dimensions.Constraint"
2917: profile3.Dimensions.Constraint = False
2918: stepName = "profile3.Dimensions.AddLength"
2919: dimension9 = profile3.Dimensions.AddLength(line8)
2920: stepName = "profile3.Relations2d.AddKeypoint"
2921: profile3.Relations2d.AddKeypoint(line4, 1, arc6, 1)
2922: stepName = "profile3.Relations2d.AddKeypoint"
2923: profile3.Relations2d.AddKeypoint(arc6, 2, line8, 0)
2924: stepName = "profile3.Relations2d.AddFix"
2925: profile3.Relations2d.AddFix(line4)
2926: stepName = "profile3.End"
2927: validation10 = profile3.[End](12)
2928: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
2929: stepName = "profile3.Visible"
2930: profile3.Visible = False
2931: stepName = "helpers.BasePlane"
2932: plane11 = BasePlane(doc, "YZ")
2933: stepName = "doc.ProfileSets.Add"
2934: ps12 = doc.ProfileSets.Add()
2935: stepName = "ps12.Profiles.Add"
2936: profile13 = ps12.Profiles.Add(plane11)
2937: stepName = "profile13.Circles2d.AddByCenterRadius"
2938: circle14 = profile13.Circles2d.AddByCenterRadius(Coordinate(profile13, 0.0, 0.0, 0.0, 0), Coordinate(profile13, 0.0, 0.0, 0.0, 1), 0.002)
2939: stepName = "profile13.Relations2d.AddFix"
2940: profile13.Relations2d.AddFix(circle14)
2941: stepName = "profile13.Dimensions.Constraint"
2942: profile13.Dimensions.Constraint = False
2943: stepName = "profile13.Dimensions.AddCircularDiameter"
2944: dimension15 = profile13.Dimensions.AddCircularDiameter(circle14)
2945: stepName = "profile13.End"
2946: validation16 = profile13.[End](1)
2947: If CInt(validation16) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation16))
2948: stepName = "profile13.Visible"
2949: profile13.Visible = False
2950: stepName = "helpers.BodyVolume"
2951: volume17 = BodyVolume(doc)
2952: stepName = "doc.Models.AddSweptProtrusion"
2953: array54 = TypedArray("Profile", New Object() {profile3})
2954: array55 = TypedArray("Int32", New Object() {ApiConstant("FeaturePropertyConstants", "igProfileBasedCrossSection")})
2955: array56 = TypedArray("Profile", New Object() {profile13})
2956: array57 = TypedArray("Int32", New Object() {ApiConstant("FeaturePropertyConstants", "igProfileBasedCrossSection")})
2957: array58 = TypedArray("Object", New Object() {TypedArray("Double", New Object() {0, 0})})
2958: model = TrySectionShapes(doc.Models, "AddSweptProtrusion", New Object() {1, array54, array55, 1, array56, array57, array58, Nothing, ApiConstant("FeaturePropertyConstants", "igLeft"), ApiConstant("FeaturePropertyConstants", "igNone"), 0, Nothing, ApiConstant("FeaturePropertyConstants", "igNone"), 0, Nothing})
2959: stepName = "helpers.CheckFeature"
2960: CheckFeature(doc, model, volume17, "add", "doc.Models.AddSweptProtrusion", True)
2961: stepName = "model.SweptProtrusions.Item"
2962: feature18 = model.SweptProtrusions.Item(1)
            Case "P10b"
2964: stepName = "helpers.BasePlane"
2965: plane1 = BasePlane(doc, "XY")
2966: stepName = "doc.ProfileSets.Add"
2967: ps2 = doc.ProfileSets.Add()
2968: stepName = "ps2.Profiles.Add"
2969: profile3 = ps2.Profiles.Add(plane1)
2970: stepName = "profile3.Lines2d.AddBy2Points"
2971: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1))
2972: stepName = "profile3.Dimensions.Constraint"
2973: profile3.Dimensions.Constraint = False
2974: stepName = "profile3.Dimensions.AddLength"
2975: dimension5 = profile3.Dimensions.AddLength(line4)
2976: stepName = "profile3.Arcs2d.AddByCenterStartEnd"
2977: arc6 = profile3.Arcs2d.AddByCenterStartEnd(Coordinate(profile3, 0.03, 0.01, 0.0, 0), Coordinate(profile3, 0.03, 0.01, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1), Coordinate(profile3, 0.04, 0.01, 0.0, 0), Coordinate(profile3, 0.04, 0.01, 0.0, 1))
2978: stepName = "profile3.Dimensions.Constraint"
2979: profile3.Dimensions.Constraint = False
2980: stepName = "profile3.Dimensions.AddCircularDiameter"
2981: dimension7 = profile3.Dimensions.AddCircularDiameter(arc6)
2982: stepName = "profile3.Lines2d.AddBy2Points"
2983: line8 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.04, 0.01, 0.0, 0), Coordinate(profile3, 0.04, 0.01, 0.0, 1), Coordinate(profile3, 0.04, 0.03, 0.0, 0), Coordinate(profile3, 0.04, 0.03, 0.0, 1))
2984: stepName = "profile3.Dimensions.Constraint"
2985: profile3.Dimensions.Constraint = False
2986: stepName = "profile3.Dimensions.AddLength"
2987: dimension9 = profile3.Dimensions.AddLength(line8)
2988: stepName = "profile3.Relations2d.AddKeypoint"
2989: profile3.Relations2d.AddKeypoint(line4, 1, arc6, 1)
2990: stepName = "profile3.Relations2d.AddKeypoint"
2991: profile3.Relations2d.AddKeypoint(arc6, 2, line8, 0)
2992: stepName = "profile3.Relations2d.AddFix"
2993: profile3.Relations2d.AddFix(line4)
2994: stepName = "profile3.End"
2995: validation10 = profile3.[End](12)
2996: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
2997: stepName = "profile3.Visible"
2998: profile3.Visible = False
2999: stepName = "helpers.BasePlane"
3000: plane11 = BasePlane(doc, "YZ")
3001: stepName = "doc.ProfileSets.Add"
3002: ps12 = doc.ProfileSets.Add()
3003: stepName = "ps12.Profiles.Add"
3004: profile13 = ps12.Profiles.Add(plane11)
3005: stepName = "profile13.Circles2d.AddByCenterRadius"
3006: circle14 = profile13.Circles2d.AddByCenterRadius(Coordinate(profile13, 0.0, 0.0, 0.0, 0), Coordinate(profile13, 0.0, 0.0, 0.0, 1), 0.0025)
3007: stepName = "profile13.Relations2d.AddFix"
3008: profile13.Relations2d.AddFix(circle14)
3009: stepName = "profile13.Dimensions.Constraint"
3010: profile13.Dimensions.Constraint = False
3011: stepName = "profile13.Dimensions.AddCircularDiameter"
3012: dimension15 = profile13.Dimensions.AddCircularDiameter(circle14)
3013: stepName = "profile13.End"
3014: validation16 = profile13.[End](1)
3015: If CInt(validation16) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation16))
3016: stepName = "profile13.Visible"
3017: profile13.Visible = False
3018: stepName = "helpers.BodyVolume"
3019: volume17 = BodyVolume(doc)
3020: stepName = "doc.Models.AddSweptProtrusion"
3021: array59 = TypedArray("Profile", New Object() {profile3})
3022: array60 = TypedArray("Int32", New Object() {ApiConstant("FeaturePropertyConstants", "igProfileBasedCrossSection")})
3023: array61 = TypedArray("Profile", New Object() {profile13})
3024: array62 = TypedArray("Int32", New Object() {ApiConstant("FeaturePropertyConstants", "igProfileBasedCrossSection")})
3025: array63 = TypedArray("Object", New Object() {TypedArray("Double", New Object() {0, 0})})
3026: model = TrySectionShapes(doc.Models, "AddSweptProtrusion", New Object() {1, array59, array60, 1, array61, array62, array63, Nothing, ApiConstant("FeaturePropertyConstants", "igLeft"), ApiConstant("FeaturePropertyConstants", "igNone"), 0, Nothing, ApiConstant("FeaturePropertyConstants", "igNone"), 0, Nothing})
3027: stepName = "helpers.CheckFeature"
3028: CheckFeature(doc, model, volume17, "add", "doc.Models.AddSweptProtrusion", True)
3029: stepName = "model.SweptProtrusions.Item"
3030: feature18 = model.SweptProtrusions.Item(1)
            Case "P11a"
3032: stepName = "helpers.BasePlane"
3033: plane1 = BasePlane(doc, "XY")
3034: stepName = "doc.ProfileSets.Add"
3035: ps2 = doc.ProfileSets.Add()
3036: stepName = "ps2.Profiles.Add"
3037: profile3 = ps2.Profiles.Add(plane1)
3038: stepName = "profile3.Lines2d.AddBy2Points"
3039: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.01, 0.0, 0), Coordinate(profile3, -0.01, -0.01, 0.0, 1), Coordinate(profile3, 0.01, -0.01, 0.0, 0), Coordinate(profile3, 0.01, -0.01, 0.0, 1))
3040: stepName = "profile3.Lines2d.AddBy2Points"
3041: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.01, 0.0, 0), Coordinate(profile3, 0.01, -0.01, 0.0, 1), Coordinate(profile3, 0.01, 0.01, 0.0, 0), Coordinate(profile3, 0.01, 0.01, 0.0, 1))
3042: stepName = "profile3.Lines2d.AddBy2Points"
3043: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.01, 0.0, 0), Coordinate(profile3, 0.01, 0.01, 0.0, 1), Coordinate(profile3, -0.01, 0.01, 0.0, 0), Coordinate(profile3, -0.01, 0.01, 0.0, 1))
3044: stepName = "profile3.Lines2d.AddBy2Points"
3045: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.01, 0.0, 0), Coordinate(profile3, -0.01, 0.01, 0.0, 1), Coordinate(profile3, -0.01, -0.01, 0.0, 0), Coordinate(profile3, -0.01, -0.01, 0.0, 1))
3046: stepName = "profile3.Relations2d.AddKeypoint"
3047: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
3048: stepName = "profile3.Relations2d.AddKeypoint"
3049: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
3050: stepName = "profile3.Relations2d.AddKeypoint"
3051: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
3052: stepName = "profile3.Relations2d.AddKeypoint"
3053: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
3054: stepName = "profile3.Relations2d.AddFix"
3055: profile3.Relations2d.AddFix(line4)
3056: stepName = "profile3.Relations2d.AddFix"
3057: profile3.Relations2d.AddFix(line6)
3058: stepName = "profile3.Dimensions.Constraint"
3059: profile3.Dimensions.Constraint = False
3060: stepName = "profile3.Dimensions.AddLength"
3061: dimension8 = profile3.Dimensions.AddLength(line4)
3062: stepName = "profile3.Dimensions.AddLength"
3063: dimension9 = profile3.Dimensions.AddLength(line5)
3064: stepName = "profile3.End"
3065: validation10 = profile3.[End](1)
3066: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
3067: stepName = "profile3.Visible"
3068: profile3.Visible = False
3069: stepName = "helpers.BasePlane"
3070: plane11 = BasePlane(doc, "XY")
3071: stepName = "doc.RefPlanes.AddParallelByDistance"
3072: plane12 = doc.RefPlanes.AddParallelByDistance(plane11, 0.03, PlaneSide(plane11, 2, 2))
3073: stepName = "doc.ProfileSets.Add"
3074: ps13 = doc.ProfileSets.Add()
3075: stepName = "ps13.Profiles.Add"
3076: profile14 = ps13.Profiles.Add(plane12)
3077: stepName = "profile14.Circles2d.AddByCenterRadius"
3078: circle15 = profile14.Circles2d.AddByCenterRadius(Coordinate(profile14, 0.0, 0.0, 0.03, 0), Coordinate(profile14, 0.0, 0.0, 0.03, 1), 0.005)
3079: stepName = "profile14.Relations2d.AddFix"
3080: profile14.Relations2d.AddFix(circle15)
3081: stepName = "profile14.Dimensions.Constraint"
3082: profile14.Dimensions.Constraint = False
3083: stepName = "profile14.Dimensions.AddCircularDiameter"
3084: dimension16 = profile14.Dimensions.AddCircularDiameter(circle15)
3085: stepName = "profile14.End"
3086: validation17 = profile14.[End](1)
3087: If CInt(validation17) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation17))
3088: stepName = "profile14.Visible"
3089: profile14.Visible = False
3090: stepName = "helpers.ValidateLoftSections"
3091: array64 = TypedArray("Profile", New Object() {profile3, profile14})
3092: array65 = TypedArray("Object", New Object() {plane1, plane12})
3093: ValidateLoftSections(array64, array65)
3094: stepName = "helpers.BodyVolume"
3095: volume18 = BodyVolume(doc)
3096: stepName = "doc.Models.AddLoftedProtrusion"
3097: array66 = TypedArray("Profile", New Object() {profile3, profile14})
3098: array67 = TypedArray("Int32", New Object() {ApiConstant("FeaturePropertyConstants", "igProfileBasedCrossSection"), ApiConstant("FeaturePropertyConstants", "igProfileBasedCrossSection")})
3099: array68 = TypedArray("Object", New Object() {TypedArray("Double", New Object() {Coordinate(profile3, -0.01, -0.01, 0.0, 0), Coordinate(profile3, -0.01, -0.01, 0.0, 1)}), TypedArray("Double", New Object() {0, 0})})
3100: model = TrySectionShapes(doc.Models, "AddLoftedProtrusion", New Object() {2, array66, array67, array68, Nothing, ApiConstant("FeaturePropertyConstants", "igLeft"), ApiConstant("FeaturePropertyConstants", "igNone"), 0, Nothing, ApiConstant("FeaturePropertyConstants", "igNone"), 0, Nothing, ApiConstant("FeaturePropertyConstants", "igNone"), 0, ApiConstant("FeaturePropertyConstants", "igNone"), 0})
3101: stepName = "helpers.CheckFeature"
3102: CheckFeature(doc, model, volume18, "add", "doc.Models.AddLoftedProtrusion", True)
3103: stepName = "model.LoftedProtrusions.Item"
3104: feature19 = model.LoftedProtrusions.Item(1)
            Case "P11b"
3106: stepName = "helpers.BasePlane"
3107: plane1 = BasePlane(doc, "XY")
3108: stepName = "doc.ProfileSets.Add"
3109: ps2 = doc.ProfileSets.Add()
3110: stepName = "ps2.Profiles.Add"
3111: profile3 = ps2.Profiles.Add(plane1)
3112: stepName = "profile3.Lines2d.AddBy2Points"
3113: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.01, 0.0, 0), Coordinate(profile3, -0.01, -0.01, 0.0, 1), Coordinate(profile3, 0.01, -0.01, 0.0, 0), Coordinate(profile3, 0.01, -0.01, 0.0, 1))
3114: stepName = "profile3.Lines2d.AddBy2Points"
3115: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.01, 0.0, 0), Coordinate(profile3, 0.01, -0.01, 0.0, 1), Coordinate(profile3, 0.01, 0.01, 0.0, 0), Coordinate(profile3, 0.01, 0.01, 0.0, 1))
3116: stepName = "profile3.Lines2d.AddBy2Points"
3117: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.01, 0.0, 0), Coordinate(profile3, 0.01, 0.01, 0.0, 1), Coordinate(profile3, -0.01, 0.01, 0.0, 0), Coordinate(profile3, -0.01, 0.01, 0.0, 1))
3118: stepName = "profile3.Lines2d.AddBy2Points"
3119: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.01, 0.0, 0), Coordinate(profile3, -0.01, 0.01, 0.0, 1), Coordinate(profile3, -0.01, -0.01, 0.0, 0), Coordinate(profile3, -0.01, -0.01, 0.0, 1))
3120: stepName = "profile3.Relations2d.AddKeypoint"
3121: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
3122: stepName = "profile3.Relations2d.AddKeypoint"
3123: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
3124: stepName = "profile3.Relations2d.AddKeypoint"
3125: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
3126: stepName = "profile3.Relations2d.AddKeypoint"
3127: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
3128: stepName = "profile3.Relations2d.AddFix"
3129: profile3.Relations2d.AddFix(line4)
3130: stepName = "profile3.Relations2d.AddFix"
3131: profile3.Relations2d.AddFix(line6)
3132: stepName = "profile3.Dimensions.Constraint"
3133: profile3.Dimensions.Constraint = False
3134: stepName = "profile3.Dimensions.AddLength"
3135: dimension8 = profile3.Dimensions.AddLength(line4)
3136: stepName = "profile3.Dimensions.AddLength"
3137: dimension9 = profile3.Dimensions.AddLength(line5)
3138: stepName = "profile3.End"
3139: validation10 = profile3.[End](1)
3140: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
3141: stepName = "profile3.Visible"
3142: profile3.Visible = False
3143: stepName = "helpers.BasePlane"
3144: plane11 = BasePlane(doc, "XY")
3145: stepName = "doc.RefPlanes.AddParallelByDistance"
3146: plane12 = doc.RefPlanes.AddParallelByDistance(plane11, 0.04, PlaneSide(plane11, 2, 2))
3147: stepName = "doc.ProfileSets.Add"
3148: ps13 = doc.ProfileSets.Add()
3149: stepName = "ps13.Profiles.Add"
3150: profile14 = ps13.Profiles.Add(plane12)
3151: stepName = "profile14.Circles2d.AddByCenterRadius"
3152: circle15 = profile14.Circles2d.AddByCenterRadius(Coordinate(profile14, 0.0, 0.0, 0.04, 0), Coordinate(profile14, 0.0, 0.0, 0.04, 1), 0.005)
3153: stepName = "profile14.Relations2d.AddFix"
3154: profile14.Relations2d.AddFix(circle15)
3155: stepName = "profile14.Dimensions.Constraint"
3156: profile14.Dimensions.Constraint = False
3157: stepName = "profile14.Dimensions.AddCircularDiameter"
3158: dimension16 = profile14.Dimensions.AddCircularDiameter(circle15)
3159: stepName = "profile14.End"
3160: validation17 = profile14.[End](1)
3161: If CInt(validation17) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation17))
3162: stepName = "profile14.Visible"
3163: profile14.Visible = False
3164: stepName = "helpers.ValidateLoftSections"
3165: array69 = TypedArray("Profile", New Object() {profile3, profile14})
3166: array70 = TypedArray("Object", New Object() {plane1, plane12})
3167: ValidateLoftSections(array69, array70)
3168: stepName = "helpers.BodyVolume"
3169: volume18 = BodyVolume(doc)
3170: stepName = "doc.Models.AddLoftedProtrusion"
3171: array71 = TypedArray("Profile", New Object() {profile3, profile14})
3172: array72 = TypedArray("Int32", New Object() {ApiConstant("FeaturePropertyConstants", "igProfileBasedCrossSection"), ApiConstant("FeaturePropertyConstants", "igProfileBasedCrossSection")})
3173: array73 = TypedArray("Object", New Object() {TypedArray("Double", New Object() {Coordinate(profile3, -0.01, -0.01, 0.0, 0), Coordinate(profile3, -0.01, -0.01, 0.0, 1)}), TypedArray("Double", New Object() {0, 0})})
3174: model = TrySectionShapes(doc.Models, "AddLoftedProtrusion", New Object() {2, array71, array72, array73, Nothing, ApiConstant("FeaturePropertyConstants", "igLeft"), ApiConstant("FeaturePropertyConstants", "igNone"), 0, Nothing, ApiConstant("FeaturePropertyConstants", "igNone"), 0, Nothing, ApiConstant("FeaturePropertyConstants", "igNone"), 0, ApiConstant("FeaturePropertyConstants", "igNone"), 0})
3175: stepName = "helpers.CheckFeature"
3176: CheckFeature(doc, model, volume18, "add", "doc.Models.AddLoftedProtrusion", True)
3177: stepName = "model.LoftedProtrusions.Item"
3178: feature19 = model.LoftedProtrusions.Item(1)
            Case "P12a"
3180: stepName = "helpers.ParametricPlate"
3181: model = ParametricPlate(doc, "plate_w", 20, 30, 10, "plate_w/2")
3182: stepName = "helpers.CheckFeature"
3183: CheckFeature(doc, model, 0.0, "add", "parametric plate", True)
            Case "P12b"
3185: stepName = "helpers.ParametricPlate"
3186: model = ParametricPlate(doc, "plate_w", 25, 30, 12.5, "plate_w/2")
3187: stepName = "helpers.CheckFeature"
3188: CheckFeature(doc, model, 0.0, "add", "parametric plate", True)
            Case "P13a"
3190: stepName = "helpers.BasePlane"
3191: plane1 = BasePlane(doc, "XY")
3192: stepName = "doc.RefPlanes.AddParallelByDistance"
3193: plane2 = doc.RefPlanes.AddParallelByDistance(plane1, 0.015, PlaneSide(plane1, 2, 2))
3194: stepName = "doc.ProfileSets.Add"
3195: ps3 = doc.ProfileSets.Add()
3196: stepName = "ps3.Profiles.Add"
3197: profile4 = ps3.Profiles.Add(plane2)
3198: stepName = "profile4.Circles2d.AddByCenterRadius"
3199: circle5 = profile4.Circles2d.AddByCenterRadius(Coordinate(profile4, 0.0, 0.0, 0.015, 0), Coordinate(profile4, 0.0, 0.0, 0.015, 1), 0.005)
3200: stepName = "profile4.Relations2d.AddFix"
3201: profile4.Relations2d.AddFix(circle5)
3202: stepName = "profile4.Dimensions.Constraint"
3203: profile4.Dimensions.Constraint = False
3204: stepName = "profile4.Dimensions.AddCircularDiameter"
3205: dimension6 = profile4.Dimensions.AddCircularDiameter(circle5)
3206: stepName = "profile4.End"
3207: validation7 = profile4.[End](12)
3208: If CInt(validation7) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation7))
3209: stepName = "profile4.Visible"
3210: profile4.Visible = False
3211: stepName = "helpers.BodyVolume"
3212: volume8 = BodyVolume(doc)
3213: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
3214: array74 = TypedArray("Profile", New Object() {profile4})
3215: model = doc.Models.AddFiniteExtrudedProtrusion(1, array74, PlaneSide(plane2, 2, 2), 0.005)
3216: stepName = "helpers.CheckFeature"
3217: CheckFeature(doc, model, volume8, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
3218: stepName = "model.ExtrudedProtrusions.Item"
3219: feature9 = model.ExtrudedProtrusions.Item(1)
            Case "P13b"
3221: stepName = "helpers.BasePlane"
3222: plane1 = BasePlane(doc, "XY")
3223: stepName = "doc.RefPlanes.AddParallelByDistance"
3224: plane2 = doc.RefPlanes.AddParallelByDistance(plane1, 0.02, PlaneSide(plane1, 2, 2))
3225: stepName = "doc.ProfileSets.Add"
3226: ps3 = doc.ProfileSets.Add()
3227: stepName = "ps3.Profiles.Add"
3228: profile4 = ps3.Profiles.Add(plane2)
3229: stepName = "profile4.Circles2d.AddByCenterRadius"
3230: circle5 = profile4.Circles2d.AddByCenterRadius(Coordinate(profile4, 0.0, 0.0, 0.02, 0), Coordinate(profile4, 0.0, 0.0, 0.02, 1), 0.005)
3231: stepName = "profile4.Relations2d.AddFix"
3232: profile4.Relations2d.AddFix(circle5)
3233: stepName = "profile4.Dimensions.Constraint"
3234: profile4.Dimensions.Constraint = False
3235: stepName = "profile4.Dimensions.AddCircularDiameter"
3236: dimension6 = profile4.Dimensions.AddCircularDiameter(circle5)
3237: stepName = "profile4.End"
3238: validation7 = profile4.[End](12)
3239: If CInt(validation7) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation7))
3240: stepName = "profile4.Visible"
3241: profile4.Visible = False
3242: stepName = "helpers.BodyVolume"
3243: volume8 = BodyVolume(doc)
3244: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
3245: array75 = TypedArray("Profile", New Object() {profile4})
3246: model = doc.Models.AddFiniteExtrudedProtrusion(1, array75, PlaneSide(plane2, 2, 2), 0.005)
3247: stepName = "helpers.CheckFeature"
3248: CheckFeature(doc, model, volume8, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
3249: stepName = "model.ExtrudedProtrusions.Item"
3250: feature9 = model.ExtrudedProtrusions.Item(1)
            Case "P15a"
3252: stepName = "helpers.BasePlane"
3253: plane1 = BasePlane(doc, "XY")
3254: stepName = "doc.ProfileSets.Add"
3255: ps2 = doc.ProfileSets.Add()
3256: stepName = "ps2.Profiles.Add"
3257: profile3 = ps2.Profiles.Add(plane1)
3258: stepName = "profile3.Lines2d.AddBy2Points"
3259: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
3260: stepName = "profile3.Lines2d.AddBy2Points"
3261: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
3262: stepName = "profile3.Lines2d.AddBy2Points"
3263: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
3264: stepName = "profile3.Lines2d.AddBy2Points"
3265: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
3266: stepName = "profile3.Relations2d.AddKeypoint"
3267: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
3268: stepName = "profile3.Relations2d.AddKeypoint"
3269: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
3270: stepName = "profile3.Relations2d.AddKeypoint"
3271: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
3272: stepName = "profile3.Relations2d.AddKeypoint"
3273: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
3274: stepName = "profile3.Relations2d.AddFix"
3275: profile3.Relations2d.AddFix(line4)
3276: stepName = "profile3.Relations2d.AddFix"
3277: profile3.Relations2d.AddFix(line6)
3278: stepName = "profile3.Dimensions.Constraint"
3279: profile3.Dimensions.Constraint = False
3280: stepName = "profile3.Dimensions.AddLength"
3281: dimension8 = profile3.Dimensions.AddLength(line4)
3282: stepName = "profile3.Dimensions.AddLength"
3283: dimension9 = profile3.Dimensions.AddLength(line5)
3284: stepName = "profile3.End"
3285: validation10 = profile3.[End](12)
3286: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
3287: stepName = "profile3.Visible"
3288: profile3.Visible = False
3289: stepName = "helpers.BodyVolume"
3290: volume11 = BodyVolume(doc)
3291: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
3292: array76 = TypedArray("Profile", New Object() {profile3})
3293: model = doc.Models.AddFiniteExtrudedProtrusion(1, array76, PlaneSide(plane1, 2, 2), 0.01)
3294: stepName = "helpers.CheckFeature"
3295: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
3296: stepName = "model.ExtrudedProtrusions.Item"
3297: feature12 = model.ExtrudedProtrusions.Item(1)
3298: stepName = "helpers.ApplyAppearance"
3299: ApplyAppearance(doc, model, "red", "model")
            Case "P15b"
3301: stepName = "helpers.BasePlane"
3302: plane1 = BasePlane(doc, "XY")
3303: stepName = "doc.ProfileSets.Add"
3304: ps2 = doc.ProfileSets.Add()
3305: stepName = "ps2.Profiles.Add"
3306: profile3 = ps2.Profiles.Add(plane1)
3307: stepName = "profile3.Lines2d.AddBy2Points"
3308: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
3309: stepName = "profile3.Lines2d.AddBy2Points"
3310: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
3311: stepName = "profile3.Lines2d.AddBy2Points"
3312: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
3313: stepName = "profile3.Lines2d.AddBy2Points"
3314: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
3315: stepName = "profile3.Relations2d.AddKeypoint"
3316: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
3317: stepName = "profile3.Relations2d.AddKeypoint"
3318: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
3319: stepName = "profile3.Relations2d.AddKeypoint"
3320: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
3321: stepName = "profile3.Relations2d.AddKeypoint"
3322: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
3323: stepName = "profile3.Relations2d.AddFix"
3324: profile3.Relations2d.AddFix(line4)
3325: stepName = "profile3.Relations2d.AddFix"
3326: profile3.Relations2d.AddFix(line6)
3327: stepName = "profile3.Dimensions.Constraint"
3328: profile3.Dimensions.Constraint = False
3329: stepName = "profile3.Dimensions.AddLength"
3330: dimension8 = profile3.Dimensions.AddLength(line4)
3331: stepName = "profile3.Dimensions.AddLength"
3332: dimension9 = profile3.Dimensions.AddLength(line5)
3333: stepName = "profile3.End"
3334: validation10 = profile3.[End](12)
3335: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
3336: stepName = "profile3.Visible"
3337: profile3.Visible = False
3338: stepName = "helpers.BodyVolume"
3339: volume11 = BodyVolume(doc)
3340: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
3341: array77 = TypedArray("Profile", New Object() {profile3})
3342: model = doc.Models.AddFiniteExtrudedProtrusion(1, array77, PlaneSide(plane1, 2, 2), 0.01)
3343: stepName = "helpers.CheckFeature"
3344: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
3345: stepName = "model.ExtrudedProtrusions.Item"
3346: feature12 = model.ExtrudedProtrusions.Item(1)
3347: stepName = "helpers.ApplyAppearance"
3348: ApplyAppearance(doc, model, "red", "model")
3349: stepName = "helpers.ApplyAppearance"
3350: ApplyAppearance(doc, model, "red", "model")
3351: stepName = "helpers.FaceAt"
3352: face13 = FaceAt(model, 0.0, 0.0, 0.01, 0, 0, 1)
3353: stepName = "helpers.ApplyAppearance"
3354: ApplyAppearance(doc, face13, "blue", "face")
            Case "P16a"
3356: stepName = "helpers.BasePlane"
3357: plane1 = BasePlane(doc, "XY")
3358: stepName = "doc.ProfileSets.Add"
3359: ps2 = doc.ProfileSets.Add()
3360: stepName = "ps2.Profiles.Add"
3361: profile3 = ps2.Profiles.Add(plane1)
3362: stepName = "profile3.Circles2d.AddByCenterRadius"
3363: circle4 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), 0.0025)
3364: stepName = "profile3.Relations2d.AddFix"
3365: profile3.Relations2d.AddFix(circle4)
3366: stepName = "profile3.Dimensions.Constraint"
3367: profile3.Dimensions.Constraint = False
3368: stepName = "profile3.Dimensions.AddCircularDiameter"
3369: dimension5 = profile3.Dimensions.AddCircularDiameter(circle4)
3370: stepName = "profile3.End"
3371: validation6 = profile3.[End](12)
3372: If CInt(validation6) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation6))
3373: stepName = "profile3.Visible"
3374: profile3.Visible = False
3375: stepName = "helpers.BodyVolume"
3376: volume7 = BodyVolume(doc)
3377: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
3378: array78 = TypedArray("Profile", New Object() {profile3})
3379: model = doc.Models.AddFiniteExtrudedProtrusion(1, array78, PlaneSide(plane1, 2, 2), 0.02)
3380: stepName = "helpers.CheckFeature"
3381: CheckFeature(doc, model, volume7, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
3382: stepName = "model.ExtrudedProtrusions.Item"
3383: feature8 = model.ExtrudedProtrusions.Item(1)
            Case "S01a"
3385: stepName = "helpers.BasePlane"
3386: plane1 = BasePlane(doc, "XY")
3387: stepName = "doc.ProfileSets.Add"
3388: ps2 = doc.ProfileSets.Add()
3389: stepName = "ps2.Profiles.Add"
3390: profile3 = ps2.Profiles.Add(plane1)
3391: stepName = "profile3.Lines2d.AddBy2Points"
3392: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
3393: stepName = "profile3.Lines2d.AddBy2Points"
3394: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
3395: stepName = "profile3.Lines2d.AddBy2Points"
3396: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
3397: stepName = "profile3.Lines2d.AddBy2Points"
3398: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
3399: stepName = "profile3.Relations2d.AddKeypoint"
3400: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
3401: stepName = "profile3.Relations2d.AddKeypoint"
3402: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
3403: stepName = "profile3.Relations2d.AddKeypoint"
3404: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
3405: stepName = "profile3.Relations2d.AddKeypoint"
3406: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
3407: stepName = "profile3.Relations2d.AddFix"
3408: profile3.Relations2d.AddFix(line4)
3409: stepName = "profile3.Relations2d.AddFix"
3410: profile3.Relations2d.AddFix(line6)
3411: stepName = "profile3.Dimensions.Constraint"
3412: profile3.Dimensions.Constraint = False
3413: stepName = "profile3.Dimensions.AddLength"
3414: dimension8 = profile3.Dimensions.AddLength(line4)
3415: stepName = "profile3.Dimensions.AddLength"
3416: dimension9 = profile3.Dimensions.AddLength(line5)
3417: stepName = "profile3.End"
3418: validation10 = profile3.[End](12)
3419: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
3420: stepName = "profile3.Visible"
3421: profile3.Visible = False
3422: stepName = "doc.SetGlobalParameter"
3423: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
3424: stepName = "doc.SetGlobalParameter"
3425: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
3426: stepName = "doc.SetGlobalParameter"
3427: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
3428: stepName = "helpers.BodyVolume"
3429: volume11 = BodyVolume(doc)
3430: stepName = "doc.Models.AddBaseTab"
3431: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
3432: stepName = "helpers.CheckFeature"
3433: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
            Case "S01b"
3435: stepName = "helpers.BasePlane"
3436: plane1 = BasePlane(doc, "XY")
3437: stepName = "doc.ProfileSets.Add"
3438: ps2 = doc.ProfileSets.Add()
3439: stepName = "ps2.Profiles.Add"
3440: profile3 = ps2.Profiles.Add(plane1)
3441: stepName = "profile3.Lines2d.AddBy2Points"
3442: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
3443: stepName = "profile3.Lines2d.AddBy2Points"
3444: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
3445: stepName = "profile3.Lines2d.AddBy2Points"
3446: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
3447: stepName = "profile3.Lines2d.AddBy2Points"
3448: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
3449: stepName = "profile3.Relations2d.AddKeypoint"
3450: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
3451: stepName = "profile3.Relations2d.AddKeypoint"
3452: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
3453: stepName = "profile3.Relations2d.AddKeypoint"
3454: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
3455: stepName = "profile3.Relations2d.AddKeypoint"
3456: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
3457: stepName = "profile3.Relations2d.AddFix"
3458: profile3.Relations2d.AddFix(line4)
3459: stepName = "profile3.Relations2d.AddFix"
3460: profile3.Relations2d.AddFix(line6)
3461: stepName = "profile3.Dimensions.Constraint"
3462: profile3.Dimensions.Constraint = False
3463: stepName = "profile3.Dimensions.AddLength"
3464: dimension8 = profile3.Dimensions.AddLength(line4)
3465: stepName = "profile3.Dimensions.AddLength"
3466: dimension9 = profile3.Dimensions.AddLength(line5)
3467: stepName = "profile3.End"
3468: validation10 = profile3.[End](12)
3469: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
3470: stepName = "profile3.Visible"
3471: profile3.Visible = False
3472: stepName = "doc.SetGlobalParameter"
3473: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.0025)
3474: stepName = "doc.SetGlobalParameter"
3475: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
3476: stepName = "doc.SetGlobalParameter"
3477: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
3478: stepName = "helpers.BodyVolume"
3479: volume11 = BodyVolume(doc)
3480: stepName = "doc.Models.AddBaseTab"
3481: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
3482: stepName = "helpers.CheckFeature"
3483: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
            Case "S02a"
3485: stepName = "helpers.BasePlane"
3486: plane1 = BasePlane(doc, "XY")
3487: stepName = "doc.ProfileSets.Add"
3488: ps2 = doc.ProfileSets.Add()
3489: stepName = "ps2.Profiles.Add"
3490: profile3 = ps2.Profiles.Add(plane1)
3491: stepName = "profile3.Lines2d.AddBy2Points"
3492: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
3493: stepName = "profile3.Lines2d.AddBy2Points"
3494: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
3495: stepName = "profile3.Lines2d.AddBy2Points"
3496: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
3497: stepName = "profile3.Lines2d.AddBy2Points"
3498: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
3499: stepName = "profile3.Relations2d.AddKeypoint"
3500: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
3501: stepName = "profile3.Relations2d.AddKeypoint"
3502: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
3503: stepName = "profile3.Relations2d.AddKeypoint"
3504: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
3505: stepName = "profile3.Relations2d.AddKeypoint"
3506: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
3507: stepName = "profile3.Relations2d.AddFix"
3508: profile3.Relations2d.AddFix(line4)
3509: stepName = "profile3.Relations2d.AddFix"
3510: profile3.Relations2d.AddFix(line6)
3511: stepName = "profile3.Dimensions.Constraint"
3512: profile3.Dimensions.Constraint = False
3513: stepName = "profile3.Dimensions.AddLength"
3514: dimension8 = profile3.Dimensions.AddLength(line4)
3515: stepName = "profile3.Dimensions.AddLength"
3516: dimension9 = profile3.Dimensions.AddLength(line5)
3517: stepName = "profile3.End"
3518: validation10 = profile3.[End](12)
3519: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
3520: stepName = "profile3.Visible"
3521: profile3.Visible = False
3522: stepName = "doc.SetGlobalParameter"
3523: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
3524: stepName = "doc.SetGlobalParameter"
3525: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
3526: stepName = "doc.SetGlobalParameter"
3527: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
3528: stepName = "helpers.BodyVolume"
3529: volume11 = BodyVolume(doc)
3530: stepName = "doc.Models.AddBaseTab"
3531: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
3532: stepName = "helpers.CheckFeature"
3533: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
3534: stepName = "helpers.EdgeAt"
3535: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
3536: stepName = "helpers.FlangeDiagnostic"
3537: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, ApiConstant("FeaturePropertyConstants", "igLeft"), 0.02, 0.001, 0.44, 1.5707963267948966)
3538: stepName = "helpers.BodyVolume"
3539: volume15 = BodyVolume(doc)
3540: stepName = "model.Flanges.Add"
3541: flange14 = InvokeFlange(model.Flanges, New Object() {edge12, ApiConstant("FeaturePropertyConstants", "igLeft"), 0.02, System.Reflection.Missing.Value, 0.001, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 0.44, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), ApiConstant("FeaturePropertyConstants", "igNone"), 0.0})
3542: stepName = "helpers.CheckFeature"
3543: CheckFeature(doc, flange14, volume15, "add", "model.Flanges.Add", False)
            Case "S02b"
3545: stepName = "helpers.BasePlane"
3546: plane1 = BasePlane(doc, "XY")
3547: stepName = "doc.ProfileSets.Add"
3548: ps2 = doc.ProfileSets.Add()
3549: stepName = "ps2.Profiles.Add"
3550: profile3 = ps2.Profiles.Add(plane1)
3551: stepName = "profile3.Lines2d.AddBy2Points"
3552: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
3553: stepName = "profile3.Lines2d.AddBy2Points"
3554: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
3555: stepName = "profile3.Lines2d.AddBy2Points"
3556: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
3557: stepName = "profile3.Lines2d.AddBy2Points"
3558: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
3559: stepName = "profile3.Relations2d.AddKeypoint"
3560: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
3561: stepName = "profile3.Relations2d.AddKeypoint"
3562: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
3563: stepName = "profile3.Relations2d.AddKeypoint"
3564: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
3565: stepName = "profile3.Relations2d.AddKeypoint"
3566: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
3567: stepName = "profile3.Relations2d.AddFix"
3568: profile3.Relations2d.AddFix(line4)
3569: stepName = "profile3.Relations2d.AddFix"
3570: profile3.Relations2d.AddFix(line6)
3571: stepName = "profile3.Dimensions.Constraint"
3572: profile3.Dimensions.Constraint = False
3573: stepName = "profile3.Dimensions.AddLength"
3574: dimension8 = profile3.Dimensions.AddLength(line4)
3575: stepName = "profile3.Dimensions.AddLength"
3576: dimension9 = profile3.Dimensions.AddLength(line5)
3577: stepName = "profile3.End"
3578: validation10 = profile3.[End](12)
3579: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
3580: stepName = "profile3.Visible"
3581: profile3.Visible = False
3582: stepName = "doc.SetGlobalParameter"
3583: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
3584: stepName = "doc.SetGlobalParameter"
3585: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
3586: stepName = "doc.SetGlobalParameter"
3587: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
3588: stepName = "helpers.BodyVolume"
3589: volume11 = BodyVolume(doc)
3590: stepName = "doc.Models.AddBaseTab"
3591: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
3592: stepName = "helpers.CheckFeature"
3593: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
3594: stepName = "helpers.EdgeAt"
3595: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
3596: stepName = "helpers.FlangeDiagnostic"
3597: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, ApiConstant("FeaturePropertyConstants", "igLeft"), 0.025, 0.001, 0.44, 1.5707963267948966)
3598: stepName = "helpers.BodyVolume"
3599: volume15 = BodyVolume(doc)
3600: stepName = "model.Flanges.Add"
3601: flange14 = InvokeFlange(model.Flanges, New Object() {edge12, ApiConstant("FeaturePropertyConstants", "igLeft"), 0.025, System.Reflection.Missing.Value, 0.001, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 0.44, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), ApiConstant("FeaturePropertyConstants", "igNone"), 0.0})
3602: stepName = "helpers.CheckFeature"
3603: CheckFeature(doc, flange14, volume15, "add", "model.Flanges.Add", False)
            Case "S02c"
3605: stepName = "helpers.BasePlane"
3606: plane1 = BasePlane(doc, "XY")
3607: stepName = "doc.ProfileSets.Add"
3608: ps2 = doc.ProfileSets.Add()
3609: stepName = "ps2.Profiles.Add"
3610: profile3 = ps2.Profiles.Add(plane1)
3611: stepName = "profile3.Lines2d.AddBy2Points"
3612: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
3613: stepName = "profile3.Lines2d.AddBy2Points"
3614: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
3615: stepName = "profile3.Lines2d.AddBy2Points"
3616: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
3617: stepName = "profile3.Lines2d.AddBy2Points"
3618: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
3619: stepName = "profile3.Relations2d.AddKeypoint"
3620: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
3621: stepName = "profile3.Relations2d.AddKeypoint"
3622: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
3623: stepName = "profile3.Relations2d.AddKeypoint"
3624: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
3625: stepName = "profile3.Relations2d.AddKeypoint"
3626: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
3627: stepName = "profile3.Relations2d.AddFix"
3628: profile3.Relations2d.AddFix(line4)
3629: stepName = "profile3.Relations2d.AddFix"
3630: profile3.Relations2d.AddFix(line6)
3631: stepName = "profile3.Dimensions.Constraint"
3632: profile3.Dimensions.Constraint = False
3633: stepName = "profile3.Dimensions.AddLength"
3634: dimension8 = profile3.Dimensions.AddLength(line4)
3635: stepName = "profile3.Dimensions.AddLength"
3636: dimension9 = profile3.Dimensions.AddLength(line5)
3637: stepName = "profile3.End"
3638: validation10 = profile3.[End](12)
3639: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
3640: stepName = "profile3.Visible"
3641: profile3.Visible = False
3642: stepName = "doc.SetGlobalParameter"
3643: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
3644: stepName = "doc.SetGlobalParameter"
3645: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
3646: stepName = "doc.SetGlobalParameter"
3647: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
3648: stepName = "helpers.BodyVolume"
3649: volume11 = BodyVolume(doc)
3650: stepName = "doc.Models.AddBaseTab"
3651: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
3652: stepName = "helpers.CheckFeature"
3653: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
3654: stepName = "helpers.EdgeAt"
3655: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
3656: stepName = "helpers.FlangeDiagnostic"
3657: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, ApiConstant("FeaturePropertyConstants", "igLeft"), 0.02, 0.001, 0.44, 1.0471975511965976)
3658: stepName = "helpers.BodyVolume"
3659: volume15 = BodyVolume(doc)
3660: stepName = "model.Flanges.Add"
3661: flange14 = InvokeFlange(model.Flanges, New Object() {edge12, ApiConstant("FeaturePropertyConstants", "igLeft"), 0.02, System.Reflection.Missing.Value, 0.001, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 0.44, System.Reflection.Missing.Value, 1.0471975511965976, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), ApiConstant("FeaturePropertyConstants", "igNone"), 0.0})
3662: stepName = "helpers.CheckFeature"
3663: CheckFeature(doc, flange14, volume15, "add", "model.Flanges.Add", False)
            Case "S02d"
3665: stepName = "helpers.BasePlane"
3666: plane1 = BasePlane(doc, "XY")
3667: stepName = "doc.ProfileSets.Add"
3668: ps2 = doc.ProfileSets.Add()
3669: stepName = "ps2.Profiles.Add"
3670: profile3 = ps2.Profiles.Add(plane1)
3671: stepName = "profile3.Lines2d.AddBy2Points"
3672: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
3673: stepName = "profile3.Lines2d.AddBy2Points"
3674: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
3675: stepName = "profile3.Lines2d.AddBy2Points"
3676: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
3677: stepName = "profile3.Lines2d.AddBy2Points"
3678: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
3679: stepName = "profile3.Relations2d.AddKeypoint"
3680: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
3681: stepName = "profile3.Relations2d.AddKeypoint"
3682: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
3683: stepName = "profile3.Relations2d.AddKeypoint"
3684: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
3685: stepName = "profile3.Relations2d.AddKeypoint"
3686: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
3687: stepName = "profile3.Relations2d.AddFix"
3688: profile3.Relations2d.AddFix(line4)
3689: stepName = "profile3.Relations2d.AddFix"
3690: profile3.Relations2d.AddFix(line6)
3691: stepName = "profile3.Dimensions.Constraint"
3692: profile3.Dimensions.Constraint = False
3693: stepName = "profile3.Dimensions.AddLength"
3694: dimension8 = profile3.Dimensions.AddLength(line4)
3695: stepName = "profile3.Dimensions.AddLength"
3696: dimension9 = profile3.Dimensions.AddLength(line5)
3697: stepName = "profile3.End"
3698: validation10 = profile3.[End](12)
3699: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
3700: stepName = "profile3.Visible"
3701: profile3.Visible = False
3702: stepName = "doc.SetGlobalParameter"
3703: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
3704: stepName = "doc.SetGlobalParameter"
3705: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
3706: stepName = "doc.SetGlobalParameter"
3707: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
3708: stepName = "helpers.BodyVolume"
3709: volume11 = BodyVolume(doc)
3710: stepName = "doc.Models.AddBaseTab"
3711: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
3712: stepName = "helpers.CheckFeature"
3713: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
3714: stepName = "helpers.EdgeAt"
3715: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
3716: stepName = "helpers.FlangeDiagnostic"
3717: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, ApiConstant("FeaturePropertyConstants", "igLeft"), 0.02, 0.001, 0.44, 1.5707963267948966)
3718: stepName = "helpers.BodyVolume"
3719: volume15 = BodyVolume(doc)
3720: stepName = "model.Flanges.Add"
3721: flange14 = InvokeFlange(model.Flanges, New Object() {edge12, ApiConstant("FeaturePropertyConstants", "igLeft"), 0.02, System.Reflection.Missing.Value, 0.001, ApiConstant("FeaturePropertyConstants", "igLeft"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 0.44, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), ApiConstant("FeaturePropertyConstants", "igNone"), 0.0})
3722: stepName = "helpers.CheckFeature"
3723: CheckFeature(doc, flange14, volume15, "add", "model.Flanges.Add", False)
            Case "S02e"
3725: stepName = "helpers.BasePlane"
3726: plane1 = BasePlane(doc, "XY")
3727: stepName = "doc.ProfileSets.Add"
3728: ps2 = doc.ProfileSets.Add()
3729: stepName = "ps2.Profiles.Add"
3730: profile3 = ps2.Profiles.Add(plane1)
3731: stepName = "profile3.Lines2d.AddBy2Points"
3732: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
3733: stepName = "profile3.Lines2d.AddBy2Points"
3734: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
3735: stepName = "profile3.Lines2d.AddBy2Points"
3736: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
3737: stepName = "profile3.Lines2d.AddBy2Points"
3738: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
3739: stepName = "profile3.Relations2d.AddKeypoint"
3740: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
3741: stepName = "profile3.Relations2d.AddKeypoint"
3742: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
3743: stepName = "profile3.Relations2d.AddKeypoint"
3744: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
3745: stepName = "profile3.Relations2d.AddKeypoint"
3746: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
3747: stepName = "profile3.Relations2d.AddFix"
3748: profile3.Relations2d.AddFix(line4)
3749: stepName = "profile3.Relations2d.AddFix"
3750: profile3.Relations2d.AddFix(line6)
3751: stepName = "profile3.Dimensions.Constraint"
3752: profile3.Dimensions.Constraint = False
3753: stepName = "profile3.Dimensions.AddLength"
3754: dimension8 = profile3.Dimensions.AddLength(line4)
3755: stepName = "profile3.Dimensions.AddLength"
3756: dimension9 = profile3.Dimensions.AddLength(line5)
3757: stepName = "profile3.End"
3758: validation10 = profile3.[End](12)
3759: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
3760: stepName = "profile3.Visible"
3761: profile3.Visible = False
3762: stepName = "doc.SetGlobalParameter"
3763: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
3764: stepName = "doc.SetGlobalParameter"
3765: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
3766: stepName = "doc.SetGlobalParameter"
3767: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
3768: stepName = "helpers.BodyVolume"
3769: volume11 = BodyVolume(doc)
3770: stepName = "doc.Models.AddBaseTab"
3771: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
3772: stepName = "helpers.CheckFeature"
3773: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
3774: stepName = "helpers.EdgeAt"
3775: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
3776: stepName = "helpers.FlangeDiagnostic"
3777: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, ApiConstant("FeaturePropertyConstants", "igLeft"), 0.02, 0.001, 0.44, 1.5707963267948966)
3778: stepName = "helpers.BodyVolume"
3779: volume15 = BodyVolume(doc)
3780: stepName = "model.Flanges.Add"
3781: flange14 = InvokeFlange(model.Flanges, New Object() {edge12, ApiConstant("FeaturePropertyConstants", "igLeft"), 0.02, ApiConstant("FeaturePropertyConstants", "igOutside"), 0.001, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 0.44, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), ApiConstant("FeaturePropertyConstants", "igNone"), 0.0})
3782: stepName = "helpers.CheckFeature"
3783: CheckFeature(doc, flange14, volume15, "add", "model.Flanges.Add", False)
            Case "S02f"
3785: stepName = "helpers.BasePlane"
3786: plane1 = BasePlane(doc, "XY")
3787: stepName = "doc.ProfileSets.Add"
3788: ps2 = doc.ProfileSets.Add()
3789: stepName = "ps2.Profiles.Add"
3790: profile3 = ps2.Profiles.Add(plane1)
3791: stepName = "profile3.Lines2d.AddBy2Points"
3792: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
3793: stepName = "profile3.Lines2d.AddBy2Points"
3794: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
3795: stepName = "profile3.Lines2d.AddBy2Points"
3796: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
3797: stepName = "profile3.Lines2d.AddBy2Points"
3798: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
3799: stepName = "profile3.Relations2d.AddKeypoint"
3800: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
3801: stepName = "profile3.Relations2d.AddKeypoint"
3802: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
3803: stepName = "profile3.Relations2d.AddKeypoint"
3804: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
3805: stepName = "profile3.Relations2d.AddKeypoint"
3806: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
3807: stepName = "profile3.Relations2d.AddFix"
3808: profile3.Relations2d.AddFix(line4)
3809: stepName = "profile3.Relations2d.AddFix"
3810: profile3.Relations2d.AddFix(line6)
3811: stepName = "profile3.Dimensions.Constraint"
3812: profile3.Dimensions.Constraint = False
3813: stepName = "profile3.Dimensions.AddLength"
3814: dimension8 = profile3.Dimensions.AddLength(line4)
3815: stepName = "profile3.Dimensions.AddLength"
3816: dimension9 = profile3.Dimensions.AddLength(line5)
3817: stepName = "profile3.End"
3818: validation10 = profile3.[End](12)
3819: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
3820: stepName = "profile3.Visible"
3821: profile3.Visible = False
3822: stepName = "doc.SetGlobalParameter"
3823: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
3824: stepName = "doc.SetGlobalParameter"
3825: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
3826: stepName = "doc.SetGlobalParameter"
3827: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
3828: stepName = "helpers.BodyVolume"
3829: volume11 = BodyVolume(doc)
3830: stepName = "doc.Models.AddBaseTab"
3831: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
3832: stepName = "helpers.CheckFeature"
3833: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
3834: stepName = "helpers.EdgeAt"
3835: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
3836: stepName = "helpers.FlangeDiagnostic"
3837: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, ApiConstant("FeaturePropertyConstants", "igLeft"), 0.02, 0.001, 0.44, 1.5707963267948966)
3838: stepName = "helpers.BodyVolume"
3839: volume15 = BodyVolume(doc)
3840: stepName = "model.Flanges.Add"
3841: flange14 = InvokeFlange(model.Flanges, New Object() {edge12, ApiConstant("FeaturePropertyConstants", "igLeft"), 0.02, System.Reflection.Missing.Value, 0.001, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 0.44, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeStartFromEndEdge"), ApiConstant("FeaturePropertyConstants", "igNone"), 0.0})
3842: stepName = "helpers.CheckFeature"
3843: CheckFeature(doc, flange14, volume15, "add", "model.Flanges.Add", False)
3844: stepName = "helpers.PartialFlange"
3845: PartialFlange(doc, model, 0.02, 0.05, -1.0)
            Case "S02g"
3847: stepName = "helpers.BasePlane"
3848: plane1 = BasePlane(doc, "XY")
3849: stepName = "doc.ProfileSets.Add"
3850: ps2 = doc.ProfileSets.Add()
3851: stepName = "ps2.Profiles.Add"
3852: profile3 = ps2.Profiles.Add(plane1)
3853: stepName = "profile3.Lines2d.AddBy2Points"
3854: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
3855: stepName = "profile3.Lines2d.AddBy2Points"
3856: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
3857: stepName = "profile3.Lines2d.AddBy2Points"
3858: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
3859: stepName = "profile3.Lines2d.AddBy2Points"
3860: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
3861: stepName = "profile3.Relations2d.AddKeypoint"
3862: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
3863: stepName = "profile3.Relations2d.AddKeypoint"
3864: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
3865: stepName = "profile3.Relations2d.AddKeypoint"
3866: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
3867: stepName = "profile3.Relations2d.AddKeypoint"
3868: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
3869: stepName = "profile3.Relations2d.AddFix"
3870: profile3.Relations2d.AddFix(line4)
3871: stepName = "profile3.Relations2d.AddFix"
3872: profile3.Relations2d.AddFix(line6)
3873: stepName = "profile3.Dimensions.Constraint"
3874: profile3.Dimensions.Constraint = False
3875: stepName = "profile3.Dimensions.AddLength"
3876: dimension8 = profile3.Dimensions.AddLength(line4)
3877: stepName = "profile3.Dimensions.AddLength"
3878: dimension9 = profile3.Dimensions.AddLength(line5)
3879: stepName = "profile3.End"
3880: validation10 = profile3.[End](12)
3881: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
3882: stepName = "profile3.Visible"
3883: profile3.Visible = False
3884: stepName = "doc.SetGlobalParameter"
3885: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
3886: stepName = "doc.SetGlobalParameter"
3887: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
3888: stepName = "doc.SetGlobalParameter"
3889: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
3890: stepName = "helpers.BodyVolume"
3891: volume11 = BodyVolume(doc)
3892: stepName = "doc.Models.AddBaseTab"
3893: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
3894: stepName = "helpers.CheckFeature"
3895: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
3896: stepName = "helpers.EdgeAt"
3897: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
3898: stepName = "helpers.FlangeDiagnostic"
3899: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, ApiConstant("FeaturePropertyConstants", "igLeft"), 0.02, 0.001, 0.44, 1.5707963267948966)
3900: stepName = "helpers.BodyVolume"
3901: volume15 = BodyVolume(doc)
3902: stepName = "model.Flanges.Add"
3903: flange14 = InvokeFlange(model.Flanges, New Object() {edge12, ApiConstant("FeaturePropertyConstants", "igLeft"), 0.02, System.Reflection.Missing.Value, 0.001, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 0.44, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFromBothEndsOfEdge"), ApiConstant("FeaturePropertyConstants", "igNone"), 0.0})
3904: stepName = "helpers.CheckFeature"
3905: CheckFeature(doc, flange14, volume15, "add", "model.Flanges.Add", False)
3906: stepName = "helpers.PartialFlange"
3907: PartialFlange(doc, model, 0.01, -1.0, 0.03)
            Case "S02h"
3909: stepName = "helpers.BasePlane"
3910: plane1 = BasePlane(doc, "XY")
3911: stepName = "doc.ProfileSets.Add"
3912: ps2 = doc.ProfileSets.Add()
3913: stepName = "ps2.Profiles.Add"
3914: profile3 = ps2.Profiles.Add(plane1)
3915: stepName = "profile3.Lines2d.AddBy2Points"
3916: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
3917: stepName = "profile3.Lines2d.AddBy2Points"
3918: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
3919: stepName = "profile3.Lines2d.AddBy2Points"
3920: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
3921: stepName = "profile3.Lines2d.AddBy2Points"
3922: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
3923: stepName = "profile3.Relations2d.AddKeypoint"
3924: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
3925: stepName = "profile3.Relations2d.AddKeypoint"
3926: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
3927: stepName = "profile3.Relations2d.AddKeypoint"
3928: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
3929: stepName = "profile3.Relations2d.AddKeypoint"
3930: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
3931: stepName = "profile3.Relations2d.AddFix"
3932: profile3.Relations2d.AddFix(line4)
3933: stepName = "profile3.Relations2d.AddFix"
3934: profile3.Relations2d.AddFix(line6)
3935: stepName = "profile3.Dimensions.Constraint"
3936: profile3.Dimensions.Constraint = False
3937: stepName = "profile3.Dimensions.AddLength"
3938: dimension8 = profile3.Dimensions.AddLength(line4)
3939: stepName = "profile3.Dimensions.AddLength"
3940: dimension9 = profile3.Dimensions.AddLength(line5)
3941: stepName = "profile3.End"
3942: validation10 = profile3.[End](12)
3943: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
3944: stepName = "profile3.Visible"
3945: profile3.Visible = False
3946: stepName = "doc.SetGlobalParameter"
3947: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
3948: stepName = "doc.SetGlobalParameter"
3949: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
3950: stepName = "doc.SetGlobalParameter"
3951: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
3952: stepName = "helpers.BodyVolume"
3953: volume11 = BodyVolume(doc)
3954: stepName = "doc.Models.AddBaseTab"
3955: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
3956: stepName = "helpers.CheckFeature"
3957: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
3958: stepName = "helpers.EdgeAt"
3959: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
3960: stepName = "helpers.FlangeDiagnostic"
3961: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, ApiConstant("FeaturePropertyConstants", "igLeft"), 0.02, 0.001, 0.44, 1.5707963267948966)
3962: stepName = "helpers.BodyVolume"
3963: volume15 = BodyVolume(doc)
3964: stepName = "model.Flanges.Add"
3965: flange14 = InvokeFlange(model.Flanges, New Object() {edge12, ApiConstant("FeaturePropertyConstants", "igLeft"), 0.02, System.Reflection.Missing.Value, 0.001, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 0.44, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), ApiConstant("FeaturePropertyConstants", "igNone"), 0.0})
3966: stepName = "helpers.CheckFeature"
3967: CheckFeature(doc, flange14, volume15, "add", "model.Flanges.Add", False)
3968: stepName = "helpers.FlangeRelief"
3969: FlangeRelief(flange14, "default", -1.0, 0.001)
            Case "S03a"
3971: stepName = "helpers.BasePlane"
3972: plane1 = BasePlane(doc, "XY")
3973: stepName = "doc.ProfileSets.Add"
3974: ps2 = doc.ProfileSets.Add()
3975: stepName = "ps2.Profiles.Add"
3976: profile3 = ps2.Profiles.Add(plane1)
3977: stepName = "profile3.Lines2d.AddBy2Points"
3978: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
3979: stepName = "profile3.Lines2d.AddBy2Points"
3980: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
3981: stepName = "profile3.Lines2d.AddBy2Points"
3982: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
3983: stepName = "profile3.Lines2d.AddBy2Points"
3984: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
3985: stepName = "profile3.Relations2d.AddKeypoint"
3986: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
3987: stepName = "profile3.Relations2d.AddKeypoint"
3988: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
3989: stepName = "profile3.Relations2d.AddKeypoint"
3990: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
3991: stepName = "profile3.Relations2d.AddKeypoint"
3992: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
3993: stepName = "profile3.Relations2d.AddFix"
3994: profile3.Relations2d.AddFix(line4)
3995: stepName = "profile3.Relations2d.AddFix"
3996: profile3.Relations2d.AddFix(line6)
3997: stepName = "profile3.Dimensions.Constraint"
3998: profile3.Dimensions.Constraint = False
3999: stepName = "profile3.Dimensions.AddLength"
4000: dimension8 = profile3.Dimensions.AddLength(line4)
4001: stepName = "profile3.Dimensions.AddLength"
4002: dimension9 = profile3.Dimensions.AddLength(line5)
4003: stepName = "profile3.End"
4004: validation10 = profile3.[End](12)
4005: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
4006: stepName = "profile3.Visible"
4007: profile3.Visible = False
4008: stepName = "doc.SetGlobalParameter"
4009: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
4010: stepName = "doc.SetGlobalParameter"
4011: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
4012: stepName = "doc.SetGlobalParameter"
4013: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
4014: stepName = "helpers.BodyVolume"
4015: volume11 = BodyVolume(doc)
4016: stepName = "doc.Models.AddBaseTab"
4017: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
4018: stepName = "helpers.CheckFeature"
4019: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
4020: stepName = "helpers.BodyVolume"
4021: volume12 = BodyVolume(doc)
4022: stepName = "helpers.MultiFlange"
4023: corner13 = MultiFlange(doc, model, "{""edges"":[{""edge"":{""through"":[50,60,2],""dir"":""X""}},{""edge"":{""through"":[100,30,2],""dir"":""Y""}}],""height"":20,""angle"":90,""direction"":""+Z"",""height_datum"":""default"",""bend_position"":""default"",""bend_radius"":1,""corner_relief"":""round"",""corner_relief_size"":4,""corner_gap"":0.5}", 0.002, 0.001, 0.44)
4024: stepName = "helpers.CheckFeature"
4025: CheckFeature(doc, corner13, volume12, "add", "multi-edge flange", False)
            Case "S03b"
4027: stepName = "helpers.BasePlane"
4028: plane1 = BasePlane(doc, "XY")
4029: stepName = "doc.ProfileSets.Add"
4030: ps2 = doc.ProfileSets.Add()
4031: stepName = "ps2.Profiles.Add"
4032: profile3 = ps2.Profiles.Add(plane1)
4033: stepName = "profile3.Lines2d.AddBy2Points"
4034: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
4035: stepName = "profile3.Lines2d.AddBy2Points"
4036: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
4037: stepName = "profile3.Lines2d.AddBy2Points"
4038: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
4039: stepName = "profile3.Lines2d.AddBy2Points"
4040: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
4041: stepName = "profile3.Relations2d.AddKeypoint"
4042: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
4043: stepName = "profile3.Relations2d.AddKeypoint"
4044: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
4045: stepName = "profile3.Relations2d.AddKeypoint"
4046: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
4047: stepName = "profile3.Relations2d.AddKeypoint"
4048: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
4049: stepName = "profile3.Relations2d.AddFix"
4050: profile3.Relations2d.AddFix(line4)
4051: stepName = "profile3.Relations2d.AddFix"
4052: profile3.Relations2d.AddFix(line6)
4053: stepName = "profile3.Dimensions.Constraint"
4054: profile3.Dimensions.Constraint = False
4055: stepName = "profile3.Dimensions.AddLength"
4056: dimension8 = profile3.Dimensions.AddLength(line4)
4057: stepName = "profile3.Dimensions.AddLength"
4058: dimension9 = profile3.Dimensions.AddLength(line5)
4059: stepName = "profile3.End"
4060: validation10 = profile3.[End](12)
4061: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
4062: stepName = "profile3.Visible"
4063: profile3.Visible = False
4064: stepName = "doc.SetGlobalParameter"
4065: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
4066: stepName = "doc.SetGlobalParameter"
4067: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
4068: stepName = "doc.SetGlobalParameter"
4069: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
4070: stepName = "helpers.BodyVolume"
4071: volume11 = BodyVolume(doc)
4072: stepName = "doc.Models.AddBaseTab"
4073: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
4074: stepName = "helpers.CheckFeature"
4075: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
4076: stepName = "helpers.BodyVolume"
4077: volume12 = BodyVolume(doc)
4078: stepName = "helpers.MultiFlange"
4079: corner13 = MultiFlange(doc, model, "{""edges"":[{""edge"":{""through"":[50,60,2],""dir"":""X""}},{""edge"":{""through"":[100,30,2],""dir"":""Y""}}],""height"":20,""angle"":90,""direction"":""+Z"",""height_datum"":""default"",""bend_position"":""default"",""bend_radius"":1,""corner_relief"":""square"",""corner_relief_size"":4,""corner_gap"":0.5}", 0.002, 0.001, 0.44)
4080: stepName = "helpers.CheckFeature"
4081: CheckFeature(doc, corner13, volume12, "add", "multi-edge flange", False)
            Case "S03c"
4083: stepName = "helpers.BasePlane"
4084: plane1 = BasePlane(doc, "XY")
4085: stepName = "doc.ProfileSets.Add"
4086: ps2 = doc.ProfileSets.Add()
4087: stepName = "ps2.Profiles.Add"
4088: profile3 = ps2.Profiles.Add(plane1)
4089: stepName = "profile3.Lines2d.AddBy2Points"
4090: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
4091: stepName = "profile3.Lines2d.AddBy2Points"
4092: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
4093: stepName = "profile3.Lines2d.AddBy2Points"
4094: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
4095: stepName = "profile3.Lines2d.AddBy2Points"
4096: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
4097: stepName = "profile3.Relations2d.AddKeypoint"
4098: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
4099: stepName = "profile3.Relations2d.AddKeypoint"
4100: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
4101: stepName = "profile3.Relations2d.AddKeypoint"
4102: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
4103: stepName = "profile3.Relations2d.AddKeypoint"
4104: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
4105: stepName = "profile3.Relations2d.AddFix"
4106: profile3.Relations2d.AddFix(line4)
4107: stepName = "profile3.Relations2d.AddFix"
4108: profile3.Relations2d.AddFix(line6)
4109: stepName = "profile3.Dimensions.Constraint"
4110: profile3.Dimensions.Constraint = False
4111: stepName = "profile3.Dimensions.AddLength"
4112: dimension8 = profile3.Dimensions.AddLength(line4)
4113: stepName = "profile3.Dimensions.AddLength"
4114: dimension9 = profile3.Dimensions.AddLength(line5)
4115: stepName = "profile3.End"
4116: validation10 = profile3.[End](12)
4117: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
4118: stepName = "profile3.Visible"
4119: profile3.Visible = False
4120: stepName = "doc.SetGlobalParameter"
4121: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
4122: stepName = "doc.SetGlobalParameter"
4123: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
4124: stepName = "doc.SetGlobalParameter"
4125: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
4126: stepName = "helpers.BodyVolume"
4127: volume11 = BodyVolume(doc)
4128: stepName = "doc.Models.AddBaseTab"
4129: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
4130: stepName = "helpers.CheckFeature"
4131: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
4132: stepName = "helpers.BodyVolume"
4133: volume12 = BodyVolume(doc)
4134: stepName = "helpers.MultiFlange"
4135: corner13 = MultiFlange(doc, model, "{""edges"":[{""edge"":{""through"":[50,60,2],""dir"":""X""}},{""edge"":{""through"":[100,30,2],""dir"":""Y""}}],""height"":20,""angle"":90,""direction"":""+Z"",""height_datum"":""default"",""bend_position"":""default"",""bend_radius"":1,""corner_relief"":""tear"",""corner_relief_size"":4,""corner_gap"":0.5}", 0.002, 0.001, 0.44)
4136: stepName = "helpers.CheckFeature"
4137: CheckFeature(doc, corner13, volume12, "add", "multi-edge flange", False)
            Case "S03d"
4139: stepName = "helpers.BasePlane"
4140: plane1 = BasePlane(doc, "XY")
4141: stepName = "doc.ProfileSets.Add"
4142: ps2 = doc.ProfileSets.Add()
4143: stepName = "ps2.Profiles.Add"
4144: profile3 = ps2.Profiles.Add(plane1)
4145: stepName = "profile3.Lines2d.AddBy2Points"
4146: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
4147: stepName = "profile3.Lines2d.AddBy2Points"
4148: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
4149: stepName = "profile3.Lines2d.AddBy2Points"
4150: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
4151: stepName = "profile3.Lines2d.AddBy2Points"
4152: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
4153: stepName = "profile3.Relations2d.AddKeypoint"
4154: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
4155: stepName = "profile3.Relations2d.AddKeypoint"
4156: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
4157: stepName = "profile3.Relations2d.AddKeypoint"
4158: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
4159: stepName = "profile3.Relations2d.AddKeypoint"
4160: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
4161: stepName = "profile3.Relations2d.AddFix"
4162: profile3.Relations2d.AddFix(line4)
4163: stepName = "profile3.Relations2d.AddFix"
4164: profile3.Relations2d.AddFix(line6)
4165: stepName = "profile3.Dimensions.Constraint"
4166: profile3.Dimensions.Constraint = False
4167: stepName = "profile3.Dimensions.AddLength"
4168: dimension8 = profile3.Dimensions.AddLength(line4)
4169: stepName = "profile3.Dimensions.AddLength"
4170: dimension9 = profile3.Dimensions.AddLength(line5)
4171: stepName = "profile3.End"
4172: validation10 = profile3.[End](12)
4173: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
4174: stepName = "profile3.Visible"
4175: profile3.Visible = False
4176: stepName = "doc.SetGlobalParameter"
4177: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
4178: stepName = "doc.SetGlobalParameter"
4179: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
4180: stepName = "doc.SetGlobalParameter"
4181: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
4182: stepName = "helpers.BodyVolume"
4183: volume11 = BodyVolume(doc)
4184: stepName = "doc.Models.AddBaseTab"
4185: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
4186: stepName = "helpers.CheckFeature"
4187: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
4188: stepName = "helpers.BodyVolume"
4189: volume12 = BodyVolume(doc)
4190: stepName = "helpers.MultiFlange"
4191: corner13 = MultiFlange(doc, model, "{""edges"":[{""edge"":{""through"":[50,60,2],""dir"":""X""}},{""edge"":{""through"":[100,30,2],""dir"":""Y""}}],""height"":20,""angle"":90,""direction"":""+Z"",""height_datum"":""default"",""bend_position"":""default"",""bend_radius"":1,""corner_relief"":""round"",""corner_relief_size"":5,""corner_gap"":0.5}", 0.002, 0.001, 0.44)
4192: stepName = "helpers.CheckFeature"
4193: CheckFeature(doc, corner13, volume12, "add", "multi-edge flange", False)
            Case "S03e"
4195: stepName = "helpers.BasePlane"
4196: plane1 = BasePlane(doc, "XY")
4197: stepName = "doc.ProfileSets.Add"
4198: ps2 = doc.ProfileSets.Add()
4199: stepName = "ps2.Profiles.Add"
4200: profile3 = ps2.Profiles.Add(plane1)
4201: stepName = "profile3.Lines2d.AddBy2Points"
4202: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
4203: stepName = "profile3.Lines2d.AddBy2Points"
4204: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
4205: stepName = "profile3.Lines2d.AddBy2Points"
4206: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
4207: stepName = "profile3.Lines2d.AddBy2Points"
4208: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
4209: stepName = "profile3.Relations2d.AddKeypoint"
4210: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
4211: stepName = "profile3.Relations2d.AddKeypoint"
4212: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
4213: stepName = "profile3.Relations2d.AddKeypoint"
4214: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
4215: stepName = "profile3.Relations2d.AddKeypoint"
4216: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
4217: stepName = "profile3.Relations2d.AddFix"
4218: profile3.Relations2d.AddFix(line4)
4219: stepName = "profile3.Relations2d.AddFix"
4220: profile3.Relations2d.AddFix(line6)
4221: stepName = "profile3.Dimensions.Constraint"
4222: profile3.Dimensions.Constraint = False
4223: stepName = "profile3.Dimensions.AddLength"
4224: dimension8 = profile3.Dimensions.AddLength(line4)
4225: stepName = "profile3.Dimensions.AddLength"
4226: dimension9 = profile3.Dimensions.AddLength(line5)
4227: stepName = "profile3.End"
4228: validation10 = profile3.[End](12)
4229: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
4230: stepName = "profile3.Visible"
4231: profile3.Visible = False
4232: stepName = "doc.SetGlobalParameter"
4233: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
4234: stepName = "doc.SetGlobalParameter"
4235: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
4236: stepName = "doc.SetGlobalParameter"
4237: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
4238: stepName = "helpers.BodyVolume"
4239: volume11 = BodyVolume(doc)
4240: stepName = "doc.Models.AddBaseTab"
4241: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
4242: stepName = "helpers.CheckFeature"
4243: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
4244: stepName = "helpers.BodyVolume"
4245: volume12 = BodyVolume(doc)
4246: stepName = "helpers.MultiFlange"
4247: corner13 = MultiFlange(doc, model, "{""edges"":[{""edge"":{""through"":[50,60,2],""dir"":""X""}},{""edge"":{""through"":[100,30,2],""dir"":""Y""}}],""height"":20,""angle"":90,""direction"":""+Z"",""height_datum"":""default"",""bend_position"":""default"",""bend_radius"":1,""corner_relief"":""round"",""corner_relief_size"":4,""corner_gap"":0.8}", 0.002, 0.001, 0.44)
4248: stepName = "helpers.CheckFeature"
4249: CheckFeature(doc, corner13, volume12, "add", "multi-edge flange", False)
            Case "S04a"
4251: stepName = "helpers.BasePlane"
4252: plane1 = BasePlane(doc, "XY")
4253: stepName = "doc.ProfileSets.Add"
4254: ps2 = doc.ProfileSets.Add()
4255: stepName = "ps2.Profiles.Add"
4256: profile3 = ps2.Profiles.Add(plane1)
4257: stepName = "profile3.Lines2d.AddBy2Points"
4258: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
4259: stepName = "profile3.Lines2d.AddBy2Points"
4260: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
4261: stepName = "profile3.Lines2d.AddBy2Points"
4262: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
4263: stepName = "profile3.Lines2d.AddBy2Points"
4264: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
4265: stepName = "profile3.Relations2d.AddKeypoint"
4266: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
4267: stepName = "profile3.Relations2d.AddKeypoint"
4268: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
4269: stepName = "profile3.Relations2d.AddKeypoint"
4270: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
4271: stepName = "profile3.Relations2d.AddKeypoint"
4272: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
4273: stepName = "profile3.Relations2d.AddFix"
4274: profile3.Relations2d.AddFix(line4)
4275: stepName = "profile3.Relations2d.AddFix"
4276: profile3.Relations2d.AddFix(line6)
4277: stepName = "profile3.Dimensions.Constraint"
4278: profile3.Dimensions.Constraint = False
4279: stepName = "profile3.Dimensions.AddLength"
4280: dimension8 = profile3.Dimensions.AddLength(line4)
4281: stepName = "profile3.Dimensions.AddLength"
4282: dimension9 = profile3.Dimensions.AddLength(line5)
4283: stepName = "profile3.End"
4284: validation10 = profile3.[End](12)
4285: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
4286: stepName = "profile3.Visible"
4287: profile3.Visible = False
4288: stepName = "doc.SetGlobalParameter"
4289: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
4290: stepName = "doc.SetGlobalParameter"
4291: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
4292: stepName = "doc.SetGlobalParameter"
4293: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
4294: stepName = "helpers.BodyVolume"
4295: volume11 = BodyVolume(doc)
4296: stepName = "doc.Models.AddBaseTab"
4297: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
4298: stepName = "helpers.CheckFeature"
4299: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
4300: stepName = "helpers.EdgeAt"
4301: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
4302: stepName = "helpers.FlangeDiagnostic"
4303: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, ApiConstant("FeaturePropertyConstants", "igLeft"), 0.02, 0.001, 0.44, 1.5707963267948966)
4304: stepName = "helpers.BodyVolume"
4305: volume15 = BodyVolume(doc)
4306: stepName = "model.Flanges.Add"
4307: flange14 = InvokeFlange(model.Flanges, New Object() {edge12, ApiConstant("FeaturePropertyConstants", "igLeft"), 0.02, System.Reflection.Missing.Value, 0.001, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 0.44, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), ApiConstant("FeaturePropertyConstants", "igNone"), 0.0})
4308: stepName = "helpers.CheckFeature"
4309: CheckFeature(doc, flange14, volume15, "add", "model.Flanges.Add", False)
4310: stepName = "helpers.BodyVolume"
4311: volume16 = BodyVolume(doc)
4312: stepName = "helpers.MakeHem"
4313: hem17 = MakeHem(doc, model, "single", "-Y", 0.001, 0.008, 0.002, 0.44)
4314: stepName = "helpers.CheckFeature"
4315: CheckFeature(doc, hem17, volume16, "add", "hem", False)
            Case "S04b"
4317: stepName = "helpers.BasePlane"
4318: plane1 = BasePlane(doc, "XY")
4319: stepName = "doc.ProfileSets.Add"
4320: ps2 = doc.ProfileSets.Add()
4321: stepName = "ps2.Profiles.Add"
4322: profile3 = ps2.Profiles.Add(plane1)
4323: stepName = "profile3.Lines2d.AddBy2Points"
4324: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
4325: stepName = "profile3.Lines2d.AddBy2Points"
4326: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
4327: stepName = "profile3.Lines2d.AddBy2Points"
4328: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
4329: stepName = "profile3.Lines2d.AddBy2Points"
4330: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
4331: stepName = "profile3.Relations2d.AddKeypoint"
4332: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
4333: stepName = "profile3.Relations2d.AddKeypoint"
4334: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
4335: stepName = "profile3.Relations2d.AddKeypoint"
4336: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
4337: stepName = "profile3.Relations2d.AddKeypoint"
4338: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
4339: stepName = "profile3.Relations2d.AddFix"
4340: profile3.Relations2d.AddFix(line4)
4341: stepName = "profile3.Relations2d.AddFix"
4342: profile3.Relations2d.AddFix(line6)
4343: stepName = "profile3.Dimensions.Constraint"
4344: profile3.Dimensions.Constraint = False
4345: stepName = "profile3.Dimensions.AddLength"
4346: dimension8 = profile3.Dimensions.AddLength(line4)
4347: stepName = "profile3.Dimensions.AddLength"
4348: dimension9 = profile3.Dimensions.AddLength(line5)
4349: stepName = "profile3.End"
4350: validation10 = profile3.[End](12)
4351: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
4352: stepName = "profile3.Visible"
4353: profile3.Visible = False
4354: stepName = "doc.SetGlobalParameter"
4355: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
4356: stepName = "doc.SetGlobalParameter"
4357: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
4358: stepName = "doc.SetGlobalParameter"
4359: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
4360: stepName = "helpers.BodyVolume"
4361: volume11 = BodyVolume(doc)
4362: stepName = "doc.Models.AddBaseTab"
4363: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
4364: stepName = "helpers.CheckFeature"
4365: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
4366: stepName = "helpers.EdgeAt"
4367: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
4368: stepName = "helpers.FlangeDiagnostic"
4369: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, ApiConstant("FeaturePropertyConstants", "igLeft"), 0.02, 0.001, 0.44, 1.5707963267948966)
4370: stepName = "helpers.BodyVolume"
4371: volume15 = BodyVolume(doc)
4372: stepName = "model.Flanges.Add"
4373: flange14 = InvokeFlange(model.Flanges, New Object() {edge12, ApiConstant("FeaturePropertyConstants", "igLeft"), 0.02, System.Reflection.Missing.Value, 0.001, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 0.44, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), ApiConstant("FeaturePropertyConstants", "igNone"), 0.0})
4374: stepName = "helpers.CheckFeature"
4375: CheckFeature(doc, flange14, volume15, "add", "model.Flanges.Add", False)
4376: stepName = "helpers.BodyVolume"
4377: volume16 = BodyVolume(doc)
4378: stepName = "helpers.MakeHem"
4379: hem17 = MakeHem(doc, model, "single", "-Y", 0.0015, 0.008, 0.002, 0.44)
4380: stepName = "helpers.CheckFeature"
4381: CheckFeature(doc, hem17, volume16, "add", "hem", False)
            Case "S04c"
4383: stepName = "helpers.BasePlane"
4384: plane1 = BasePlane(doc, "XY")
4385: stepName = "doc.ProfileSets.Add"
4386: ps2 = doc.ProfileSets.Add()
4387: stepName = "ps2.Profiles.Add"
4388: profile3 = ps2.Profiles.Add(plane1)
4389: stepName = "profile3.Lines2d.AddBy2Points"
4390: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
4391: stepName = "profile3.Lines2d.AddBy2Points"
4392: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
4393: stepName = "profile3.Lines2d.AddBy2Points"
4394: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
4395: stepName = "profile3.Lines2d.AddBy2Points"
4396: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
4397: stepName = "profile3.Relations2d.AddKeypoint"
4398: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
4399: stepName = "profile3.Relations2d.AddKeypoint"
4400: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
4401: stepName = "profile3.Relations2d.AddKeypoint"
4402: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
4403: stepName = "profile3.Relations2d.AddKeypoint"
4404: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
4405: stepName = "profile3.Relations2d.AddFix"
4406: profile3.Relations2d.AddFix(line4)
4407: stepName = "profile3.Relations2d.AddFix"
4408: profile3.Relations2d.AddFix(line6)
4409: stepName = "profile3.Dimensions.Constraint"
4410: profile3.Dimensions.Constraint = False
4411: stepName = "profile3.Dimensions.AddLength"
4412: dimension8 = profile3.Dimensions.AddLength(line4)
4413: stepName = "profile3.Dimensions.AddLength"
4414: dimension9 = profile3.Dimensions.AddLength(line5)
4415: stepName = "profile3.End"
4416: validation10 = profile3.[End](12)
4417: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
4418: stepName = "profile3.Visible"
4419: profile3.Visible = False
4420: stepName = "doc.SetGlobalParameter"
4421: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
4422: stepName = "doc.SetGlobalParameter"
4423: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
4424: stepName = "doc.SetGlobalParameter"
4425: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
4426: stepName = "helpers.BodyVolume"
4427: volume11 = BodyVolume(doc)
4428: stepName = "doc.Models.AddBaseTab"
4429: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
4430: stepName = "helpers.CheckFeature"
4431: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
4432: stepName = "helpers.EdgeAt"
4433: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
4434: stepName = "helpers.FlangeDiagnostic"
4435: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, ApiConstant("FeaturePropertyConstants", "igLeft"), 0.02, 0.001, 0.44, 1.5707963267948966)
4436: stepName = "helpers.BodyVolume"
4437: volume15 = BodyVolume(doc)
4438: stepName = "model.Flanges.Add"
4439: flange14 = InvokeFlange(model.Flanges, New Object() {edge12, ApiConstant("FeaturePropertyConstants", "igLeft"), 0.02, System.Reflection.Missing.Value, 0.001, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 0.44, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), ApiConstant("FeaturePropertyConstants", "igNone"), 0.0})
4440: stepName = "helpers.CheckFeature"
4441: CheckFeature(doc, flange14, volume15, "add", "model.Flanges.Add", False)
4442: stepName = "helpers.BodyVolume"
4443: volume16 = BodyVolume(doc)
4444: stepName = "helpers.MakeHem"
4445: hem17 = MakeHem(doc, model, "double", "-Y", -1.0, -1.0, 0.002, 0.44)
4446: stepName = "helpers.CheckFeature"
4447: CheckFeature(doc, hem17, volume16, "add", "hem", False)
            Case "S04d"
4449: stepName = "helpers.BasePlane"
4450: plane1 = BasePlane(doc, "XY")
4451: stepName = "doc.ProfileSets.Add"
4452: ps2 = doc.ProfileSets.Add()
4453: stepName = "ps2.Profiles.Add"
4454: profile3 = ps2.Profiles.Add(plane1)
4455: stepName = "profile3.Lines2d.AddBy2Points"
4456: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
4457: stepName = "profile3.Lines2d.AddBy2Points"
4458: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
4459: stepName = "profile3.Lines2d.AddBy2Points"
4460: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
4461: stepName = "profile3.Lines2d.AddBy2Points"
4462: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
4463: stepName = "profile3.Relations2d.AddKeypoint"
4464: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
4465: stepName = "profile3.Relations2d.AddKeypoint"
4466: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
4467: stepName = "profile3.Relations2d.AddKeypoint"
4468: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
4469: stepName = "profile3.Relations2d.AddKeypoint"
4470: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
4471: stepName = "profile3.Relations2d.AddFix"
4472: profile3.Relations2d.AddFix(line4)
4473: stepName = "profile3.Relations2d.AddFix"
4474: profile3.Relations2d.AddFix(line6)
4475: stepName = "profile3.Dimensions.Constraint"
4476: profile3.Dimensions.Constraint = False
4477: stepName = "profile3.Dimensions.AddLength"
4478: dimension8 = profile3.Dimensions.AddLength(line4)
4479: stepName = "profile3.Dimensions.AddLength"
4480: dimension9 = profile3.Dimensions.AddLength(line5)
4481: stepName = "profile3.End"
4482: validation10 = profile3.[End](12)
4483: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
4484: stepName = "profile3.Visible"
4485: profile3.Visible = False
4486: stepName = "doc.SetGlobalParameter"
4487: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
4488: stepName = "doc.SetGlobalParameter"
4489: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
4490: stepName = "doc.SetGlobalParameter"
4491: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
4492: stepName = "helpers.BodyVolume"
4493: volume11 = BodyVolume(doc)
4494: stepName = "doc.Models.AddBaseTab"
4495: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
4496: stepName = "helpers.CheckFeature"
4497: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
4498: stepName = "helpers.EdgeAt"
4499: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
4500: stepName = "helpers.FlangeDiagnostic"
4501: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, ApiConstant("FeaturePropertyConstants", "igLeft"), 0.02, 0.001, 0.44, 1.5707963267948966)
4502: stepName = "helpers.BodyVolume"
4503: volume15 = BodyVolume(doc)
4504: stepName = "model.Flanges.Add"
4505: flange14 = InvokeFlange(model.Flanges, New Object() {edge12, ApiConstant("FeaturePropertyConstants", "igLeft"), 0.02, System.Reflection.Missing.Value, 0.001, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 0.44, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), ApiConstant("FeaturePropertyConstants", "igNone"), 0.0})
4506: stepName = "helpers.CheckFeature"
4507: CheckFeature(doc, flange14, volume15, "add", "model.Flanges.Add", False)
4508: stepName = "helpers.BodyVolume"
4509: volume16 = BodyVolume(doc)
4510: stepName = "helpers.MakeHem"
4511: hem17 = MakeHem(doc, model, "teardrop", "-Y", -1.0, -1.0, 0.002, 0.44)
4512: stepName = "helpers.CheckFeature"
4513: CheckFeature(doc, hem17, volume16, "add", "hem", False)
            Case "S04e"
4515: stepName = "helpers.BasePlane"
4516: plane1 = BasePlane(doc, "XY")
4517: stepName = "doc.ProfileSets.Add"
4518: ps2 = doc.ProfileSets.Add()
4519: stepName = "ps2.Profiles.Add"
4520: profile3 = ps2.Profiles.Add(plane1)
4521: stepName = "profile3.Lines2d.AddBy2Points"
4522: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
4523: stepName = "profile3.Lines2d.AddBy2Points"
4524: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
4525: stepName = "profile3.Lines2d.AddBy2Points"
4526: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
4527: stepName = "profile3.Lines2d.AddBy2Points"
4528: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
4529: stepName = "profile3.Relations2d.AddKeypoint"
4530: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
4531: stepName = "profile3.Relations2d.AddKeypoint"
4532: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
4533: stepName = "profile3.Relations2d.AddKeypoint"
4534: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
4535: stepName = "profile3.Relations2d.AddKeypoint"
4536: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
4537: stepName = "profile3.Relations2d.AddFix"
4538: profile3.Relations2d.AddFix(line4)
4539: stepName = "profile3.Relations2d.AddFix"
4540: profile3.Relations2d.AddFix(line6)
4541: stepName = "profile3.Dimensions.Constraint"
4542: profile3.Dimensions.Constraint = False
4543: stepName = "profile3.Dimensions.AddLength"
4544: dimension8 = profile3.Dimensions.AddLength(line4)
4545: stepName = "profile3.Dimensions.AddLength"
4546: dimension9 = profile3.Dimensions.AddLength(line5)
4547: stepName = "profile3.End"
4548: validation10 = profile3.[End](12)
4549: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
4550: stepName = "profile3.Visible"
4551: profile3.Visible = False
4552: stepName = "doc.SetGlobalParameter"
4553: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
4554: stepName = "doc.SetGlobalParameter"
4555: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
4556: stepName = "doc.SetGlobalParameter"
4557: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
4558: stepName = "helpers.BodyVolume"
4559: volume11 = BodyVolume(doc)
4560: stepName = "doc.Models.AddBaseTab"
4561: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
4562: stepName = "helpers.CheckFeature"
4563: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
4564: stepName = "helpers.EdgeAt"
4565: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
4566: stepName = "helpers.FlangeDiagnostic"
4567: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, ApiConstant("FeaturePropertyConstants", "igLeft"), 0.02, 0.001, 0.44, 1.5707963267948966)
4568: stepName = "helpers.BodyVolume"
4569: volume15 = BodyVolume(doc)
4570: stepName = "model.Flanges.Add"
4571: flange14 = InvokeFlange(model.Flanges, New Object() {edge12, ApiConstant("FeaturePropertyConstants", "igLeft"), 0.02, System.Reflection.Missing.Value, 0.001, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 0.44, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), ApiConstant("FeaturePropertyConstants", "igNone"), 0.0})
4572: stepName = "helpers.CheckFeature"
4573: CheckFeature(doc, flange14, volume15, "add", "model.Flanges.Add", False)
4574: stepName = "helpers.BodyVolume"
4575: volume16 = BodyVolume(doc)
4576: stepName = "helpers.MakeHem"
4577: hem17 = MakeHem(doc, model, "rolled", "-Y", -1.0, -1.0, 0.002, 0.44)
4578: stepName = "helpers.CheckFeature"
4579: CheckFeature(doc, hem17, volume16, "add", "hem", False)
            Case "S04f"
4581: stepName = "helpers.BasePlane"
4582: plane1 = BasePlane(doc, "XY")
4583: stepName = "doc.ProfileSets.Add"
4584: ps2 = doc.ProfileSets.Add()
4585: stepName = "ps2.Profiles.Add"
4586: profile3 = ps2.Profiles.Add(plane1)
4587: stepName = "profile3.Lines2d.AddBy2Points"
4588: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
4589: stepName = "profile3.Lines2d.AddBy2Points"
4590: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
4591: stepName = "profile3.Lines2d.AddBy2Points"
4592: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
4593: stepName = "profile3.Lines2d.AddBy2Points"
4594: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
4595: stepName = "profile3.Relations2d.AddKeypoint"
4596: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
4597: stepName = "profile3.Relations2d.AddKeypoint"
4598: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
4599: stepName = "profile3.Relations2d.AddKeypoint"
4600: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
4601: stepName = "profile3.Relations2d.AddKeypoint"
4602: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
4603: stepName = "profile3.Relations2d.AddFix"
4604: profile3.Relations2d.AddFix(line4)
4605: stepName = "profile3.Relations2d.AddFix"
4606: profile3.Relations2d.AddFix(line6)
4607: stepName = "profile3.Dimensions.Constraint"
4608: profile3.Dimensions.Constraint = False
4609: stepName = "profile3.Dimensions.AddLength"
4610: dimension8 = profile3.Dimensions.AddLength(line4)
4611: stepName = "profile3.Dimensions.AddLength"
4612: dimension9 = profile3.Dimensions.AddLength(line5)
4613: stepName = "profile3.End"
4614: validation10 = profile3.[End](12)
4615: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
4616: stepName = "profile3.Visible"
4617: profile3.Visible = False
4618: stepName = "doc.SetGlobalParameter"
4619: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
4620: stepName = "doc.SetGlobalParameter"
4621: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
4622: stepName = "doc.SetGlobalParameter"
4623: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
4624: stepName = "helpers.BodyVolume"
4625: volume11 = BodyVolume(doc)
4626: stepName = "doc.Models.AddBaseTab"
4627: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
4628: stepName = "helpers.CheckFeature"
4629: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
4630: stepName = "helpers.EdgeAt"
4631: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
4632: stepName = "helpers.FlangeDiagnostic"
4633: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, ApiConstant("FeaturePropertyConstants", "igLeft"), 0.02, 0.001, 0.44, 1.5707963267948966)
4634: stepName = "helpers.BodyVolume"
4635: volume15 = BodyVolume(doc)
4636: stepName = "model.Flanges.Add"
4637: flange14 = InvokeFlange(model.Flanges, New Object() {edge12, ApiConstant("FeaturePropertyConstants", "igLeft"), 0.02, System.Reflection.Missing.Value, 0.001, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 0.44, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), ApiConstant("FeaturePropertyConstants", "igNone"), 0.0})
4638: stepName = "helpers.CheckFeature"
4639: CheckFeature(doc, flange14, volume15, "add", "model.Flanges.Add", False)
4640: stepName = "helpers.BodyVolume"
4641: volume16 = BodyVolume(doc)
4642: stepName = "helpers.MakeHem"
4643: hem17 = MakeHem(doc, model, "single", "+Y", 0.001, 0.008, 0.002, 0.44)
4644: stepName = "helpers.CheckFeature"
4645: CheckFeature(doc, hem17, volume16, "add", "hem", False)
            Case "S04g"
4647: stepName = "helpers.BasePlane"
4648: plane1 = BasePlane(doc, "XY")
4649: stepName = "doc.ProfileSets.Add"
4650: ps2 = doc.ProfileSets.Add()
4651: stepName = "ps2.Profiles.Add"
4652: profile3 = ps2.Profiles.Add(plane1)
4653: stepName = "profile3.Lines2d.AddBy2Points"
4654: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
4655: stepName = "profile3.Lines2d.AddBy2Points"
4656: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
4657: stepName = "profile3.Lines2d.AddBy2Points"
4658: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
4659: stepName = "profile3.Lines2d.AddBy2Points"
4660: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
4661: stepName = "profile3.Relations2d.AddKeypoint"
4662: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
4663: stepName = "profile3.Relations2d.AddKeypoint"
4664: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
4665: stepName = "profile3.Relations2d.AddKeypoint"
4666: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
4667: stepName = "profile3.Relations2d.AddKeypoint"
4668: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
4669: stepName = "profile3.Relations2d.AddFix"
4670: profile3.Relations2d.AddFix(line4)
4671: stepName = "profile3.Relations2d.AddFix"
4672: profile3.Relations2d.AddFix(line6)
4673: stepName = "profile3.Dimensions.Constraint"
4674: profile3.Dimensions.Constraint = False
4675: stepName = "profile3.Dimensions.AddLength"
4676: dimension8 = profile3.Dimensions.AddLength(line4)
4677: stepName = "profile3.Dimensions.AddLength"
4678: dimension9 = profile3.Dimensions.AddLength(line5)
4679: stepName = "profile3.End"
4680: validation10 = profile3.[End](12)
4681: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
4682: stepName = "profile3.Visible"
4683: profile3.Visible = False
4684: stepName = "doc.SetGlobalParameter"
4685: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
4686: stepName = "doc.SetGlobalParameter"
4687: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
4688: stepName = "doc.SetGlobalParameter"
4689: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
4690: stepName = "helpers.BodyVolume"
4691: volume11 = BodyVolume(doc)
4692: stepName = "doc.Models.AddBaseTab"
4693: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
4694: stepName = "helpers.CheckFeature"
4695: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
4696: stepName = "helpers.EdgeAt"
4697: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
4698: stepName = "helpers.FlangeDiagnostic"
4699: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, ApiConstant("FeaturePropertyConstants", "igLeft"), 0.02, 0.001, 0.44, 1.5707963267948966)
4700: stepName = "helpers.BodyVolume"
4701: volume15 = BodyVolume(doc)
4702: stepName = "model.Flanges.Add"
4703: flange14 = InvokeFlange(model.Flanges, New Object() {edge12, ApiConstant("FeaturePropertyConstants", "igLeft"), 0.02, System.Reflection.Missing.Value, 0.001, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 0.44, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), ApiConstant("FeaturePropertyConstants", "igNone"), 0.0})
4704: stepName = "helpers.CheckFeature"
4705: CheckFeature(doc, flange14, volume15, "add", "model.Flanges.Add", False)
4706: stepName = "helpers.BodyVolume"
4707: volume16 = BodyVolume(doc)
4708: stepName = "helpers.MakeHem"
4709: hem17 = MakeHem(doc, model, "single", "-Y", 0.001, 0.012, 0.002, 0.44)
4710: stepName = "helpers.CheckFeature"
4711: CheckFeature(doc, hem17, volume16, "add", "hem", False)
            Case "S05a"
4713: stepName = "helpers.BasePlane"
4714: plane1 = BasePlane(doc, "XY")
4715: stepName = "doc.ProfileSets.Add"
4716: ps2 = doc.ProfileSets.Add()
4717: stepName = "ps2.Profiles.Add"
4718: profile3 = ps2.Profiles.Add(plane1)
4719: stepName = "profile3.Lines2d.AddBy2Points"
4720: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
4721: stepName = "profile3.Lines2d.AddBy2Points"
4722: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
4723: stepName = "profile3.Lines2d.AddBy2Points"
4724: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
4725: stepName = "profile3.Lines2d.AddBy2Points"
4726: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
4727: stepName = "profile3.Relations2d.AddKeypoint"
4728: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
4729: stepName = "profile3.Relations2d.AddKeypoint"
4730: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
4731: stepName = "profile3.Relations2d.AddKeypoint"
4732: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
4733: stepName = "profile3.Relations2d.AddKeypoint"
4734: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
4735: stepName = "profile3.Relations2d.AddFix"
4736: profile3.Relations2d.AddFix(line4)
4737: stepName = "profile3.Relations2d.AddFix"
4738: profile3.Relations2d.AddFix(line6)
4739: stepName = "profile3.Dimensions.Constraint"
4740: profile3.Dimensions.Constraint = False
4741: stepName = "profile3.Dimensions.AddLength"
4742: dimension8 = profile3.Dimensions.AddLength(line4)
4743: stepName = "profile3.Dimensions.AddLength"
4744: dimension9 = profile3.Dimensions.AddLength(line5)
4745: stepName = "profile3.End"
4746: validation10 = profile3.[End](12)
4747: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
4748: stepName = "profile3.Visible"
4749: profile3.Visible = False
4750: stepName = "doc.SetGlobalParameter"
4751: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
4752: stepName = "doc.SetGlobalParameter"
4753: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
4754: stepName = "doc.SetGlobalParameter"
4755: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
4756: stepName = "helpers.BodyVolume"
4757: volume11 = BodyVolume(doc)
4758: stepName = "doc.Models.AddBaseTab"
4759: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
4760: stepName = "helpers.CheckFeature"
4761: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
4762: stepName = "helpers.BodyVolume"
4763: volume12 = BodyVolume(doc)
4764: stepName = "helpers.MultiFlange"
4765: corner13 = MultiFlange(doc, model, "{""edges"":[{""edge"":{""through"":[50,60,2],""dir"":""X""}},{""edge"":{""through"":[100,30,2],""dir"":""Y""}}],""height"":20,""angle"":90,""direction"":""+Z"",""height_datum"":""default"",""bend_position"":""default"",""bend_radius"":1,""corner_relief"":""round"",""corner_relief_size"":4,""corner_gap"":0.5}", 0.002, 0.001, 0.44)
4766: stepName = "helpers.CheckFeature"
4767: CheckFeature(doc, corner13, volume12, "add", "multi-edge flange", False)
4768: stepName = "helpers.MakeFlatPattern"
4769: MakeFlatPattern(doc, model)
            Case "S06a"
4771: stepName = "helpers.BasePlane"
4772: plane1 = BasePlane(doc, "XY")
4773: stepName = "doc.ProfileSets.Add"
4774: ps2 = doc.ProfileSets.Add()
4775: stepName = "ps2.Profiles.Add"
4776: profile3 = ps2.Profiles.Add(plane1)
4777: stepName = "profile3.Lines2d.AddBy2Points"
4778: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
4779: stepName = "profile3.Lines2d.AddBy2Points"
4780: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
4781: stepName = "profile3.Lines2d.AddBy2Points"
4782: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
4783: stepName = "profile3.Lines2d.AddBy2Points"
4784: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
4785: stepName = "profile3.Relations2d.AddKeypoint"
4786: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
4787: stepName = "profile3.Relations2d.AddKeypoint"
4788: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
4789: stepName = "profile3.Relations2d.AddKeypoint"
4790: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
4791: stepName = "profile3.Relations2d.AddKeypoint"
4792: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
4793: stepName = "profile3.Relations2d.AddFix"
4794: profile3.Relations2d.AddFix(line4)
4795: stepName = "profile3.Relations2d.AddFix"
4796: profile3.Relations2d.AddFix(line6)
4797: stepName = "profile3.Dimensions.Constraint"
4798: profile3.Dimensions.Constraint = False
4799: stepName = "profile3.Dimensions.AddLength"
4800: dimension8 = profile3.Dimensions.AddLength(line4)
4801: stepName = "profile3.Dimensions.AddLength"
4802: dimension9 = profile3.Dimensions.AddLength(line5)
4803: stepName = "profile3.End"
4804: validation10 = profile3.[End](12)
4805: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
4806: stepName = "profile3.Visible"
4807: profile3.Visible = False
4808: stepName = "doc.SetGlobalParameter"
4809: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
4810: stepName = "doc.SetGlobalParameter"
4811: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
4812: stepName = "doc.SetGlobalParameter"
4813: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
4814: stepName = "helpers.BodyVolume"
4815: volume11 = BodyVolume(doc)
4816: stepName = "doc.Models.AddBaseTab"
4817: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
4818: stepName = "helpers.CheckFeature"
4819: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
4820: stepName = "helpers.EdgeAt"
4821: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
4822: stepName = "helpers.FlangeDiagnostic"
4823: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, ApiConstant("FeaturePropertyConstants", "igLeft"), 0.02, 0.001, 0.44, 1.5707963267948966)
4824: stepName = "helpers.BodyVolume"
4825: volume15 = BodyVolume(doc)
4826: stepName = "model.Flanges.Add"
4827: flange14 = InvokeFlange(model.Flanges, New Object() {edge12, ApiConstant("FeaturePropertyConstants", "igLeft"), 0.02, System.Reflection.Missing.Value, 0.001, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 0.44, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), ApiConstant("FeaturePropertyConstants", "igNone"), 0.0})
4828: stepName = "helpers.CheckFeature"
4829: CheckFeature(doc, flange14, volume15, "add", "model.Flanges.Add", False)
4830: stepName = "helpers.FlangeRelief"
4831: FlangeRelief(flange14, "round", 0.003, -1.0)
            Case "S06b"
4833: stepName = "helpers.BasePlane"
4834: plane1 = BasePlane(doc, "XY")
4835: stepName = "doc.ProfileSets.Add"
4836: ps2 = doc.ProfileSets.Add()
4837: stepName = "ps2.Profiles.Add"
4838: profile3 = ps2.Profiles.Add(plane1)
4839: stepName = "profile3.Lines2d.AddBy2Points"
4840: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
4841: stepName = "profile3.Lines2d.AddBy2Points"
4842: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
4843: stepName = "profile3.Lines2d.AddBy2Points"
4844: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
4845: stepName = "profile3.Lines2d.AddBy2Points"
4846: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
4847: stepName = "profile3.Relations2d.AddKeypoint"
4848: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
4849: stepName = "profile3.Relations2d.AddKeypoint"
4850: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
4851: stepName = "profile3.Relations2d.AddKeypoint"
4852: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
4853: stepName = "profile3.Relations2d.AddKeypoint"
4854: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
4855: stepName = "profile3.Relations2d.AddFix"
4856: profile3.Relations2d.AddFix(line4)
4857: stepName = "profile3.Relations2d.AddFix"
4858: profile3.Relations2d.AddFix(line6)
4859: stepName = "profile3.Dimensions.Constraint"
4860: profile3.Dimensions.Constraint = False
4861: stepName = "profile3.Dimensions.AddLength"
4862: dimension8 = profile3.Dimensions.AddLength(line4)
4863: stepName = "profile3.Dimensions.AddLength"
4864: dimension9 = profile3.Dimensions.AddLength(line5)
4865: stepName = "profile3.End"
4866: validation10 = profile3.[End](12)
4867: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
4868: stepName = "profile3.Visible"
4869: profile3.Visible = False
4870: stepName = "doc.SetGlobalParameter"
4871: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
4872: stepName = "doc.SetGlobalParameter"
4873: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
4874: stepName = "doc.SetGlobalParameter"
4875: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
4876: stepName = "helpers.BodyVolume"
4877: volume11 = BodyVolume(doc)
4878: stepName = "doc.Models.AddBaseTab"
4879: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
4880: stepName = "helpers.CheckFeature"
4881: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
4882: stepName = "helpers.EdgeAt"
4883: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
4884: stepName = "helpers.FlangeDiagnostic"
4885: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, ApiConstant("FeaturePropertyConstants", "igLeft"), 0.02, 0.001, 0.44, 1.5707963267948966)
4886: stepName = "helpers.BodyVolume"
4887: volume15 = BodyVolume(doc)
4888: stepName = "model.Flanges.Add"
4889: flange14 = InvokeFlange(model.Flanges, New Object() {edge12, ApiConstant("FeaturePropertyConstants", "igLeft"), 0.02, System.Reflection.Missing.Value, 0.001, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 0.44, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), ApiConstant("FeaturePropertyConstants", "igNone"), 0.0})
4890: stepName = "helpers.CheckFeature"
4891: CheckFeature(doc, flange14, volume15, "add", "model.Flanges.Add", False)
4892: stepName = "helpers.FlangeRelief"
4893: FlangeRelief(flange14, "straight", 0.003, -1.0)
            Case "S06c"
4895: stepName = "helpers.BasePlane"
4896: plane1 = BasePlane(doc, "XY")
4897: stepName = "doc.ProfileSets.Add"
4898: ps2 = doc.ProfileSets.Add()
4899: stepName = "ps2.Profiles.Add"
4900: profile3 = ps2.Profiles.Add(plane1)
4901: stepName = "profile3.Lines2d.AddBy2Points"
4902: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
4903: stepName = "profile3.Lines2d.AddBy2Points"
4904: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
4905: stepName = "profile3.Lines2d.AddBy2Points"
4906: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
4907: stepName = "profile3.Lines2d.AddBy2Points"
4908: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
4909: stepName = "profile3.Relations2d.AddKeypoint"
4910: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
4911: stepName = "profile3.Relations2d.AddKeypoint"
4912: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
4913: stepName = "profile3.Relations2d.AddKeypoint"
4914: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
4915: stepName = "profile3.Relations2d.AddKeypoint"
4916: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
4917: stepName = "profile3.Relations2d.AddFix"
4918: profile3.Relations2d.AddFix(line4)
4919: stepName = "profile3.Relations2d.AddFix"
4920: profile3.Relations2d.AddFix(line6)
4921: stepName = "profile3.Dimensions.Constraint"
4922: profile3.Dimensions.Constraint = False
4923: stepName = "profile3.Dimensions.AddLength"
4924: dimension8 = profile3.Dimensions.AddLength(line4)
4925: stepName = "profile3.Dimensions.AddLength"
4926: dimension9 = profile3.Dimensions.AddLength(line5)
4927: stepName = "profile3.End"
4928: validation10 = profile3.[End](12)
4929: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
4930: stepName = "profile3.Visible"
4931: profile3.Visible = False
4932: stepName = "doc.SetGlobalParameter"
4933: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
4934: stepName = "doc.SetGlobalParameter"
4935: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
4936: stepName = "doc.SetGlobalParameter"
4937: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
4938: stepName = "helpers.BodyVolume"
4939: volume11 = BodyVolume(doc)
4940: stepName = "doc.Models.AddBaseTab"
4941: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
4942: stepName = "helpers.CheckFeature"
4943: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
4944: stepName = "helpers.EdgeAt"
4945: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
4946: stepName = "helpers.FlangeDiagnostic"
4947: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, ApiConstant("FeaturePropertyConstants", "igLeft"), 0.02, 0.001, 0.44, 1.5707963267948966)
4948: stepName = "helpers.BodyVolume"
4949: volume15 = BodyVolume(doc)
4950: stepName = "model.Flanges.Add"
4951: flange14 = InvokeFlange(model.Flanges, New Object() {edge12, ApiConstant("FeaturePropertyConstants", "igLeft"), 0.02, System.Reflection.Missing.Value, 0.001, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 0.44, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), ApiConstant("FeaturePropertyConstants", "igNone"), 0.0})
4952: stepName = "helpers.CheckFeature"
4953: CheckFeature(doc, flange14, volume15, "add", "model.Flanges.Add", False)
4954: stepName = "helpers.FlangeRelief"
4955: FlangeRelief(flange14, "default", 0.003, -1.0)
            Case "S06d"
4957: stepName = "helpers.BasePlane"
4958: plane1 = BasePlane(doc, "XY")
4959: stepName = "doc.ProfileSets.Add"
4960: ps2 = doc.ProfileSets.Add()
4961: stepName = "ps2.Profiles.Add"
4962: profile3 = ps2.Profiles.Add(plane1)
4963: stepName = "profile3.Lines2d.AddBy2Points"
4964: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
4965: stepName = "profile3.Lines2d.AddBy2Points"
4966: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
4967: stepName = "profile3.Lines2d.AddBy2Points"
4968: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
4969: stepName = "profile3.Lines2d.AddBy2Points"
4970: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
4971: stepName = "profile3.Relations2d.AddKeypoint"
4972: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
4973: stepName = "profile3.Relations2d.AddKeypoint"
4974: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
4975: stepName = "profile3.Relations2d.AddKeypoint"
4976: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
4977: stepName = "profile3.Relations2d.AddKeypoint"
4978: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
4979: stepName = "profile3.Relations2d.AddFix"
4980: profile3.Relations2d.AddFix(line4)
4981: stepName = "profile3.Relations2d.AddFix"
4982: profile3.Relations2d.AddFix(line6)
4983: stepName = "profile3.Dimensions.Constraint"
4984: profile3.Dimensions.Constraint = False
4985: stepName = "profile3.Dimensions.AddLength"
4986: dimension8 = profile3.Dimensions.AddLength(line4)
4987: stepName = "profile3.Dimensions.AddLength"
4988: dimension9 = profile3.Dimensions.AddLength(line5)
4989: stepName = "profile3.End"
4990: validation10 = profile3.[End](12)
4991: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
4992: stepName = "profile3.Visible"
4993: profile3.Visible = False
4994: stepName = "doc.SetGlobalParameter"
4995: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
4996: stepName = "doc.SetGlobalParameter"
4997: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
4998: stepName = "doc.SetGlobalParameter"
4999: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
5000: stepName = "helpers.BodyVolume"
5001: volume11 = BodyVolume(doc)
5002: stepName = "doc.Models.AddBaseTab"
5003: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
5004: stepName = "helpers.CheckFeature"
5005: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
5006: stepName = "helpers.EdgeAt"
5007: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
5008: stepName = "helpers.FlangeDiagnostic"
5009: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, ApiConstant("FeaturePropertyConstants", "igLeft"), 0.02, 0.001, 0.44, 1.5707963267948966)
5010: stepName = "helpers.BodyVolume"
5011: volume15 = BodyVolume(doc)
5012: stepName = "model.Flanges.Add"
5013: flange14 = InvokeFlange(model.Flanges, New Object() {edge12, ApiConstant("FeaturePropertyConstants", "igLeft"), 0.02, System.Reflection.Missing.Value, 0.001, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 0.44, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), ApiConstant("FeaturePropertyConstants", "igNone"), 0.0})
5014: stepName = "helpers.CheckFeature"
5015: CheckFeature(doc, flange14, volume15, "add", "model.Flanges.Add", False)
5016: stepName = "helpers.FlangeRelief"
5017: FlangeRelief(flange14, "round", -1.0, -1.0)
            Case "S07a"
5019: stepName = "helpers.BasePlane"
5020: plane1 = BasePlane(doc, "XY")
5021: stepName = "doc.ProfileSets.Add"
5022: ps2 = doc.ProfileSets.Add()
5023: stepName = "ps2.Profiles.Add"
5024: profile3 = ps2.Profiles.Add(plane1)
5025: stepName = "profile3.Lines2d.AddBy2Points"
5026: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
5027: stepName = "profile3.Lines2d.AddBy2Points"
5028: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
5029: stepName = "profile3.Lines2d.AddBy2Points"
5030: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
5031: stepName = "profile3.Lines2d.AddBy2Points"
5032: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
5033: stepName = "profile3.Relations2d.AddKeypoint"
5034: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
5035: stepName = "profile3.Relations2d.AddKeypoint"
5036: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
5037: stepName = "profile3.Relations2d.AddKeypoint"
5038: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
5039: stepName = "profile3.Relations2d.AddKeypoint"
5040: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
5041: stepName = "profile3.Relations2d.AddFix"
5042: profile3.Relations2d.AddFix(line4)
5043: stepName = "profile3.Relations2d.AddFix"
5044: profile3.Relations2d.AddFix(line6)
5045: stepName = "profile3.Dimensions.Constraint"
5046: profile3.Dimensions.Constraint = False
5047: stepName = "profile3.Dimensions.AddLength"
5048: dimension8 = profile3.Dimensions.AddLength(line4)
5049: stepName = "profile3.Dimensions.AddLength"
5050: dimension9 = profile3.Dimensions.AddLength(line5)
5051: stepName = "profile3.End"
5052: validation10 = profile3.[End](12)
5053: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
5054: stepName = "profile3.Visible"
5055: profile3.Visible = False
5056: stepName = "doc.SetGlobalParameter"
5057: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
5058: stepName = "doc.SetGlobalParameter"
5059: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
5060: stepName = "doc.SetGlobalParameter"
5061: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
5062: stepName = "helpers.BodyVolume"
5063: volume11 = BodyVolume(doc)
5064: stepName = "doc.Models.AddBaseTab"
5065: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
5066: stepName = "helpers.CheckFeature"
5067: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
5068: stepName = "helpers.EdgeAt"
5069: edge12 = EdgeAt(model, 0.1, 0.06, 0.001, 2)
5070: stepName = "helpers.BodyVolume"
5071: volume14 = BodyVolume(doc)
5072: stepName = "model.Rounds.Add"
5073: array79 = TypedArray("Edge", New Object() {edge12})
5074: array80 = TypedArray("Double", New Object() {0.003})
5075: round13 = model.Rounds.Add(1, array79, array80)
5076: stepName = "helpers.CheckFeature"
5077: CheckFeature(doc, round13, volume14, "change", "model.Rounds.Add", False)
            Case "S07b"
5079: stepName = "helpers.BasePlane"
5080: plane1 = BasePlane(doc, "XY")
5081: stepName = "doc.ProfileSets.Add"
5082: ps2 = doc.ProfileSets.Add()
5083: stepName = "ps2.Profiles.Add"
5084: profile3 = ps2.Profiles.Add(plane1)
5085: stepName = "profile3.Lines2d.AddBy2Points"
5086: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
5087: stepName = "profile3.Lines2d.AddBy2Points"
5088: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
5089: stepName = "profile3.Lines2d.AddBy2Points"
5090: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
5091: stepName = "profile3.Lines2d.AddBy2Points"
5092: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
5093: stepName = "profile3.Relations2d.AddKeypoint"
5094: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
5095: stepName = "profile3.Relations2d.AddKeypoint"
5096: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
5097: stepName = "profile3.Relations2d.AddKeypoint"
5098: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
5099: stepName = "profile3.Relations2d.AddKeypoint"
5100: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
5101: stepName = "profile3.Relations2d.AddFix"
5102: profile3.Relations2d.AddFix(line4)
5103: stepName = "profile3.Relations2d.AddFix"
5104: profile3.Relations2d.AddFix(line6)
5105: stepName = "profile3.Dimensions.Constraint"
5106: profile3.Dimensions.Constraint = False
5107: stepName = "profile3.Dimensions.AddLength"
5108: dimension8 = profile3.Dimensions.AddLength(line4)
5109: stepName = "profile3.Dimensions.AddLength"
5110: dimension9 = profile3.Dimensions.AddLength(line5)
5111: stepName = "profile3.End"
5112: validation10 = profile3.[End](12)
5113: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
5114: stepName = "profile3.Visible"
5115: profile3.Visible = False
5116: stepName = "doc.SetGlobalParameter"
5117: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
5118: stepName = "doc.SetGlobalParameter"
5119: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
5120: stepName = "doc.SetGlobalParameter"
5121: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
5122: stepName = "helpers.BodyVolume"
5123: volume11 = BodyVolume(doc)
5124: stepName = "doc.Models.AddBaseTab"
5125: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
5126: stepName = "helpers.CheckFeature"
5127: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
5128: stepName = "helpers.EdgeAt"
5129: edge12 = EdgeAt(model, 0.1, 0.06, 0.001, 2)
5130: stepName = "helpers.BodyVolume"
5131: volume14 = BodyVolume(doc)
5132: stepName = "model.Rounds.Add"
5133: array81 = TypedArray("Edge", New Object() {edge12})
5134: array82 = TypedArray("Double", New Object() {0.005})
5135: round13 = model.Rounds.Add(1, array81, array82)
5136: stepName = "helpers.CheckFeature"
5137: CheckFeature(doc, round13, volume14, "change", "model.Rounds.Add", False)
            Case "S07c"
5139: stepName = "helpers.BasePlane"
5140: plane1 = BasePlane(doc, "XY")
5141: stepName = "doc.ProfileSets.Add"
5142: ps2 = doc.ProfileSets.Add()
5143: stepName = "ps2.Profiles.Add"
5144: profile3 = ps2.Profiles.Add(plane1)
5145: stepName = "profile3.Lines2d.AddBy2Points"
5146: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
5147: stepName = "profile3.Lines2d.AddBy2Points"
5148: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
5149: stepName = "profile3.Lines2d.AddBy2Points"
5150: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
5151: stepName = "profile3.Lines2d.AddBy2Points"
5152: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
5153: stepName = "profile3.Relations2d.AddKeypoint"
5154: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
5155: stepName = "profile3.Relations2d.AddKeypoint"
5156: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
5157: stepName = "profile3.Relations2d.AddKeypoint"
5158: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
5159: stepName = "profile3.Relations2d.AddKeypoint"
5160: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
5161: stepName = "profile3.Relations2d.AddFix"
5162: profile3.Relations2d.AddFix(line4)
5163: stepName = "profile3.Relations2d.AddFix"
5164: profile3.Relations2d.AddFix(line6)
5165: stepName = "profile3.Dimensions.Constraint"
5166: profile3.Dimensions.Constraint = False
5167: stepName = "profile3.Dimensions.AddLength"
5168: dimension8 = profile3.Dimensions.AddLength(line4)
5169: stepName = "profile3.Dimensions.AddLength"
5170: dimension9 = profile3.Dimensions.AddLength(line5)
5171: stepName = "profile3.End"
5172: validation10 = profile3.[End](12)
5173: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
5174: stepName = "profile3.Visible"
5175: profile3.Visible = False
5176: stepName = "doc.SetGlobalParameter"
5177: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
5178: stepName = "doc.SetGlobalParameter"
5179: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
5180: stepName = "doc.SetGlobalParameter"
5181: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
5182: stepName = "helpers.BodyVolume"
5183: volume11 = BodyVolume(doc)
5184: stepName = "doc.Models.AddBaseTab"
5185: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
5186: stepName = "helpers.CheckFeature"
5187: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
5188: stepName = "helpers.EdgeAt"
5189: edge12 = EdgeAt(model, 0.0, 0.0, 0.001, 2)
5190: stepName = "helpers.EdgeAt"
5191: edge13 = EdgeAt(model, 0.1, 0.0, 0.001, 2)
5192: stepName = "helpers.EdgeAt"
5193: edge14 = EdgeAt(model, 0.1, 0.06, 0.001, 2)
5194: stepName = "helpers.EdgeAt"
5195: edge15 = EdgeAt(model, 0.0, 0.06, 0.001, 2)
5196: stepName = "helpers.BodyVolume"
5197: volume17 = BodyVolume(doc)
5198: stepName = "model.Rounds.Add"
5199: array83 = TypedArray("Edge", New Object() {edge12, edge13, edge14, edge15})
5200: array84 = TypedArray("Double", New Object() {0.003, 0.003, 0.003, 0.003})
5201: round16 = model.Rounds.Add(4, array83, array84)
5202: stepName = "helpers.CheckFeature"
5203: CheckFeature(doc, round16, volume17, "change", "model.Rounds.Add", False)
            Case "S13a"
5205: stepName = "helpers.BasePlane"
5206: plane1 = BasePlane(doc, "XY")
5207: stepName = "doc.ProfileSets.Add"
5208: ps2 = doc.ProfileSets.Add()
5209: stepName = "ps2.Profiles.Add"
5210: profile3 = ps2.Profiles.Add(plane1)
5211: stepName = "profile3.Lines2d.AddBy2Points"
5212: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
5213: stepName = "profile3.Lines2d.AddBy2Points"
5214: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
5215: stepName = "profile3.Lines2d.AddBy2Points"
5216: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
5217: stepName = "profile3.Lines2d.AddBy2Points"
5218: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
5219: stepName = "profile3.Relations2d.AddKeypoint"
5220: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
5221: stepName = "profile3.Relations2d.AddKeypoint"
5222: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
5223: stepName = "profile3.Relations2d.AddKeypoint"
5224: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
5225: stepName = "profile3.Relations2d.AddKeypoint"
5226: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
5227: stepName = "profile3.Relations2d.AddFix"
5228: profile3.Relations2d.AddFix(line4)
5229: stepName = "profile3.Relations2d.AddFix"
5230: profile3.Relations2d.AddFix(line6)
5231: stepName = "profile3.Dimensions.Constraint"
5232: profile3.Dimensions.Constraint = False
5233: stepName = "profile3.Dimensions.AddLength"
5234: dimension8 = profile3.Dimensions.AddLength(line4)
5235: stepName = "profile3.Dimensions.AddLength"
5236: dimension9 = profile3.Dimensions.AddLength(line5)
5237: stepName = "profile3.End"
5238: validation10 = profile3.[End](12)
5239: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
5240: stepName = "profile3.Visible"
5241: profile3.Visible = False
5242: stepName = "doc.SetGlobalParameter"
5243: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
5244: stepName = "doc.SetGlobalParameter"
5245: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
5246: stepName = "doc.SetGlobalParameter"
5247: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
5248: stepName = "helpers.BodyVolume"
5249: volume11 = BodyVolume(doc)
5250: stepName = "doc.Models.AddBaseTab"
5251: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
5252: stepName = "helpers.CheckFeature"
5253: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
5254: stepName = "helpers.FaceAt"
5255: face12 = FaceAt(model, 0.01, 0.01, 0.002, 0, 0, 1)
5256: stepName = "doc.RefPlanes.AddParallelByDistance"
5257: plane13 = doc.RefPlanes.AddParallelByDistance(face12, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
5258: stepName = "doc.ProfileSets.Add"
5259: ps14 = doc.ProfileSets.Add()
5260: stepName = "ps14.Profiles.Add"
5261: profile15 = ps14.Profiles.Add(plane13)
5262: stepName = "profile15.Holes2d.Add"
5263: point16 = profile15.Holes2d.Add(Coordinate(profile15, 0.01, 0.01, 0.002, 0), Coordinate(profile15, 0.01, 0.01, 0.002, 1))
5264: stepName = "profile15.End"
5265: validation17 = profile15.[End](1)
5266: If CInt(validation17) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation17))
5267: stepName = "profile15.Visible"
5268: profile15.Visible = False
5269: stepName = "doc.HoleDataCollection.Add"
5270: holedata18 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.006, 0.0, 0.0, 0.0, 0.0, 0)
5271: stepName = "helpers.BodyVolume"
5272: volume20 = BodyVolume(doc)
5273: stepName = "model.Holes.AddThroughAll"
5274: hole19 = model.Holes.AddThroughAll(profile15, 1, holedata18)
5275: stepName = "helpers.CheckFeature"
5276: CheckFeature(doc, hole19, volume20, "change", "model.Holes.AddThroughAll", False)
            Case "S13b"
5278: stepName = "helpers.BasePlane"
5279: plane1 = BasePlane(doc, "XY")
5280: stepName = "doc.ProfileSets.Add"
5281: ps2 = doc.ProfileSets.Add()
5282: stepName = "ps2.Profiles.Add"
5283: profile3 = ps2.Profiles.Add(plane1)
5284: stepName = "profile3.Lines2d.AddBy2Points"
5285: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
5286: stepName = "profile3.Lines2d.AddBy2Points"
5287: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
5288: stepName = "profile3.Lines2d.AddBy2Points"
5289: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
5290: stepName = "profile3.Lines2d.AddBy2Points"
5291: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
5292: stepName = "profile3.Relations2d.AddKeypoint"
5293: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
5294: stepName = "profile3.Relations2d.AddKeypoint"
5295: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
5296: stepName = "profile3.Relations2d.AddKeypoint"
5297: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
5298: stepName = "profile3.Relations2d.AddKeypoint"
5299: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
5300: stepName = "profile3.Relations2d.AddFix"
5301: profile3.Relations2d.AddFix(line4)
5302: stepName = "profile3.Relations2d.AddFix"
5303: profile3.Relations2d.AddFix(line6)
5304: stepName = "profile3.Dimensions.Constraint"
5305: profile3.Dimensions.Constraint = False
5306: stepName = "profile3.Dimensions.AddLength"
5307: dimension8 = profile3.Dimensions.AddLength(line4)
5308: stepName = "profile3.Dimensions.AddLength"
5309: dimension9 = profile3.Dimensions.AddLength(line5)
5310: stepName = "profile3.End"
5311: validation10 = profile3.[End](12)
5312: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
5313: stepName = "profile3.Visible"
5314: profile3.Visible = False
5315: stepName = "doc.SetGlobalParameter"
5316: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
5317: stepName = "doc.SetGlobalParameter"
5318: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
5319: stepName = "doc.SetGlobalParameter"
5320: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
5321: stepName = "helpers.BodyVolume"
5322: volume11 = BodyVolume(doc)
5323: stepName = "doc.Models.AddBaseTab"
5324: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
5325: stepName = "helpers.CheckFeature"
5326: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
5327: stepName = "helpers.FaceAt"
5328: face12 = FaceAt(model, 0.01, 0.01, 0.002, 0, 0, 1)
5329: stepName = "doc.RefPlanes.AddParallelByDistance"
5330: plane13 = doc.RefPlanes.AddParallelByDistance(face12, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
5331: stepName = "doc.ProfileSets.Add"
5332: ps14 = doc.ProfileSets.Add()
5333: stepName = "ps14.Profiles.Add"
5334: profile15 = ps14.Profiles.Add(plane13)
5335: stepName = "profile15.Holes2d.Add"
5336: point16 = profile15.Holes2d.Add(Coordinate(profile15, 0.01, 0.01, 0.002, 0), Coordinate(profile15, 0.01, 0.01, 0.002, 1))
5337: stepName = "profile15.End"
5338: validation17 = profile15.[End](1)
5339: If CInt(validation17) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation17))
5340: stepName = "profile15.Visible"
5341: profile15.Visible = False
5342: stepName = "doc.HoleDataCollection.Add"
5343: holedata18 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.006, 0.0, 0.0, 0.0, 0.0, 0)
5344: stepName = "helpers.BodyVolume"
5345: volume20 = BodyVolume(doc)
5346: stepName = "model.Holes.AddThroughAll"
5347: hole19 = model.Holes.AddThroughAll(profile15, 1, holedata18)
5348: stepName = "helpers.CheckFeature"
5349: CheckFeature(doc, hole19, volume20, "change", "model.Holes.AddThroughAll", False)
5350: stepName = "helpers.BasePlane"
5351: plane21 = BasePlane(doc, "XY")
5352: stepName = "helpers.BodyVolume"
5353: volume23 = BodyVolume(doc)
5354: stepName = "model.Patterns.AddByRectangular"
5355: array85 = TypedArray("Hole", New Object() {hole19})
5356: pattern22 = model.Patterns.AddByRectangular(1, array85, plane21, 3, 1, 0.015, 0.015, 0, ApiConstant("PatternOffsetTypeConstants", "sePatternFixedOffset"), 0)
5357: stepName = "helpers.CheckFeature"
5358: CheckFeature(doc, pattern22, volume23, "change", "model.Patterns.AddByRectangular", False)
            Case "S13c"
5360: stepName = "helpers.BasePlane"
5361: plane1 = BasePlane(doc, "XY")
5362: stepName = "doc.ProfileSets.Add"
5363: ps2 = doc.ProfileSets.Add()
5364: stepName = "ps2.Profiles.Add"
5365: profile3 = ps2.Profiles.Add(plane1)
5366: stepName = "profile3.Lines2d.AddBy2Points"
5367: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
5368: stepName = "profile3.Lines2d.AddBy2Points"
5369: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
5370: stepName = "profile3.Lines2d.AddBy2Points"
5371: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
5372: stepName = "profile3.Lines2d.AddBy2Points"
5373: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
5374: stepName = "profile3.Relations2d.AddKeypoint"
5375: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
5376: stepName = "profile3.Relations2d.AddKeypoint"
5377: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
5378: stepName = "profile3.Relations2d.AddKeypoint"
5379: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
5380: stepName = "profile3.Relations2d.AddKeypoint"
5381: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
5382: stepName = "profile3.Relations2d.AddFix"
5383: profile3.Relations2d.AddFix(line4)
5384: stepName = "profile3.Relations2d.AddFix"
5385: profile3.Relations2d.AddFix(line6)
5386: stepName = "profile3.Dimensions.Constraint"
5387: profile3.Dimensions.Constraint = False
5388: stepName = "profile3.Dimensions.AddLength"
5389: dimension8 = profile3.Dimensions.AddLength(line4)
5390: stepName = "profile3.Dimensions.AddLength"
5391: dimension9 = profile3.Dimensions.AddLength(line5)
5392: stepName = "profile3.End"
5393: validation10 = profile3.[End](12)
5394: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
5395: stepName = "profile3.Visible"
5396: profile3.Visible = False
5397: stepName = "doc.SetGlobalParameter"
5398: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
5399: stepName = "doc.SetGlobalParameter"
5400: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
5401: stepName = "doc.SetGlobalParameter"
5402: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
5403: stepName = "helpers.BodyVolume"
5404: volume11 = BodyVolume(doc)
5405: stepName = "doc.Models.AddBaseTab"
5406: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
5407: stepName = "helpers.CheckFeature"
5408: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
5409: stepName = "helpers.FaceAt"
5410: face12 = FaceAt(model, 0.01, 0.01, 0.002, 0, 0, 1)
5411: stepName = "doc.RefPlanes.AddParallelByDistance"
5412: plane13 = doc.RefPlanes.AddParallelByDistance(face12, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
5413: stepName = "doc.ProfileSets.Add"
5414: ps14 = doc.ProfileSets.Add()
5415: stepName = "ps14.Profiles.Add"
5416: profile15 = ps14.Profiles.Add(plane13)
5417: stepName = "profile15.Holes2d.Add"
5418: point16 = profile15.Holes2d.Add(Coordinate(profile15, 0.01, 0.01, 0.002, 0), Coordinate(profile15, 0.01, 0.01, 0.002, 1))
5419: stepName = "profile15.End"
5420: validation17 = profile15.[End](1)
5421: If CInt(validation17) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation17))
5422: stepName = "profile15.Visible"
5423: profile15.Visible = False
5424: stepName = "doc.HoleDataCollection.Add"
5425: holedata18 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.006, 0.0, 0.0, 0.0, 0.0, 0)
5426: stepName = "helpers.BodyVolume"
5427: volume20 = BodyVolume(doc)
5428: stepName = "model.Holes.AddThroughAll"
5429: hole19 = model.Holes.AddThroughAll(profile15, 1, holedata18)
5430: stepName = "helpers.CheckFeature"
5431: CheckFeature(doc, hole19, volume20, "change", "model.Holes.AddThroughAll", False)
5432: stepName = "helpers.BasePlane"
5433: plane21 = BasePlane(doc, "XY")
5434: stepName = "helpers.BodyVolume"
5435: volume23 = BodyVolume(doc)
5436: stepName = "model.Patterns.AddByRectangular"
5437: array86 = TypedArray("Hole", New Object() {hole19})
5438: pattern22 = model.Patterns.AddByRectangular(1, array86, plane21, 3, 1, 0.015, 0.015, 0, ApiConstant("PatternOffsetTypeConstants", "sePatternFixedOffset"), 0)
5439: stepName = "helpers.CheckFeature"
5440: CheckFeature(doc, pattern22, volume23, "change", "model.Patterns.AddByRectangular", False)
5441: stepName = "helpers.BasePlane"
5442: plane24 = BasePlane(doc, "YZ")
5443: stepName = "doc.RefPlanes.AddParallelByDistance"
5444: plane25 = doc.RefPlanes.AddParallelByDistance(plane24, 0.05, PlaneSide(plane24, 0, 2))
5445: stepName = "helpers.BasePlane"
5446: plane26 = BasePlane(doc, "YZ")
5447: stepName = "doc.RefPlanes.AddParallelByDistance"
5448: plane27 = doc.RefPlanes.AddParallelByDistance(plane26, 0.05, PlaneSide(plane26, 0, 2))
5449: stepName = "helpers.BodyVolume"
5450: volume29 = BodyVolume(doc)
5451: stepName = "model.MirrorCopies.Add"
5452: array87 = TypedArray("Object", New Object() {hole19, pattern22})
5453: mirror28 = model.MirrorCopies.Add(plane27, 2, array87)
5454: stepName = "helpers.CheckFeature"
5455: CheckFeature(doc, mirror28, volume29, "change", "model.MirrorCopies.Add", False)
            Case "S13d"
5457: stepName = "helpers.BasePlane"
5458: plane1 = BasePlane(doc, "XY")
5459: stepName = "doc.ProfileSets.Add"
5460: ps2 = doc.ProfileSets.Add()
5461: stepName = "ps2.Profiles.Add"
5462: profile3 = ps2.Profiles.Add(plane1)
5463: stepName = "profile3.Lines2d.AddBy2Points"
5464: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
5465: stepName = "profile3.Lines2d.AddBy2Points"
5466: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
5467: stepName = "profile3.Lines2d.AddBy2Points"
5468: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
5469: stepName = "profile3.Lines2d.AddBy2Points"
5470: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
5471: stepName = "profile3.Relations2d.AddKeypoint"
5472: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
5473: stepName = "profile3.Relations2d.AddKeypoint"
5474: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
5475: stepName = "profile3.Relations2d.AddKeypoint"
5476: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
5477: stepName = "profile3.Relations2d.AddKeypoint"
5478: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
5479: stepName = "profile3.Relations2d.AddFix"
5480: profile3.Relations2d.AddFix(line4)
5481: stepName = "profile3.Relations2d.AddFix"
5482: profile3.Relations2d.AddFix(line6)
5483: stepName = "profile3.Dimensions.Constraint"
5484: profile3.Dimensions.Constraint = False
5485: stepName = "profile3.Dimensions.AddLength"
5486: dimension8 = profile3.Dimensions.AddLength(line4)
5487: stepName = "profile3.Dimensions.AddLength"
5488: dimension9 = profile3.Dimensions.AddLength(line5)
5489: stepName = "profile3.End"
5490: validation10 = profile3.[End](12)
5491: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
5492: stepName = "profile3.Visible"
5493: profile3.Visible = False
5494: stepName = "doc.SetGlobalParameter"
5495: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
5496: stepName = "doc.SetGlobalParameter"
5497: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
5498: stepName = "doc.SetGlobalParameter"
5499: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
5500: stepName = "helpers.BodyVolume"
5501: volume11 = BodyVolume(doc)
5502: stepName = "doc.Models.AddBaseTab"
5503: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
5504: stepName = "helpers.CheckFeature"
5505: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
5506: stepName = "helpers.FaceAt"
5507: face12 = FaceAt(model, 0.01, 0.01, 0.002, 0, 0, 1)
5508: stepName = "doc.RefPlanes.AddParallelByDistance"
5509: plane13 = doc.RefPlanes.AddParallelByDistance(face12, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
5510: stepName = "doc.ProfileSets.Add"
5511: ps14 = doc.ProfileSets.Add()
5512: stepName = "ps14.Profiles.Add"
5513: profile15 = ps14.Profiles.Add(plane13)
5514: stepName = "profile15.Holes2d.Add"
5515: point16 = profile15.Holes2d.Add(Coordinate(profile15, 0.01, 0.01, 0.002, 0), Coordinate(profile15, 0.01, 0.01, 0.002, 1))
5516: stepName = "profile15.End"
5517: validation17 = profile15.[End](1)
5518: If CInt(validation17) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation17))
5519: stepName = "profile15.Visible"
5520: profile15.Visible = False
5521: stepName = "doc.HoleDataCollection.Add"
5522: holedata18 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.006, 0.0, 0.0, 0.0, 0.0, 0)
5523: stepName = "helpers.BodyVolume"
5524: volume20 = BodyVolume(doc)
5525: stepName = "model.Holes.AddThroughAll"
5526: hole19 = model.Holes.AddThroughAll(profile15, 1, holedata18)
5527: stepName = "helpers.CheckFeature"
5528: CheckFeature(doc, hole19, volume20, "change", "model.Holes.AddThroughAll", False)
5529: stepName = "helpers.BasePlane"
5530: plane21 = BasePlane(doc, "XY")
5531: stepName = "helpers.BodyVolume"
5532: volume23 = BodyVolume(doc)
5533: stepName = "model.Patterns.AddByRectangular"
5534: array88 = TypedArray("Hole", New Object() {hole19})
5535: pattern22 = model.Patterns.AddByRectangular(1, array88, plane21, 3, 1, 0.015, 0.015, 0, ApiConstant("PatternOffsetTypeConstants", "sePatternFixedOffset"), 0)
5536: stepName = "helpers.CheckFeature"
5537: CheckFeature(doc, pattern22, volume23, "change", "model.Patterns.AddByRectangular", False)
5538: stepName = "helpers.BasePlane"
5539: plane24 = BasePlane(doc, "YZ")
5540: stepName = "doc.RefPlanes.AddParallelByDistance"
5541: plane25 = doc.RefPlanes.AddParallelByDistance(plane24, 0.05, PlaneSide(plane24, 0, 2))
5542: stepName = "helpers.BasePlane"
5543: plane26 = BasePlane(doc, "YZ")
5544: stepName = "doc.RefPlanes.AddParallelByDistance"
5545: plane27 = doc.RefPlanes.AddParallelByDistance(plane26, 0.05, PlaneSide(plane26, 0, 2))
5546: stepName = "helpers.BodyVolume"
5547: volume29 = BodyVolume(doc)
5548: stepName = "model.MirrorCopies.Add"
5549: array89 = TypedArray("Object", New Object() {hole19, pattern22})
5550: mirror28 = model.MirrorCopies.Add(plane27, 2, array89)
5551: stepName = "helpers.CheckFeature"
5552: CheckFeature(doc, mirror28, volume29, "change", "model.MirrorCopies.Add", False)
5553: stepName = "helpers.MakeFlatPattern"
5554: MakeFlatPattern(doc, model)
            Case "A01a"
5556: stepName = "helpers.Dependency"
5557: filename1 = Dependency("P01a")
5558: stepName = "doc.Occurrences.AddByFilename"
5559: occurrence2 = doc.Occurrences.AddByFilename(filename1)
5560: stepName = "helpers.ClearInitialRelations"
5561: ClearInitialRelations(occurrence2)
5562: stepName = "occurrence2.PutTransform"
5563: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
5564: stepName = "doc.Relations3d.AddGround"
5565: ground3 = doc.Relations3d.AddGround(occurrence2)
5566: stepName = "helpers.Dependency"
5567: filename4 = Dependency("P02a")
5568: stepName = "doc.Occurrences.AddByFilename"
5569: occurrence5 = doc.Occurrences.AddByFilename(filename4)
5570: stepName = "helpers.ClearInitialRelations"
5571: ClearInitialRelations(occurrence5)
5572: stepName = "occurrence5.PutTransform"
5573: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
5574: stepName = "helpers.CheckAssembly"
5575: CheckAssembly(doc, 2, 1, 0)
            Case "A01b"
5577: stepName = "helpers.Dependency"
5578: filename1 = Dependency("P01a")
5579: stepName = "doc.Occurrences.AddByFilename"
5580: occurrence2 = doc.Occurrences.AddByFilename(filename1)
5581: stepName = "helpers.ClearInitialRelations"
5582: ClearInitialRelations(occurrence2)
5583: stepName = "occurrence2.PutTransform"
5584: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
5585: stepName = "doc.Relations3d.AddGround"
5586: ground3 = doc.Relations3d.AddGround(occurrence2)
5587: stepName = "helpers.Dependency"
5588: filename4 = Dependency("P02a")
5589: stepName = "doc.Occurrences.AddByFilename"
5590: occurrence5 = doc.Occurrences.AddByFilename(filename4)
5591: stepName = "helpers.ClearInitialRelations"
5592: ClearInitialRelations(occurrence5)
5593: stepName = "occurrence5.PutTransform"
5594: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
5595: stepName = "ground3.Delete"
5596: ground3.Delete()
5597: stepName = "helpers.CheckAssembly"
5598: CheckAssembly(doc, 2, 0, 0)
            Case "A01c"
5600: stepName = "helpers.Dependency"
5601: filename1 = Dependency("P01a")
5602: stepName = "doc.Occurrences.AddByFilename"
5603: occurrence2 = doc.Occurrences.AddByFilename(filename1)
5604: stepName = "helpers.ClearInitialRelations"
5605: ClearInitialRelations(occurrence2)
5606: stepName = "occurrence2.PutTransform"
5607: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
5608: stepName = "doc.Relations3d.AddGround"
5609: ground3 = doc.Relations3d.AddGround(occurrence2)
5610: stepName = "helpers.Dependency"
5611: filename4 = Dependency("P02a")
5612: stepName = "doc.Occurrences.AddByFilename"
5613: occurrence5 = doc.Occurrences.AddByFilename(filename4)
5614: stepName = "helpers.ClearInitialRelations"
5615: ClearInitialRelations(occurrence5)
5616: stepName = "occurrence5.PutTransform"
5617: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
5618: stepName = "doc.Relations3d.AddGround"
5619: ground6 = doc.Relations3d.AddGround(occurrence5)
5620: stepName = "helpers.CheckAssembly"
5621: CheckAssembly(doc, 2, 2, 0)
            Case "A01d"
5623: stepName = "helpers.Dependency"
5624: filename1 = Dependency("P01a")
5625: stepName = "doc.Occurrences.AddByFilename"
5626: occurrence2 = doc.Occurrences.AddByFilename(filename1)
5627: stepName = "helpers.ClearInitialRelations"
5628: ClearInitialRelations(occurrence2)
5629: stepName = "occurrence2.PutTransform"
5630: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
5631: stepName = "doc.Relations3d.AddGround"
5632: ground3 = doc.Relations3d.AddGround(occurrence2)
5633: stepName = "helpers.Dependency"
5634: filename4 = Dependency("P02a")
5635: stepName = "doc.Occurrences.AddByFilename"
5636: occurrence5 = doc.Occurrences.AddByFilename(filename4)
5637: stepName = "helpers.ClearInitialRelations"
5638: ClearInitialRelations(occurrence5)
5639: stepName = "occurrence5.PutTransform"
5640: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
5641: stepName = "occurrence5.Visible"
5642: occurrence5.Visible = False
5643: stepName = "helpers.CheckAssembly"
5644: CheckAssembly(doc, 2, 1, 0)
            Case "A01e"
5646: stepName = "helpers.Dependency"
5647: filename1 = Dependency("P01a")
5648: stepName = "doc.Occurrences.AddByFilename"
5649: occurrence2 = doc.Occurrences.AddByFilename(filename1)
5650: stepName = "helpers.ClearInitialRelations"
5651: ClearInitialRelations(occurrence2)
5652: stepName = "occurrence2.PutTransform"
5653: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
5654: stepName = "doc.Relations3d.AddGround"
5655: ground3 = doc.Relations3d.AddGround(occurrence2)
5656: stepName = "helpers.Dependency"
5657: filename4 = Dependency("P02a")
5658: stepName = "doc.Occurrences.AddByFilename"
5659: occurrence5 = doc.Occurrences.AddByFilename(filename4)
5660: stepName = "helpers.ClearInitialRelations"
5661: ClearInitialRelations(occurrence5)
5662: stepName = "occurrence5.PutTransform"
5663: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
5664: stepName = "helpers.SuppressOccurrence"
5665: SuppressOccurrence(occurrence5, True)
5666: stepName = "helpers.CheckAssembly"
5667: CheckAssembly(doc, 1, 1, 0)
            Case "A02a"
5669: stepName = "helpers.Dependency"
5670: filename1 = Dependency("P01a")
5671: stepName = "doc.Occurrences.AddByFilename"
5672: occurrence2 = doc.Occurrences.AddByFilename(filename1)
5673: stepName = "helpers.ClearInitialRelations"
5674: ClearInitialRelations(occurrence2)
5675: stepName = "occurrence2.PutTransform"
5676: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
5677: stepName = "doc.Relations3d.AddGround"
5678: ground3 = doc.Relations3d.AddGround(occurrence2)
5679: stepName = "helpers.Dependency"
5680: filename4 = Dependency("P02a")
5681: stepName = "doc.Occurrences.AddByFilename"
5682: occurrence5 = doc.Occurrences.AddByFilename(filename4)
5683: stepName = "helpers.ClearInitialRelations"
5684: ClearInitialRelations(occurrence5)
5685: stepName = "occurrence5.PutTransform"
5686: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
5687: stepName = "occurrence5.OccurrenceDocument.Models.Item"
5688: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
5689: stepName = "helpers.FaceAt"
5690: face7 = FaceAt(componentmodel6, 0.025, 0.0, 0.0, 0, 0, -1)
5691: stepName = "doc.CreateReference"
5692: reference8 = doc.CreateReference(occurrence5, face7)
5693: stepName = "occurrence2.OccurrenceDocument.Models.Item"
5694: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
5695: stepName = "helpers.FaceAt"
5696: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.01, 0, 0, 1)
5697: stepName = "doc.CreateReference"
5698: reference11 = doc.CreateReference(occurrence2, face10)
5699: stepName = "doc.Relations3d.AddPlanar"
5700: array90 = TypedArray("Double", New Object() {0.025, 0.0, 0.0})
5701: array91 = TypedArray("Double", New Object() {0.0, 0.0, 0.01})
5702: relation12 = doc.Relations3d.AddPlanar(reference8, reference11, False, array90, array91)
5703: stepName = "relation12.FixedOffset"
5704: relation12.FixedOffset = True
5705: stepName = "relation12.Offset"
5706: relation12.Offset = 0.0
5707: stepName = "relation12.NormalsAligned"
5708: relation12.NormalsAligned = False
5709: stepName = "helpers.CheckJoint"
5710: CheckJoint(relation12, "planar", 0.0, 0.0, False)
5711: stepName = "helpers.CheckAssembly"
5712: CheckAssembly(doc, 2, 2, 1)
            Case "A02b"
5714: stepName = "helpers.Dependency"
5715: filename1 = Dependency("P01a")
5716: stepName = "doc.Occurrences.AddByFilename"
5717: occurrence2 = doc.Occurrences.AddByFilename(filename1)
5718: stepName = "helpers.ClearInitialRelations"
5719: ClearInitialRelations(occurrence2)
5720: stepName = "occurrence2.PutTransform"
5721: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
5722: stepName = "doc.Relations3d.AddGround"
5723: ground3 = doc.Relations3d.AddGround(occurrence2)
5724: stepName = "helpers.Dependency"
5725: filename4 = Dependency("P02a")
5726: stepName = "doc.Occurrences.AddByFilename"
5727: occurrence5 = doc.Occurrences.AddByFilename(filename4)
5728: stepName = "helpers.ClearInitialRelations"
5729: ClearInitialRelations(occurrence5)
5730: stepName = "occurrence5.PutTransform"
5731: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
5732: stepName = "occurrence5.OccurrenceDocument.Models.Item"
5733: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
5734: stepName = "helpers.FaceAt"
5735: face7 = FaceAt(componentmodel6, 0.025, 0.0, 0.0, 0, 0, -1)
5736: stepName = "doc.CreateReference"
5737: reference8 = doc.CreateReference(occurrence5, face7)
5738: stepName = "occurrence2.OccurrenceDocument.Models.Item"
5739: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
5740: stepName = "helpers.FaceAt"
5741: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.01, 0, 0, 1)
5742: stepName = "doc.CreateReference"
5743: reference11 = doc.CreateReference(occurrence2, face10)
5744: stepName = "doc.Relations3d.AddPlanar"
5745: array92 = TypedArray("Double", New Object() {0.025, 0.0, 0.0})
5746: array93 = TypedArray("Double", New Object() {0.0, 0.0, 0.01})
5747: relation12 = doc.Relations3d.AddPlanar(reference8, reference11, False, array92, array93)
5748: stepName = "relation12.FixedOffset"
5749: relation12.FixedOffset = True
5750: stepName = "relation12.Offset"
5751: relation12.Offset = 0.005
5752: stepName = "relation12.NormalsAligned"
5753: relation12.NormalsAligned = False
5754: stepName = "helpers.CheckJoint"
5755: CheckJoint(relation12, "planar", 0.005, 0.0, False)
5756: stepName = "helpers.CheckAssembly"
5757: CheckAssembly(doc, 2, 2, 1)
            Case "A03a"
5759: stepName = "helpers.Dependency"
5760: filename1 = Dependency("P01a")
5761: stepName = "doc.Occurrences.AddByFilename"
5762: occurrence2 = doc.Occurrences.AddByFilename(filename1)
5763: stepName = "helpers.ClearInitialRelations"
5764: ClearInitialRelations(occurrence2)
5765: stepName = "occurrence2.PutTransform"
5766: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
5767: stepName = "doc.Relations3d.AddGround"
5768: ground3 = doc.Relations3d.AddGround(occurrence2)
5769: stepName = "helpers.Dependency"
5770: filename4 = Dependency("P02a")
5771: stepName = "doc.Occurrences.AddByFilename"
5772: occurrence5 = doc.Occurrences.AddByFilename(filename4)
5773: stepName = "helpers.ClearInitialRelations"
5774: ClearInitialRelations(occurrence5)
5775: stepName = "occurrence5.PutTransform"
5776: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
5777: stepName = "occurrence5.OccurrenceDocument.Models.Item"
5778: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
5779: stepName = "helpers.FaceAt"
5780: face7 = FaceAt(componentmodel6, 0.025, 0.0, 0.0, 0, 0, -1)
5781: stepName = "doc.CreateReference"
5782: reference8 = doc.CreateReference(occurrence5, face7)
5783: stepName = "occurrence2.OccurrenceDocument.Models.Item"
5784: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
5785: stepName = "helpers.FaceAt"
5786: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.0, 0, 0, -1)
5787: stepName = "doc.CreateReference"
5788: reference11 = doc.CreateReference(occurrence2, face10)
5789: stepName = "doc.Relations3d.AddPlanar"
5790: array94 = TypedArray("Double", New Object() {0.025, 0.0, 0.0})
5791: array95 = TypedArray("Double", New Object() {0.0, 0.0, 0.0})
5792: relation12 = doc.Relations3d.AddPlanar(reference8, reference11, True, array94, array95)
5793: stepName = "relation12.FixedOffset"
5794: relation12.FixedOffset = True
5795: stepName = "relation12.Offset"
5796: relation12.Offset = 0.0
5797: stepName = "relation12.NormalsAligned"
5798: relation12.NormalsAligned = True
5799: stepName = "helpers.CheckJoint"
5800: CheckJoint(relation12, "planar", 0.0, 0.0, True)
5801: stepName = "helpers.CheckAssembly"
5802: CheckAssembly(doc, 2, 2, 1)
            Case "A03b"
5804: stepName = "helpers.Dependency"
5805: filename1 = Dependency("P01a")
5806: stepName = "doc.Occurrences.AddByFilename"
5807: occurrence2 = doc.Occurrences.AddByFilename(filename1)
5808: stepName = "helpers.ClearInitialRelations"
5809: ClearInitialRelations(occurrence2)
5810: stepName = "occurrence2.PutTransform"
5811: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
5812: stepName = "doc.Relations3d.AddGround"
5813: ground3 = doc.Relations3d.AddGround(occurrence2)
5814: stepName = "helpers.Dependency"
5815: filename4 = Dependency("P02a")
5816: stepName = "doc.Occurrences.AddByFilename"
5817: occurrence5 = doc.Occurrences.AddByFilename(filename4)
5818: stepName = "helpers.ClearInitialRelations"
5819: ClearInitialRelations(occurrence5)
5820: stepName = "occurrence5.PutTransform"
5821: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
5822: stepName = "occurrence5.OccurrenceDocument.Models.Item"
5823: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
5824: stepName = "helpers.FaceAt"
5825: face7 = FaceAt(componentmodel6, 0.025, 0.0, 0.0, 0, 0, -1)
5826: stepName = "doc.CreateReference"
5827: reference8 = doc.CreateReference(occurrence5, face7)
5828: stepName = "occurrence2.OccurrenceDocument.Models.Item"
5829: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
5830: stepName = "helpers.FaceAt"
5831: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.0, 0, 0, -1)
5832: stepName = "doc.CreateReference"
5833: reference11 = doc.CreateReference(occurrence2, face10)
5834: stepName = "doc.Relations3d.AddPlanar"
5835: array96 = TypedArray("Double", New Object() {0.025, 0.0, 0.0})
5836: array97 = TypedArray("Double", New Object() {0.0, 0.0, 0.0})
5837: relation12 = doc.Relations3d.AddPlanar(reference8, reference11, True, array96, array97)
5838: stepName = "relation12.FixedOffset"
5839: relation12.FixedOffset = True
5840: stepName = "relation12.Offset"
5841: relation12.Offset = 0.005
5842: stepName = "relation12.NormalsAligned"
5843: relation12.NormalsAligned = True
5844: stepName = "helpers.CheckJoint"
5845: CheckJoint(relation12, "planar", 0.005, 0.0, True)
5846: stepName = "helpers.CheckAssembly"
5847: CheckAssembly(doc, 2, 2, 1)
            Case "A04a"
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
5867: stepName = "occurrence2.OccurrenceDocument.Models.Item"
5868: componentmodel6 = occurrence2.OccurrenceDocument.Models.Item(1)
5869: stepName = "helpers.FaceAt"
5870: face7 = FaceAt(componentmodel6, 0.0, 0.0, 0.01, 0, 0, 1)
5871: stepName = "doc.CreateReference"
5872: reference8 = doc.CreateReference(occurrence2, face7)
5873: stepName = "occurrence5.OccurrenceDocument.Models.Item"
5874: componentmodel9 = occurrence5.OccurrenceDocument.Models.Item(1)
5875: stepName = "helpers.FaceAt"
5876: face10 = FaceAt(componentmodel9, 0.025, 0.0, 0.04, 0, 0, 1)
5877: stepName = "doc.CreateReference"
5878: reference11 = doc.CreateReference(occurrence5, face10)
5879: stepName = "doc.Relations3d.AddAngular"
5880: relation12 = doc.Relations3d.AddAngular(reference8, reference11, False, False, occurrence2, occurrence5, 0.5235987755982988, True, True, True)
5881: stepName = "helpers.CheckJoint"
5882: CheckJoint(relation12, "angular", 0.0, 0.5235987755982988, False)
5883: stepName = "helpers.CheckAssembly"
5884: CheckAssembly(doc, 2, 2, 1)
            Case "A04b"
5886: stepName = "helpers.Dependency"
5887: filename1 = Dependency("P01a")
5888: stepName = "doc.Occurrences.AddByFilename"
5889: occurrence2 = doc.Occurrences.AddByFilename(filename1)
5890: stepName = "helpers.ClearInitialRelations"
5891: ClearInitialRelations(occurrence2)
5892: stepName = "occurrence2.PutTransform"
5893: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
5894: stepName = "doc.Relations3d.AddGround"
5895: ground3 = doc.Relations3d.AddGround(occurrence2)
5896: stepName = "helpers.Dependency"
5897: filename4 = Dependency("P02a")
5898: stepName = "doc.Occurrences.AddByFilename"
5899: occurrence5 = doc.Occurrences.AddByFilename(filename4)
5900: stepName = "helpers.ClearInitialRelations"
5901: ClearInitialRelations(occurrence5)
5902: stepName = "occurrence5.PutTransform"
5903: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
5904: stepName = "occurrence2.OccurrenceDocument.Models.Item"
5905: componentmodel6 = occurrence2.OccurrenceDocument.Models.Item(1)
5906: stepName = "helpers.FaceAt"
5907: face7 = FaceAt(componentmodel6, 0.0, 0.0, 0.01, 0, 0, 1)
5908: stepName = "doc.CreateReference"
5909: reference8 = doc.CreateReference(occurrence2, face7)
5910: stepName = "occurrence5.OccurrenceDocument.Models.Item"
5911: componentmodel9 = occurrence5.OccurrenceDocument.Models.Item(1)
5912: stepName = "helpers.FaceAt"
5913: face10 = FaceAt(componentmodel9, 0.025, 0.0, 0.04, 0, 0, 1)
5914: stepName = "doc.CreateReference"
5915: reference11 = doc.CreateReference(occurrence5, face10)
5916: stepName = "doc.Relations3d.AddAngular"
5917: relation12 = doc.Relations3d.AddAngular(reference8, reference11, False, False, occurrence2, occurrence5, 0.7853981633974483, True, True, True)
5918: stepName = "helpers.CheckJoint"
5919: CheckJoint(relation12, "angular", 0.0, 0.7853981633974483, False)
5920: stepName = "helpers.CheckAssembly"
5921: CheckAssembly(doc, 2, 2, 1)
            Case "A05a"
5923: stepName = "helpers.Dependency"
5924: filename1 = Dependency("P03a")
5925: stepName = "doc.Occurrences.AddByFilename"
5926: occurrence2 = doc.Occurrences.AddByFilename(filename1)
5927: stepName = "helpers.ClearInitialRelations"
5928: ClearInitialRelations(occurrence2)
5929: stepName = "occurrence2.PutTransform"
5930: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
5931: stepName = "doc.Relations3d.AddGround"
5932: ground3 = doc.Relations3d.AddGround(occurrence2)
5933: stepName = "helpers.Dependency"
5934: filename4 = Dependency("P16a")
5935: stepName = "doc.Occurrences.AddByFilename"
5936: occurrence5 = doc.Occurrences.AddByFilename(filename4)
5937: stepName = "helpers.ClearInitialRelations"
5938: ClearInitialRelations(occurrence5)
5939: stepName = "occurrence5.PutTransform"
5940: occurrence5.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
5941: stepName = "occurrence5.OccurrenceDocument.Models.Item"
5942: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
5943: stepName = "helpers.CurvedEdgeAt"
5944: edge7 = CurvedEdgeAt(componentmodel6, 0.0025, 0.0, 0.0, 0, 1, 0)
5945: stepName = "doc.CreateReference"
5946: reference8 = doc.CreateReference(occurrence5, edge7)
5947: stepName = "occurrence2.OccurrenceDocument.Models.Item"
5948: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
5949: stepName = "helpers.CurvedEdgeAt"
5950: edge10 = CurvedEdgeAt(componentmodel9, 0.0025, 0.0, 0.01, 0, 1, 0)
5951: stepName = "doc.CreateReference"
5952: reference11 = doc.CreateReference(occurrence2, edge10)
5953: stepName = "occurrence5.OccurrenceDocument.Models.Item"
5954: componentmodel12 = occurrence5.OccurrenceDocument.Models.Item(1)
5955: stepName = "helpers.FaceAt"
5956: face13 = FaceAt(componentmodel12, 0.0025, 0.0, 0.0, 1, 0, 0)
5957: stepName = "doc.CreateReference"
5958: reference14 = doc.CreateReference(occurrence5, face13)
5959: stepName = "occurrence2.OccurrenceDocument.Models.Item"
5960: componentmodel15 = occurrence2.OccurrenceDocument.Models.Item(1)
5961: stepName = "helpers.FaceAt"
5962: face16 = FaceAt(componentmodel15, 0.0025, 0.0, 0.01, -1, 0, 0)
5963: stepName = "doc.CreateReference"
5964: reference17 = doc.CreateReference(occurrence2, face16)
5965: stepName = "doc.Relations3d.AddAxial"
5966: axial18 = doc.Relations3d.AddAxial(reference14, reference17, False)
5967: stepName = "occurrence5.OccurrenceDocument.Models.Item"
5968: componentmodel19 = occurrence5.OccurrenceDocument.Models.Item(1)
5969: stepName = "helpers.FaceAt"
5970: face20 = FaceAt(componentmodel19, 0.0025, 0.0, 0.0, 0, 0, -1)
5971: stepName = "doc.CreateReference"
5972: reference21 = doc.CreateReference(occurrence5, face20)
5973: stepName = "occurrence2.OccurrenceDocument.Models.Item"
5974: componentmodel22 = occurrence2.OccurrenceDocument.Models.Item(1)
5975: stepName = "helpers.FaceAt"
5976: face23 = FaceAt(componentmodel22, 0.0025, 0.0, 0.01, 0, 0, 1)
5977: stepName = "doc.CreateReference"
5978: reference24 = doc.CreateReference(occurrence2, face23)
5979: stepName = "doc.Relations3d.AddPlanar"
5980: array98 = TypedArray("Double", New Object() {0.0025, 0.0, 0.0})
5981: array99 = TypedArray("Double", New Object() {0.0025, 0.0, 0.01})
5982: relation25 = doc.Relations3d.AddPlanar(reference21, reference24, False, array98, array99)
5983: stepName = "relation25.FixedOffset"
5984: relation25.FixedOffset = True
5985: stepName = "relation25.Offset"
5986: relation25.Offset = 0.0
5987: stepName = "relation25.NormalsAligned"
5988: relation25.NormalsAligned = False
5989: stepName = "helpers.CheckJoint"
5990: CheckJoint(axial18, "axial", 0.0, 0.0, False)
5991: stepName = "helpers.CheckJoint"
5992: CheckJoint(relation25, "planar", 0.0, 0.0, False)
5993: stepName = "helpers.CheckAssembly"
5994: CheckAssembly(doc, 2, 3, 2)
            Case "A05b"
5996: stepName = "helpers.Dependency"
5997: filename1 = Dependency("P03a")
5998: stepName = "doc.Occurrences.AddByFilename"
5999: occurrence2 = doc.Occurrences.AddByFilename(filename1)
6000: stepName = "helpers.ClearInitialRelations"
6001: ClearInitialRelations(occurrence2)
6002: stepName = "occurrence2.PutTransform"
6003: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
6004: stepName = "doc.Relations3d.AddGround"
6005: ground3 = doc.Relations3d.AddGround(occurrence2)
6006: stepName = "helpers.Dependency"
6007: filename4 = Dependency("P16a")
6008: stepName = "doc.Occurrences.AddByFilename"
6009: occurrence5 = doc.Occurrences.AddByFilename(filename4)
6010: stepName = "helpers.ClearInitialRelations"
6011: ClearInitialRelations(occurrence5)
6012: stepName = "occurrence5.PutTransform"
6013: occurrence5.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
6014: stepName = "occurrence5.OccurrenceDocument.Models.Item"
6015: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
6016: stepName = "helpers.CurvedEdgeAt"
6017: edge7 = CurvedEdgeAt(componentmodel6, 0.0025, 0.0, 0.0, 0, 1, 0)
6018: stepName = "doc.CreateReference"
6019: reference8 = doc.CreateReference(occurrence5, edge7)
6020: stepName = "occurrence2.OccurrenceDocument.Models.Item"
6021: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
6022: stepName = "helpers.CurvedEdgeAt"
6023: edge10 = CurvedEdgeAt(componentmodel9, 0.0025, 0.0, 0.01, 0, 1, 0)
6024: stepName = "doc.CreateReference"
6025: reference11 = doc.CreateReference(occurrence2, edge10)
6026: stepName = "occurrence5.OccurrenceDocument.Models.Item"
6027: componentmodel12 = occurrence5.OccurrenceDocument.Models.Item(1)
6028: stepName = "helpers.FaceAt"
6029: face13 = FaceAt(componentmodel12, 0.0025, 0.0, 0.0, 1, 0, 0)
6030: stepName = "doc.CreateReference"
6031: reference14 = doc.CreateReference(occurrence5, face13)
6032: stepName = "occurrence2.OccurrenceDocument.Models.Item"
6033: componentmodel15 = occurrence2.OccurrenceDocument.Models.Item(1)
6034: stepName = "helpers.FaceAt"
6035: face16 = FaceAt(componentmodel15, 0.0025, 0.0, 0.01, -1, 0, 0)
6036: stepName = "doc.CreateReference"
6037: reference17 = doc.CreateReference(occurrence2, face16)
6038: stepName = "doc.Relations3d.AddAxial"
6039: axial18 = doc.Relations3d.AddAxial(reference14, reference17, False)
6040: stepName = "occurrence5.OccurrenceDocument.Models.Item"
6041: componentmodel19 = occurrence5.OccurrenceDocument.Models.Item(1)
6042: stepName = "helpers.FaceAt"
6043: face20 = FaceAt(componentmodel19, 0.0025, 0.0, 0.0, 0, 0, -1)
6044: stepName = "doc.CreateReference"
6045: reference21 = doc.CreateReference(occurrence5, face20)
6046: stepName = "occurrence2.OccurrenceDocument.Models.Item"
6047: componentmodel22 = occurrence2.OccurrenceDocument.Models.Item(1)
6048: stepName = "helpers.FaceAt"
6049: face23 = FaceAt(componentmodel22, 0.0025, 0.0, 0.01, 0, 0, 1)
6050: stepName = "doc.CreateReference"
6051: reference24 = doc.CreateReference(occurrence2, face23)
6052: stepName = "doc.Relations3d.AddPlanar"
6053: array100 = TypedArray("Double", New Object() {0.0025, 0.0, 0.0})
6054: array101 = TypedArray("Double", New Object() {0.0025, 0.0, 0.01})
6055: relation25 = doc.Relations3d.AddPlanar(reference21, reference24, False, array100, array101)
6056: stepName = "relation25.FixedOffset"
6057: relation25.FixedOffset = True
6058: stepName = "relation25.Offset"
6059: relation25.Offset = 0.002
6060: stepName = "relation25.NormalsAligned"
6061: relation25.NormalsAligned = False
6062: stepName = "helpers.CheckJoint"
6063: CheckJoint(axial18, "axial", 0.0, 0.0, False)
6064: stepName = "helpers.CheckJoint"
6065: CheckJoint(relation25, "planar", 0.002, 0.0, False)
6066: stepName = "helpers.CheckAssembly"
6067: CheckAssembly(doc, 2, 3, 2)
            Case "A06a"
6069: stepName = "helpers.Dependency"
6070: filename1 = Dependency("P01a")
6071: stepName = "doc.Occurrences.AddByFilename"
6072: occurrence2 = doc.Occurrences.AddByFilename(filename1)
6073: stepName = "helpers.ClearInitialRelations"
6074: ClearInitialRelations(occurrence2)
6075: stepName = "occurrence2.PutTransform"
6076: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
6077: stepName = "doc.Relations3d.AddGround"
6078: ground3 = doc.Relations3d.AddGround(occurrence2)
6079: stepName = "helpers.Dependency"
6080: filename4 = Dependency("P16a")
6081: stepName = "doc.Occurrences.AddByFilename"
6082: occurrence5 = doc.Occurrences.AddByFilename(filename4)
6083: stepName = "helpers.ClearInitialRelations"
6084: ClearInitialRelations(occurrence5)
6085: stepName = "occurrence5.PutTransform"
6086: occurrence5.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
6087: stepName = "occurrence5.OccurrenceDocument.Models.Item"
6088: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
6089: stepName = "helpers.FaceAt"
6090: face7 = FaceAt(componentmodel6, 0.0025, 0.0, 0.01, 1, 0, 0)
6091: stepName = "doc.CreateReference"
6092: reference8 = doc.CreateReference(occurrence5, face7)
6093: stepName = "occurrence2.OccurrenceDocument.Models.Item"
6094: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
6095: stepName = "helpers.FaceAt"
6096: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.01, 0, 0, 1)
6097: stepName = "doc.CreateReference"
6098: reference11 = doc.CreateReference(occurrence2, face10)
6099: stepName = "doc.Relations3d.AddTangent"
6100: array102 = TypedArray("Double", New Object() {0.0025, 0.0, 0.01})
6101: array103 = TypedArray("Double", New Object() {0.0, 0.0, 0.01})
6102: relation12 = doc.Relations3d.AddTangent(reference8, reference11, array102, array103, 0.0, True)
6103: stepName = "helpers.CheckJoint"
6104: CheckJoint(relation12, "tangent", 0.0, 0.0, False)
6105: stepName = "helpers.CheckAssembly"
6106: CheckAssembly(doc, 2, 2, 1)
            Case "A06b"
6108: stepName = "helpers.Dependency"
6109: filename1 = Dependency("P01a")
6110: stepName = "doc.Occurrences.AddByFilename"
6111: occurrence2 = doc.Occurrences.AddByFilename(filename1)
6112: stepName = "helpers.ClearInitialRelations"
6113: ClearInitialRelations(occurrence2)
6114: stepName = "occurrence2.PutTransform"
6115: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
6116: stepName = "doc.Relations3d.AddGround"
6117: ground3 = doc.Relations3d.AddGround(occurrence2)
6118: stepName = "helpers.Dependency"
6119: filename4 = Dependency("P16a")
6120: stepName = "doc.Occurrences.AddByFilename"
6121: occurrence5 = doc.Occurrences.AddByFilename(filename4)
6122: stepName = "helpers.ClearInitialRelations"
6123: ClearInitialRelations(occurrence5)
6124: stepName = "occurrence5.PutTransform"
6125: occurrence5.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
6126: stepName = "occurrence5.OccurrenceDocument.Models.Item"
6127: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
6128: stepName = "helpers.FaceAt"
6129: face7 = FaceAt(componentmodel6, 0.0025, 0.0, 0.01, 1, 0, 0)
6130: stepName = "doc.CreateReference"
6131: reference8 = doc.CreateReference(occurrence5, face7)
6132: stepName = "occurrence2.OccurrenceDocument.Models.Item"
6133: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
6134: stepName = "helpers.FaceAt"
6135: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.01, 0, 0, 1)
6136: stepName = "doc.CreateReference"
6137: reference11 = doc.CreateReference(occurrence2, face10)
6138: stepName = "doc.Relations3d.AddTangent"
6139: array104 = TypedArray("Double", New Object() {0.0025, 0.0, 0.01})
6140: array105 = TypedArray("Double", New Object() {0.0, 0.0, 0.01})
6141: relation12 = doc.Relations3d.AddTangent(reference8, reference11, array104, array105, 0.0, False)
6142: stepName = "helpers.CheckJoint"
6143: CheckJoint(relation12, "tangent", 0.0, 0.0, False)
6144: stepName = "helpers.CheckAssembly"
6145: CheckAssembly(doc, 2, 2, 1)
            Case "A07a"
6147: stepName = "helpers.Dependency"
6148: filename1 = Dependency("P01a")
6149: stepName = "doc.Occurrences.AddByFilename"
6150: occurrence2 = doc.Occurrences.AddByFilename(filename1)
6151: stepName = "helpers.ClearInitialRelations"
6152: ClearInitialRelations(occurrence2)
6153: stepName = "occurrence2.PutTransform"
6154: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
6155: stepName = "doc.Relations3d.AddGround"
6156: ground3 = doc.Relations3d.AddGround(occurrence2)
6157: stepName = "helpers.Dependency"
6158: filename4 = Dependency("P02a")
6159: stepName = "doc.Occurrences.AddByFilename"
6160: occurrence5 = doc.Occurrences.AddByFilename(filename4)
6161: stepName = "helpers.ClearInitialRelations"
6162: ClearInitialRelations(occurrence5)
6163: stepName = "occurrence5.PutTransform"
6164: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
6165: stepName = "helpers.CheckAssembly"
6166: CheckAssembly(doc, 2, 1, 0)
            Case "A07b"
6168: stepName = "helpers.Dependency"
6169: filename1 = Dependency("P01a")
6170: stepName = "doc.Occurrences.AddByFilename"
6171: occurrence2 = doc.Occurrences.AddByFilename(filename1)
6172: stepName = "helpers.ClearInitialRelations"
6173: ClearInitialRelations(occurrence2)
6174: stepName = "occurrence2.PutTransform"
6175: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
6176: stepName = "doc.Relations3d.AddGround"
6177: ground3 = doc.Relations3d.AddGround(occurrence2)
6178: stepName = "helpers.Dependency"
6179: filename4 = Dependency("P02a")
6180: stepName = "doc.Occurrences.AddByFilename"
6181: occurrence5 = doc.Occurrences.AddByFilename(filename4)
6182: stepName = "helpers.ClearInitialRelations"
6183: ClearInitialRelations(occurrence5)
6184: stepName = "occurrence5.PutTransform"
6185: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
6186: stepName = "helpers.CheckAssembly"
6187: CheckAssembly(doc, 2, 1, 0)
            Case "A08a"
6189: stepName = "helpers.Dependency"
6190: filename1 = Dependency("P01a")
6191: stepName = "doc.Occurrences.AddByFilename"
6192: occurrence2 = doc.Occurrences.AddByFilename(filename1)
6193: stepName = "helpers.ClearInitialRelations"
6194: ClearInitialRelations(occurrence2)
6195: stepName = "occurrence2.PutTransform"
6196: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
6197: stepName = "doc.Relations3d.AddGround"
6198: ground3 = doc.Relations3d.AddGround(occurrence2)
6199: stepName = "helpers.Dependency"
6200: filename4 = Dependency("P02a")
6201: stepName = "doc.Occurrences.AddByFilename"
6202: occurrence5 = doc.Occurrences.AddByFilename(filename4)
6203: stepName = "helpers.ClearInitialRelations"
6204: ClearInitialRelations(occurrence5)
6205: stepName = "occurrence5.PutTransform"
6206: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
6207: stepName = "helpers.AssemblyState"
6208: array106 = TypedArray("Occurrence", New Object() {occurrence5})
6209: AssemblyState(doc, array106, "second", "master", True)
6210: stepName = "helpers.CheckAssembly"
6211: CheckAssembly(doc, 2, 1, 0)
            Case "A08b"
6213: stepName = "helpers.Dependency"
6214: filename1 = Dependency("P01a")
6215: stepName = "doc.Occurrences.AddByFilename"
6216: occurrence2 = doc.Occurrences.AddByFilename(filename1)
6217: stepName = "helpers.ClearInitialRelations"
6218: ClearInitialRelations(occurrence2)
6219: stepName = "occurrence2.PutTransform"
6220: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
6221: stepName = "doc.Relations3d.AddGround"
6222: ground3 = doc.Relations3d.AddGround(occurrence2)
6223: stepName = "helpers.Dependency"
6224: filename4 = Dependency("P02a")
6225: stepName = "doc.Occurrences.AddByFilename"
6226: occurrence5 = doc.Occurrences.AddByFilename(filename4)
6227: stepName = "helpers.ClearInitialRelations"
6228: ClearInitialRelations(occurrence5)
6229: stepName = "occurrence5.PutTransform"
6230: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
6231: stepName = "helpers.AssemblyState"
6232: array107 = TypedArray("Occurrence", New Object() {occurrence5})
6233: AssemblyState(doc, array107, "second", "second", True)
6234: stepName = "helpers.CheckAssembly"
6235: CheckAssembly(doc, 1, 1, 0)
            Case "A09a"
6237: stepName = "helpers.Dependency"
6238: filename1 = Dependency("P01a")
6239: stepName = "doc.Occurrences.AddByFilename"
6240: occurrence2 = doc.Occurrences.AddByFilename(filename1)
6241: stepName = "helpers.ClearInitialRelations"
6242: ClearInitialRelations(occurrence2)
6243: stepName = "occurrence2.PutTransform"
6244: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
6245: stepName = "doc.Relations3d.AddGround"
6246: ground3 = doc.Relations3d.AddGround(occurrence2)
6247: stepName = "helpers.Dependency"
6248: filename4 = Dependency("P02a")
6249: stepName = "doc.Occurrences.AddByFilename"
6250: occurrence5 = doc.Occurrences.AddByFilename(filename4)
6251: stepName = "helpers.ClearInitialRelations"
6252: ClearInitialRelations(occurrence5)
6253: stepName = "occurrence5.PutTransform"
6254: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
6255: stepName = "helpers.AssemblyState"
6256: array108 = TypedArray("Occurrence", New Object() {occurrence5})
6257: AssemblyState(doc, array108, "View1", "Default", False)
6258: stepName = "helpers.CheckAssembly"
6259: CheckAssembly(doc, 2, 1, 0)
            Case "A09b"
6261: stepName = "helpers.Dependency"
6262: filename1 = Dependency("P01a")
6263: stepName = "doc.Occurrences.AddByFilename"
6264: occurrence2 = doc.Occurrences.AddByFilename(filename1)
6265: stepName = "helpers.ClearInitialRelations"
6266: ClearInitialRelations(occurrence2)
6267: stepName = "occurrence2.PutTransform"
6268: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
6269: stepName = "doc.Relations3d.AddGround"
6270: ground3 = doc.Relations3d.AddGround(occurrence2)
6271: stepName = "helpers.Dependency"
6272: filename4 = Dependency("P02a")
6273: stepName = "doc.Occurrences.AddByFilename"
6274: occurrence5 = doc.Occurrences.AddByFilename(filename4)
6275: stepName = "helpers.ClearInitialRelations"
6276: ClearInitialRelations(occurrence5)
6277: stepName = "occurrence5.PutTransform"
6278: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
6279: stepName = "helpers.AssemblyState"
6280: array109 = TypedArray("Occurrence", New Object() {occurrence5})
6281: AssemblyState(doc, array109, "View1", "View1", False)
6282: stepName = "helpers.CheckAssembly"
6283: CheckAssembly(doc, 2, 1, 0)
            Case "A10a"
6285: stepName = "helpers.Dependency"
6286: filename1 = Dependency("P01a")
6287: stepName = "doc.Occurrences.AddByFilename"
6288: occurrence2 = doc.Occurrences.AddByFilename(filename1)
6289: stepName = "helpers.ClearInitialRelations"
6290: ClearInitialRelations(occurrence2)
6291: stepName = "occurrence2.PutTransform"
6292: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
6293: stepName = "doc.Relations3d.AddGround"
6294: ground3 = doc.Relations3d.AddGround(occurrence2)
6295: stepName = "helpers.Dependency"
6296: filename4 = Dependency("P02a")
6297: stepName = "doc.Occurrences.AddByFilename"
6298: occurrence5 = doc.Occurrences.AddByFilename(filename4)
6299: stepName = "helpers.ClearInitialRelations"
6300: ClearInitialRelations(occurrence5)
6301: stepName = "occurrence5.PutTransform"
6302: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
6303: stepName = "helpers.ApplyAppearance"
6304: ApplyAppearance(doc, occurrence2, "blue", "occurrence")
6305: stepName = "helpers.CheckAssembly"
6306: CheckAssembly(doc, 2, 1, 0)
            Case "A10b"
6308: stepName = "helpers.Dependency"
6309: filename1 = Dependency("P01a")
6310: stepName = "doc.Occurrences.AddByFilename"
6311: occurrence2 = doc.Occurrences.AddByFilename(filename1)
6312: stepName = "helpers.ClearInitialRelations"
6313: ClearInitialRelations(occurrence2)
6314: stepName = "occurrence2.PutTransform"
6315: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
6316: stepName = "doc.Relations3d.AddGround"
6317: ground3 = doc.Relations3d.AddGround(occurrence2)
6318: stepName = "helpers.Dependency"
6319: filename4 = Dependency("P02a")
6320: stepName = "doc.Occurrences.AddByFilename"
6321: occurrence5 = doc.Occurrences.AddByFilename(filename4)
6322: stepName = "helpers.ClearInitialRelations"
6323: ClearInitialRelations(occurrence5)
6324: stepName = "occurrence5.PutTransform"
6325: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
6326: stepName = "helpers.ApplyAppearance"
6327: ApplyAppearance(doc, occurrence2, "green", "occurrence")
6328: stepName = "helpers.CheckAssembly"
6329: CheckAssembly(doc, 2, 1, 0)
            Case Else
6331: Throw New Exception("No emitted design: " & id)
        End Select
        Catch ex As Exception
6334: If flangeDiagnosticText <> "" Then LogMessage(id & ": " & flangeDiagnosticText)
6335: If Not ex.Data.Contains("FixtureLine") Then ex.Data("FixtureLine") = Erl()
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
6346: Return ConvertLibrary(DirectCast(library, System.Runtime.InteropServices.ComTypes.ITypeLib))
    End Function
    Public Shared Function ConvertLibrary(ByVal library As System.Runtime.InteropServices.ComTypes.ITypeLib) As System.Reflection.Assembly
6349: Dim name As String = System.Runtime.InteropServices.Marshal.GetTypeLibName(library)
6350: If Cache.ContainsKey(name) Then Return Cache(name)
6351: Dim converter As New System.Runtime.InteropServices.TypeLibConverter()
6352: Dim result As System.Reflection.Assembly = converter.ConvertTypeLibToAssembly(library, "Interop." & name & ".dll", System.Runtime.InteropServices.TypeLibImporterFlags.None, New InteropSink(), Nothing, Nothing, "Interop." & name, Nothing)
        Cache.Add(name, result)
6354: Return result
    End Function
End Class

'@
Add-Type -TypeDefinition $source -Language VisualBasic -ReferencedAssemblies 'System.dll','System.Core.dll','Microsoft.VisualBasic.dll','System.Web.Extensions.dll'
$designs = @'
[{"id":"P01a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":6000,"bbox":[[-10,-15,0],[10,15,10]]}},{"id":"P01b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":7200,"bbox":[[-10,-15,0],[10,15,12]]}},{"id":"P02a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":62831.85,"bbox":[[-30,-30,0],[30,30,40]]}},{"id":"P02b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":47123.89,"bbox":[[null,null,0],[null,null,40]],"hints":[{"bbox":[[null,null,-40],[null,null,0]],"text":"It sits below the XY plane (upside down). Fig. 2 shows how to keep it above."}]}},{"id":"P03a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":5803.65,"bbox":[[-10,-15,0],[10,15,10]]}},{"id":"P03b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":5671.7,"bbox":[[-10,-15,0],[10,15,10]]}},{"id":"P04a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":5991.42,"bbox":[[-10,-15,0],[10,15,10]]}},{"id":"P04b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":5980.69,"bbox":[[-10,-15,0],[10,15,10]]}},{"id":"P04c","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":5982.83,"bbox":[[-10,-15,0],[10,15,10]],"hints":[{"volume":5961.36,"text":"Both edges look like R3, so it was probably made from P04b. Open P04a (R2), add the second edge to the same fillet, and Save As P04c."}]}},{"id":"P04d","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":null,"bbox":[[-10,-15,0],[10,15,10]],"manual":"How the radius changes between the two ends is up to the app, so we compare the volume by hand (about 5990.7 mm\u00b3 if the radius grows evenly from R1 at the bottom to R3 at the top)."}},{"id":"P04e","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":null,"bbox":[[-10,-15,0],[10,15,10]],"manual":"By symmetry, the evenly varying fillet has the same volume as P04d (about 5990.7 mm\u00b3), so we compare the volume by hand."}},{"id":"P05a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":5990,"bbox":[[-10,-15,0],[10,15,10]]}},{"id":"P05b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":5977.5,"bbox":[[-10,-15,0],[10,15,10]]}},{"id":"P05c","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":5980,"bbox":[[-10,-15,0],[10,15,10]],"hints":[{"volume":5960,"text":"Both distances look like 2. Distance 1 is 1, Distance 2 is 2."}]}},{"id":"P05d","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":5980,"bbox":[[-10,-15,0],[10,15,10]],"manual":"Flip swaps the 1 and the 2 between the faces, so its numbers match your P05c on purpose; we check by hand that the 2 is on the other face. P05d must not be the same as P05c.","hints":[{"volume":5960,"text":"Both distances look like 2. Distance 1 is 1, Distance 2 is 2."}]}},{"id":"P05e","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":5976.91,"bbox":[[-10,-15,0],[10,15,10]],"hints":[{"volume":5930.72,"text":"The cut is 2 \u00d7 3.46, not 2 \u00d7 1.15: the angle looks like 60\u00b0, or it was measured from the other face. Check the Angle is 30; if it is, write on the card that the app measured it from the other face."},{"volume":5960,"text":"Both sides of the cut look like 2: the angle may still be 45\u00b0. Set the Angle to 30."}]}},{"id":"P05f","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":5976.91,"bbox":[[-10,-15,0],[10,15,10]],"manual":"Flip moves the 2 to the other face, so its numbers match your P05e on purpose; we check by hand that the 2 runs along the other face. P05f must not be the same as P05e.","hints":[{"volume":5930.72,"text":"The cut is 2 \u00d7 3.46, not 2 \u00d7 1.15: the angle looks like 60\u00b0, or it was measured from the other face. Check the Angle is 30; if it is, write on the card that the app measured it from the other face."},{"volume":5960,"text":"Both sides of the cut look like 2: the angle may still be 45\u00b0. Set the Angle to 30."}]}},{"id":"P06a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":2098.5,"bbox":[[-10,-15,0],[10,15,10]]}},{"id":"P06b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":2672,"bbox":[[-10,-15,0],[10,15,10]]}},{"id":"P07a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":11623.01,"bbox":[[0,0,0],[60,40,5]]}},{"id":"P07b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":11497.35,"bbox":[[0,0,0],[60,40,5]]}},{"id":"P08a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":13288.94,"bbox":[[-30,-30,0],[30,30,5]]}},{"id":"P08b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":13006.19,"bbox":[[-30,-30,0],[30,30,5]]}},{"id":"P09a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":6250,"bbox":[[-10,-20,0],[10,20,10]]}},{"id":"P09b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":6300,"bbox":[[-10,-20,0],[10,20,10]]}},{"id":"P10a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":825.71}},{"id":"P10b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":1290.17}},{"id":"P11a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"bbox":[[-10,-10,0],[10,10,30]]}},{"id":"P11b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"bbox":[[-10,-10,0],[10,10,40]]}},{"id":"P12a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":6000,"size":[20,30,10]}},{"id":"P12b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":9375,"size":[25,30,12.5]}},{"id":"P13a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":392.7,"bbox":[[-5,-5,15],[5,5,20]]}},{"id":"P13b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":392.7,"bbox":[[-5,-5,20],[5,5,25]]}},{"id":"P14a","scripted":false,"why_not":"Solid Edge mapping not implemented for sketch3d; preserve requested application semantics","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":299.43}},{"id":"P14b","scripted":false,"why_not":"Solid Edge mapping not implemented for sketch3d; preserve requested application semantics","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":318.09}},{"id":"P15a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":6000,"bbox":[[-10,-15,0],[10,15,10]]}},{"id":"P15b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":6000,"bbox":[[-10,-15,0],[10,15,10]]}},{"id":"P16a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":392.7,"size":[5,5,20]}},{"id":"S01a","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"volume":12000,"bbox":[[0,0,0],[100,60,2]]}},{"id":"S01b","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2.5,"bend_radius":1,"k_factor":0.44},"volume":15000,"bbox":[[0,0,0],[100,60,2.5]]}},{"id":"S02a","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"volume":15428.32,"bbox":[[0,0,0],[100,null,20]]}},{"id":"S02b","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"volume":16428.32,"bbox":[[0,0,0],[100,null,25]]}},{"id":"S02c","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"manual":"The volume depends on the option you picked; we compare it by hand."}},{"id":"S02d","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"manual":"The volume depends on the option you picked; we compare it by hand."}},{"id":"S02e","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"manual":"The volume depends on the option you picked; we compare it by hand."}},{"id":"S02f","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"bbox":[[0,0,0],[100,null,20]],"manual":"A part-width flange adds bend reliefs at its ends; we compare it by hand."}},{"id":"S02g","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"bbox":[[0,0,0],[100,null,20]],"manual":"A part-width flange adds bend reliefs at its ends; we compare it by hand."}},{"id":"S02h","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"volume":15428.32,"bbox":[[0,0,0],[100,null,20]],"manual":"The relief depth doesn't change this part's shape, so we check the setting in the file by hand."}},{"id":"S02i","scripted":false,"why_not":"Installed ordered Flange has no bend-transition choice: Flange/Flanges type-library inventory has no member or argument; COM BendTransition setter probe rejected the member (2026 CE)","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"manual":"We check the bend transition by hand."}},{"id":"S03a","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"bbox":[[0,0,0],[null,null,20]],"hints":[{"bbox":[[null,null,null],[null,null,25]],"text":"The flanges are 25 tall; the recipe says 20. Also check the bend radius is 1: a new rule can default it to the thickness (2)."}]}},{"id":"S03b","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"bbox":[[0,0,0],[null,null,20]],"differs_from":"a","hints":[{"bbox":[[null,null,null],[null,null,25]],"text":"The flanges are 25 tall; the recipe says 20. Also check the bend radius is 1: a new rule can default it to the thickness (2)."}]}},{"id":"S03c","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"bbox":[[0,0,0],[null,null,20]],"differs_from":"a","hints":[{"bbox":[[null,null,null],[null,null,25]],"text":"The flanges are 25 tall; the recipe says 20. Also check the bend radius is 1: a new rule can default it to the thickness (2)."}]}},{"id":"S03d","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"bbox":[[0,0,0],[null,null,20]],"differs_from":"a","hints":[{"bbox":[[null,null,null],[null,null,25]],"text":"The flanges are 25 tall; the recipe says 20. Also check the bend radius is 1: a new rule can default it to the thickness (2)."}]}},{"id":"S03e","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"bbox":[[0,0,0],[null,null,20]],"differs_from":"a","hints":[{"bbox":[[null,null,null],[null,null,25]],"text":"The flanges are 25 tall; the recipe says 20. Also check the bend radius is 1: a new rule can default it to the thickness (2)."}]}},{"id":"S03f","scripted":false,"why_not":"Probed 2026 CE full-width/default round bend relief with the specified circular corner relief leaves this twin identical to S03a (volume, faces, bounds and vertex fingerprint); cannot satisfy differs_from while preserving the requested defaults","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"bbox":[[0,0,0],[null,null,20]],"differs_from":"a","hints":[{"bbox":[[null,null,null],[null,null,25]],"text":"The flanges are 25 tall; the recipe says 20. Also check the bend radius is 1: a new rule can default it to the thickness (2)."}]}},{"id":"S04a","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"volume":16970.8}},{"id":"S04b","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"volume":17027.88}},{"id":"S04c","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"manual":"A double hem has values the recipe leaves as they come; we check it by hand.","differs_from":"a"}},{"id":"S04d","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"manual":"A teardrop hem has values the recipe leaves as they come; we check it by hand.","differs_from":"a"}},{"id":"S04e","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"manual":"A rolled hem has values the recipe leaves as they come; we check it by hand.","differs_from":"a"}},{"id":"S04f","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"volume":16970.8,"manual":"Folding the hem the other way keeps the same size and volume, so we check the direction in the file by hand."}},{"id":"S04g","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"manual":"A longer hem has values the recipe leaves as they come; we check it by hand.","differs_from":"a"}},{"id":"S05a","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"bbox":[[0,0,0],[null,null,20]],"hints":[{"bbox":[[null,null,null],[null,null,25]],"text":"The flanges are 25 tall; the recipe says 20. Also check the bend radius is 1: a new rule can default it to the thickness (2)."}],"flat":[116.95,76.95]}},{"id":"S06a","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"volume":15428.32}},{"id":"S06b","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"volume":15428.32}},{"id":"S06c","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"volume":15428.32,"manual":"The relief width doesn't change this part's size or volume, so we check the setting in the file by hand."}},{"id":"S06d","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"volume":15428.32,"manual":"The relief shape doesn't change this part's size or volume, so we check the setting in the file by hand."}},{"id":"S07a","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"volume":11996.14,"bbox":[[0,0,0],[100,60,2]]}},{"id":"S07b","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"volume":11989.27,"bbox":[[0,0,0],[100,60,2]]}},{"id":"S07c","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"volume":11984.55,"bbox":[[0,0,0],[100,60,2]]}},{"id":"S13a","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"volume":11943.45,"bbox":[[0,0,0],[100,60,2]]}},{"id":"S13b","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"volume":11830.35,"bbox":[[0,0,0],[100,60,2]]}},{"id":"S13c","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"volume":11660.71,"bbox":[[0,0,0],[100,60,2]]}},{"id":"S13d","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"volume":11660.71,"bbox":[[0,0,0],[100,60,2]],"flat":[100,60]}},{"id":"A01a","scripted":true,"why_not":"","progid":"SolidEdge.AssemblyDocument","suffix":".asm","expect":{}},{"id":"A01b","scripted":true,"why_not":"","progid":"SolidEdge.AssemblyDocument","suffix":".asm","expect":{}},{"id":"A01c","scripted":true,"why_not":"","progid":"SolidEdge.AssemblyDocument","suffix":".asm","expect":{}},{"id":"A01d","scripted":true,"why_not":"","progid":"SolidEdge.AssemblyDocument","suffix":".asm","expect":{}},{"id":"A01e","scripted":true,"why_not":"","progid":"SolidEdge.AssemblyDocument","suffix":".asm","expect":{}},{"id":"A02a","scripted":true,"why_not":"","progid":"SolidEdge.AssemblyDocument","suffix":".asm","expect":{}},{"id":"A02b","scripted":true,"why_not":"","progid":"SolidEdge.AssemblyDocument","suffix":".asm","expect":{}},{"id":"A03a","scripted":true,"why_not":"","progid":"SolidEdge.AssemblyDocument","suffix":".asm","expect":{}},{"id":"A03b","scripted":true,"why_not":"","progid":"SolidEdge.AssemblyDocument","suffix":".asm","expect":{}},{"id":"A04a","scripted":true,"why_not":"","progid":"SolidEdge.AssemblyDocument","suffix":".asm","expect":{}},{"id":"A04b","scripted":true,"why_not":"","progid":"SolidEdge.AssemblyDocument","suffix":".asm","expect":{}},{"id":"A05a","scripted":true,"why_not":"","progid":"SolidEdge.AssemblyDocument","suffix":".asm","expect":{}},{"id":"A05b","scripted":true,"why_not":"","progid":"SolidEdge.AssemblyDocument","suffix":".asm","expect":{}},{"id":"A06a","scripted":true,"why_not":"","progid":"SolidEdge.AssemblyDocument","suffix":".asm","expect":{}},{"id":"A06b","scripted":true,"why_not":"","progid":"SolidEdge.AssemblyDocument","suffix":".asm","expect":{}},{"id":"A07a","scripted":true,"why_not":"","progid":"SolidEdge.AssemblyDocument","suffix":".asm","expect":{}},{"id":"A07b","scripted":true,"why_not":"","progid":"SolidEdge.AssemblyDocument","suffix":".asm","expect":{}},{"id":"A08a","scripted":true,"why_not":"","progid":"SolidEdge.AssemblyDocument","suffix":".asm","expect":{}},{"id":"A08b","scripted":true,"why_not":"","progid":"SolidEdge.AssemblyDocument","suffix":".asm","expect":{}},{"id":"A09a","scripted":true,"why_not":"","progid":"SolidEdge.AssemblyDocument","suffix":".asm","expect":{}},{"id":"A09b","scripted":true,"why_not":"","progid":"SolidEdge.AssemblyDocument","suffix":".asm","expect":{}},{"id":"A10a","scripted":true,"why_not":"","progid":"SolidEdge.AssemblyDocument","suffix":".asm","expect":{}},{"id":"A10b","scripted":true,"why_not":"","progid":"SolidEdge.AssemblyDocument","suffix":".asm","expect":{}}]
'@
[SolidEdgeFixtureBuilder]::Run($OutputFolder, $designs)
Add-Type -AssemblyName System.IO.Compression.FileSystem
$run = [SolidEdgeFixtureBuilder]::RunFolder
[IO.Compression.ZipFile]::CreateFromDirectory($run, ($run + '.zip'), [IO.Compression.CompressionLevel]::Optimal, $true)
Write-Output ($run + '.zip')
