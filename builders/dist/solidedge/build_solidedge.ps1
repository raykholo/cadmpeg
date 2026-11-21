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

    Private Function DiagnosticBaseTab(ByVal app As Object, ByRef doc As Object) As Object
227: doc = app.Documents.Add("SolidEdge.SheetMetalDocument")
228: doc.ModelingMode = 2
        doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
        doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
        doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
232: Dim plane As Object = BasePlane(doc, "XY")
233: Dim profile As Object = doc.ProfileSets.Add().Profiles.Add(plane)
234: Dim points As Double(,) = {{0, 0}, {0.1, 0}, {0.1, 0.06}, {0, 0.06}}
        For i As Integer = 0 To 3
236: Dim j As Integer = (i + 1) Mod 4
            profile.Lines2d.AddBy2Points(Coordinate(profile, points(i, 0), points(i, 1), 0, 0), Coordinate(profile, points(i, 0), points(i, 1), 0, 1), Coordinate(profile, points(j, 0), points(j, 1), 0, 0), Coordinate(profile, points(j, 0), points(j, 1), 0, 1))
        Next
        ' Join the corners like the builder's own profiles (line end = 1 to the next line's start = 0).
        For i As Integer = 1 To 4
            profile.Relations2d.AddKeypoint(profile.Lines2d.Item(i), 1, profile.Lines2d.Item((i Mod 4) + 1), 0)
        Next
243: If CInt(profile.End(1)) <> 0 Then Throw New Exception("Diagnostic tab profile invalid")
244: Dim model As Object = doc.Models.AddBaseTab(profile, PlaneSide(plane, 2, 2))
        CheckFeature(doc, model, 0, "add", "diagnostic base tab", True)
246: Return model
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
265: Dim x1, y1, z1, x2, y2, z2 As Double
            flange.Range(x1, y1, z1, x2, y2, z2)
            LogMessage(phase & " returned.Range(m)=" & String.Join(",", New String() {CStr(x1), CStr(y1), CStr(z1), CStr(x2), CStr(y2), CStr(z2)}))
        Catch ex As Exception
            LogMessage(phase & " returned.Range unavailable: " & SafeError(ex))
        End Try
    End Sub
    Private Function DiagnosticArguments(ByVal method As System.Reflection.MethodInfo, ByVal edge As Object, ByVal face As Object, ByVal matchPlane As Object, ByVal side As String, ByVal thickness As String) As Object()
273: Dim parameters As System.Reflection.ParameterInfo() = method.GetParameters()
274: Dim args(parameters.Length - 1) As Object
        For i As Integer = 0 To parameters.Length - 1
276: Dim p As System.Reflection.ParameterInfo = parameters(i)
277: Dim key As String = p.Name.ToLowerInvariant()
278: Dim v As Object = System.Reflection.Missing.Value
            Select Case key
                Case "plocatededge", "locatededge", "edge", "pedges", "edgearray" : v = edge
                Case "prefface", "referenceface", "matchface" : v = If(key = "matchface", matchPlane, face)
                Case "flangeside" : v = ApiConstant("FeaturePropertyConstants", side)
                Case "flangelength" : v = 0.02
                Case "thicknessside"
285: If thickness <> "missing" Then v = ApiConstant("FeaturePropertyConstants", thickness)
                Case "insideradius" : v = 0.001
                Case "neutralfactor" : v = 0.44
                Case "bendangle" : v = Math.PI / 2
                Case "flangetype" : v = ApiConstant("FeaturePropertyConstants", If(method.Name = "AddByMatchFace", "igFlangeMatchFace", "igFlangeFullEdge"))
                Case "offsettype", "matchfaceoffsettype" : v = ApiConstant("FeaturePropertyConstants", "igNone")
                Case "offsetvalue", "matchfaceoffsetvalue" : v = 0.0
                Case Else
293: If Not p.IsOptional Then
                        ' Deliberately log unmatched required inputs rather than inventing geometry.
                        LogMessage("UNBOUND required " & p.Name & ":" & p.ParameterType.ToString() & " supplied Nothing")
                        v = Nothing
                    End If
            End Select
            args(i) = v
300: Dim rendered As String = If(v Is System.Reflection.Missing.Value, "Missing", If(v Is Nothing, "Nothing", If(System.Runtime.InteropServices.Marshal.IsComObject(v), "COM geometry", Convert.ToString(v, Globalization.CultureInfo.InvariantCulture))))
            LogMessage("  " & p.Name & "=" & rendered)
        Next
303: Return BindFlangeArguments(method, args)
    End Function
    Private Function BindFlangeArguments(ByVal method As System.Reflection.MethodInfo, ByVal values As Object()) As Object()
306: Dim parameters As System.Reflection.ParameterInfo() = method.GetParameters()
307: If values.Length <> parameters.Length Then Throw New Exception("Flange argument count differs from installed signature")
308: Dim args(parameters.Length - 1) As Object
        For i As Integer = 0 To parameters.Length - 1
310: Dim p As System.Reflection.ParameterInfo = parameters(i)
311: Dim v As Object = values(i)
312: Dim target As Type = p.ParameterType
313: If target.IsByRef Then target = target.GetElementType()
314: If v IsNot Nothing AndAlso v IsNot System.Reflection.Missing.Value AndAlso target.IsEnum Then v = [Enum].ToObject(target, Convert.ToInt32(v))
            args(i) = v
        Next
317: Return args
    End Function
    Private Function InvokeFlange(ByVal flanges As Object, ByVal values As Object()) As Object
320: Dim method As System.Reflection.MethodInfo = ApiType("Flanges").GetMethod("Add")
321: Return method.Invoke(flanges, BindFlangeArguments(method, values))
    End Function
    Public Sub DiagnoseFlange(ByVal output As String)
        Directory.CreateDirectory(output)
        RunFolder = output
326: Dim app As Object = System.Runtime.InteropServices.Marshal.GetActiveObject("SolidEdge.Application")
        InitializeInterop(app)
328: Dim alerts As Boolean = CBool(app.DisplayAlerts)
329: Dim methods As New List(Of System.Reflection.MethodInfo)()
        Try
            app.DisplayAlerts = False
            LogMessage("BEGIN flange diagnostic; volumes m^3; endpoints and ranges m; fresh document per attempt")
            ' Inventory first, including all creation members on Flanges and any flange member on Models.
            For Each owner As String In New String() {"Flanges", "Models", "EdgebarFeatures"}
                Try
336: Dim found As Integer = 0
                    For Each method As System.Reflection.MethodInfo In ApiType(owner).GetMethods()
338: If method.Name.IndexOf("Flange", StringComparison.OrdinalIgnoreCase) < 0 AndAlso Not (owner = "Flanges" AndAlso method.Name.StartsWith("Add")) Then Continue For
                        found += 1
340: Dim parameters As New List(Of String)()
                        For Each p As System.Reflection.ParameterInfo In method.GetParameters()
                            parameters.Add(p.Name & ":" & p.ParameterType.ToString() & If(p.IsOptional, " optional", " required"))
                        Next
                        LogMessage("INSTALLED " & owner & "." & method.Name & "(" & String.Join(", ", parameters.ToArray()) & ") -> " & method.ReturnType.ToString())
345: If method.Name.StartsWith("Add") Then methods.Add(method)
                    Next
                    LogMessage(owner & " matching methods=" & CStr(found))
                Catch ex As Exception
                    LogMessage(owner & " inventory unavailable: " & SafeError(ex))
                End Try
            Next
            ' Eight straight perimeter edges: four at z=.002 and four at z=0.
353: Dim corners As Double(,) = {{0, 0}, {0.1, 0}, {0.1, 0.06}, {0, 0.06}}
354: Dim attempt As Integer = 0
            For Each method As System.Reflection.MethodInfo In methods
            For Each z As Double In New Double() {0.002, 0.0}
            For edgeIndex As Integer = 0 To 3
            For Each side As String In New String() {"igLeft", "igRight"}
            For Each thickness As String In New String() {"igLeft", "igRight", "missing"}
            For Each recompute As Boolean In New Boolean() {False, True}
                attempt += 1
362: Dim doc As Object = Nothing, model As Object = Nothing, flange As Object = Nothing
363: Dim label As String = "case=" & CStr(attempt) & " " & method.DeclaringType.Name & "." & method.Name & " edge=" & CStr(edgeIndex) & " z=" & CStr(z) & " side=" & side & " thickness=" & thickness & " recompute=" & CStr(recompute)
                LogMessage(label)
                Try
                    model = DiagnosticBaseTab(app, doc)
                    DiagnosticReadings(doc, model, Nothing, "before")
368: Dim j As Integer = (edgeIndex + 1) Mod 4
369: Dim x As Double = (corners(edgeIndex, 0) + corners(j, 0)) / 2
370: Dim y As Double = (corners(edgeIndex, 1) + corners(j, 1)) / 2
371: Dim edge As Object = EdgeAt(model, x, y, z, If(edgeIndex Mod 2 = 0, 0, 1))
372: Dim a(2), b(2) As Double
                    edge.StartVertex.GetPointData(a)
                    edge.EndVertex.GetPointData(b)
                    LogMessage("selected endpoints(m)=" & String.Join(",", Array.ConvertAll(a, Function(v) CStr(v))) & " -> " & String.Join(",", Array.ConvertAll(b, Function(v) CStr(v))))
376: Dim face As Object = FaceAt(model, x, y, z, 0, 0, If(z > 0, 1, -1))
377: Dim matchPlane As Object = Nothing
378: If method.Name = "AddByMatchFace" Then
379: Dim axis As Integer = If(edgeIndex Mod 2 = 0, 1, 0)
380: Dim base As Object = BasePlane(doc, If(axis = 1, "XZ", "YZ"))
381: Dim location As Double = If(axis = 1, y, x)
382: Dim sign As Integer = If(edgeIndex = 0 OrElse edgeIndex = 3, -1, 1)
383: Dim offset As Double = location + sign * 0.02
                        matchPlane = doc.RefPlanes.AddParallelByDistance(base, Math.Abs(offset), PlaneSide(base, axis, If(offset >= 0, 2, 1)))
                        LogMessage("MatchFace reference plane offset(m)=" & CStr(offset))
                    End If
387: Dim owner As Object = Nothing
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
399: Dim args As Object() = DiagnosticArguments(method, edge, face, matchPlane, side, thickness)
                    Try
                        flange = method.Invoke(owner, args)
                        LogMessage("creation returned " & If(flange Is Nothing, "Nothing", "object"))
                    Catch ex As Exception
                        LogMessage("creation failed: " & SafeError(ex))
                    End Try
406: If recompute Then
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
418: If doc IsNot Nothing Then
                        Try
420: doc.Close(False, System.Reflection.Missing.Value, False)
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
440: Dim normal(2), root(2) As Double
441: Dim plane As Object = planes.GetValue(i)
442: plane.GetNormal(normal)
443: plane.GetRootPoint(root)
            LogMessage("Loft section " & CStr(i) & " root(m)=" & String.Join(",", Array.ConvertAll(root, Function(v) CStr(v))) & " normal=" & String.Join(",", Array.ConvertAll(normal, Function(v) CStr(v))))
            For j As Integer = 0 To i - 1
446: Dim otherNormal(2), otherRoot(2) As Double
447: Dim other As Object = planes.GetValue(j)
                other.GetNormal(otherNormal)
                other.GetRootPoint(otherRoot)
450: Dim dot As Double = 0, distance As Double = 0
                For k As Integer = 0 To 2
                    dot += normal(k) * otherNormal(k)
                    distance += normal(k) * (root(k) - otherRoot(k))
                Next
455: If Math.Abs(dot) > 0.999999 AndAlso Math.Abs(distance) < 0.0000001 Then Throw New Exception("Coincident loft section planes")
            Next
        Next
    End Sub

    Private Function BodyVolume(ByVal doc As Object) As Double
461: Dim total As Double = 0
        For i As Integer = 1 To doc.Models.Count
463: Dim volume As Double = CDbl(doc.Models.Item(i).Body.Volume)
464: If Double.IsNaN(volume) OrElse Double.IsInfinity(volume) OrElse volume <= 0 Then Throw New Exception("Invalid body volume")
            total += volume
        Next
467: Return total
    End Function
    Private Sub CheckFeature(ByVal doc As Object, ByVal feature As Object, ByVal before As Double, ByVal effect As String, ByVal label As String, ByVal isModel As Boolean)
        ' Real Solid Edge 2026: reading Status (or a Model's Features) on a good feature can raise E_FAIL, and
        ' Status codes vary by feature type. The volume change is the dependable signal: a feature that leaves
        ' the body unchanged (or an additive one that does not add) is a silent failure.
473: If feature Is Nothing Then Throw New Exception(label & ": returned no feature")
474: Dim after As Double = BodyVolume(doc)
475: Dim tolerance As Double = Math.Max(0.000000000000001, Math.Abs(before) * 0.000000001)
476: If Math.Abs(after - before) <= tolerance OrElse (effect = "add" AndAlso after <= before + tolerance) Then Throw New Exception(label & ": feature changed nothing or did not add material; volume before=" & CStr(before) & " after=" & CStr(after) & " m^3")
477: If label = "model.Flanges.Add" Then
478: Dim low(2), high(2) As Double
            doc.Models.Item(1).Body.GetRange(low, high)
480: If (flangeDirection = "+Z" AndAlso high(2) <= flangeBeforeHigh(2) + 0.0000001) OrElse (flangeDirection = "-Z" AndAlso low(2) >= flangeBeforeLow(2) - 0.0000001) Then Throw New Exception(label & ": flange did not grow in requested direction " & flangeDirection)
        End If
    End Sub
    Private flangeBeforeLow(2), flangeBeforeHigh(2) As Double
    Private flangeDirection As String
    Private Function FlangeDiagnostic(ByVal model As Object, ByVal direction As String, ByVal edge As Object, ByVal side As Object, ByVal height As Double, ByVal radius As Double, ByVal neutral As Double, ByVal angle As Double) As Object
486: Dim start(2), finish(2) As Double
        flangeDirection = direction
        model.Body.GetRange(flangeBeforeLow, flangeBeforeHigh)
        edge.StartVertex.GetPointData(start)
        edge.EndVertex.GetPointData(finish)
        flangeDiagnosticText = "Flanges.Add endpoints(m)=(" & String.Join(",", Array.ConvertAll(Of Double, String)(start, Function(v As Double) v.ToString("R", Globalization.CultureInfo.InvariantCulture))) & ") -> (" & String.Join(",", Array.ConvertAll(Of Double, String)(finish, Function(v As Double) v.ToString("R", Globalization.CultureInfo.InvariantCulture))) & "); args=[pLocatedEdge=chosen edge, FlangeSide=" & CStr(side) & ", FlangeLength(m)=" & CStr(height) & ", ThicknessSide=Missing, InsideRadius(m)=" & CStr(radius) & ", DimSide=Missing, BRType=Missing, BRWidth=Missing, BRLength=Missing, CRType=Missing, NeutralFactor=" & CStr(neutral) & ", BnParamType=Missing, BendAngle(rad)=" & CStr(angle) & ", FlangeType=igFlangeFullEdge, OffsetType=igNone, OffsetValue=0]"
492: Dim method As System.Reflection.MethodInfo = ApiType("Flanges").GetMethod("Add")
493: If method Is Nothing Then Throw New Exception("Installed Flanges.Add signature missing")
494: Dim parameters As System.Reflection.ParameterInfo() = method.GetParameters()
495: Dim expected As String() = {"pLocatedEdge", "FlangeSide", "FlangeLength", "ThicknessSide", "InsideRadius", "DimSide", "BRType", "BRWidth", "BRLength", "CRType", "NeutralFactor", "BnParamType", "BendAngle", "FlangeType", "OffsetType", "OffsetValue"}
496: If parameters.Length < expected.Length Then Throw New Exception("Installed Flanges.Add signature too short")
        For i As Integer = 0 To expected.Length - 1
498: If parameters(i).Name <> expected(i) Then Throw New Exception("Installed Flanges.Add parameter " & CStr(i + 1) & " is " & parameters(i).Name & "; expected " & expected(i))
        Next
500: If parameters(1).ParameterType.Name <> "FeaturePropertyConstants" OrElse parameters(2).ParameterType IsNot GetType(Double) Then Throw New Exception("Installed Flanges.Add side/length types differ from audited signature")
501: If height <= 0 Then Throw New Exception("FlangeLength must be positive metres")
502: Return Nothing
    End Function
    Private Function PlaneSide(ByVal plane As Object, ByVal axis As Integer, ByVal side As Integer) As Integer
        Try
506: If side = 3 Then Return side
507: Dim normal(2) As Double
508: plane.GetNormal(normal)
509: If Math.Abs(normal(axis)) < 0.999999 Then Throw New Exception("Extrusion/offset axis is not normal to sketch plane")
510: Return If(normal(axis) < 0, 3-side, side)
        Catch ex As Exception
512: If Not ex.Data.Contains("FixtureLine") Then ex.Data("FixtureLine") = Erl()
            Throw
        End Try
    End Function
    Private Function Coordinate(ByVal profile As Object, ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal index As Integer) As Double
        Try
518: Dim u, v As Double
519: profile.Convert3DCoordinate(x, y, z, u, v)
520: Return If(index = 0, u, v)
        Catch ex As Exception
522: If Not ex.Data.Contains("FixtureLine") Then ex.Data("FixtureLine") = Erl()
            Throw
        End Try
    End Function
    Private Function BasePlane(ByVal doc As Object, ByVal name As String) As Object
        Try
        ' Identify defaults by measured normals, independent of template plane order.
529: Dim axis As Integer = If(name = "XY", 2, If(name = "XZ", 1, 0))
530: Dim matches As New List(Of Object)()
        For i As Integer = 1 To doc.RefPlanes.Count
532: Dim candidate As Object = doc.RefPlanes.Item(i)
533: Dim normal(2), root(2) As Double
534: candidate.GetNormal(normal)
535: candidate.GetRootPoint(root)
536: If Math.Abs(normal(axis)) > 0.999999 AndAlso Math.Abs(root(axis)) < 0.0000001 Then matches.Add(candidate)
        Next
538: If matches.Count <> 1 Then Throw New Exception("Expected one origin reference plane " & name & "; found " & matches.Count)
539: Return matches(0)
        Catch ex As Exception
541: If Not ex.Data.Contains("FixtureLine") Then ex.Data("FixtureLine") = Erl()
            Throw
        End Try
    End Function
    Private Function Unique(ByVal matches As List(Of Object), ByVal label As String) As Object
        Try
547: If matches.Count <> 1 Then Throw New Exception(label & " selector expected one match; found " & matches.Count)
548: Return matches(0)
        Catch ex As Exception
550: If Not ex.Data.Contains("FixtureLine") Then ex.Data("FixtureLine") = Erl()
            Throw
        End Try
    End Function
    Private Function FaceAt(ByVal model As Object, ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal nx As Double, ByVal ny As Double, ByVal nz As Double) As Object
        Try
556: Dim matches As New List(Of Object)()
557: Dim faces As Object = model.Body.Faces(ApiConstant("FeatureTopologyQueryTypeConstants", "igQueryAll"))
        For i As Integer = 1 To faces.Count
559: Dim face As Object = faces.Item(i)
560: Dim low(2), high(2) As Double
561: Dim points() As Double = {x, y, z}
562: face.GetRange(low, high)
563: Dim inside As Boolean = True
            For k As Integer = 0 To 2
565: If points(k) < low(k) - 0.0000001 OrElse points(k) > high(k) + 0.0000001 Then inside = False
            Next
567: If inside Then
568: Dim guess(1), deviations(0), parameters(1), normal(2), evaluated(2) As Double
                deviations(0) = 0.0000001
570: Dim flags(0) As Integer
571: Dim onFace(0) As Boolean
572: face.GetParamAtPoint(1, points, guess, deviations, parameters, flags)
573: face.GetNormal(1, parameters, normal)
574: face.GetPointAtParam(1, parameters, evaluated)
575: face.GetParamOnFace(1, parameters, onFace)
576: Dim distance As Double = Math.Sqrt((evaluated(0)-x)^2 + (evaluated(1)-y)^2 + (evaluated(2)-z)^2)
577: If onFace(0) AndAlso flags(0) = 0 AndAlso distance < 0.0000001 AndAlso normal(0) * nx + normal(1) * ny + normal(2) * nz > 0.999999 Then matches.Add(face)
            End If
        Next
580: Return Unique(matches, "face")
        Catch ex As Exception
582: If Not ex.Data.Contains("FixtureLine") Then ex.Data("FixtureLine") = Erl()
            Throw
        End Try
    End Function
    Private Function EdgeAt(ByVal model As Object, ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal axis As Integer) As Object
        Try
588: Dim matches As New List(Of Object)()
589: Dim edges As Object = model.Body.Edges(ApiConstant("FeatureTopologyQueryTypeConstants", "igQueryAll"))
        For i As Integer = 1 To edges.Count
591: Dim edge As Object = edges.Item(i)
592: Dim low(2), high(2) As Double
593: Dim point() As Double = {x, y, z}
594: edge.GetRange(low, high)
595: Dim fits As Boolean = high(axis) - low(axis) > 0.0000001
            For k As Integer = 0 To 2
597: If point(k) < low(k) - 0.0000001 OrElse point(k) > high(k) + 0.0000001 Then fits = False
598: If k <> axis AndAlso high(k) - low(k) > 0.0000001 Then fits = False
            Next
600: If fits Then matches.Add(edge)
        Next
602: Return Unique(matches, "straight edge")
        Catch ex As Exception
604: If Not ex.Data.Contains("FixtureLine") Then ex.Data("FixtureLine") = Erl()
            Throw
        End Try
    End Function
    Private Function VertexAt(ByVal edge As Object, ByVal x As Double, ByVal y As Double, ByVal z As Double) As Object
        Try
610: Dim matches As New List(Of Object)()
        For Each vertex As Object In New Object() {edge.StartVertex, edge.EndVertex}
612: Dim p(2) As Double
613: vertex.GetPointData(p)
614: If Math.Abs(p(0)-x) + Math.Abs(p(1)-y) + Math.Abs(p(2)-z) < 0.0000001 Then matches.Add(vertex)
        Next
616: Return Unique(matches, "vertex")
        Catch ex As Exception
618: If Not ex.Data.Contains("FixtureLine") Then ex.Data("FixtureLine") = Erl()
            Throw
        End Try
    End Function
    Private Function AdjacentFaces(ByVal model As Object, ByVal edge As Object) As List(Of Object)
623: Dim matches As New List(Of Object)()
624: Dim faces As Object = model.Body.Faces(ApiConstant("FeatureTopologyQueryTypeConstants", "igQueryAll"))
        For i As Integer = 1 To faces.Count
626: Dim face As Object = faces.Item(i)
627: Dim edges As Object = face.Edges
            For j As Integer = 1 To edges.Count
629: If CStr(edges.Item(j).ID) = CStr(edge.ID) Then
                    matches.Add(face)
                    Exit For
                End If
            Next
        Next
635: Return matches
    End Function

    Private Function ChamferFace(ByVal model As Object, ByVal edge As Object, ByVal flip As Boolean) As Object
        Try
        ' Canonical order by world-space bounds, rather than transient face indices.
641: Dim faces As List(Of Object) = AdjacentFaces(model, edge)
642: If faces.Count <> 2 Then Throw New Exception("Chamfer edge must have two adjacent faces")
643: Dim a As Object = faces.Item(0), b As Object = faces.Item(1)
644: Dim sa As String = FaceKey(a), sb As String = FaceKey(b)
645: If sa = sb Then Throw New Exception("Cannot order adjacent chamfer faces")
646: Return If((String.CompareOrdinal(sa, sb) < 0) Xor flip, a, b)
        Catch ex As Exception
648: If Not ex.Data.Contains("FixtureLine") Then ex.Data("FixtureLine") = Erl()
            Throw
        End Try
    End Function
    Private Function FaceKey(ByVal face As Object) As String
        Try
654: Dim low(2), high(2) As Double
655: face.GetRange(low, high)
656: Return String.Join(",", Array.ConvertAll(low, Function(v) v.ToString("R", Globalization.CultureInfo.InvariantCulture))) & ";" & String.Join(",", Array.ConvertAll(high, Function(v) v.ToString("R", Globalization.CultureInfo.InvariantCulture)))
        Catch ex As Exception
658: If Not ex.Data.Contains("FixtureLine") Then ex.Data("FixtureLine") = Erl()
            Throw
        End Try
    End Function
    Private Function OtherFace(ByVal model As Object, ByVal edge As Object, ByVal face As Object) As Object
        Try
664: Dim faces As List(Of Object) = AdjacentFaces(model, edge)
665: If faces.Count <> 2 Then Throw New Exception("Chamfer edge must have two adjacent faces")
666: If CStr(faces.Item(0).ID) <> CStr(face.ID) AndAlso CStr(faces.Item(1).ID) <> CStr(face.ID) Then Throw New Exception("Reference face is not adjacent to chamfer edge")
        For i As Integer = 0 To 1
668: If CStr(faces.Item(i).ID) <> CStr(face.ID) Then Return faces.Item(i)
        Next
670: Throw New Exception("No opposite chamfer face")
        Catch ex As Exception
672: If Not ex.Data.Contains("FixtureLine") Then ex.Data("FixtureLine") = Erl()
            Throw
        End Try
    End Function

    Private Function Dependency(ByVal id As String) As String
        Try
679: Dim filename As String = Path.Combine(RunFolder, id & ".par")
680: If Not File.Exists(filename) Then Throw New Exception("Missing successful native dependency " & id)
681: Return filename
        Catch ex As Exception
683: If Not ex.Data.Contains("FixtureLine") Then ex.Data("FixtureLine") = Erl()
            Throw
        End Try
    End Function
    Private Sub ClearInitialRelations(ByVal occurrence As Object)
        Try
        ' Newly inserted occurrence has no user relations; remove automatic ground.
        For i As Integer = occurrence.Relations3d.Count To 1 Step -1
691: occurrence.Relations3d.Item(i).Delete()
        Next
        Catch ex As Exception
694: If Not ex.Data.Contains("FixtureLine") Then ex.Data("FixtureLine") = Erl()
            Throw
        End Try
    End Sub
    Private Function SafeError(ByVal ex As Exception) As String
        While ex.InnerException IsNot Nothing
            ex = ex.InnerException
        End While
702: Dim message As String = ex.Message
        message = System.Text.RegularExpressions.Regex.Replace(message, "(?i)[A-Z]:\\[^\r\n""<>|]*|\\\\[^\r\n""<>|]+", "<path>")
        message = System.Text.RegularExpressions.Regex.Replace(message, "/(?:[^\s/]+/)+[^\s]*", "<path>")
        For Each value As String In New String() {Environment.UserName, Environment.MachineName}
706: If value.Length > 0 Then message = System.Text.RegularExpressions.Regex.Replace(message, "(?i)\b" & System.Text.RegularExpressions.Regex.Escape(value) & "\b", "<private>")
        Next
708: Return message
    End Function

    Private Sub BlankProperties(ByVal doc As Object)
712: Dim sets As Object = doc.Properties
713: Dim summary As Object = doc.SummaryInfo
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
728: If prop Is Nothing Then Continue For
                Try
730: Dim key As String = CStr(prop.Name).Replace(" ", "").Replace("-", "").ToLowerInvariant()
731: If New List(Of String)(New String() {"author", "company", "lastauthor", "lastsavedby", "manager", "username", "hardware"}).Contains(key) Then prop.Value = ""
                Catch ex As Exception
                    ' Read-only or unnamed entries are left as they are.
                End Try
            Next
        Next
    End Sub

    Public Sub Run(ByVal output As String, ByVal payload As String)
740: Dim app As Object = System.Runtime.InteropServices.Marshal.GetActiveObject("SolidEdge.Application")
741: Dim oldAlerts As Boolean = CBool(app.DisplayAlerts)
742: Dim serializer As New JavaScriptSerializer()
        serializer.MaxJsonLength = Integer.MaxValue
744: Dim rows As New List(Of Object)()
        Try
            app.DisplayAlerts = False
747: Dim version As String = CStr(app.Version)
748: Dim parts As String() = version.Split("."c)
749: If parts.Length <> 4 Then Throw New Exception("Expected Solid Edge aa.bb.cc.dd version")
750: Dim build As String = parts(2) & "." & parts(3)
751: Dim label As String = "SolidEdge-" & version & "-Build-" & build
            label = System.Text.RegularExpressions.Regex.Replace(label, "[^A-Za-z0-9_.-]", "-")
            RunFolder = Path.Combine(output, label)
754: If Directory.Exists(RunFolder) OrElse File.Exists(RunFolder & ".zip") Then Throw New Exception("Choose a fresh output folder")
            Directory.CreateDirectory(RunFolder)
            For Each design As Object In CType(serializer.DeserializeObject(payload), Object())
757: Dim id As String = CStr(design("id"))
758: Dim row As New Dictionary(Of String, Object) From {{"id", id}, {"app", "SolidEdge"}, {"version", version}, {"build", build}, {"status", "not_scripted"}, {"error", CStr(design("why_not"))}, {"files", New String() {}}, {"seconds", 0.0}}
759: Dim nativeSuffix As String = CStr(design("suffix"))
760: Dim clock As System.Diagnostics.Stopwatch = System.Diagnostics.Stopwatch.StartNew()
761: Dim doc As Object = Nothing
                Try
763: If CBool(design("scripted")) Then
764: stepName = "Documents.Add"
765: doc = app.Documents.Add(CStr(design("progid")))
766: stepName = "ModelingMode"
767: If CStr(design("suffix")) <> ".asm" Then doc.ModelingMode = 2
768: stepName = "runtime interop"
                        InitializeInterop(app)
770: BuildDesign(doc, id)
771: stepName = "privacy/native"
772: BlankProperties(doc)
773: stepName = "SaveAs/native"
774: doc.SaveAs(Path.Combine(RunFolder, id & nativeSuffix))
775: stepName = "privacy/STEP"
776: BlankProperties(doc)
777: stepName = "SaveAs/STEP"
778: doc.SaveAs(Path.Combine(RunFolder, id & ".step"))
                        For Each suffix As String In New String() {nativeSuffix, ".step"}
780: Dim saved As New FileInfo(Path.Combine(RunFolder, id & suffix))
781: If Not saved.Exists OrElse saved.Length = 0 Then Throw New Exception("Save did not produce " & id & suffix)
                        Next
                        row("status") = "ok"
                        row("error") = ""
                        row("files") = New String() {id & nativeSuffix, id & ".step"}
                    End If
                Catch ex As Exception
                    LogDispatchFailure(ex, stepName)
789: Dim location As Integer = Erl()
790: If ex.Data.Contains("FixtureLine") Then location = CInt(ex.Data("FixtureLine"))
791: Dim errorText As String = id & ": " & stepName & ": line " & CStr(location) & ": " & SafeError(ex)
                    File.AppendAllText(Path.Combine(RunFolder, "FixtureBuilder.log"), errorText & Environment.NewLine)
                    row("status") = "failed"
                    row("error") = errorText
                Finally
796: If doc IsNot Nothing Then
                        Try
798: stepName = "Close"
799: doc.Close(False, System.Reflection.Missing.Value, False)
                        Catch ex As Exception
801: Dim errorText As String = id & ": Close: line " & CStr(Erl()) & ": " & SafeError(ex)
                            File.AppendAllText(Path.Combine(RunFolder, "FixtureBuilder.log"), errorText & Environment.NewLine)
                            row("status") = "failed"
                            row("error") = errorText
                        End Try
                    End If
807: If CStr(row("status")) = "failed" Then
                        ' Close first: Windows may lock a partially saved document.
                        For Each suffix As String In New String() {nativeSuffix, ".step"}
                            Try
                                File.Delete(Path.Combine(RunFolder, id & suffix))
                            Catch ex As Exception
813: Dim errorText As String = id & ": cleanup: line " & CStr(Erl()) & ": " & SafeError(ex)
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
832: Dim arc6, axis12, axisline11, chamfer14, chamfer15, chamfer16, circle14, circle15, circle4, circle5, componentmodel6, componentmodel9, diagnostic13, dimension15, dimension16, dimension21, dimension22, dimension5, dimension6, dimension7, dimension8, dimension9, edge12, edge13, edge14, face10, face12, face13, face14, face15, face7, face9, feature12, feature14, feature18, feature19, feature24, feature8, feature9, filename1, filename4, flange14, ground3, ground6, hole16, hole19, hole20, holedata15, holedata18, holedata19, line17, line18, line19, line20, line4, line5, line6, line7, line8, mirror26, model, occurrence2, occurrence5, pattern19, pattern22, pattern23, plane1, plane10, plane11, plane12, plane13, plane14, plane18, plane2, plane21, plane22, plane27, point13, point16, point17, profile12, profile13, profile14, profile15, profile16, profile3, profile4, ps11, ps12, ps13, ps14, ps15, ps2, ps3, reference11, reference8, relation12, round14, round15, round16, thinwall13, validation10, validation14, validation16, validation17, validation18, validation23, validation6, validation7, vertex14, vertex15, volume11, volume13, volume15, volume16, volume17, volume18, volume20, volume21, volume23, volume24, volume25, volume28, volume7, volume8 As Object
833: Dim array1, array10, array11, array12, array13, array14, array15, array16, array17, array18, array19, array2, array20, array21, array22, array23, array24, array25, array26, array27, array28, array29, array3, array30, array31, array32, array33, array34, array35, array36, array37, array38, array39, array4, array40, array41, array42, array43, array44, array45, array46, array47, array48, array49, array5, array50, array51, array52, array53, array54, array55, array56, array57, array58, array59, array6, array60, array61, array62, array63, array64, array65, array66, array67, array68, array69, array7, array70, array71, array72, array73, array74, array75, array76, array77, array78, array79, array8, array80, array81, array82, array83, array84, array85, array9 As Array
        Try
        flangeDiagnosticText = ""
        Select Case id
            Case "P01a"
838: stepName = "helpers.BasePlane"
839: plane1 = BasePlane(doc, "XY")
840: stepName = "doc.ProfileSets.Add"
841: ps2 = doc.ProfileSets.Add()
842: stepName = "ps2.Profiles.Add"
843: profile3 = ps2.Profiles.Add(plane1)
844: stepName = "profile3.Lines2d.AddBy2Points"
845: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
846: stepName = "profile3.Lines2d.AddBy2Points"
847: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
848: stepName = "profile3.Lines2d.AddBy2Points"
849: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
850: stepName = "profile3.Lines2d.AddBy2Points"
851: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
852: stepName = "profile3.Relations2d.AddKeypoint"
853: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
854: stepName = "profile3.Relations2d.AddKeypoint"
855: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
856: stepName = "profile3.Relations2d.AddKeypoint"
857: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
858: stepName = "profile3.Relations2d.AddKeypoint"
859: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
860: stepName = "profile3.Relations2d.AddFix"
861: profile3.Relations2d.AddFix(line4)
862: stepName = "profile3.Relations2d.AddFix"
863: profile3.Relations2d.AddFix(line6)
864: stepName = "profile3.Dimensions.Constraint"
865: profile3.Dimensions.Constraint = False
866: stepName = "profile3.Dimensions.AddLength"
867: dimension8 = profile3.Dimensions.AddLength(line4)
868: stepName = "profile3.Dimensions.AddLength"
869: dimension9 = profile3.Dimensions.AddLength(line5)
870: stepName = "profile3.End"
871: validation10 = profile3.[End](8)
872: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
873: stepName = "profile3.Visible"
874: profile3.Visible = False
875: stepName = "helpers.BodyVolume"
876: volume11 = BodyVolume(doc)
877: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
878: array1 = TypedArray("Profile", New Object() {profile3})
879: model = doc.Models.AddFiniteExtrudedProtrusion(1, array1, PlaneSide(plane1, 2, 2), 0.01)
880: stepName = "helpers.CheckFeature"
881: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
882: stepName = "model.ExtrudedProtrusions.Item"
883: feature12 = model.ExtrudedProtrusions.Item(1)
            Case "P01b"
885: stepName = "helpers.BasePlane"
886: plane1 = BasePlane(doc, "XY")
887: stepName = "doc.ProfileSets.Add"
888: ps2 = doc.ProfileSets.Add()
889: stepName = "ps2.Profiles.Add"
890: profile3 = ps2.Profiles.Add(plane1)
891: stepName = "profile3.Lines2d.AddBy2Points"
892: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
893: stepName = "profile3.Lines2d.AddBy2Points"
894: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
895: stepName = "profile3.Lines2d.AddBy2Points"
896: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
897: stepName = "profile3.Lines2d.AddBy2Points"
898: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
899: stepName = "profile3.Relations2d.AddKeypoint"
900: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
901: stepName = "profile3.Relations2d.AddKeypoint"
902: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
903: stepName = "profile3.Relations2d.AddKeypoint"
904: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
905: stepName = "profile3.Relations2d.AddKeypoint"
906: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
907: stepName = "profile3.Relations2d.AddFix"
908: profile3.Relations2d.AddFix(line4)
909: stepName = "profile3.Relations2d.AddFix"
910: profile3.Relations2d.AddFix(line6)
911: stepName = "profile3.Dimensions.Constraint"
912: profile3.Dimensions.Constraint = False
913: stepName = "profile3.Dimensions.AddLength"
914: dimension8 = profile3.Dimensions.AddLength(line4)
915: stepName = "profile3.Dimensions.AddLength"
916: dimension9 = profile3.Dimensions.AddLength(line5)
917: stepName = "profile3.End"
918: validation10 = profile3.[End](8)
919: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
920: stepName = "profile3.Visible"
921: profile3.Visible = False
922: stepName = "helpers.BodyVolume"
923: volume11 = BodyVolume(doc)
924: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
925: array2 = TypedArray("Profile", New Object() {profile3})
926: model = doc.Models.AddFiniteExtrudedProtrusion(1, array2, PlaneSide(plane1, 2, 2), 0.012)
927: stepName = "helpers.CheckFeature"
928: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
929: stepName = "model.ExtrudedProtrusions.Item"
930: feature12 = model.ExtrudedProtrusions.Item(1)
            Case "P02a"
932: stepName = "helpers.BasePlane"
933: plane1 = BasePlane(doc, "XZ")
934: stepName = "doc.ProfileSets.Add"
935: ps2 = doc.ProfileSets.Add()
936: stepName = "ps2.Profiles.Add"
937: profile3 = ps2.Profiles.Add(plane1)
938: stepName = "profile3.Lines2d.AddBy2Points"
939: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1))
940: stepName = "profile3.Lines2d.AddBy2Points"
941: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.04, 0), Coordinate(profile3, 0.03, 0.0, 0.04, 1))
942: stepName = "profile3.Lines2d.AddBy2Points"
943: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.0, 0.04, 0), Coordinate(profile3, 0.03, 0.0, 0.04, 1), Coordinate(profile3, 0.02, 0.0, 0.04, 0), Coordinate(profile3, 0.02, 0.0, 0.04, 1))
944: stepName = "profile3.Lines2d.AddBy2Points"
945: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.0, 0.04, 0), Coordinate(profile3, 0.02, 0.0, 0.04, 1), Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1))
946: stepName = "profile3.Relations2d.AddKeypoint"
947: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
948: stepName = "profile3.Relations2d.AddKeypoint"
949: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
950: stepName = "profile3.Relations2d.AddKeypoint"
951: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
952: stepName = "profile3.Relations2d.AddKeypoint"
953: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
954: stepName = "profile3.Relations2d.AddFix"
955: profile3.Relations2d.AddFix(line4)
956: stepName = "profile3.Relations2d.AddFix"
957: profile3.Relations2d.AddFix(line6)
958: stepName = "profile3.Dimensions.Constraint"
959: profile3.Dimensions.Constraint = False
960: stepName = "profile3.Dimensions.AddLength"
961: dimension8 = profile3.Dimensions.AddLength(line4)
962: stepName = "profile3.Dimensions.AddLength"
963: dimension9 = profile3.Dimensions.AddLength(line5)
964: stepName = "profile3.End"
965: validation10 = profile3.[End](8)
966: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
967: stepName = "profile3.Visible"
968: profile3.Visible = False
969: stepName = "profile3.Lines2d.AddBy2Points"
970: axisline11 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.1, 0), Coordinate(profile3, 0.0, 0.0, 0.1, 1))
971: stepName = "profile3.SetAxisOfRevolution"
972: axis12 = profile3.SetAxisOfRevolution(axisline11)
973: stepName = "helpers.BodyVolume"
974: volume13 = BodyVolume(doc)
975: stepName = "doc.Models.AddFiniteRevolvedProtrusion"
976: array3 = TypedArray("Profile", New Object() {profile3})
977: model = doc.Models.AddFiniteRevolvedProtrusion(1, array3, axis12, 2, 6.283185307179586)
978: stepName = "helpers.CheckFeature"
979: CheckFeature(doc, model, volume13, "add", "doc.Models.AddFiniteRevolvedProtrusion", True)
980: stepName = "model.RevolvedProtrusions.Item"
981: feature14 = model.RevolvedProtrusions.Item(1)
            Case "P02b"
983: stepName = "helpers.BasePlane"
984: plane1 = BasePlane(doc, "XZ")
985: stepName = "doc.ProfileSets.Add"
986: ps2 = doc.ProfileSets.Add()
987: stepName = "ps2.Profiles.Add"
988: profile3 = ps2.Profiles.Add(plane1)
989: stepName = "profile3.Lines2d.AddBy2Points"
990: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1))
991: stepName = "profile3.Lines2d.AddBy2Points"
992: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.04, 0), Coordinate(profile3, 0.03, 0.0, 0.04, 1))
993: stepName = "profile3.Lines2d.AddBy2Points"
994: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.0, 0.04, 0), Coordinate(profile3, 0.03, 0.0, 0.04, 1), Coordinate(profile3, 0.02, 0.0, 0.04, 0), Coordinate(profile3, 0.02, 0.0, 0.04, 1))
995: stepName = "profile3.Lines2d.AddBy2Points"
996: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.0, 0.04, 0), Coordinate(profile3, 0.02, 0.0, 0.04, 1), Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1))
997: stepName = "profile3.Relations2d.AddKeypoint"
998: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
999: stepName = "profile3.Relations2d.AddKeypoint"
1000: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
1001: stepName = "profile3.Relations2d.AddKeypoint"
1002: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
1003: stepName = "profile3.Relations2d.AddKeypoint"
1004: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
1005: stepName = "profile3.Relations2d.AddFix"
1006: profile3.Relations2d.AddFix(line4)
1007: stepName = "profile3.Relations2d.AddFix"
1008: profile3.Relations2d.AddFix(line6)
1009: stepName = "profile3.Dimensions.Constraint"
1010: profile3.Dimensions.Constraint = False
1011: stepName = "profile3.Dimensions.AddLength"
1012: dimension8 = profile3.Dimensions.AddLength(line4)
1013: stepName = "profile3.Dimensions.AddLength"
1014: dimension9 = profile3.Dimensions.AddLength(line5)
1015: stepName = "profile3.End"
1016: validation10 = profile3.[End](8)
1017: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
1018: stepName = "profile3.Visible"
1019: profile3.Visible = False
1020: stepName = "profile3.Lines2d.AddBy2Points"
1021: axisline11 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.1, 0), Coordinate(profile3, 0.0, 0.0, 0.1, 1))
1022: stepName = "profile3.SetAxisOfRevolution"
1023: axis12 = profile3.SetAxisOfRevolution(axisline11)
1024: stepName = "helpers.BodyVolume"
1025: volume13 = BodyVolume(doc)
1026: stepName = "doc.Models.AddFiniteRevolvedProtrusion"
1027: array4 = TypedArray("Profile", New Object() {profile3})
1028: model = doc.Models.AddFiniteRevolvedProtrusion(1, array4, axis12, 2, 4.71238898038469)
1029: stepName = "helpers.CheckFeature"
1030: CheckFeature(doc, model, volume13, "add", "doc.Models.AddFiniteRevolvedProtrusion", True)
1031: stepName = "model.RevolvedProtrusions.Item"
1032: feature14 = model.RevolvedProtrusions.Item(1)
            Case "P03a"
1034: stepName = "helpers.BasePlane"
1035: plane1 = BasePlane(doc, "XY")
1036: stepName = "doc.ProfileSets.Add"
1037: ps2 = doc.ProfileSets.Add()
1038: stepName = "ps2.Profiles.Add"
1039: profile3 = ps2.Profiles.Add(plane1)
1040: stepName = "profile3.Lines2d.AddBy2Points"
1041: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
1042: stepName = "profile3.Lines2d.AddBy2Points"
1043: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
1044: stepName = "profile3.Lines2d.AddBy2Points"
1045: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
1046: stepName = "profile3.Lines2d.AddBy2Points"
1047: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
1048: stepName = "profile3.Relations2d.AddKeypoint"
1049: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
1050: stepName = "profile3.Relations2d.AddKeypoint"
1051: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
1052: stepName = "profile3.Relations2d.AddKeypoint"
1053: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
1054: stepName = "profile3.Relations2d.AddKeypoint"
1055: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
1056: stepName = "profile3.Relations2d.AddFix"
1057: profile3.Relations2d.AddFix(line4)
1058: stepName = "profile3.Relations2d.AddFix"
1059: profile3.Relations2d.AddFix(line6)
1060: stepName = "profile3.Dimensions.Constraint"
1061: profile3.Dimensions.Constraint = False
1062: stepName = "profile3.Dimensions.AddLength"
1063: dimension8 = profile3.Dimensions.AddLength(line4)
1064: stepName = "profile3.Dimensions.AddLength"
1065: dimension9 = profile3.Dimensions.AddLength(line5)
1066: stepName = "profile3.End"
1067: validation10 = profile3.[End](8)
1068: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
1069: stepName = "profile3.Visible"
1070: profile3.Visible = False
1071: stepName = "helpers.BodyVolume"
1072: volume11 = BodyVolume(doc)
1073: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
1074: array5 = TypedArray("Profile", New Object() {profile3})
1075: model = doc.Models.AddFiniteExtrudedProtrusion(1, array5, PlaneSide(plane1, 2, 2), 0.01)
1076: stepName = "helpers.CheckFeature"
1077: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
1078: stepName = "model.ExtrudedProtrusions.Item"
1079: feature12 = model.ExtrudedProtrusions.Item(1)
1080: stepName = "helpers.FaceAt"
1081: face13 = FaceAt(model, 0.0, 0.0, 0.01, 0, 0, 1)
1082: stepName = "doc.RefPlanes.AddParallelByDistance"
1083: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
1084: stepName = "doc.ProfileSets.Add"
1085: ps15 = doc.ProfileSets.Add()
1086: stepName = "ps15.Profiles.Add"
1087: profile16 = ps15.Profiles.Add(plane14)
1088: stepName = "profile16.Holes2d.Add"
1089: point17 = profile16.Holes2d.Add(Coordinate(profile16, 0.0, 0.0, 0.01, 0), Coordinate(profile16, 0.0, 0.0, 0.01, 1))
1090: stepName = "profile16.End"
1091: validation18 = profile16.[End](1)
1092: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
1093: stepName = "profile16.Visible"
1094: profile16.Visible = False
1095: stepName = "doc.HoleDataCollection.Add"
1096: holedata19 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.005, 0.0, 0.0, 0.0, 0.0, 0)
1097: stepName = "helpers.BodyVolume"
1098: volume21 = BodyVolume(doc)
1099: stepName = "model.Holes.AddThroughAll"
1100: hole20 = model.Holes.AddThroughAll(profile16, 1, holedata19)
1101: stepName = "helpers.CheckFeature"
1102: CheckFeature(doc, hole20, volume21, "change", "model.Holes.AddThroughAll", False)
            Case "P03b"
1104: stepName = "helpers.BasePlane"
1105: plane1 = BasePlane(doc, "XY")
1106: stepName = "doc.ProfileSets.Add"
1107: ps2 = doc.ProfileSets.Add()
1108: stepName = "ps2.Profiles.Add"
1109: profile3 = ps2.Profiles.Add(plane1)
1110: stepName = "profile3.Lines2d.AddBy2Points"
1111: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
1112: stepName = "profile3.Lines2d.AddBy2Points"
1113: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
1114: stepName = "profile3.Lines2d.AddBy2Points"
1115: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
1116: stepName = "profile3.Lines2d.AddBy2Points"
1117: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
1118: stepName = "profile3.Relations2d.AddKeypoint"
1119: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
1120: stepName = "profile3.Relations2d.AddKeypoint"
1121: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
1122: stepName = "profile3.Relations2d.AddKeypoint"
1123: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
1124: stepName = "profile3.Relations2d.AddKeypoint"
1125: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
1126: stepName = "profile3.Relations2d.AddFix"
1127: profile3.Relations2d.AddFix(line4)
1128: stepName = "profile3.Relations2d.AddFix"
1129: profile3.Relations2d.AddFix(line6)
1130: stepName = "profile3.Dimensions.Constraint"
1131: profile3.Dimensions.Constraint = False
1132: stepName = "profile3.Dimensions.AddLength"
1133: dimension8 = profile3.Dimensions.AddLength(line4)
1134: stepName = "profile3.Dimensions.AddLength"
1135: dimension9 = profile3.Dimensions.AddLength(line5)
1136: stepName = "profile3.End"
1137: validation10 = profile3.[End](8)
1138: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
1139: stepName = "profile3.Visible"
1140: profile3.Visible = False
1141: stepName = "helpers.BodyVolume"
1142: volume11 = BodyVolume(doc)
1143: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
1144: array6 = TypedArray("Profile", New Object() {profile3})
1145: model = doc.Models.AddFiniteExtrudedProtrusion(1, array6, PlaneSide(plane1, 2, 2), 0.01)
1146: stepName = "helpers.CheckFeature"
1147: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
1148: stepName = "model.ExtrudedProtrusions.Item"
1149: feature12 = model.ExtrudedProtrusions.Item(1)
1150: stepName = "helpers.FaceAt"
1151: face13 = FaceAt(model, 0.0, 0.0, 0.01, 0, 0, 1)
1152: stepName = "doc.RefPlanes.AddParallelByDistance"
1153: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
1154: stepName = "doc.ProfileSets.Add"
1155: ps15 = doc.ProfileSets.Add()
1156: stepName = "ps15.Profiles.Add"
1157: profile16 = ps15.Profiles.Add(plane14)
1158: stepName = "profile16.Holes2d.Add"
1159: point17 = profile16.Holes2d.Add(Coordinate(profile16, 0.0, 0.0, 0.01, 0), Coordinate(profile16, 0.0, 0.0, 0.01, 1))
1160: stepName = "profile16.End"
1161: validation18 = profile16.[End](1)
1162: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
1163: stepName = "profile16.Visible"
1164: profile16.Visible = False
1165: stepName = "doc.HoleDataCollection.Add"
1166: holedata19 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igCounterboreHole"), 0.005, 0.009, 0.003, 0.0, 0.0, 0)
1167: stepName = "helpers.BodyVolume"
1168: volume21 = BodyVolume(doc)
1169: stepName = "model.Holes.AddThroughAll"
1170: hole20 = model.Holes.AddThroughAll(profile16, 1, holedata19)
1171: stepName = "helpers.CheckFeature"
1172: CheckFeature(doc, hole20, volume21, "change", "model.Holes.AddThroughAll", False)
            Case "P04a"
1174: stepName = "helpers.BasePlane"
1175: plane1 = BasePlane(doc, "XY")
1176: stepName = "doc.ProfileSets.Add"
1177: ps2 = doc.ProfileSets.Add()
1178: stepName = "ps2.Profiles.Add"
1179: profile3 = ps2.Profiles.Add(plane1)
1180: stepName = "profile3.Lines2d.AddBy2Points"
1181: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
1182: stepName = "profile3.Lines2d.AddBy2Points"
1183: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
1184: stepName = "profile3.Lines2d.AddBy2Points"
1185: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
1186: stepName = "profile3.Lines2d.AddBy2Points"
1187: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
1188: stepName = "profile3.Relations2d.AddKeypoint"
1189: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
1190: stepName = "profile3.Relations2d.AddKeypoint"
1191: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
1192: stepName = "profile3.Relations2d.AddKeypoint"
1193: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
1194: stepName = "profile3.Relations2d.AddKeypoint"
1195: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
1196: stepName = "profile3.Relations2d.AddFix"
1197: profile3.Relations2d.AddFix(line4)
1198: stepName = "profile3.Relations2d.AddFix"
1199: profile3.Relations2d.AddFix(line6)
1200: stepName = "profile3.Dimensions.Constraint"
1201: profile3.Dimensions.Constraint = False
1202: stepName = "profile3.Dimensions.AddLength"
1203: dimension8 = profile3.Dimensions.AddLength(line4)
1204: stepName = "profile3.Dimensions.AddLength"
1205: dimension9 = profile3.Dimensions.AddLength(line5)
1206: stepName = "profile3.End"
1207: validation10 = profile3.[End](8)
1208: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
1209: stepName = "profile3.Visible"
1210: profile3.Visible = False
1211: stepName = "helpers.BodyVolume"
1212: volume11 = BodyVolume(doc)
1213: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
1214: array7 = TypedArray("Profile", New Object() {profile3})
1215: model = doc.Models.AddFiniteExtrudedProtrusion(1, array7, PlaneSide(plane1, 2, 2), 0.01)
1216: stepName = "helpers.CheckFeature"
1217: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
1218: stepName = "model.ExtrudedProtrusions.Item"
1219: feature12 = model.ExtrudedProtrusions.Item(1)
1220: stepName = "helpers.EdgeAt"
1221: edge13 = EdgeAt(model, 0.01, 0.015, 0.005, 2)
1222: stepName = "helpers.BodyVolume"
1223: volume15 = BodyVolume(doc)
1224: stepName = "model.Rounds.Add"
1225: array8 = TypedArray("Edge", New Object() {edge13})
1226: array9 = TypedArray("Double", New Object() {0.002})
1227: round14 = model.Rounds.Add(1, array8, array9)
1228: stepName = "helpers.CheckFeature"
1229: CheckFeature(doc, round14, volume15, "change", "model.Rounds.Add", False)
            Case "P04b"
1231: stepName = "helpers.BasePlane"
1232: plane1 = BasePlane(doc, "XY")
1233: stepName = "doc.ProfileSets.Add"
1234: ps2 = doc.ProfileSets.Add()
1235: stepName = "ps2.Profiles.Add"
1236: profile3 = ps2.Profiles.Add(plane1)
1237: stepName = "profile3.Lines2d.AddBy2Points"
1238: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
1239: stepName = "profile3.Lines2d.AddBy2Points"
1240: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
1241: stepName = "profile3.Lines2d.AddBy2Points"
1242: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
1243: stepName = "profile3.Lines2d.AddBy2Points"
1244: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
1245: stepName = "profile3.Relations2d.AddKeypoint"
1246: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
1247: stepName = "profile3.Relations2d.AddKeypoint"
1248: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
1249: stepName = "profile3.Relations2d.AddKeypoint"
1250: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
1251: stepName = "profile3.Relations2d.AddKeypoint"
1252: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
1253: stepName = "profile3.Relations2d.AddFix"
1254: profile3.Relations2d.AddFix(line4)
1255: stepName = "profile3.Relations2d.AddFix"
1256: profile3.Relations2d.AddFix(line6)
1257: stepName = "profile3.Dimensions.Constraint"
1258: profile3.Dimensions.Constraint = False
1259: stepName = "profile3.Dimensions.AddLength"
1260: dimension8 = profile3.Dimensions.AddLength(line4)
1261: stepName = "profile3.Dimensions.AddLength"
1262: dimension9 = profile3.Dimensions.AddLength(line5)
1263: stepName = "profile3.End"
1264: validation10 = profile3.[End](8)
1265: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
1266: stepName = "profile3.Visible"
1267: profile3.Visible = False
1268: stepName = "helpers.BodyVolume"
1269: volume11 = BodyVolume(doc)
1270: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
1271: array10 = TypedArray("Profile", New Object() {profile3})
1272: model = doc.Models.AddFiniteExtrudedProtrusion(1, array10, PlaneSide(plane1, 2, 2), 0.01)
1273: stepName = "helpers.CheckFeature"
1274: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
1275: stepName = "model.ExtrudedProtrusions.Item"
1276: feature12 = model.ExtrudedProtrusions.Item(1)
1277: stepName = "helpers.EdgeAt"
1278: edge13 = EdgeAt(model, 0.01, 0.015, 0.005, 2)
1279: stepName = "helpers.BodyVolume"
1280: volume15 = BodyVolume(doc)
1281: stepName = "model.Rounds.Add"
1282: array11 = TypedArray("Edge", New Object() {edge13})
1283: array12 = TypedArray("Double", New Object() {0.003})
1284: round14 = model.Rounds.Add(1, array11, array12)
1285: stepName = "helpers.CheckFeature"
1286: CheckFeature(doc, round14, volume15, "change", "model.Rounds.Add", False)
            Case "P04c"
1288: stepName = "helpers.BasePlane"
1289: plane1 = BasePlane(doc, "XY")
1290: stepName = "doc.ProfileSets.Add"
1291: ps2 = doc.ProfileSets.Add()
1292: stepName = "ps2.Profiles.Add"
1293: profile3 = ps2.Profiles.Add(plane1)
1294: stepName = "profile3.Lines2d.AddBy2Points"
1295: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
1296: stepName = "profile3.Lines2d.AddBy2Points"
1297: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
1298: stepName = "profile3.Lines2d.AddBy2Points"
1299: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
1300: stepName = "profile3.Lines2d.AddBy2Points"
1301: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
1302: stepName = "profile3.Relations2d.AddKeypoint"
1303: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
1304: stepName = "profile3.Relations2d.AddKeypoint"
1305: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
1306: stepName = "profile3.Relations2d.AddKeypoint"
1307: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
1308: stepName = "profile3.Relations2d.AddKeypoint"
1309: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
1310: stepName = "profile3.Relations2d.AddFix"
1311: profile3.Relations2d.AddFix(line4)
1312: stepName = "profile3.Relations2d.AddFix"
1313: profile3.Relations2d.AddFix(line6)
1314: stepName = "profile3.Dimensions.Constraint"
1315: profile3.Dimensions.Constraint = False
1316: stepName = "profile3.Dimensions.AddLength"
1317: dimension8 = profile3.Dimensions.AddLength(line4)
1318: stepName = "profile3.Dimensions.AddLength"
1319: dimension9 = profile3.Dimensions.AddLength(line5)
1320: stepName = "profile3.End"
1321: validation10 = profile3.[End](8)
1322: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
1323: stepName = "profile3.Visible"
1324: profile3.Visible = False
1325: stepName = "helpers.BodyVolume"
1326: volume11 = BodyVolume(doc)
1327: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
1328: array13 = TypedArray("Profile", New Object() {profile3})
1329: model = doc.Models.AddFiniteExtrudedProtrusion(1, array13, PlaneSide(plane1, 2, 2), 0.01)
1330: stepName = "helpers.CheckFeature"
1331: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
1332: stepName = "model.ExtrudedProtrusions.Item"
1333: feature12 = model.ExtrudedProtrusions.Item(1)
1334: stepName = "helpers.EdgeAt"
1335: edge13 = EdgeAt(model, 0.01, 0.015, 0.005, 2)
1336: stepName = "helpers.EdgeAt"
1337: edge14 = EdgeAt(model, -0.01, 0.015, 0.005, 2)
1338: stepName = "helpers.BodyVolume"
1339: volume16 = BodyVolume(doc)
1340: stepName = "model.Rounds.Add"
1341: array14 = TypedArray("Edge", New Object() {edge13, edge14})
1342: array15 = TypedArray("Double", New Object() {0.002, 0.002})
1343: round15 = model.Rounds.Add(2, array14, array15)
1344: stepName = "helpers.CheckFeature"
1345: CheckFeature(doc, round15, volume16, "change", "model.Rounds.Add", False)
            Case "P04d"
1347: stepName = "helpers.BasePlane"
1348: plane1 = BasePlane(doc, "XY")
1349: stepName = "doc.ProfileSets.Add"
1350: ps2 = doc.ProfileSets.Add()
1351: stepName = "ps2.Profiles.Add"
1352: profile3 = ps2.Profiles.Add(plane1)
1353: stepName = "profile3.Lines2d.AddBy2Points"
1354: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
1355: stepName = "profile3.Lines2d.AddBy2Points"
1356: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
1357: stepName = "profile3.Lines2d.AddBy2Points"
1358: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
1359: stepName = "profile3.Lines2d.AddBy2Points"
1360: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
1361: stepName = "profile3.Relations2d.AddKeypoint"
1362: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
1363: stepName = "profile3.Relations2d.AddKeypoint"
1364: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
1365: stepName = "profile3.Relations2d.AddKeypoint"
1366: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
1367: stepName = "profile3.Relations2d.AddKeypoint"
1368: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
1369: stepName = "profile3.Relations2d.AddFix"
1370: profile3.Relations2d.AddFix(line4)
1371: stepName = "profile3.Relations2d.AddFix"
1372: profile3.Relations2d.AddFix(line6)
1373: stepName = "profile3.Dimensions.Constraint"
1374: profile3.Dimensions.Constraint = False
1375: stepName = "profile3.Dimensions.AddLength"
1376: dimension8 = profile3.Dimensions.AddLength(line4)
1377: stepName = "profile3.Dimensions.AddLength"
1378: dimension9 = profile3.Dimensions.AddLength(line5)
1379: stepName = "profile3.End"
1380: validation10 = profile3.[End](8)
1381: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
1382: stepName = "profile3.Visible"
1383: profile3.Visible = False
1384: stepName = "helpers.BodyVolume"
1385: volume11 = BodyVolume(doc)
1386: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
1387: array16 = TypedArray("Profile", New Object() {profile3})
1388: model = doc.Models.AddFiniteExtrudedProtrusion(1, array16, PlaneSide(plane1, 2, 2), 0.01)
1389: stepName = "helpers.CheckFeature"
1390: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
1391: stepName = "model.ExtrudedProtrusions.Item"
1392: feature12 = model.ExtrudedProtrusions.Item(1)
1393: stepName = "helpers.EdgeAt"
1394: edge13 = EdgeAt(model, 0.01, 0.015, 0.005, 2)
1395: stepName = "helpers.VertexAt"
1396: vertex14 = VertexAt(edge13, 0.01, 0.015, 0.0)
1397: stepName = "helpers.VertexAt"
1398: vertex15 = VertexAt(edge13, 0.01, 0.015, 0.01)
1399: stepName = "helpers.BodyVolume"
1400: volume17 = BodyVolume(doc)
1401: stepName = "model.Rounds.AddVariable"
1402: array17 = TypedArray("Edge", New Object() {edge13})
1403: array18 = TypedArray("Vertex", New Object() {vertex14, vertex15})
1404: array19 = TypedArray("Double", New Object() {0.001, 0.003})
1405: round16 = model.Rounds.AddVariable(1, array17, 2, array18, array19)
1406: stepName = "helpers.CheckFeature"
1407: CheckFeature(doc, round16, volume17, "change", "model.Rounds.AddVariable", False)
            Case "P04e"
1409: stepName = "helpers.BasePlane"
1410: plane1 = BasePlane(doc, "XY")
1411: stepName = "doc.ProfileSets.Add"
1412: ps2 = doc.ProfileSets.Add()
1413: stepName = "ps2.Profiles.Add"
1414: profile3 = ps2.Profiles.Add(plane1)
1415: stepName = "profile3.Lines2d.AddBy2Points"
1416: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
1417: stepName = "profile3.Lines2d.AddBy2Points"
1418: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
1419: stepName = "profile3.Lines2d.AddBy2Points"
1420: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
1421: stepName = "profile3.Lines2d.AddBy2Points"
1422: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
1423: stepName = "profile3.Relations2d.AddKeypoint"
1424: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
1425: stepName = "profile3.Relations2d.AddKeypoint"
1426: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
1427: stepName = "profile3.Relations2d.AddKeypoint"
1428: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
1429: stepName = "profile3.Relations2d.AddKeypoint"
1430: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
1431: stepName = "profile3.Relations2d.AddFix"
1432: profile3.Relations2d.AddFix(line4)
1433: stepName = "profile3.Relations2d.AddFix"
1434: profile3.Relations2d.AddFix(line6)
1435: stepName = "profile3.Dimensions.Constraint"
1436: profile3.Dimensions.Constraint = False
1437: stepName = "profile3.Dimensions.AddLength"
1438: dimension8 = profile3.Dimensions.AddLength(line4)
1439: stepName = "profile3.Dimensions.AddLength"
1440: dimension9 = profile3.Dimensions.AddLength(line5)
1441: stepName = "profile3.End"
1442: validation10 = profile3.[End](8)
1443: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
1444: stepName = "profile3.Visible"
1445: profile3.Visible = False
1446: stepName = "helpers.BodyVolume"
1447: volume11 = BodyVolume(doc)
1448: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
1449: array20 = TypedArray("Profile", New Object() {profile3})
1450: model = doc.Models.AddFiniteExtrudedProtrusion(1, array20, PlaneSide(plane1, 2, 2), 0.01)
1451: stepName = "helpers.CheckFeature"
1452: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
1453: stepName = "model.ExtrudedProtrusions.Item"
1454: feature12 = model.ExtrudedProtrusions.Item(1)
1455: stepName = "helpers.EdgeAt"
1456: edge13 = EdgeAt(model, 0.01, 0.015, 0.005, 2)
1457: stepName = "helpers.VertexAt"
1458: vertex14 = VertexAt(edge13, 0.01, 0.015, 0.0)
1459: stepName = "helpers.VertexAt"
1460: vertex15 = VertexAt(edge13, 0.01, 0.015, 0.01)
1461: stepName = "helpers.BodyVolume"
1462: volume17 = BodyVolume(doc)
1463: stepName = "model.Rounds.AddVariable"
1464: array21 = TypedArray("Edge", New Object() {edge13})
1465: array22 = TypedArray("Vertex", New Object() {vertex14, vertex15})
1466: array23 = TypedArray("Double", New Object() {0.003, 0.001})
1467: round16 = model.Rounds.AddVariable(1, array21, 2, array22, array23)
1468: stepName = "helpers.CheckFeature"
1469: CheckFeature(doc, round16, volume17, "change", "model.Rounds.AddVariable", False)
            Case "P05a"
1471: stepName = "helpers.BasePlane"
1472: plane1 = BasePlane(doc, "XY")
1473: stepName = "doc.ProfileSets.Add"
1474: ps2 = doc.ProfileSets.Add()
1475: stepName = "ps2.Profiles.Add"
1476: profile3 = ps2.Profiles.Add(plane1)
1477: stepName = "profile3.Lines2d.AddBy2Points"
1478: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
1479: stepName = "profile3.Lines2d.AddBy2Points"
1480: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
1481: stepName = "profile3.Lines2d.AddBy2Points"
1482: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
1483: stepName = "profile3.Lines2d.AddBy2Points"
1484: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
1485: stepName = "profile3.Relations2d.AddKeypoint"
1486: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
1487: stepName = "profile3.Relations2d.AddKeypoint"
1488: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
1489: stepName = "profile3.Relations2d.AddKeypoint"
1490: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
1491: stepName = "profile3.Relations2d.AddKeypoint"
1492: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
1493: stepName = "profile3.Relations2d.AddFix"
1494: profile3.Relations2d.AddFix(line4)
1495: stepName = "profile3.Relations2d.AddFix"
1496: profile3.Relations2d.AddFix(line6)
1497: stepName = "profile3.Dimensions.Constraint"
1498: profile3.Dimensions.Constraint = False
1499: stepName = "profile3.Dimensions.AddLength"
1500: dimension8 = profile3.Dimensions.AddLength(line4)
1501: stepName = "profile3.Dimensions.AddLength"
1502: dimension9 = profile3.Dimensions.AddLength(line5)
1503: stepName = "profile3.End"
1504: validation10 = profile3.[End](8)
1505: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
1506: stepName = "profile3.Visible"
1507: profile3.Visible = False
1508: stepName = "helpers.BodyVolume"
1509: volume11 = BodyVolume(doc)
1510: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
1511: array24 = TypedArray("Profile", New Object() {profile3})
1512: model = doc.Models.AddFiniteExtrudedProtrusion(1, array24, PlaneSide(plane1, 2, 2), 0.01)
1513: stepName = "helpers.CheckFeature"
1514: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
1515: stepName = "model.ExtrudedProtrusions.Item"
1516: feature12 = model.ExtrudedProtrusions.Item(1)
1517: stepName = "helpers.EdgeAt"
1518: edge13 = EdgeAt(model, 0.0, 0.015, 0.01, 0)
1519: stepName = "helpers.BodyVolume"
1520: volume15 = BodyVolume(doc)
1521: stepName = "model.Chamfers.AddEqualSetback"
1522: array25 = TypedArray("Edge", New Object() {edge13})
1523: chamfer14 = model.Chamfers.AddEqualSetback(1, array25, 0.001)
1524: stepName = "helpers.CheckFeature"
1525: CheckFeature(doc, chamfer14, volume15, "change", "model.Chamfers.AddEqualSetback", False)
            Case "P05b"
1527: stepName = "helpers.BasePlane"
1528: plane1 = BasePlane(doc, "XY")
1529: stepName = "doc.ProfileSets.Add"
1530: ps2 = doc.ProfileSets.Add()
1531: stepName = "ps2.Profiles.Add"
1532: profile3 = ps2.Profiles.Add(plane1)
1533: stepName = "profile3.Lines2d.AddBy2Points"
1534: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
1535: stepName = "profile3.Lines2d.AddBy2Points"
1536: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
1537: stepName = "profile3.Lines2d.AddBy2Points"
1538: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
1539: stepName = "profile3.Lines2d.AddBy2Points"
1540: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
1541: stepName = "profile3.Relations2d.AddKeypoint"
1542: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
1543: stepName = "profile3.Relations2d.AddKeypoint"
1544: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
1545: stepName = "profile3.Relations2d.AddKeypoint"
1546: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
1547: stepName = "profile3.Relations2d.AddKeypoint"
1548: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
1549: stepName = "profile3.Relations2d.AddFix"
1550: profile3.Relations2d.AddFix(line4)
1551: stepName = "profile3.Relations2d.AddFix"
1552: profile3.Relations2d.AddFix(line6)
1553: stepName = "profile3.Dimensions.Constraint"
1554: profile3.Dimensions.Constraint = False
1555: stepName = "profile3.Dimensions.AddLength"
1556: dimension8 = profile3.Dimensions.AddLength(line4)
1557: stepName = "profile3.Dimensions.AddLength"
1558: dimension9 = profile3.Dimensions.AddLength(line5)
1559: stepName = "profile3.End"
1560: validation10 = profile3.[End](8)
1561: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
1562: stepName = "profile3.Visible"
1563: profile3.Visible = False
1564: stepName = "helpers.BodyVolume"
1565: volume11 = BodyVolume(doc)
1566: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
1567: array26 = TypedArray("Profile", New Object() {profile3})
1568: model = doc.Models.AddFiniteExtrudedProtrusion(1, array26, PlaneSide(plane1, 2, 2), 0.01)
1569: stepName = "helpers.CheckFeature"
1570: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
1571: stepName = "model.ExtrudedProtrusions.Item"
1572: feature12 = model.ExtrudedProtrusions.Item(1)
1573: stepName = "helpers.EdgeAt"
1574: edge13 = EdgeAt(model, 0.0, 0.015, 0.01, 0)
1575: stepName = "helpers.BodyVolume"
1576: volume15 = BodyVolume(doc)
1577: stepName = "model.Chamfers.AddEqualSetback"
1578: array27 = TypedArray("Edge", New Object() {edge13})
1579: chamfer14 = model.Chamfers.AddEqualSetback(1, array27, 0.0015)
1580: stepName = "helpers.CheckFeature"
1581: CheckFeature(doc, chamfer14, volume15, "change", "model.Chamfers.AddEqualSetback", False)
            Case "P05c"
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
1623: array28 = TypedArray("Profile", New Object() {profile3})
1624: model = doc.Models.AddFiniteExtrudedProtrusion(1, array28, PlaneSide(plane1, 2, 2), 0.01)
1625: stepName = "helpers.CheckFeature"
1626: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
1627: stepName = "model.ExtrudedProtrusions.Item"
1628: feature12 = model.ExtrudedProtrusions.Item(1)
1629: stepName = "helpers.EdgeAt"
1630: edge13 = EdgeAt(model, 0.0, 0.015, 0.01, 0)
1631: stepName = "helpers.ChamferFace"
1632: face14 = ChamferFace(model, edge13, False)
1633: stepName = "helpers.BodyVolume"
1634: volume16 = BodyVolume(doc)
1635: stepName = "model.Chamfers.AddUnequalSetback"
1636: array29 = TypedArray("Edge", New Object() {edge13})
1637: chamfer15 = model.Chamfers.AddUnequalSetback(face14, 1, array29, 0.001, 0.002)
1638: stepName = "helpers.CheckFeature"
1639: CheckFeature(doc, chamfer15, volume16, "change", "model.Chamfers.AddUnequalSetback", False)
            Case "P05d"
1641: stepName = "helpers.BasePlane"
1642: plane1 = BasePlane(doc, "XY")
1643: stepName = "doc.ProfileSets.Add"
1644: ps2 = doc.ProfileSets.Add()
1645: stepName = "ps2.Profiles.Add"
1646: profile3 = ps2.Profiles.Add(plane1)
1647: stepName = "profile3.Lines2d.AddBy2Points"
1648: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
1649: stepName = "profile3.Lines2d.AddBy2Points"
1650: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
1651: stepName = "profile3.Lines2d.AddBy2Points"
1652: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
1653: stepName = "profile3.Lines2d.AddBy2Points"
1654: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
1655: stepName = "profile3.Relations2d.AddKeypoint"
1656: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
1657: stepName = "profile3.Relations2d.AddKeypoint"
1658: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
1659: stepName = "profile3.Relations2d.AddKeypoint"
1660: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
1661: stepName = "profile3.Relations2d.AddKeypoint"
1662: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
1663: stepName = "profile3.Relations2d.AddFix"
1664: profile3.Relations2d.AddFix(line4)
1665: stepName = "profile3.Relations2d.AddFix"
1666: profile3.Relations2d.AddFix(line6)
1667: stepName = "profile3.Dimensions.Constraint"
1668: profile3.Dimensions.Constraint = False
1669: stepName = "profile3.Dimensions.AddLength"
1670: dimension8 = profile3.Dimensions.AddLength(line4)
1671: stepName = "profile3.Dimensions.AddLength"
1672: dimension9 = profile3.Dimensions.AddLength(line5)
1673: stepName = "profile3.End"
1674: validation10 = profile3.[End](8)
1675: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
1676: stepName = "profile3.Visible"
1677: profile3.Visible = False
1678: stepName = "helpers.BodyVolume"
1679: volume11 = BodyVolume(doc)
1680: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
1681: array30 = TypedArray("Profile", New Object() {profile3})
1682: model = doc.Models.AddFiniteExtrudedProtrusion(1, array30, PlaneSide(plane1, 2, 2), 0.01)
1683: stepName = "helpers.CheckFeature"
1684: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
1685: stepName = "model.ExtrudedProtrusions.Item"
1686: feature12 = model.ExtrudedProtrusions.Item(1)
1687: stepName = "helpers.EdgeAt"
1688: edge13 = EdgeAt(model, 0.0, 0.015, 0.01, 0)
1689: stepName = "helpers.ChamferFace"
1690: face14 = ChamferFace(model, edge13, True)
1691: stepName = "helpers.BodyVolume"
1692: volume16 = BodyVolume(doc)
1693: stepName = "model.Chamfers.AddUnequalSetback"
1694: array31 = TypedArray("Edge", New Object() {edge13})
1695: chamfer15 = model.Chamfers.AddUnequalSetback(face14, 1, array31, 0.001, 0.002)
1696: stepName = "helpers.CheckFeature"
1697: CheckFeature(doc, chamfer15, volume16, "change", "model.Chamfers.AddUnequalSetback", False)
            Case "P05e"
1699: stepName = "helpers.BasePlane"
1700: plane1 = BasePlane(doc, "XY")
1701: stepName = "doc.ProfileSets.Add"
1702: ps2 = doc.ProfileSets.Add()
1703: stepName = "ps2.Profiles.Add"
1704: profile3 = ps2.Profiles.Add(plane1)
1705: stepName = "profile3.Lines2d.AddBy2Points"
1706: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
1707: stepName = "profile3.Lines2d.AddBy2Points"
1708: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
1709: stepName = "profile3.Lines2d.AddBy2Points"
1710: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
1711: stepName = "profile3.Lines2d.AddBy2Points"
1712: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
1713: stepName = "profile3.Relations2d.AddKeypoint"
1714: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
1715: stepName = "profile3.Relations2d.AddKeypoint"
1716: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
1717: stepName = "profile3.Relations2d.AddKeypoint"
1718: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
1719: stepName = "profile3.Relations2d.AddKeypoint"
1720: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
1721: stepName = "profile3.Relations2d.AddFix"
1722: profile3.Relations2d.AddFix(line4)
1723: stepName = "profile3.Relations2d.AddFix"
1724: profile3.Relations2d.AddFix(line6)
1725: stepName = "profile3.Dimensions.Constraint"
1726: profile3.Dimensions.Constraint = False
1727: stepName = "profile3.Dimensions.AddLength"
1728: dimension8 = profile3.Dimensions.AddLength(line4)
1729: stepName = "profile3.Dimensions.AddLength"
1730: dimension9 = profile3.Dimensions.AddLength(line5)
1731: stepName = "profile3.End"
1732: validation10 = profile3.[End](8)
1733: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
1734: stepName = "profile3.Visible"
1735: profile3.Visible = False
1736: stepName = "helpers.BodyVolume"
1737: volume11 = BodyVolume(doc)
1738: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
1739: array32 = TypedArray("Profile", New Object() {profile3})
1740: model = doc.Models.AddFiniteExtrudedProtrusion(1, array32, PlaneSide(plane1, 2, 2), 0.01)
1741: stepName = "helpers.CheckFeature"
1742: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
1743: stepName = "model.ExtrudedProtrusions.Item"
1744: feature12 = model.ExtrudedProtrusions.Item(1)
1745: stepName = "helpers.EdgeAt"
1746: edge13 = EdgeAt(model, 0.0, 0.015, 0.01, 0)
1747: stepName = "helpers.FaceAt"
1748: face14 = FaceAt(model, 0.0, 0.0, 0.01, 0, 0, 1)
1749: stepName = "helpers.BodyVolume"
1750: volume16 = BodyVolume(doc)
1751: stepName = "model.Chamfers.AddSetbackAngle"
1752: array33 = TypedArray("Edge", New Object() {edge13})
1753: chamfer15 = model.Chamfers.AddSetbackAngle(face14, 1, array33, 0.002, 0.5235987755982988)
1754: stepName = "helpers.CheckFeature"
1755: CheckFeature(doc, chamfer15, volume16, "change", "model.Chamfers.AddSetbackAngle", False)
            Case "P05f"
1757: stepName = "helpers.BasePlane"
1758: plane1 = BasePlane(doc, "XY")
1759: stepName = "doc.ProfileSets.Add"
1760: ps2 = doc.ProfileSets.Add()
1761: stepName = "ps2.Profiles.Add"
1762: profile3 = ps2.Profiles.Add(plane1)
1763: stepName = "profile3.Lines2d.AddBy2Points"
1764: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
1765: stepName = "profile3.Lines2d.AddBy2Points"
1766: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
1767: stepName = "profile3.Lines2d.AddBy2Points"
1768: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
1769: stepName = "profile3.Lines2d.AddBy2Points"
1770: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
1771: stepName = "profile3.Relations2d.AddKeypoint"
1772: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
1773: stepName = "profile3.Relations2d.AddKeypoint"
1774: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
1775: stepName = "profile3.Relations2d.AddKeypoint"
1776: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
1777: stepName = "profile3.Relations2d.AddKeypoint"
1778: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
1779: stepName = "profile3.Relations2d.AddFix"
1780: profile3.Relations2d.AddFix(line4)
1781: stepName = "profile3.Relations2d.AddFix"
1782: profile3.Relations2d.AddFix(line6)
1783: stepName = "profile3.Dimensions.Constraint"
1784: profile3.Dimensions.Constraint = False
1785: stepName = "profile3.Dimensions.AddLength"
1786: dimension8 = profile3.Dimensions.AddLength(line4)
1787: stepName = "profile3.Dimensions.AddLength"
1788: dimension9 = profile3.Dimensions.AddLength(line5)
1789: stepName = "profile3.End"
1790: validation10 = profile3.[End](8)
1791: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
1792: stepName = "profile3.Visible"
1793: profile3.Visible = False
1794: stepName = "helpers.BodyVolume"
1795: volume11 = BodyVolume(doc)
1796: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
1797: array34 = TypedArray("Profile", New Object() {profile3})
1798: model = doc.Models.AddFiniteExtrudedProtrusion(1, array34, PlaneSide(plane1, 2, 2), 0.01)
1799: stepName = "helpers.CheckFeature"
1800: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
1801: stepName = "model.ExtrudedProtrusions.Item"
1802: feature12 = model.ExtrudedProtrusions.Item(1)
1803: stepName = "helpers.EdgeAt"
1804: edge13 = EdgeAt(model, 0.0, 0.015, 0.01, 0)
1805: stepName = "helpers.FaceAt"
1806: face14 = FaceAt(model, 0.0, 0.0, 0.01, 0, 0, 1)
1807: stepName = "helpers.OtherFace"
1808: face15 = OtherFace(model, edge13, face14)
1809: stepName = "helpers.BodyVolume"
1810: volume17 = BodyVolume(doc)
1811: stepName = "model.Chamfers.AddSetbackAngle"
1812: array35 = TypedArray("Edge", New Object() {edge13})
1813: chamfer16 = model.Chamfers.AddSetbackAngle(face15, 1, array35, 0.002, 0.5235987755982988)
1814: stepName = "helpers.CheckFeature"
1815: CheckFeature(doc, chamfer16, volume17, "change", "model.Chamfers.AddSetbackAngle", False)
            Case "P06a"
1817: stepName = "helpers.BasePlane"
1818: plane1 = BasePlane(doc, "XY")
1819: stepName = "doc.ProfileSets.Add"
1820: ps2 = doc.ProfileSets.Add()
1821: stepName = "ps2.Profiles.Add"
1822: profile3 = ps2.Profiles.Add(plane1)
1823: stepName = "profile3.Lines2d.AddBy2Points"
1824: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
1825: stepName = "profile3.Lines2d.AddBy2Points"
1826: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
1827: stepName = "profile3.Lines2d.AddBy2Points"
1828: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
1829: stepName = "profile3.Lines2d.AddBy2Points"
1830: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
1831: stepName = "profile3.Relations2d.AddKeypoint"
1832: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
1833: stepName = "profile3.Relations2d.AddKeypoint"
1834: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
1835: stepName = "profile3.Relations2d.AddKeypoint"
1836: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
1837: stepName = "profile3.Relations2d.AddKeypoint"
1838: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
1839: stepName = "profile3.Relations2d.AddFix"
1840: profile3.Relations2d.AddFix(line4)
1841: stepName = "profile3.Relations2d.AddFix"
1842: profile3.Relations2d.AddFix(line6)
1843: stepName = "profile3.Dimensions.Constraint"
1844: profile3.Dimensions.Constraint = False
1845: stepName = "profile3.Dimensions.AddLength"
1846: dimension8 = profile3.Dimensions.AddLength(line4)
1847: stepName = "profile3.Dimensions.AddLength"
1848: dimension9 = profile3.Dimensions.AddLength(line5)
1849: stepName = "profile3.End"
1850: validation10 = profile3.[End](8)
1851: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
1852: stepName = "profile3.Visible"
1853: profile3.Visible = False
1854: stepName = "helpers.BodyVolume"
1855: volume11 = BodyVolume(doc)
1856: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
1857: array36 = TypedArray("Profile", New Object() {profile3})
1858: model = doc.Models.AddFiniteExtrudedProtrusion(1, array36, PlaneSide(plane1, 2, 2), 0.01)
1859: stepName = "helpers.CheckFeature"
1860: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
1861: stepName = "model.ExtrudedProtrusions.Item"
1862: feature12 = model.ExtrudedProtrusions.Item(1)
1863: stepName = "helpers.FaceAt"
1864: face14 = FaceAt(model, 0.0, 0.0, 0.01, 0, 0, 1)
1865: stepName = "helpers.BodyVolume"
1866: volume15 = BodyVolume(doc)
1867: stepName = "model.Thinwalls.Add"
1868: array37 = TypedArray("Face", New Object() {face14})
1869: thinwall13 = model.Thinwalls.Add(ApiConstant("FeaturePropertyConstants", "igInside"), 0.0015, array37)
1870: stepName = "helpers.CheckFeature"
1871: CheckFeature(doc, thinwall13, volume15, "change", "model.Thinwalls.Add", False)
            Case "P06b"
1873: stepName = "helpers.BasePlane"
1874: plane1 = BasePlane(doc, "XY")
1875: stepName = "doc.ProfileSets.Add"
1876: ps2 = doc.ProfileSets.Add()
1877: stepName = "ps2.Profiles.Add"
1878: profile3 = ps2.Profiles.Add(plane1)
1879: stepName = "profile3.Lines2d.AddBy2Points"
1880: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
1881: stepName = "profile3.Lines2d.AddBy2Points"
1882: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
1883: stepName = "profile3.Lines2d.AddBy2Points"
1884: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
1885: stepName = "profile3.Lines2d.AddBy2Points"
1886: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
1887: stepName = "profile3.Relations2d.AddKeypoint"
1888: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
1889: stepName = "profile3.Relations2d.AddKeypoint"
1890: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
1891: stepName = "profile3.Relations2d.AddKeypoint"
1892: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
1893: stepName = "profile3.Relations2d.AddKeypoint"
1894: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
1895: stepName = "profile3.Relations2d.AddFix"
1896: profile3.Relations2d.AddFix(line4)
1897: stepName = "profile3.Relations2d.AddFix"
1898: profile3.Relations2d.AddFix(line6)
1899: stepName = "profile3.Dimensions.Constraint"
1900: profile3.Dimensions.Constraint = False
1901: stepName = "profile3.Dimensions.AddLength"
1902: dimension8 = profile3.Dimensions.AddLength(line4)
1903: stepName = "profile3.Dimensions.AddLength"
1904: dimension9 = profile3.Dimensions.AddLength(line5)
1905: stepName = "profile3.End"
1906: validation10 = profile3.[End](8)
1907: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
1908: stepName = "profile3.Visible"
1909: profile3.Visible = False
1910: stepName = "helpers.BodyVolume"
1911: volume11 = BodyVolume(doc)
1912: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
1913: array38 = TypedArray("Profile", New Object() {profile3})
1914: model = doc.Models.AddFiniteExtrudedProtrusion(1, array38, PlaneSide(plane1, 2, 2), 0.01)
1915: stepName = "helpers.CheckFeature"
1916: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
1917: stepName = "model.ExtrudedProtrusions.Item"
1918: feature12 = model.ExtrudedProtrusions.Item(1)
1919: stepName = "helpers.FaceAt"
1920: face14 = FaceAt(model, 0.0, 0.0, 0.01, 0, 0, 1)
1921: stepName = "helpers.BodyVolume"
1922: volume15 = BodyVolume(doc)
1923: stepName = "model.Thinwalls.Add"
1924: array39 = TypedArray("Face", New Object() {face14})
1925: thinwall13 = model.Thinwalls.Add(ApiConstant("FeaturePropertyConstants", "igInside"), 0.002, array39)
1926: stepName = "helpers.CheckFeature"
1927: CheckFeature(doc, thinwall13, volume15, "change", "model.Thinwalls.Add", False)
            Case "P07a"
1929: stepName = "helpers.BasePlane"
1930: plane1 = BasePlane(doc, "XY")
1931: stepName = "doc.ProfileSets.Add"
1932: ps2 = doc.ProfileSets.Add()
1933: stepName = "ps2.Profiles.Add"
1934: profile3 = ps2.Profiles.Add(plane1)
1935: stepName = "profile3.Lines2d.AddBy2Points"
1936: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.06, 0.0, 0.0, 0), Coordinate(profile3, 0.06, 0.0, 0.0, 1))
1937: stepName = "profile3.Lines2d.AddBy2Points"
1938: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.06, 0.0, 0.0, 0), Coordinate(profile3, 0.06, 0.0, 0.0, 1), Coordinate(profile3, 0.06, 0.04, 0.0, 0), Coordinate(profile3, 0.06, 0.04, 0.0, 1))
1939: stepName = "profile3.Lines2d.AddBy2Points"
1940: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.06, 0.04, 0.0, 0), Coordinate(profile3, 0.06, 0.04, 0.0, 1), Coordinate(profile3, 0.0, 0.04, 0.0, 0), Coordinate(profile3, 0.0, 0.04, 0.0, 1))
1941: stepName = "profile3.Lines2d.AddBy2Points"
1942: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.04, 0.0, 0), Coordinate(profile3, 0.0, 0.04, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
1943: stepName = "profile3.Relations2d.AddKeypoint"
1944: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
1945: stepName = "profile3.Relations2d.AddKeypoint"
1946: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
1947: stepName = "profile3.Relations2d.AddKeypoint"
1948: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
1949: stepName = "profile3.Relations2d.AddKeypoint"
1950: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
1951: stepName = "profile3.Relations2d.AddFix"
1952: profile3.Relations2d.AddFix(line4)
1953: stepName = "profile3.Relations2d.AddFix"
1954: profile3.Relations2d.AddFix(line6)
1955: stepName = "profile3.Dimensions.Constraint"
1956: profile3.Dimensions.Constraint = False
1957: stepName = "profile3.Dimensions.AddLength"
1958: dimension8 = profile3.Dimensions.AddLength(line4)
1959: stepName = "profile3.Dimensions.AddLength"
1960: dimension9 = profile3.Dimensions.AddLength(line5)
1961: stepName = "profile3.End"
1962: validation10 = profile3.[End](8)
1963: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
1964: stepName = "profile3.Visible"
1965: profile3.Visible = False
1966: stepName = "helpers.BodyVolume"
1967: volume11 = BodyVolume(doc)
1968: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
1969: array40 = TypedArray("Profile", New Object() {profile3})
1970: model = doc.Models.AddFiniteExtrudedProtrusion(1, array40, PlaneSide(plane1, 2, 2), 0.005)
1971: stepName = "helpers.CheckFeature"
1972: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
1973: stepName = "model.ExtrudedProtrusions.Item"
1974: feature12 = model.ExtrudedProtrusions.Item(1)
1975: stepName = "helpers.FaceAt"
1976: face13 = FaceAt(model, 0.005, 0.005, 0.005, 0, 0, 1)
1977: stepName = "doc.RefPlanes.AddParallelByDistance"
1978: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
1979: stepName = "doc.ProfileSets.Add"
1980: ps15 = doc.ProfileSets.Add()
1981: stepName = "ps15.Profiles.Add"
1982: profile16 = ps15.Profiles.Add(plane14)
1983: stepName = "profile16.Holes2d.Add"
1984: point17 = profile16.Holes2d.Add(Coordinate(profile16, 0.005, 0.005, 0.005, 0), Coordinate(profile16, 0.005, 0.005, 0.005, 1))
1985: stepName = "profile16.End"
1986: validation18 = profile16.[End](1)
1987: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
1988: stepName = "profile16.Visible"
1989: profile16.Visible = False
1990: stepName = "doc.HoleDataCollection.Add"
1991: holedata19 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.004, 0.0, 0.0, 0.0, 0.0, 0)
1992: stepName = "helpers.BodyVolume"
1993: volume21 = BodyVolume(doc)
1994: stepName = "model.Holes.AddThroughAll"
1995: hole20 = model.Holes.AddThroughAll(profile16, 1, holedata19)
1996: stepName = "helpers.CheckFeature"
1997: CheckFeature(doc, hole20, volume21, "change", "model.Holes.AddThroughAll", False)
1998: stepName = "helpers.BasePlane"
1999: plane22 = BasePlane(doc, "XY")
2000: stepName = "helpers.BodyVolume"
2001: volume24 = BodyVolume(doc)
2002: stepName = "model.Patterns.AddByRectangular"
2003: array41 = TypedArray("Hole", New Object() {hole20})
2004: pattern23 = model.Patterns.AddByRectangular(1, array41, plane22, 3, 2, 0.01, 0.01, 0, ApiConstant("PatternOffsetTypeConstants", "sePatternFixedOffset"), 0)
2005: stepName = "helpers.CheckFeature"
2006: CheckFeature(doc, pattern23, volume24, "change", "model.Patterns.AddByRectangular", False)
            Case "P07b"
2008: stepName = "helpers.BasePlane"
2009: plane1 = BasePlane(doc, "XY")
2010: stepName = "doc.ProfileSets.Add"
2011: ps2 = doc.ProfileSets.Add()
2012: stepName = "ps2.Profiles.Add"
2013: profile3 = ps2.Profiles.Add(plane1)
2014: stepName = "profile3.Lines2d.AddBy2Points"
2015: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.06, 0.0, 0.0, 0), Coordinate(profile3, 0.06, 0.0, 0.0, 1))
2016: stepName = "profile3.Lines2d.AddBy2Points"
2017: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.06, 0.0, 0.0, 0), Coordinate(profile3, 0.06, 0.0, 0.0, 1), Coordinate(profile3, 0.06, 0.04, 0.0, 0), Coordinate(profile3, 0.06, 0.04, 0.0, 1))
2018: stepName = "profile3.Lines2d.AddBy2Points"
2019: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.06, 0.04, 0.0, 0), Coordinate(profile3, 0.06, 0.04, 0.0, 1), Coordinate(profile3, 0.0, 0.04, 0.0, 0), Coordinate(profile3, 0.0, 0.04, 0.0, 1))
2020: stepName = "profile3.Lines2d.AddBy2Points"
2021: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.04, 0.0, 0), Coordinate(profile3, 0.0, 0.04, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
2022: stepName = "profile3.Relations2d.AddKeypoint"
2023: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
2024: stepName = "profile3.Relations2d.AddKeypoint"
2025: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
2026: stepName = "profile3.Relations2d.AddKeypoint"
2027: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
2028: stepName = "profile3.Relations2d.AddKeypoint"
2029: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
2030: stepName = "profile3.Relations2d.AddFix"
2031: profile3.Relations2d.AddFix(line4)
2032: stepName = "profile3.Relations2d.AddFix"
2033: profile3.Relations2d.AddFix(line6)
2034: stepName = "profile3.Dimensions.Constraint"
2035: profile3.Dimensions.Constraint = False
2036: stepName = "profile3.Dimensions.AddLength"
2037: dimension8 = profile3.Dimensions.AddLength(line4)
2038: stepName = "profile3.Dimensions.AddLength"
2039: dimension9 = profile3.Dimensions.AddLength(line5)
2040: stepName = "profile3.End"
2041: validation10 = profile3.[End](8)
2042: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
2043: stepName = "profile3.Visible"
2044: profile3.Visible = False
2045: stepName = "helpers.BodyVolume"
2046: volume11 = BodyVolume(doc)
2047: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
2048: array42 = TypedArray("Profile", New Object() {profile3})
2049: model = doc.Models.AddFiniteExtrudedProtrusion(1, array42, PlaneSide(plane1, 2, 2), 0.005)
2050: stepName = "helpers.CheckFeature"
2051: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
2052: stepName = "model.ExtrudedProtrusions.Item"
2053: feature12 = model.ExtrudedProtrusions.Item(1)
2054: stepName = "helpers.FaceAt"
2055: face13 = FaceAt(model, 0.005, 0.005, 0.005, 0, 0, 1)
2056: stepName = "doc.RefPlanes.AddParallelByDistance"
2057: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
2058: stepName = "doc.ProfileSets.Add"
2059: ps15 = doc.ProfileSets.Add()
2060: stepName = "ps15.Profiles.Add"
2061: profile16 = ps15.Profiles.Add(plane14)
2062: stepName = "profile16.Holes2d.Add"
2063: point17 = profile16.Holes2d.Add(Coordinate(profile16, 0.005, 0.005, 0.005, 0), Coordinate(profile16, 0.005, 0.005, 0.005, 1))
2064: stepName = "profile16.End"
2065: validation18 = profile16.[End](1)
2066: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
2067: stepName = "profile16.Visible"
2068: profile16.Visible = False
2069: stepName = "doc.HoleDataCollection.Add"
2070: holedata19 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.004, 0.0, 0.0, 0.0, 0.0, 0)
2071: stepName = "helpers.BodyVolume"
2072: volume21 = BodyVolume(doc)
2073: stepName = "model.Holes.AddThroughAll"
2074: hole20 = model.Holes.AddThroughAll(profile16, 1, holedata19)
2075: stepName = "helpers.CheckFeature"
2076: CheckFeature(doc, hole20, volume21, "change", "model.Holes.AddThroughAll", False)
2077: stepName = "helpers.BasePlane"
2078: plane22 = BasePlane(doc, "XY")
2079: stepName = "helpers.BodyVolume"
2080: volume24 = BodyVolume(doc)
2081: stepName = "model.Patterns.AddByRectangular"
2082: array43 = TypedArray("Hole", New Object() {hole20})
2083: pattern23 = model.Patterns.AddByRectangular(1, array43, plane22, 4, 2, 0.01, 0.01, 0, ApiConstant("PatternOffsetTypeConstants", "sePatternFixedOffset"), 0)
2084: stepName = "helpers.CheckFeature"
2085: CheckFeature(doc, pattern23, volume24, "change", "model.Patterns.AddByRectangular", False)
            Case "P08a"
2087: stepName = "helpers.BasePlane"
2088: plane1 = BasePlane(doc, "XY")
2089: stepName = "doc.ProfileSets.Add"
2090: ps2 = doc.ProfileSets.Add()
2091: stepName = "ps2.Profiles.Add"
2092: profile3 = ps2.Profiles.Add(plane1)
2093: stepName = "profile3.Circles2d.AddByCenterRadius"
2094: circle4 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), 0.03)
2095: stepName = "profile3.Relations2d.AddFix"
2096: profile3.Relations2d.AddFix(circle4)
2097: stepName = "profile3.Dimensions.Constraint"
2098: profile3.Dimensions.Constraint = False
2099: stepName = "profile3.Dimensions.AddCircularDiameter"
2100: dimension5 = profile3.Dimensions.AddCircularDiameter(circle4)
2101: stepName = "profile3.End"
2102: validation6 = profile3.[End](8)
2103: If CInt(validation6) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation6))
2104: stepName = "profile3.Visible"
2105: profile3.Visible = False
2106: stepName = "helpers.BodyVolume"
2107: volume7 = BodyVolume(doc)
2108: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
2109: array44 = TypedArray("Profile", New Object() {profile3})
2110: model = doc.Models.AddFiniteExtrudedProtrusion(1, array44, PlaneSide(plane1, 2, 2), 0.005)
2111: stepName = "helpers.CheckFeature"
2112: CheckFeature(doc, model, volume7, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
2113: stepName = "model.ExtrudedProtrusions.Item"
2114: feature8 = model.ExtrudedProtrusions.Item(1)
2115: stepName = "helpers.FaceAt"
2116: face9 = FaceAt(model, 0.02, 0.0, 0.005, 0, 0, 1)
2117: stepName = "doc.RefPlanes.AddParallelByDistance"
2118: plane10 = doc.RefPlanes.AddParallelByDistance(face9, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
2119: stepName = "doc.ProfileSets.Add"
2120: ps11 = doc.ProfileSets.Add()
2121: stepName = "ps11.Profiles.Add"
2122: profile12 = ps11.Profiles.Add(plane10)
2123: stepName = "profile12.Holes2d.Add"
2124: point13 = profile12.Holes2d.Add(Coordinate(profile12, 0.02, 0.0, 0.005, 0), Coordinate(profile12, 0.02, 0.0, 0.005, 1))
2125: stepName = "profile12.End"
2126: validation14 = profile12.[End](1)
2127: If CInt(validation14) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation14))
2128: stepName = "profile12.Visible"
2129: profile12.Visible = False
2130: stepName = "doc.HoleDataCollection.Add"
2131: holedata15 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.006, 0.0, 0.0, 0.0, 0.0, 0)
2132: stepName = "helpers.BodyVolume"
2133: volume17 = BodyVolume(doc)
2134: stepName = "model.Holes.AddThroughAll"
2135: hole16 = model.Holes.AddThroughAll(profile12, 1, holedata15)
2136: stepName = "helpers.CheckFeature"
2137: CheckFeature(doc, hole16, volume17, "change", "model.Holes.AddThroughAll", False)
2138: stepName = "helpers.BasePlane"
2139: plane18 = BasePlane(doc, "XY")
2140: stepName = "helpers.BodyVolume"
2141: volume20 = BodyVolume(doc)
2142: stepName = "model.Patterns.AddByCircular"
2143: array45 = TypedArray("Hole", New Object() {hole16})
2144: array46 = TypedArray("Double", New Object() {0, 0, 0})
2145: pattern19 = model.Patterns.AddByCircular(1, array45, plane18, 6, 1.0471975511965976, array46, ApiConstant("PatternOffsetTypeConstants", "sePatternFixedOffset"), ApiConstant("PatternCurveAnchorSideConstants", "sePatternCurveLeftSide"), False)
2146: stepName = "helpers.CheckFeature"
2147: CheckFeature(doc, pattern19, volume20, "change", "model.Patterns.AddByCircular", False)
            Case "P08b"
2149: stepName = "helpers.BasePlane"
2150: plane1 = BasePlane(doc, "XY")
2151: stepName = "doc.ProfileSets.Add"
2152: ps2 = doc.ProfileSets.Add()
2153: stepName = "ps2.Profiles.Add"
2154: profile3 = ps2.Profiles.Add(plane1)
2155: stepName = "profile3.Circles2d.AddByCenterRadius"
2156: circle4 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), 0.03)
2157: stepName = "profile3.Relations2d.AddFix"
2158: profile3.Relations2d.AddFix(circle4)
2159: stepName = "profile3.Dimensions.Constraint"
2160: profile3.Dimensions.Constraint = False
2161: stepName = "profile3.Dimensions.AddCircularDiameter"
2162: dimension5 = profile3.Dimensions.AddCircularDiameter(circle4)
2163: stepName = "profile3.End"
2164: validation6 = profile3.[End](8)
2165: If CInt(validation6) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation6))
2166: stepName = "profile3.Visible"
2167: profile3.Visible = False
2168: stepName = "helpers.BodyVolume"
2169: volume7 = BodyVolume(doc)
2170: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
2171: array47 = TypedArray("Profile", New Object() {profile3})
2172: model = doc.Models.AddFiniteExtrudedProtrusion(1, array47, PlaneSide(plane1, 2, 2), 0.005)
2173: stepName = "helpers.CheckFeature"
2174: CheckFeature(doc, model, volume7, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
2175: stepName = "model.ExtrudedProtrusions.Item"
2176: feature8 = model.ExtrudedProtrusions.Item(1)
2177: stepName = "helpers.FaceAt"
2178: face9 = FaceAt(model, 0.02, 0.0, 0.005, 0, 0, 1)
2179: stepName = "doc.RefPlanes.AddParallelByDistance"
2180: plane10 = doc.RefPlanes.AddParallelByDistance(face9, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
2181: stepName = "doc.ProfileSets.Add"
2182: ps11 = doc.ProfileSets.Add()
2183: stepName = "ps11.Profiles.Add"
2184: profile12 = ps11.Profiles.Add(plane10)
2185: stepName = "profile12.Holes2d.Add"
2186: point13 = profile12.Holes2d.Add(Coordinate(profile12, 0.02, 0.0, 0.005, 0), Coordinate(profile12, 0.02, 0.0, 0.005, 1))
2187: stepName = "profile12.End"
2188: validation14 = profile12.[End](1)
2189: If CInt(validation14) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation14))
2190: stepName = "profile12.Visible"
2191: profile12.Visible = False
2192: stepName = "doc.HoleDataCollection.Add"
2193: holedata15 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.006, 0.0, 0.0, 0.0, 0.0, 0)
2194: stepName = "helpers.BodyVolume"
2195: volume17 = BodyVolume(doc)
2196: stepName = "model.Holes.AddThroughAll"
2197: hole16 = model.Holes.AddThroughAll(profile12, 1, holedata15)
2198: stepName = "helpers.CheckFeature"
2199: CheckFeature(doc, hole16, volume17, "change", "model.Holes.AddThroughAll", False)
2200: stepName = "helpers.BasePlane"
2201: plane18 = BasePlane(doc, "XY")
2202: stepName = "helpers.BodyVolume"
2203: volume20 = BodyVolume(doc)
2204: stepName = "model.Patterns.AddByCircular"
2205: array48 = TypedArray("Hole", New Object() {hole16})
2206: array49 = TypedArray("Double", New Object() {0, 0, 0})
2207: pattern19 = model.Patterns.AddByCircular(1, array48, plane18, 8, 0.7853981633974483, array49, ApiConstant("PatternOffsetTypeConstants", "sePatternFixedOffset"), ApiConstant("PatternCurveAnchorSideConstants", "sePatternCurveLeftSide"), False)
2208: stepName = "helpers.CheckFeature"
2209: CheckFeature(doc, pattern19, volume20, "change", "model.Patterns.AddByCircular", False)
            Case "P09a"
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
2244: validation10 = profile3.[End](8)
2245: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
2246: stepName = "profile3.Visible"
2247: profile3.Visible = False
2248: stepName = "helpers.BodyVolume"
2249: volume11 = BodyVolume(doc)
2250: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
2251: array50 = TypedArray("Profile", New Object() {profile3})
2252: model = doc.Models.AddFiniteExtrudedProtrusion(1, array50, PlaneSide(plane1, 2, 2), 0.01)
2253: stepName = "helpers.CheckFeature"
2254: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
2255: stepName = "model.ExtrudedProtrusions.Item"
2256: feature12 = model.ExtrudedProtrusions.Item(1)
2257: stepName = "helpers.FaceAt"
2258: face13 = FaceAt(model, 0.0, 0.015, 0.005, 0, 1, 0)
2259: stepName = "doc.RefPlanes.AddParallelByDistance"
2260: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
2261: stepName = "doc.ProfileSets.Add"
2262: ps15 = doc.ProfileSets.Add()
2263: stepName = "ps15.Profiles.Add"
2264: profile16 = ps15.Profiles.Add(plane14)
2265: stepName = "profile16.Lines2d.AddBy2Points"
2266: line17 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, -0.0025, 0.015, 0.0025, 0), Coordinate(profile16, -0.0025, 0.015, 0.0025, 1), Coordinate(profile16, 0.0025, 0.015, 0.0025, 0), Coordinate(profile16, 0.0025, 0.015, 0.0025, 1))
2267: stepName = "profile16.Lines2d.AddBy2Points"
2268: line18 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, 0.0025, 0.015, 0.0025, 0), Coordinate(profile16, 0.0025, 0.015, 0.0025, 1), Coordinate(profile16, 0.0025, 0.015, 0.0075, 0), Coordinate(profile16, 0.0025, 0.015, 0.0075, 1))
2269: stepName = "profile16.Lines2d.AddBy2Points"
2270: line19 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, 0.0025, 0.015, 0.0075, 0), Coordinate(profile16, 0.0025, 0.015, 0.0075, 1), Coordinate(profile16, -0.0025, 0.015, 0.0075, 0), Coordinate(profile16, -0.0025, 0.015, 0.0075, 1))
2271: stepName = "profile16.Lines2d.AddBy2Points"
2272: line20 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, -0.0025, 0.015, 0.0075, 0), Coordinate(profile16, -0.0025, 0.015, 0.0075, 1), Coordinate(profile16, -0.0025, 0.015, 0.0025, 0), Coordinate(profile16, -0.0025, 0.015, 0.0025, 1))
2273: stepName = "profile16.Relations2d.AddKeypoint"
2274: profile16.Relations2d.AddKeypoint(line17, 1, line18, 0)
2275: stepName = "profile16.Relations2d.AddKeypoint"
2276: profile16.Relations2d.AddKeypoint(line18, 1, line19, 0)
2277: stepName = "profile16.Relations2d.AddKeypoint"
2278: profile16.Relations2d.AddKeypoint(line19, 1, line20, 0)
2279: stepName = "profile16.Relations2d.AddKeypoint"
2280: profile16.Relations2d.AddKeypoint(line20, 1, line17, 0)
2281: stepName = "profile16.Relations2d.AddFix"
2282: profile16.Relations2d.AddFix(line17)
2283: stepName = "profile16.Relations2d.AddFix"
2284: profile16.Relations2d.AddFix(line19)
2285: stepName = "profile16.Dimensions.Constraint"
2286: profile16.Dimensions.Constraint = False
2287: stepName = "profile16.Dimensions.AddLength"
2288: dimension21 = profile16.Dimensions.AddLength(line17)
2289: stepName = "profile16.Dimensions.AddLength"
2290: dimension22 = profile16.Dimensions.AddLength(line18)
2291: stepName = "profile16.End"
2292: validation23 = profile16.[End](1)
2293: If CInt(validation23) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation23))
2294: stepName = "profile16.Visible"
2295: profile16.Visible = False
2296: stepName = "helpers.BodyVolume"
2297: volume25 = BodyVolume(doc)
2298: stepName = "model.ExtrudedProtrusions.AddFinite"
2299: feature24 = model.ExtrudedProtrusions.AddFinite(profile16, 1, PlaneSide(plane14, 1, 2), 0.005)
2300: stepName = "helpers.CheckFeature"
2301: CheckFeature(doc, feature24, volume25, "add", "model.ExtrudedProtrusions.AddFinite", False)
2302: stepName = "helpers.BasePlane"
2303: plane27 = BasePlane(doc, "XZ")
2304: stepName = "helpers.BodyVolume"
2305: volume28 = BodyVolume(doc)
2306: stepName = "model.MirrorCopies.Add"
2307: array51 = TypedArray("ExtrudedProtrusion", New Object() {feature24})
2308: mirror26 = model.MirrorCopies.Add(plane27, 1, array51)
2309: stepName = "helpers.CheckFeature"
2310: CheckFeature(doc, mirror26, volume28, "add", "model.MirrorCopies.Add", False)
            Case "P09b"
2312: stepName = "helpers.BasePlane"
2313: plane1 = BasePlane(doc, "XY")
2314: stepName = "doc.ProfileSets.Add"
2315: ps2 = doc.ProfileSets.Add()
2316: stepName = "ps2.Profiles.Add"
2317: profile3 = ps2.Profiles.Add(plane1)
2318: stepName = "profile3.Lines2d.AddBy2Points"
2319: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
2320: stepName = "profile3.Lines2d.AddBy2Points"
2321: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
2322: stepName = "profile3.Lines2d.AddBy2Points"
2323: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
2324: stepName = "profile3.Lines2d.AddBy2Points"
2325: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
2326: stepName = "profile3.Relations2d.AddKeypoint"
2327: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
2328: stepName = "profile3.Relations2d.AddKeypoint"
2329: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
2330: stepName = "profile3.Relations2d.AddKeypoint"
2331: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
2332: stepName = "profile3.Relations2d.AddKeypoint"
2333: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
2334: stepName = "profile3.Relations2d.AddFix"
2335: profile3.Relations2d.AddFix(line4)
2336: stepName = "profile3.Relations2d.AddFix"
2337: profile3.Relations2d.AddFix(line6)
2338: stepName = "profile3.Dimensions.Constraint"
2339: profile3.Dimensions.Constraint = False
2340: stepName = "profile3.Dimensions.AddLength"
2341: dimension8 = profile3.Dimensions.AddLength(line4)
2342: stepName = "profile3.Dimensions.AddLength"
2343: dimension9 = profile3.Dimensions.AddLength(line5)
2344: stepName = "profile3.End"
2345: validation10 = profile3.[End](8)
2346: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
2347: stepName = "profile3.Visible"
2348: profile3.Visible = False
2349: stepName = "helpers.BodyVolume"
2350: volume11 = BodyVolume(doc)
2351: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
2352: array52 = TypedArray("Profile", New Object() {profile3})
2353: model = doc.Models.AddFiniteExtrudedProtrusion(1, array52, PlaneSide(plane1, 2, 2), 0.01)
2354: stepName = "helpers.CheckFeature"
2355: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
2356: stepName = "model.ExtrudedProtrusions.Item"
2357: feature12 = model.ExtrudedProtrusions.Item(1)
2358: stepName = "helpers.FaceAt"
2359: face13 = FaceAt(model, 0.0, 0.015, 0.005, 0, 1, 0)
2360: stepName = "doc.RefPlanes.AddParallelByDistance"
2361: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
2362: stepName = "doc.ProfileSets.Add"
2363: ps15 = doc.ProfileSets.Add()
2364: stepName = "ps15.Profiles.Add"
2365: profile16 = ps15.Profiles.Add(plane14)
2366: stepName = "profile16.Lines2d.AddBy2Points"
2367: line17 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, -0.003, 0.015, 0.0025, 0), Coordinate(profile16, -0.003, 0.015, 0.0025, 1), Coordinate(profile16, 0.003, 0.015, 0.0025, 0), Coordinate(profile16, 0.003, 0.015, 0.0025, 1))
2368: stepName = "profile16.Lines2d.AddBy2Points"
2369: line18 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, 0.003, 0.015, 0.0025, 0), Coordinate(profile16, 0.003, 0.015, 0.0025, 1), Coordinate(profile16, 0.003, 0.015, 0.0075, 0), Coordinate(profile16, 0.003, 0.015, 0.0075, 1))
2370: stepName = "profile16.Lines2d.AddBy2Points"
2371: line19 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, 0.003, 0.015, 0.0075, 0), Coordinate(profile16, 0.003, 0.015, 0.0075, 1), Coordinate(profile16, -0.003, 0.015, 0.0075, 0), Coordinate(profile16, -0.003, 0.015, 0.0075, 1))
2372: stepName = "profile16.Lines2d.AddBy2Points"
2373: line20 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, -0.003, 0.015, 0.0075, 0), Coordinate(profile16, -0.003, 0.015, 0.0075, 1), Coordinate(profile16, -0.003, 0.015, 0.0025, 0), Coordinate(profile16, -0.003, 0.015, 0.0025, 1))
2374: stepName = "profile16.Relations2d.AddKeypoint"
2375: profile16.Relations2d.AddKeypoint(line17, 1, line18, 0)
2376: stepName = "profile16.Relations2d.AddKeypoint"
2377: profile16.Relations2d.AddKeypoint(line18, 1, line19, 0)
2378: stepName = "profile16.Relations2d.AddKeypoint"
2379: profile16.Relations2d.AddKeypoint(line19, 1, line20, 0)
2380: stepName = "profile16.Relations2d.AddKeypoint"
2381: profile16.Relations2d.AddKeypoint(line20, 1, line17, 0)
2382: stepName = "profile16.Relations2d.AddFix"
2383: profile16.Relations2d.AddFix(line17)
2384: stepName = "profile16.Relations2d.AddFix"
2385: profile16.Relations2d.AddFix(line19)
2386: stepName = "profile16.Dimensions.Constraint"
2387: profile16.Dimensions.Constraint = False
2388: stepName = "profile16.Dimensions.AddLength"
2389: dimension21 = profile16.Dimensions.AddLength(line17)
2390: stepName = "profile16.Dimensions.AddLength"
2391: dimension22 = profile16.Dimensions.AddLength(line18)
2392: stepName = "profile16.End"
2393: validation23 = profile16.[End](1)
2394: If CInt(validation23) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation23))
2395: stepName = "profile16.Visible"
2396: profile16.Visible = False
2397: stepName = "helpers.BodyVolume"
2398: volume25 = BodyVolume(doc)
2399: stepName = "model.ExtrudedProtrusions.AddFinite"
2400: feature24 = model.ExtrudedProtrusions.AddFinite(profile16, 1, PlaneSide(plane14, 1, 2), 0.005)
2401: stepName = "helpers.CheckFeature"
2402: CheckFeature(doc, feature24, volume25, "add", "model.ExtrudedProtrusions.AddFinite", False)
2403: stepName = "helpers.BasePlane"
2404: plane27 = BasePlane(doc, "XZ")
2405: stepName = "helpers.BodyVolume"
2406: volume28 = BodyVolume(doc)
2407: stepName = "model.MirrorCopies.Add"
2408: array53 = TypedArray("ExtrudedProtrusion", New Object() {feature24})
2409: mirror26 = model.MirrorCopies.Add(plane27, 1, array53)
2410: stepName = "helpers.CheckFeature"
2411: CheckFeature(doc, mirror26, volume28, "add", "model.MirrorCopies.Add", False)
            Case "P10a"
2413: stepName = "helpers.BasePlane"
2414: plane1 = BasePlane(doc, "XY")
2415: stepName = "doc.ProfileSets.Add"
2416: ps2 = doc.ProfileSets.Add()
2417: stepName = "ps2.Profiles.Add"
2418: profile3 = ps2.Profiles.Add(plane1)
2419: stepName = "profile3.Lines2d.AddBy2Points"
2420: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1))
2421: stepName = "profile3.Relations2d.AddFix"
2422: profile3.Relations2d.AddFix(line4)
2423: stepName = "profile3.Dimensions.Constraint"
2424: profile3.Dimensions.Constraint = False
2425: stepName = "profile3.Dimensions.AddLength"
2426: dimension5 = profile3.Dimensions.AddLength(line4)
2427: stepName = "profile3.Arcs2d.AddByCenterStartEnd"
2428: arc6 = profile3.Arcs2d.AddByCenterStartEnd(Coordinate(profile3, 0.03, 0.01, 0.0, 0), Coordinate(profile3, 0.03, 0.01, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1), Coordinate(profile3, 0.04, 0.01, 0.0, 0), Coordinate(profile3, 0.04, 0.01, 0.0, 1))
2429: stepName = "profile3.Relations2d.AddFix"
2430: profile3.Relations2d.AddFix(arc6)
2431: stepName = "profile3.Dimensions.Constraint"
2432: profile3.Dimensions.Constraint = False
2433: stepName = "profile3.Dimensions.AddCircularDiameter"
2434: dimension7 = profile3.Dimensions.AddCircularDiameter(arc6)
2435: stepName = "profile3.Lines2d.AddBy2Points"
2436: line8 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.04, 0.01, 0.0, 0), Coordinate(profile3, 0.04, 0.01, 0.0, 1), Coordinate(profile3, 0.04, 0.03, 0.0, 0), Coordinate(profile3, 0.04, 0.03, 0.0, 1))
2437: stepName = "profile3.Relations2d.AddFix"
2438: profile3.Relations2d.AddFix(line8)
2439: stepName = "profile3.Dimensions.Constraint"
2440: profile3.Dimensions.Constraint = False
2441: stepName = "profile3.Dimensions.AddLength"
2442: dimension9 = profile3.Dimensions.AddLength(line8)
2443: stepName = "profile3.End"
2444: validation10 = profile3.[End](8)
2445: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
2446: stepName = "profile3.Visible"
2447: profile3.Visible = False
2448: stepName = "helpers.BasePlane"
2449: plane11 = BasePlane(doc, "YZ")
2450: stepName = "doc.ProfileSets.Add"
2451: ps12 = doc.ProfileSets.Add()
2452: stepName = "ps12.Profiles.Add"
2453: profile13 = ps12.Profiles.Add(plane11)
2454: stepName = "profile13.Circles2d.AddByCenterRadius"
2455: circle14 = profile13.Circles2d.AddByCenterRadius(Coordinate(profile13, 0.0, 0.0, 0.0, 0), Coordinate(profile13, 0.0, 0.0, 0.0, 1), 0.002)
2456: stepName = "profile13.Relations2d.AddFix"
2457: profile13.Relations2d.AddFix(circle14)
2458: stepName = "profile13.Dimensions.Constraint"
2459: profile13.Dimensions.Constraint = False
2460: stepName = "profile13.Dimensions.AddCircularDiameter"
2461: dimension15 = profile13.Dimensions.AddCircularDiameter(circle14)
2462: stepName = "profile13.End"
2463: validation16 = profile13.[End](1)
2464: If CInt(validation16) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation16))
2465: stepName = "profile13.Visible"
2466: profile13.Visible = False
2467: stepName = "helpers.BodyVolume"
2468: volume17 = BodyVolume(doc)
2469: stepName = "doc.Models.AddSweptProtrusion"
2470: array54 = TypedArray("Profile", New Object() {profile3})
2471: array55 = TypedArray("Int32", New Object() {ApiConstant("FeaturePropertyConstants", "igProfileBasedCrossSection")})
2472: array56 = TypedArray("Profile", New Object() {profile13})
2473: array57 = TypedArray("Int32", New Object() {ApiConstant("FeaturePropertyConstants", "igProfileBasedCrossSection")})
2474: array58 = TypedArray("Object", New Object() {TypedArray("Double", New Object() {0, 0})})
2475: model = TrySectionShapes(doc.Models, "AddSweptProtrusion", New Object() {1, array54, array55, 1, array56, array57, array58, Nothing, ApiConstant("FeaturePropertyConstants", "igLeft"), ApiConstant("FeaturePropertyConstants", "igNone"), 0, Nothing, ApiConstant("FeaturePropertyConstants", "igNone"), 0, Nothing})
2476: stepName = "helpers.CheckFeature"
2477: CheckFeature(doc, model, volume17, "add", "doc.Models.AddSweptProtrusion", True)
2478: stepName = "model.SweptProtrusions.Item"
2479: feature18 = model.SweptProtrusions.Item(1)
            Case "P10b"
2481: stepName = "helpers.BasePlane"
2482: plane1 = BasePlane(doc, "XY")
2483: stepName = "doc.ProfileSets.Add"
2484: ps2 = doc.ProfileSets.Add()
2485: stepName = "ps2.Profiles.Add"
2486: profile3 = ps2.Profiles.Add(plane1)
2487: stepName = "profile3.Lines2d.AddBy2Points"
2488: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1))
2489: stepName = "profile3.Relations2d.AddFix"
2490: profile3.Relations2d.AddFix(line4)
2491: stepName = "profile3.Dimensions.Constraint"
2492: profile3.Dimensions.Constraint = False
2493: stepName = "profile3.Dimensions.AddLength"
2494: dimension5 = profile3.Dimensions.AddLength(line4)
2495: stepName = "profile3.Arcs2d.AddByCenterStartEnd"
2496: arc6 = profile3.Arcs2d.AddByCenterStartEnd(Coordinate(profile3, 0.03, 0.01, 0.0, 0), Coordinate(profile3, 0.03, 0.01, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1), Coordinate(profile3, 0.04, 0.01, 0.0, 0), Coordinate(profile3, 0.04, 0.01, 0.0, 1))
2497: stepName = "profile3.Relations2d.AddFix"
2498: profile3.Relations2d.AddFix(arc6)
2499: stepName = "profile3.Dimensions.Constraint"
2500: profile3.Dimensions.Constraint = False
2501: stepName = "profile3.Dimensions.AddCircularDiameter"
2502: dimension7 = profile3.Dimensions.AddCircularDiameter(arc6)
2503: stepName = "profile3.Lines2d.AddBy2Points"
2504: line8 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.04, 0.01, 0.0, 0), Coordinate(profile3, 0.04, 0.01, 0.0, 1), Coordinate(profile3, 0.04, 0.03, 0.0, 0), Coordinate(profile3, 0.04, 0.03, 0.0, 1))
2505: stepName = "profile3.Relations2d.AddFix"
2506: profile3.Relations2d.AddFix(line8)
2507: stepName = "profile3.Dimensions.Constraint"
2508: profile3.Dimensions.Constraint = False
2509: stepName = "profile3.Dimensions.AddLength"
2510: dimension9 = profile3.Dimensions.AddLength(line8)
2511: stepName = "profile3.End"
2512: validation10 = profile3.[End](8)
2513: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
2514: stepName = "profile3.Visible"
2515: profile3.Visible = False
2516: stepName = "helpers.BasePlane"
2517: plane11 = BasePlane(doc, "YZ")
2518: stepName = "doc.ProfileSets.Add"
2519: ps12 = doc.ProfileSets.Add()
2520: stepName = "ps12.Profiles.Add"
2521: profile13 = ps12.Profiles.Add(plane11)
2522: stepName = "profile13.Circles2d.AddByCenterRadius"
2523: circle14 = profile13.Circles2d.AddByCenterRadius(Coordinate(profile13, 0.0, 0.0, 0.0, 0), Coordinate(profile13, 0.0, 0.0, 0.0, 1), 0.0025)
2524: stepName = "profile13.Relations2d.AddFix"
2525: profile13.Relations2d.AddFix(circle14)
2526: stepName = "profile13.Dimensions.Constraint"
2527: profile13.Dimensions.Constraint = False
2528: stepName = "profile13.Dimensions.AddCircularDiameter"
2529: dimension15 = profile13.Dimensions.AddCircularDiameter(circle14)
2530: stepName = "profile13.End"
2531: validation16 = profile13.[End](1)
2532: If CInt(validation16) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation16))
2533: stepName = "profile13.Visible"
2534: profile13.Visible = False
2535: stepName = "helpers.BodyVolume"
2536: volume17 = BodyVolume(doc)
2537: stepName = "doc.Models.AddSweptProtrusion"
2538: array59 = TypedArray("Profile", New Object() {profile3})
2539: array60 = TypedArray("Int32", New Object() {ApiConstant("FeaturePropertyConstants", "igProfileBasedCrossSection")})
2540: array61 = TypedArray("Profile", New Object() {profile13})
2541: array62 = TypedArray("Int32", New Object() {ApiConstant("FeaturePropertyConstants", "igProfileBasedCrossSection")})
2542: array63 = TypedArray("Object", New Object() {TypedArray("Double", New Object() {0, 0})})
2543: model = TrySectionShapes(doc.Models, "AddSweptProtrusion", New Object() {1, array59, array60, 1, array61, array62, array63, Nothing, ApiConstant("FeaturePropertyConstants", "igLeft"), ApiConstant("FeaturePropertyConstants", "igNone"), 0, Nothing, ApiConstant("FeaturePropertyConstants", "igNone"), 0, Nothing})
2544: stepName = "helpers.CheckFeature"
2545: CheckFeature(doc, model, volume17, "add", "doc.Models.AddSweptProtrusion", True)
2546: stepName = "model.SweptProtrusions.Item"
2547: feature18 = model.SweptProtrusions.Item(1)
            Case "P11a"
2549: stepName = "helpers.BasePlane"
2550: plane1 = BasePlane(doc, "XY")
2551: stepName = "doc.ProfileSets.Add"
2552: ps2 = doc.ProfileSets.Add()
2553: stepName = "ps2.Profiles.Add"
2554: profile3 = ps2.Profiles.Add(plane1)
2555: stepName = "profile3.Lines2d.AddBy2Points"
2556: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.01, 0.0, 0), Coordinate(profile3, -0.01, -0.01, 0.0, 1), Coordinate(profile3, 0.01, -0.01, 0.0, 0), Coordinate(profile3, 0.01, -0.01, 0.0, 1))
2557: stepName = "profile3.Lines2d.AddBy2Points"
2558: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.01, 0.0, 0), Coordinate(profile3, 0.01, -0.01, 0.0, 1), Coordinate(profile3, 0.01, 0.01, 0.0, 0), Coordinate(profile3, 0.01, 0.01, 0.0, 1))
2559: stepName = "profile3.Lines2d.AddBy2Points"
2560: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.01, 0.0, 0), Coordinate(profile3, 0.01, 0.01, 0.0, 1), Coordinate(profile3, -0.01, 0.01, 0.0, 0), Coordinate(profile3, -0.01, 0.01, 0.0, 1))
2561: stepName = "profile3.Lines2d.AddBy2Points"
2562: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.01, 0.0, 0), Coordinate(profile3, -0.01, 0.01, 0.0, 1), Coordinate(profile3, -0.01, -0.01, 0.0, 0), Coordinate(profile3, -0.01, -0.01, 0.0, 1))
2563: stepName = "profile3.Relations2d.AddKeypoint"
2564: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
2565: stepName = "profile3.Relations2d.AddKeypoint"
2566: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
2567: stepName = "profile3.Relations2d.AddKeypoint"
2568: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
2569: stepName = "profile3.Relations2d.AddKeypoint"
2570: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
2571: stepName = "profile3.Relations2d.AddFix"
2572: profile3.Relations2d.AddFix(line4)
2573: stepName = "profile3.Relations2d.AddFix"
2574: profile3.Relations2d.AddFix(line6)
2575: stepName = "profile3.Dimensions.Constraint"
2576: profile3.Dimensions.Constraint = False
2577: stepName = "profile3.Dimensions.AddLength"
2578: dimension8 = profile3.Dimensions.AddLength(line4)
2579: stepName = "profile3.Dimensions.AddLength"
2580: dimension9 = profile3.Dimensions.AddLength(line5)
2581: stepName = "profile3.End"
2582: validation10 = profile3.[End](1)
2583: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
2584: stepName = "profile3.Visible"
2585: profile3.Visible = False
2586: stepName = "helpers.BasePlane"
2587: plane11 = BasePlane(doc, "XY")
2588: stepName = "doc.RefPlanes.AddParallelByDistance"
2589: plane12 = doc.RefPlanes.AddParallelByDistance(plane11, 0.03, PlaneSide(plane11, 2, 2))
2590: stepName = "doc.ProfileSets.Add"
2591: ps13 = doc.ProfileSets.Add()
2592: stepName = "ps13.Profiles.Add"
2593: profile14 = ps13.Profiles.Add(plane12)
2594: stepName = "profile14.Circles2d.AddByCenterRadius"
2595: circle15 = profile14.Circles2d.AddByCenterRadius(Coordinate(profile14, 0.0, 0.0, 0.03, 0), Coordinate(profile14, 0.0, 0.0, 0.03, 1), 0.005)
2596: stepName = "profile14.Relations2d.AddFix"
2597: profile14.Relations2d.AddFix(circle15)
2598: stepName = "profile14.Dimensions.Constraint"
2599: profile14.Dimensions.Constraint = False
2600: stepName = "profile14.Dimensions.AddCircularDiameter"
2601: dimension16 = profile14.Dimensions.AddCircularDiameter(circle15)
2602: stepName = "profile14.End"
2603: validation17 = profile14.[End](1)
2604: If CInt(validation17) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation17))
2605: stepName = "profile14.Visible"
2606: profile14.Visible = False
2607: stepName = "helpers.ValidateLoftSections"
2608: array64 = TypedArray("Profile", New Object() {profile3, profile14})
2609: array65 = TypedArray("Object", New Object() {plane1, plane12})
2610: ValidateLoftSections(array64, array65)
2611: stepName = "helpers.BodyVolume"
2612: volume18 = BodyVolume(doc)
2613: stepName = "doc.Models.AddLoftedProtrusion"
2614: array66 = TypedArray("Profile", New Object() {profile3, profile14})
2615: array67 = TypedArray("Int32", New Object() {ApiConstant("FeaturePropertyConstants", "igProfileBasedCrossSection"), ApiConstant("FeaturePropertyConstants", "igProfileBasedCrossSection")})
2616: array68 = TypedArray("Object", New Object() {TypedArray("Double", New Object() {Coordinate(profile3, -0.01, -0.01, 0.0, 0), Coordinate(profile3, -0.01, -0.01, 0.0, 1)}), TypedArray("Double", New Object() {0, 0})})
2617: model = TrySectionShapes(doc.Models, "AddLoftedProtrusion", New Object() {2, array66, array67, array68, Nothing, ApiConstant("FeaturePropertyConstants", "igLeft"), ApiConstant("FeaturePropertyConstants", "igNone"), 0, Nothing, ApiConstant("FeaturePropertyConstants", "igNone"), 0, Nothing, ApiConstant("FeaturePropertyConstants", "igNone"), 0, ApiConstant("FeaturePropertyConstants", "igNone"), 0})
2618: stepName = "helpers.CheckFeature"
2619: CheckFeature(doc, model, volume18, "add", "doc.Models.AddLoftedProtrusion", True)
2620: stepName = "model.LoftedProtrusions.Item"
2621: feature19 = model.LoftedProtrusions.Item(1)
            Case "P11b"
2623: stepName = "helpers.BasePlane"
2624: plane1 = BasePlane(doc, "XY")
2625: stepName = "doc.ProfileSets.Add"
2626: ps2 = doc.ProfileSets.Add()
2627: stepName = "ps2.Profiles.Add"
2628: profile3 = ps2.Profiles.Add(plane1)
2629: stepName = "profile3.Lines2d.AddBy2Points"
2630: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.01, 0.0, 0), Coordinate(profile3, -0.01, -0.01, 0.0, 1), Coordinate(profile3, 0.01, -0.01, 0.0, 0), Coordinate(profile3, 0.01, -0.01, 0.0, 1))
2631: stepName = "profile3.Lines2d.AddBy2Points"
2632: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.01, 0.0, 0), Coordinate(profile3, 0.01, -0.01, 0.0, 1), Coordinate(profile3, 0.01, 0.01, 0.0, 0), Coordinate(profile3, 0.01, 0.01, 0.0, 1))
2633: stepName = "profile3.Lines2d.AddBy2Points"
2634: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.01, 0.0, 0), Coordinate(profile3, 0.01, 0.01, 0.0, 1), Coordinate(profile3, -0.01, 0.01, 0.0, 0), Coordinate(profile3, -0.01, 0.01, 0.0, 1))
2635: stepName = "profile3.Lines2d.AddBy2Points"
2636: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.01, 0.0, 0), Coordinate(profile3, -0.01, 0.01, 0.0, 1), Coordinate(profile3, -0.01, -0.01, 0.0, 0), Coordinate(profile3, -0.01, -0.01, 0.0, 1))
2637: stepName = "profile3.Relations2d.AddKeypoint"
2638: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
2639: stepName = "profile3.Relations2d.AddKeypoint"
2640: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
2641: stepName = "profile3.Relations2d.AddKeypoint"
2642: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
2643: stepName = "profile3.Relations2d.AddKeypoint"
2644: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
2645: stepName = "profile3.Relations2d.AddFix"
2646: profile3.Relations2d.AddFix(line4)
2647: stepName = "profile3.Relations2d.AddFix"
2648: profile3.Relations2d.AddFix(line6)
2649: stepName = "profile3.Dimensions.Constraint"
2650: profile3.Dimensions.Constraint = False
2651: stepName = "profile3.Dimensions.AddLength"
2652: dimension8 = profile3.Dimensions.AddLength(line4)
2653: stepName = "profile3.Dimensions.AddLength"
2654: dimension9 = profile3.Dimensions.AddLength(line5)
2655: stepName = "profile3.End"
2656: validation10 = profile3.[End](1)
2657: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
2658: stepName = "profile3.Visible"
2659: profile3.Visible = False
2660: stepName = "helpers.BasePlane"
2661: plane11 = BasePlane(doc, "XY")
2662: stepName = "doc.RefPlanes.AddParallelByDistance"
2663: plane12 = doc.RefPlanes.AddParallelByDistance(plane11, 0.04, PlaneSide(plane11, 2, 2))
2664: stepName = "doc.ProfileSets.Add"
2665: ps13 = doc.ProfileSets.Add()
2666: stepName = "ps13.Profiles.Add"
2667: profile14 = ps13.Profiles.Add(plane12)
2668: stepName = "profile14.Circles2d.AddByCenterRadius"
2669: circle15 = profile14.Circles2d.AddByCenterRadius(Coordinate(profile14, 0.0, 0.0, 0.04, 0), Coordinate(profile14, 0.0, 0.0, 0.04, 1), 0.005)
2670: stepName = "profile14.Relations2d.AddFix"
2671: profile14.Relations2d.AddFix(circle15)
2672: stepName = "profile14.Dimensions.Constraint"
2673: profile14.Dimensions.Constraint = False
2674: stepName = "profile14.Dimensions.AddCircularDiameter"
2675: dimension16 = profile14.Dimensions.AddCircularDiameter(circle15)
2676: stepName = "profile14.End"
2677: validation17 = profile14.[End](1)
2678: If CInt(validation17) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation17))
2679: stepName = "profile14.Visible"
2680: profile14.Visible = False
2681: stepName = "helpers.ValidateLoftSections"
2682: array69 = TypedArray("Profile", New Object() {profile3, profile14})
2683: array70 = TypedArray("Object", New Object() {plane1, plane12})
2684: ValidateLoftSections(array69, array70)
2685: stepName = "helpers.BodyVolume"
2686: volume18 = BodyVolume(doc)
2687: stepName = "doc.Models.AddLoftedProtrusion"
2688: array71 = TypedArray("Profile", New Object() {profile3, profile14})
2689: array72 = TypedArray("Int32", New Object() {ApiConstant("FeaturePropertyConstants", "igProfileBasedCrossSection"), ApiConstant("FeaturePropertyConstants", "igProfileBasedCrossSection")})
2690: array73 = TypedArray("Object", New Object() {TypedArray("Double", New Object() {Coordinate(profile3, -0.01, -0.01, 0.0, 0), Coordinate(profile3, -0.01, -0.01, 0.0, 1)}), TypedArray("Double", New Object() {0, 0})})
2691: model = TrySectionShapes(doc.Models, "AddLoftedProtrusion", New Object() {2, array71, array72, array73, Nothing, ApiConstant("FeaturePropertyConstants", "igLeft"), ApiConstant("FeaturePropertyConstants", "igNone"), 0, Nothing, ApiConstant("FeaturePropertyConstants", "igNone"), 0, Nothing, ApiConstant("FeaturePropertyConstants", "igNone"), 0, ApiConstant("FeaturePropertyConstants", "igNone"), 0})
2692: stepName = "helpers.CheckFeature"
2693: CheckFeature(doc, model, volume18, "add", "doc.Models.AddLoftedProtrusion", True)
2694: stepName = "model.LoftedProtrusions.Item"
2695: feature19 = model.LoftedProtrusions.Item(1)
            Case "P13a"
2697: stepName = "helpers.BasePlane"
2698: plane1 = BasePlane(doc, "XY")
2699: stepName = "doc.RefPlanes.AddParallelByDistance"
2700: plane2 = doc.RefPlanes.AddParallelByDistance(plane1, 0.015, PlaneSide(plane1, 2, 2))
2701: stepName = "doc.ProfileSets.Add"
2702: ps3 = doc.ProfileSets.Add()
2703: stepName = "ps3.Profiles.Add"
2704: profile4 = ps3.Profiles.Add(plane2)
2705: stepName = "profile4.Circles2d.AddByCenterRadius"
2706: circle5 = profile4.Circles2d.AddByCenterRadius(Coordinate(profile4, 0.0, 0.0, 0.015, 0), Coordinate(profile4, 0.0, 0.0, 0.015, 1), 0.005)
2707: stepName = "profile4.Relations2d.AddFix"
2708: profile4.Relations2d.AddFix(circle5)
2709: stepName = "profile4.Dimensions.Constraint"
2710: profile4.Dimensions.Constraint = False
2711: stepName = "profile4.Dimensions.AddCircularDiameter"
2712: dimension6 = profile4.Dimensions.AddCircularDiameter(circle5)
2713: stepName = "profile4.End"
2714: validation7 = profile4.[End](8)
2715: If CInt(validation7) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation7))
2716: stepName = "profile4.Visible"
2717: profile4.Visible = False
2718: stepName = "helpers.BodyVolume"
2719: volume8 = BodyVolume(doc)
2720: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
2721: array74 = TypedArray("Profile", New Object() {profile4})
2722: model = doc.Models.AddFiniteExtrudedProtrusion(1, array74, PlaneSide(plane2, 2, 2), 0.005)
2723: stepName = "helpers.CheckFeature"
2724: CheckFeature(doc, model, volume8, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
2725: stepName = "model.ExtrudedProtrusions.Item"
2726: feature9 = model.ExtrudedProtrusions.Item(1)
            Case "P13b"
2728: stepName = "helpers.BasePlane"
2729: plane1 = BasePlane(doc, "XY")
2730: stepName = "doc.RefPlanes.AddParallelByDistance"
2731: plane2 = doc.RefPlanes.AddParallelByDistance(plane1, 0.02, PlaneSide(plane1, 2, 2))
2732: stepName = "doc.ProfileSets.Add"
2733: ps3 = doc.ProfileSets.Add()
2734: stepName = "ps3.Profiles.Add"
2735: profile4 = ps3.Profiles.Add(plane2)
2736: stepName = "profile4.Circles2d.AddByCenterRadius"
2737: circle5 = profile4.Circles2d.AddByCenterRadius(Coordinate(profile4, 0.0, 0.0, 0.02, 0), Coordinate(profile4, 0.0, 0.0, 0.02, 1), 0.005)
2738: stepName = "profile4.Relations2d.AddFix"
2739: profile4.Relations2d.AddFix(circle5)
2740: stepName = "profile4.Dimensions.Constraint"
2741: profile4.Dimensions.Constraint = False
2742: stepName = "profile4.Dimensions.AddCircularDiameter"
2743: dimension6 = profile4.Dimensions.AddCircularDiameter(circle5)
2744: stepName = "profile4.End"
2745: validation7 = profile4.[End](8)
2746: If CInt(validation7) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation7))
2747: stepName = "profile4.Visible"
2748: profile4.Visible = False
2749: stepName = "helpers.BodyVolume"
2750: volume8 = BodyVolume(doc)
2751: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
2752: array75 = TypedArray("Profile", New Object() {profile4})
2753: model = doc.Models.AddFiniteExtrudedProtrusion(1, array75, PlaneSide(plane2, 2, 2), 0.005)
2754: stepName = "helpers.CheckFeature"
2755: CheckFeature(doc, model, volume8, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
2756: stepName = "model.ExtrudedProtrusions.Item"
2757: feature9 = model.ExtrudedProtrusions.Item(1)
            Case "P16a"
2759: stepName = "helpers.BasePlane"
2760: plane1 = BasePlane(doc, "XY")
2761: stepName = "doc.ProfileSets.Add"
2762: ps2 = doc.ProfileSets.Add()
2763: stepName = "ps2.Profiles.Add"
2764: profile3 = ps2.Profiles.Add(plane1)
2765: stepName = "profile3.Circles2d.AddByCenterRadius"
2766: circle4 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), 0.0025)
2767: stepName = "profile3.Relations2d.AddFix"
2768: profile3.Relations2d.AddFix(circle4)
2769: stepName = "profile3.Dimensions.Constraint"
2770: profile3.Dimensions.Constraint = False
2771: stepName = "profile3.Dimensions.AddCircularDiameter"
2772: dimension5 = profile3.Dimensions.AddCircularDiameter(circle4)
2773: stepName = "profile3.End"
2774: validation6 = profile3.[End](8)
2775: If CInt(validation6) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation6))
2776: stepName = "profile3.Visible"
2777: profile3.Visible = False
2778: stepName = "helpers.BodyVolume"
2779: volume7 = BodyVolume(doc)
2780: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
2781: array76 = TypedArray("Profile", New Object() {profile3})
2782: model = doc.Models.AddFiniteExtrudedProtrusion(1, array76, PlaneSide(plane1, 2, 2), 0.02)
2783: stepName = "helpers.CheckFeature"
2784: CheckFeature(doc, model, volume7, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
2785: stepName = "model.ExtrudedProtrusions.Item"
2786: feature8 = model.ExtrudedProtrusions.Item(1)
            Case "S01a"
2788: stepName = "helpers.BasePlane"
2789: plane1 = BasePlane(doc, "XY")
2790: stepName = "doc.ProfileSets.Add"
2791: ps2 = doc.ProfileSets.Add()
2792: stepName = "ps2.Profiles.Add"
2793: profile3 = ps2.Profiles.Add(plane1)
2794: stepName = "profile3.Lines2d.AddBy2Points"
2795: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
2796: stepName = "profile3.Lines2d.AddBy2Points"
2797: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
2798: stepName = "profile3.Lines2d.AddBy2Points"
2799: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
2800: stepName = "profile3.Lines2d.AddBy2Points"
2801: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
2802: stepName = "profile3.Relations2d.AddKeypoint"
2803: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
2804: stepName = "profile3.Relations2d.AddKeypoint"
2805: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
2806: stepName = "profile3.Relations2d.AddKeypoint"
2807: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
2808: stepName = "profile3.Relations2d.AddKeypoint"
2809: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
2810: stepName = "profile3.Relations2d.AddFix"
2811: profile3.Relations2d.AddFix(line4)
2812: stepName = "profile3.Relations2d.AddFix"
2813: profile3.Relations2d.AddFix(line6)
2814: stepName = "profile3.Dimensions.Constraint"
2815: profile3.Dimensions.Constraint = False
2816: stepName = "profile3.Dimensions.AddLength"
2817: dimension8 = profile3.Dimensions.AddLength(line4)
2818: stepName = "profile3.Dimensions.AddLength"
2819: dimension9 = profile3.Dimensions.AddLength(line5)
2820: stepName = "profile3.End"
2821: validation10 = profile3.[End](8)
2822: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
2823: stepName = "profile3.Visible"
2824: profile3.Visible = False
2825: stepName = "doc.SetGlobalParameter"
2826: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
2827: stepName = "doc.SetGlobalParameter"
2828: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
2829: stepName = "doc.SetGlobalParameter"
2830: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
2831: stepName = "helpers.BodyVolume"
2832: volume11 = BodyVolume(doc)
2833: stepName = "doc.Models.AddBaseTab"
2834: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
2835: stepName = "helpers.CheckFeature"
2836: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
            Case "S01b"
2838: stepName = "helpers.BasePlane"
2839: plane1 = BasePlane(doc, "XY")
2840: stepName = "doc.ProfileSets.Add"
2841: ps2 = doc.ProfileSets.Add()
2842: stepName = "ps2.Profiles.Add"
2843: profile3 = ps2.Profiles.Add(plane1)
2844: stepName = "profile3.Lines2d.AddBy2Points"
2845: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
2846: stepName = "profile3.Lines2d.AddBy2Points"
2847: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
2848: stepName = "profile3.Lines2d.AddBy2Points"
2849: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
2850: stepName = "profile3.Lines2d.AddBy2Points"
2851: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
2852: stepName = "profile3.Relations2d.AddKeypoint"
2853: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
2854: stepName = "profile3.Relations2d.AddKeypoint"
2855: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
2856: stepName = "profile3.Relations2d.AddKeypoint"
2857: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
2858: stepName = "profile3.Relations2d.AddKeypoint"
2859: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
2860: stepName = "profile3.Relations2d.AddFix"
2861: profile3.Relations2d.AddFix(line4)
2862: stepName = "profile3.Relations2d.AddFix"
2863: profile3.Relations2d.AddFix(line6)
2864: stepName = "profile3.Dimensions.Constraint"
2865: profile3.Dimensions.Constraint = False
2866: stepName = "profile3.Dimensions.AddLength"
2867: dimension8 = profile3.Dimensions.AddLength(line4)
2868: stepName = "profile3.Dimensions.AddLength"
2869: dimension9 = profile3.Dimensions.AddLength(line5)
2870: stepName = "profile3.End"
2871: validation10 = profile3.[End](8)
2872: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
2873: stepName = "profile3.Visible"
2874: profile3.Visible = False
2875: stepName = "doc.SetGlobalParameter"
2876: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.0025)
2877: stepName = "doc.SetGlobalParameter"
2878: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
2879: stepName = "doc.SetGlobalParameter"
2880: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
2881: stepName = "helpers.BodyVolume"
2882: volume11 = BodyVolume(doc)
2883: stepName = "doc.Models.AddBaseTab"
2884: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
2885: stepName = "helpers.CheckFeature"
2886: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
            Case "S02a"
2888: stepName = "helpers.BasePlane"
2889: plane1 = BasePlane(doc, "XY")
2890: stepName = "doc.ProfileSets.Add"
2891: ps2 = doc.ProfileSets.Add()
2892: stepName = "ps2.Profiles.Add"
2893: profile3 = ps2.Profiles.Add(plane1)
2894: stepName = "profile3.Lines2d.AddBy2Points"
2895: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
2896: stepName = "profile3.Lines2d.AddBy2Points"
2897: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
2898: stepName = "profile3.Lines2d.AddBy2Points"
2899: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
2900: stepName = "profile3.Lines2d.AddBy2Points"
2901: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
2902: stepName = "profile3.Relations2d.AddKeypoint"
2903: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
2904: stepName = "profile3.Relations2d.AddKeypoint"
2905: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
2906: stepName = "profile3.Relations2d.AddKeypoint"
2907: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
2908: stepName = "profile3.Relations2d.AddKeypoint"
2909: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
2910: stepName = "profile3.Relations2d.AddFix"
2911: profile3.Relations2d.AddFix(line4)
2912: stepName = "profile3.Relations2d.AddFix"
2913: profile3.Relations2d.AddFix(line6)
2914: stepName = "profile3.Dimensions.Constraint"
2915: profile3.Dimensions.Constraint = False
2916: stepName = "profile3.Dimensions.AddLength"
2917: dimension8 = profile3.Dimensions.AddLength(line4)
2918: stepName = "profile3.Dimensions.AddLength"
2919: dimension9 = profile3.Dimensions.AddLength(line5)
2920: stepName = "profile3.End"
2921: validation10 = profile3.[End](8)
2922: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
2923: stepName = "profile3.Visible"
2924: profile3.Visible = False
2925: stepName = "doc.SetGlobalParameter"
2926: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
2927: stepName = "doc.SetGlobalParameter"
2928: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
2929: stepName = "doc.SetGlobalParameter"
2930: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
2931: stepName = "helpers.BodyVolume"
2932: volume11 = BodyVolume(doc)
2933: stepName = "doc.Models.AddBaseTab"
2934: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
2935: stepName = "helpers.CheckFeature"
2936: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
2937: stepName = "helpers.EdgeAt"
2938: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
2939: stepName = "helpers.FlangeDiagnostic"
2940: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, ApiConstant("FeaturePropertyConstants", "igLeft"), 0.02, 0.001, 0.44, 1.5707963267948966)
2941: stepName = "helpers.BodyVolume"
2942: volume15 = BodyVolume(doc)
2943: stepName = "model.Flanges.Add"
2944: flange14 = InvokeFlange(model.Flanges, New Object() {edge12, ApiConstant("FeaturePropertyConstants", "igLeft"), 0.02, System.Reflection.Missing.Value, 0.001, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 0.44, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), ApiConstant("FeaturePropertyConstants", "igNone"), 0.0})
2945: stepName = "helpers.CheckFeature"
2946: CheckFeature(doc, flange14, volume15, "add", "model.Flanges.Add", False)
            Case "S02b"
2948: stepName = "helpers.BasePlane"
2949: plane1 = BasePlane(doc, "XY")
2950: stepName = "doc.ProfileSets.Add"
2951: ps2 = doc.ProfileSets.Add()
2952: stepName = "ps2.Profiles.Add"
2953: profile3 = ps2.Profiles.Add(plane1)
2954: stepName = "profile3.Lines2d.AddBy2Points"
2955: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
2956: stepName = "profile3.Lines2d.AddBy2Points"
2957: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
2958: stepName = "profile3.Lines2d.AddBy2Points"
2959: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
2960: stepName = "profile3.Lines2d.AddBy2Points"
2961: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
2962: stepName = "profile3.Relations2d.AddKeypoint"
2963: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
2964: stepName = "profile3.Relations2d.AddKeypoint"
2965: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
2966: stepName = "profile3.Relations2d.AddKeypoint"
2967: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
2968: stepName = "profile3.Relations2d.AddKeypoint"
2969: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
2970: stepName = "profile3.Relations2d.AddFix"
2971: profile3.Relations2d.AddFix(line4)
2972: stepName = "profile3.Relations2d.AddFix"
2973: profile3.Relations2d.AddFix(line6)
2974: stepName = "profile3.Dimensions.Constraint"
2975: profile3.Dimensions.Constraint = False
2976: stepName = "profile3.Dimensions.AddLength"
2977: dimension8 = profile3.Dimensions.AddLength(line4)
2978: stepName = "profile3.Dimensions.AddLength"
2979: dimension9 = profile3.Dimensions.AddLength(line5)
2980: stepName = "profile3.End"
2981: validation10 = profile3.[End](8)
2982: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
2983: stepName = "profile3.Visible"
2984: profile3.Visible = False
2985: stepName = "doc.SetGlobalParameter"
2986: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
2987: stepName = "doc.SetGlobalParameter"
2988: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
2989: stepName = "doc.SetGlobalParameter"
2990: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
2991: stepName = "helpers.BodyVolume"
2992: volume11 = BodyVolume(doc)
2993: stepName = "doc.Models.AddBaseTab"
2994: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
2995: stepName = "helpers.CheckFeature"
2996: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
2997: stepName = "helpers.EdgeAt"
2998: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
2999: stepName = "helpers.FlangeDiagnostic"
3000: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, ApiConstant("FeaturePropertyConstants", "igLeft"), 0.025, 0.001, 0.44, 1.5707963267948966)
3001: stepName = "helpers.BodyVolume"
3002: volume15 = BodyVolume(doc)
3003: stepName = "model.Flanges.Add"
3004: flange14 = InvokeFlange(model.Flanges, New Object() {edge12, ApiConstant("FeaturePropertyConstants", "igLeft"), 0.025, System.Reflection.Missing.Value, 0.001, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 0.44, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), ApiConstant("FeaturePropertyConstants", "igNone"), 0.0})
3005: stepName = "helpers.CheckFeature"
3006: CheckFeature(doc, flange14, volume15, "add", "model.Flanges.Add", False)
            Case "S02c"
3008: stepName = "helpers.BasePlane"
3009: plane1 = BasePlane(doc, "XY")
3010: stepName = "doc.ProfileSets.Add"
3011: ps2 = doc.ProfileSets.Add()
3012: stepName = "ps2.Profiles.Add"
3013: profile3 = ps2.Profiles.Add(plane1)
3014: stepName = "profile3.Lines2d.AddBy2Points"
3015: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
3016: stepName = "profile3.Lines2d.AddBy2Points"
3017: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
3018: stepName = "profile3.Lines2d.AddBy2Points"
3019: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
3020: stepName = "profile3.Lines2d.AddBy2Points"
3021: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
3022: stepName = "profile3.Relations2d.AddKeypoint"
3023: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
3024: stepName = "profile3.Relations2d.AddKeypoint"
3025: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
3026: stepName = "profile3.Relations2d.AddKeypoint"
3027: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
3028: stepName = "profile3.Relations2d.AddKeypoint"
3029: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
3030: stepName = "profile3.Relations2d.AddFix"
3031: profile3.Relations2d.AddFix(line4)
3032: stepName = "profile3.Relations2d.AddFix"
3033: profile3.Relations2d.AddFix(line6)
3034: stepName = "profile3.Dimensions.Constraint"
3035: profile3.Dimensions.Constraint = False
3036: stepName = "profile3.Dimensions.AddLength"
3037: dimension8 = profile3.Dimensions.AddLength(line4)
3038: stepName = "profile3.Dimensions.AddLength"
3039: dimension9 = profile3.Dimensions.AddLength(line5)
3040: stepName = "profile3.End"
3041: validation10 = profile3.[End](8)
3042: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
3043: stepName = "profile3.Visible"
3044: profile3.Visible = False
3045: stepName = "doc.SetGlobalParameter"
3046: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
3047: stepName = "doc.SetGlobalParameter"
3048: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
3049: stepName = "doc.SetGlobalParameter"
3050: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
3051: stepName = "helpers.BodyVolume"
3052: volume11 = BodyVolume(doc)
3053: stepName = "doc.Models.AddBaseTab"
3054: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
3055: stepName = "helpers.CheckFeature"
3056: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
3057: stepName = "helpers.EdgeAt"
3058: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
3059: stepName = "helpers.FlangeDiagnostic"
3060: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, ApiConstant("FeaturePropertyConstants", "igLeft"), 0.02, 0.001, 0.44, 1.0471975511965976)
3061: stepName = "helpers.BodyVolume"
3062: volume15 = BodyVolume(doc)
3063: stepName = "model.Flanges.Add"
3064: flange14 = InvokeFlange(model.Flanges, New Object() {edge12, ApiConstant("FeaturePropertyConstants", "igLeft"), 0.02, System.Reflection.Missing.Value, 0.001, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 0.44, System.Reflection.Missing.Value, 1.0471975511965976, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), ApiConstant("FeaturePropertyConstants", "igNone"), 0.0})
3065: stepName = "helpers.CheckFeature"
3066: CheckFeature(doc, flange14, volume15, "add", "model.Flanges.Add", False)
            Case "S13a"
3068: stepName = "helpers.BasePlane"
3069: plane1 = BasePlane(doc, "XY")
3070: stepName = "doc.ProfileSets.Add"
3071: ps2 = doc.ProfileSets.Add()
3072: stepName = "ps2.Profiles.Add"
3073: profile3 = ps2.Profiles.Add(plane1)
3074: stepName = "profile3.Lines2d.AddBy2Points"
3075: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
3076: stepName = "profile3.Lines2d.AddBy2Points"
3077: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
3078: stepName = "profile3.Lines2d.AddBy2Points"
3079: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
3080: stepName = "profile3.Lines2d.AddBy2Points"
3081: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
3082: stepName = "profile3.Relations2d.AddKeypoint"
3083: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
3084: stepName = "profile3.Relations2d.AddKeypoint"
3085: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
3086: stepName = "profile3.Relations2d.AddKeypoint"
3087: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
3088: stepName = "profile3.Relations2d.AddKeypoint"
3089: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
3090: stepName = "profile3.Relations2d.AddFix"
3091: profile3.Relations2d.AddFix(line4)
3092: stepName = "profile3.Relations2d.AddFix"
3093: profile3.Relations2d.AddFix(line6)
3094: stepName = "profile3.Dimensions.Constraint"
3095: profile3.Dimensions.Constraint = False
3096: stepName = "profile3.Dimensions.AddLength"
3097: dimension8 = profile3.Dimensions.AddLength(line4)
3098: stepName = "profile3.Dimensions.AddLength"
3099: dimension9 = profile3.Dimensions.AddLength(line5)
3100: stepName = "profile3.End"
3101: validation10 = profile3.[End](8)
3102: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
3103: stepName = "profile3.Visible"
3104: profile3.Visible = False
3105: stepName = "doc.SetGlobalParameter"
3106: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
3107: stepName = "doc.SetGlobalParameter"
3108: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
3109: stepName = "doc.SetGlobalParameter"
3110: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
3111: stepName = "helpers.BodyVolume"
3112: volume11 = BodyVolume(doc)
3113: stepName = "doc.Models.AddBaseTab"
3114: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
3115: stepName = "helpers.CheckFeature"
3116: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
3117: stepName = "helpers.FaceAt"
3118: face12 = FaceAt(model, 0.01, 0.01, 0.002, 0, 0, 1)
3119: stepName = "doc.RefPlanes.AddParallelByDistance"
3120: plane13 = doc.RefPlanes.AddParallelByDistance(face12, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
3121: stepName = "doc.ProfileSets.Add"
3122: ps14 = doc.ProfileSets.Add()
3123: stepName = "ps14.Profiles.Add"
3124: profile15 = ps14.Profiles.Add(plane13)
3125: stepName = "profile15.Holes2d.Add"
3126: point16 = profile15.Holes2d.Add(Coordinate(profile15, 0.01, 0.01, 0.002, 0), Coordinate(profile15, 0.01, 0.01, 0.002, 1))
3127: stepName = "profile15.End"
3128: validation17 = profile15.[End](1)
3129: If CInt(validation17) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation17))
3130: stepName = "profile15.Visible"
3131: profile15.Visible = False
3132: stepName = "doc.HoleDataCollection.Add"
3133: holedata18 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.006, 0.0, 0.0, 0.0, 0.0, 0)
3134: stepName = "helpers.BodyVolume"
3135: volume20 = BodyVolume(doc)
3136: stepName = "model.Holes.AddThroughAll"
3137: hole19 = model.Holes.AddThroughAll(profile15, 1, holedata18)
3138: stepName = "helpers.CheckFeature"
3139: CheckFeature(doc, hole19, volume20, "change", "model.Holes.AddThroughAll", False)
            Case "S13b"
3141: stepName = "helpers.BasePlane"
3142: plane1 = BasePlane(doc, "XY")
3143: stepName = "doc.ProfileSets.Add"
3144: ps2 = doc.ProfileSets.Add()
3145: stepName = "ps2.Profiles.Add"
3146: profile3 = ps2.Profiles.Add(plane1)
3147: stepName = "profile3.Lines2d.AddBy2Points"
3148: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
3149: stepName = "profile3.Lines2d.AddBy2Points"
3150: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
3151: stepName = "profile3.Lines2d.AddBy2Points"
3152: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
3153: stepName = "profile3.Lines2d.AddBy2Points"
3154: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
3155: stepName = "profile3.Relations2d.AddKeypoint"
3156: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
3157: stepName = "profile3.Relations2d.AddKeypoint"
3158: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
3159: stepName = "profile3.Relations2d.AddKeypoint"
3160: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
3161: stepName = "profile3.Relations2d.AddKeypoint"
3162: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
3163: stepName = "profile3.Relations2d.AddFix"
3164: profile3.Relations2d.AddFix(line4)
3165: stepName = "profile3.Relations2d.AddFix"
3166: profile3.Relations2d.AddFix(line6)
3167: stepName = "profile3.Dimensions.Constraint"
3168: profile3.Dimensions.Constraint = False
3169: stepName = "profile3.Dimensions.AddLength"
3170: dimension8 = profile3.Dimensions.AddLength(line4)
3171: stepName = "profile3.Dimensions.AddLength"
3172: dimension9 = profile3.Dimensions.AddLength(line5)
3173: stepName = "profile3.End"
3174: validation10 = profile3.[End](8)
3175: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
3176: stepName = "profile3.Visible"
3177: profile3.Visible = False
3178: stepName = "doc.SetGlobalParameter"
3179: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
3180: stepName = "doc.SetGlobalParameter"
3181: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
3182: stepName = "doc.SetGlobalParameter"
3183: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
3184: stepName = "helpers.BodyVolume"
3185: volume11 = BodyVolume(doc)
3186: stepName = "doc.Models.AddBaseTab"
3187: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
3188: stepName = "helpers.CheckFeature"
3189: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
3190: stepName = "helpers.FaceAt"
3191: face12 = FaceAt(model, 0.01, 0.01, 0.002, 0, 0, 1)
3192: stepName = "doc.RefPlanes.AddParallelByDistance"
3193: plane13 = doc.RefPlanes.AddParallelByDistance(face12, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
3194: stepName = "doc.ProfileSets.Add"
3195: ps14 = doc.ProfileSets.Add()
3196: stepName = "ps14.Profiles.Add"
3197: profile15 = ps14.Profiles.Add(plane13)
3198: stepName = "profile15.Holes2d.Add"
3199: point16 = profile15.Holes2d.Add(Coordinate(profile15, 0.01, 0.01, 0.002, 0), Coordinate(profile15, 0.01, 0.01, 0.002, 1))
3200: stepName = "profile15.End"
3201: validation17 = profile15.[End](1)
3202: If CInt(validation17) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation17))
3203: stepName = "profile15.Visible"
3204: profile15.Visible = False
3205: stepName = "doc.HoleDataCollection.Add"
3206: holedata18 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.006, 0.0, 0.0, 0.0, 0.0, 0)
3207: stepName = "helpers.BodyVolume"
3208: volume20 = BodyVolume(doc)
3209: stepName = "model.Holes.AddThroughAll"
3210: hole19 = model.Holes.AddThroughAll(profile15, 1, holedata18)
3211: stepName = "helpers.CheckFeature"
3212: CheckFeature(doc, hole19, volume20, "change", "model.Holes.AddThroughAll", False)
3213: stepName = "helpers.BasePlane"
3214: plane21 = BasePlane(doc, "XY")
3215: stepName = "helpers.BodyVolume"
3216: volume23 = BodyVolume(doc)
3217: stepName = "model.Patterns.AddByRectangular"
3218: array77 = TypedArray("Hole", New Object() {hole19})
3219: pattern22 = model.Patterns.AddByRectangular(1, array77, plane21, 3, 1, 0.015, 0.015, 0, ApiConstant("PatternOffsetTypeConstants", "sePatternFixedOffset"), 0)
3220: stepName = "helpers.CheckFeature"
3221: CheckFeature(doc, pattern22, volume23, "change", "model.Patterns.AddByRectangular", False)
            Case "A01a"
3223: stepName = "helpers.Dependency"
3224: filename1 = Dependency("P01a")
3225: stepName = "doc.Occurrences.AddByFilename"
3226: occurrence2 = doc.Occurrences.AddByFilename(filename1)
3227: stepName = "helpers.ClearInitialRelations"
3228: ClearInitialRelations(occurrence2)
3229: stepName = "occurrence2.PutTransform"
3230: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
3231: stepName = "doc.Relations3d.AddGround"
3232: ground3 = doc.Relations3d.AddGround(occurrence2)
3233: stepName = "helpers.Dependency"
3234: filename4 = Dependency("P02a")
3235: stepName = "doc.Occurrences.AddByFilename"
3236: occurrence5 = doc.Occurrences.AddByFilename(filename4)
3237: stepName = "helpers.ClearInitialRelations"
3238: ClearInitialRelations(occurrence5)
3239: stepName = "occurrence5.PutTransform"
3240: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
            Case "A01b"
3242: stepName = "helpers.Dependency"
3243: filename1 = Dependency("P01a")
3244: stepName = "doc.Occurrences.AddByFilename"
3245: occurrence2 = doc.Occurrences.AddByFilename(filename1)
3246: stepName = "helpers.ClearInitialRelations"
3247: ClearInitialRelations(occurrence2)
3248: stepName = "occurrence2.PutTransform"
3249: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
3250: stepName = "doc.Relations3d.AddGround"
3251: ground3 = doc.Relations3d.AddGround(occurrence2)
3252: stepName = "helpers.Dependency"
3253: filename4 = Dependency("P02a")
3254: stepName = "doc.Occurrences.AddByFilename"
3255: occurrence5 = doc.Occurrences.AddByFilename(filename4)
3256: stepName = "helpers.ClearInitialRelations"
3257: ClearInitialRelations(occurrence5)
3258: stepName = "occurrence5.PutTransform"
3259: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
3260: stepName = "ground3.Delete"
3261: ground3.Delete()
            Case "A01c"
3263: stepName = "helpers.Dependency"
3264: filename1 = Dependency("P01a")
3265: stepName = "doc.Occurrences.AddByFilename"
3266: occurrence2 = doc.Occurrences.AddByFilename(filename1)
3267: stepName = "helpers.ClearInitialRelations"
3268: ClearInitialRelations(occurrence2)
3269: stepName = "occurrence2.PutTransform"
3270: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
3271: stepName = "doc.Relations3d.AddGround"
3272: ground3 = doc.Relations3d.AddGround(occurrence2)
3273: stepName = "helpers.Dependency"
3274: filename4 = Dependency("P02a")
3275: stepName = "doc.Occurrences.AddByFilename"
3276: occurrence5 = doc.Occurrences.AddByFilename(filename4)
3277: stepName = "helpers.ClearInitialRelations"
3278: ClearInitialRelations(occurrence5)
3279: stepName = "occurrence5.PutTransform"
3280: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
3281: stepName = "doc.Relations3d.AddGround"
3282: ground6 = doc.Relations3d.AddGround(occurrence5)
            Case "A01d"
3284: stepName = "helpers.Dependency"
3285: filename1 = Dependency("P01a")
3286: stepName = "doc.Occurrences.AddByFilename"
3287: occurrence2 = doc.Occurrences.AddByFilename(filename1)
3288: stepName = "helpers.ClearInitialRelations"
3289: ClearInitialRelations(occurrence2)
3290: stepName = "occurrence2.PutTransform"
3291: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
3292: stepName = "doc.Relations3d.AddGround"
3293: ground3 = doc.Relations3d.AddGround(occurrence2)
3294: stepName = "helpers.Dependency"
3295: filename4 = Dependency("P02a")
3296: stepName = "doc.Occurrences.AddByFilename"
3297: occurrence5 = doc.Occurrences.AddByFilename(filename4)
3298: stepName = "helpers.ClearInitialRelations"
3299: ClearInitialRelations(occurrence5)
3300: stepName = "occurrence5.PutTransform"
3301: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
3302: stepName = "occurrence5.Visible"
3303: occurrence5.Visible = False
            Case "A02a"
3305: stepName = "helpers.Dependency"
3306: filename1 = Dependency("P01a")
3307: stepName = "doc.Occurrences.AddByFilename"
3308: occurrence2 = doc.Occurrences.AddByFilename(filename1)
3309: stepName = "helpers.ClearInitialRelations"
3310: ClearInitialRelations(occurrence2)
3311: stepName = "occurrence2.PutTransform"
3312: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
3313: stepName = "doc.Relations3d.AddGround"
3314: ground3 = doc.Relations3d.AddGround(occurrence2)
3315: stepName = "helpers.Dependency"
3316: filename4 = Dependency("P02a")
3317: stepName = "doc.Occurrences.AddByFilename"
3318: occurrence5 = doc.Occurrences.AddByFilename(filename4)
3319: stepName = "helpers.ClearInitialRelations"
3320: ClearInitialRelations(occurrence5)
3321: stepName = "occurrence5.PutTransform"
3322: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
3323: stepName = "occurrence5.OccurrenceDocument.Models.Item"
3324: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
3325: stepName = "helpers.FaceAt"
3326: face7 = FaceAt(componentmodel6, 0.025, 0.0, 0.0, 0, 0, -1)
3327: stepName = "doc.CreateReference"
3328: reference8 = doc.CreateReference(occurrence5, face7)
3329: stepName = "occurrence2.OccurrenceDocument.Models.Item"
3330: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
3331: stepName = "helpers.FaceAt"
3332: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.01, 0, 0, 1)
3333: stepName = "doc.CreateReference"
3334: reference11 = doc.CreateReference(occurrence2, face10)
3335: stepName = "doc.Relations3d.AddPlanar"
3336: array78 = TypedArray("Double", New Object() {0.025, 0.0, 0.0})
3337: array79 = TypedArray("Double", New Object() {0.0, 0.0, 0.01})
3338: relation12 = doc.Relations3d.AddPlanar(reference8, reference11, False, array78, array79)
3339: stepName = "relation12.FixedOffset"
3340: relation12.FixedOffset = True
3341: stepName = "relation12.Offset"
3342: relation12.Offset = 0.0
            Case "A02b"
3344: stepName = "helpers.Dependency"
3345: filename1 = Dependency("P01a")
3346: stepName = "doc.Occurrences.AddByFilename"
3347: occurrence2 = doc.Occurrences.AddByFilename(filename1)
3348: stepName = "helpers.ClearInitialRelations"
3349: ClearInitialRelations(occurrence2)
3350: stepName = "occurrence2.PutTransform"
3351: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
3352: stepName = "doc.Relations3d.AddGround"
3353: ground3 = doc.Relations3d.AddGround(occurrence2)
3354: stepName = "helpers.Dependency"
3355: filename4 = Dependency("P02a")
3356: stepName = "doc.Occurrences.AddByFilename"
3357: occurrence5 = doc.Occurrences.AddByFilename(filename4)
3358: stepName = "helpers.ClearInitialRelations"
3359: ClearInitialRelations(occurrence5)
3360: stepName = "occurrence5.PutTransform"
3361: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
3362: stepName = "occurrence5.OccurrenceDocument.Models.Item"
3363: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
3364: stepName = "helpers.FaceAt"
3365: face7 = FaceAt(componentmodel6, 0.025, 0.0, 0.0, 0, 0, -1)
3366: stepName = "doc.CreateReference"
3367: reference8 = doc.CreateReference(occurrence5, face7)
3368: stepName = "occurrence2.OccurrenceDocument.Models.Item"
3369: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
3370: stepName = "helpers.FaceAt"
3371: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.01, 0, 0, 1)
3372: stepName = "doc.CreateReference"
3373: reference11 = doc.CreateReference(occurrence2, face10)
3374: stepName = "doc.Relations3d.AddPlanar"
3375: array80 = TypedArray("Double", New Object() {0.025, 0.0, 0.0})
3376: array81 = TypedArray("Double", New Object() {0.0, 0.0, 0.01})
3377: relation12 = doc.Relations3d.AddPlanar(reference8, reference11, False, array80, array81)
3378: stepName = "relation12.FixedOffset"
3379: relation12.FixedOffset = True
3380: stepName = "relation12.Offset"
3381: relation12.Offset = 0.005
            Case "A03a"
3383: stepName = "helpers.Dependency"
3384: filename1 = Dependency("P01a")
3385: stepName = "doc.Occurrences.AddByFilename"
3386: occurrence2 = doc.Occurrences.AddByFilename(filename1)
3387: stepName = "helpers.ClearInitialRelations"
3388: ClearInitialRelations(occurrence2)
3389: stepName = "occurrence2.PutTransform"
3390: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
3391: stepName = "doc.Relations3d.AddGround"
3392: ground3 = doc.Relations3d.AddGround(occurrence2)
3393: stepName = "helpers.Dependency"
3394: filename4 = Dependency("P02a")
3395: stepName = "doc.Occurrences.AddByFilename"
3396: occurrence5 = doc.Occurrences.AddByFilename(filename4)
3397: stepName = "helpers.ClearInitialRelations"
3398: ClearInitialRelations(occurrence5)
3399: stepName = "occurrence5.PutTransform"
3400: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
3401: stepName = "occurrence5.OccurrenceDocument.Models.Item"
3402: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
3403: stepName = "helpers.FaceAt"
3404: face7 = FaceAt(componentmodel6, 0.025, 0.0, 0.0, 0, 0, -1)
3405: stepName = "doc.CreateReference"
3406: reference8 = doc.CreateReference(occurrence5, face7)
3407: stepName = "occurrence2.OccurrenceDocument.Models.Item"
3408: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
3409: stepName = "helpers.FaceAt"
3410: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.0, 0, 0, -1)
3411: stepName = "doc.CreateReference"
3412: reference11 = doc.CreateReference(occurrence2, face10)
3413: stepName = "doc.Relations3d.AddPlanar"
3414: array82 = TypedArray("Double", New Object() {0.025, 0.0, 0.0})
3415: array83 = TypedArray("Double", New Object() {0.0, 0.0, 0.0})
3416: relation12 = doc.Relations3d.AddPlanar(reference8, reference11, True, array82, array83)
3417: stepName = "relation12.FixedOffset"
3418: relation12.FixedOffset = True
3419: stepName = "relation12.Offset"
3420: relation12.Offset = 0.0
            Case "A03b"
3422: stepName = "helpers.Dependency"
3423: filename1 = Dependency("P01a")
3424: stepName = "doc.Occurrences.AddByFilename"
3425: occurrence2 = doc.Occurrences.AddByFilename(filename1)
3426: stepName = "helpers.ClearInitialRelations"
3427: ClearInitialRelations(occurrence2)
3428: stepName = "occurrence2.PutTransform"
3429: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
3430: stepName = "doc.Relations3d.AddGround"
3431: ground3 = doc.Relations3d.AddGround(occurrence2)
3432: stepName = "helpers.Dependency"
3433: filename4 = Dependency("P02a")
3434: stepName = "doc.Occurrences.AddByFilename"
3435: occurrence5 = doc.Occurrences.AddByFilename(filename4)
3436: stepName = "helpers.ClearInitialRelations"
3437: ClearInitialRelations(occurrence5)
3438: stepName = "occurrence5.PutTransform"
3439: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
3440: stepName = "occurrence5.OccurrenceDocument.Models.Item"
3441: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
3442: stepName = "helpers.FaceAt"
3443: face7 = FaceAt(componentmodel6, 0.025, 0.0, 0.0, 0, 0, -1)
3444: stepName = "doc.CreateReference"
3445: reference8 = doc.CreateReference(occurrence5, face7)
3446: stepName = "occurrence2.OccurrenceDocument.Models.Item"
3447: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
3448: stepName = "helpers.FaceAt"
3449: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.0, 0, 0, -1)
3450: stepName = "doc.CreateReference"
3451: reference11 = doc.CreateReference(occurrence2, face10)
3452: stepName = "doc.Relations3d.AddPlanar"
3453: array84 = TypedArray("Double", New Object() {0.025, 0.0, 0.0})
3454: array85 = TypedArray("Double", New Object() {0.0, 0.0, 0.0})
3455: relation12 = doc.Relations3d.AddPlanar(reference8, reference11, True, array84, array85)
3456: stepName = "relation12.FixedOffset"
3457: relation12.FixedOffset = True
3458: stepName = "relation12.Offset"
3459: relation12.Offset = 0.005
            Case "A04a"
3461: stepName = "helpers.Dependency"
3462: filename1 = Dependency("P01a")
3463: stepName = "doc.Occurrences.AddByFilename"
3464: occurrence2 = doc.Occurrences.AddByFilename(filename1)
3465: stepName = "helpers.ClearInitialRelations"
3466: ClearInitialRelations(occurrence2)
3467: stepName = "occurrence2.PutTransform"
3468: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
3469: stepName = "doc.Relations3d.AddGround"
3470: ground3 = doc.Relations3d.AddGround(occurrence2)
3471: stepName = "helpers.Dependency"
3472: filename4 = Dependency("P02a")
3473: stepName = "doc.Occurrences.AddByFilename"
3474: occurrence5 = doc.Occurrences.AddByFilename(filename4)
3475: stepName = "helpers.ClearInitialRelations"
3476: ClearInitialRelations(occurrence5)
3477: stepName = "occurrence5.PutTransform"
3478: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
3479: stepName = "occurrence2.OccurrenceDocument.Models.Item"
3480: componentmodel6 = occurrence2.OccurrenceDocument.Models.Item(1)
3481: stepName = "helpers.FaceAt"
3482: face7 = FaceAt(componentmodel6, 0.0, 0.0, 0.01, 0, 0, 1)
3483: stepName = "doc.CreateReference"
3484: reference8 = doc.CreateReference(occurrence2, face7)
3485: stepName = "occurrence5.OccurrenceDocument.Models.Item"
3486: componentmodel9 = occurrence5.OccurrenceDocument.Models.Item(1)
3487: stepName = "helpers.FaceAt"
3488: face10 = FaceAt(componentmodel9, 0.025, 0.0, 0.04, 0, 0, 1)
3489: stepName = "doc.CreateReference"
3490: reference11 = doc.CreateReference(occurrence5, face10)
3491: stepName = "doc.Relations3d.AddAngular"
3492: relation12 = doc.Relations3d.AddAngular(reference8, reference11, False, False, reference8, reference11, 0.5235987755982988, True, True, True)
            Case "A04b"
3494: stepName = "helpers.Dependency"
3495: filename1 = Dependency("P01a")
3496: stepName = "doc.Occurrences.AddByFilename"
3497: occurrence2 = doc.Occurrences.AddByFilename(filename1)
3498: stepName = "helpers.ClearInitialRelations"
3499: ClearInitialRelations(occurrence2)
3500: stepName = "occurrence2.PutTransform"
3501: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
3502: stepName = "doc.Relations3d.AddGround"
3503: ground3 = doc.Relations3d.AddGround(occurrence2)
3504: stepName = "helpers.Dependency"
3505: filename4 = Dependency("P02a")
3506: stepName = "doc.Occurrences.AddByFilename"
3507: occurrence5 = doc.Occurrences.AddByFilename(filename4)
3508: stepName = "helpers.ClearInitialRelations"
3509: ClearInitialRelations(occurrence5)
3510: stepName = "occurrence5.PutTransform"
3511: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
3512: stepName = "occurrence2.OccurrenceDocument.Models.Item"
3513: componentmodel6 = occurrence2.OccurrenceDocument.Models.Item(1)
3514: stepName = "helpers.FaceAt"
3515: face7 = FaceAt(componentmodel6, 0.0, 0.0, 0.01, 0, 0, 1)
3516: stepName = "doc.CreateReference"
3517: reference8 = doc.CreateReference(occurrence2, face7)
3518: stepName = "occurrence5.OccurrenceDocument.Models.Item"
3519: componentmodel9 = occurrence5.OccurrenceDocument.Models.Item(1)
3520: stepName = "helpers.FaceAt"
3521: face10 = FaceAt(componentmodel9, 0.025, 0.0, 0.04, 0, 0, 1)
3522: stepName = "doc.CreateReference"
3523: reference11 = doc.CreateReference(occurrence5, face10)
3524: stepName = "doc.Relations3d.AddAngular"
3525: relation12 = doc.Relations3d.AddAngular(reference8, reference11, False, False, reference8, reference11, 0.7853981633974483, True, True, True)
            Case "A07a"
3527: stepName = "helpers.Dependency"
3528: filename1 = Dependency("P01a")
3529: stepName = "doc.Occurrences.AddByFilename"
3530: occurrence2 = doc.Occurrences.AddByFilename(filename1)
3531: stepName = "helpers.ClearInitialRelations"
3532: ClearInitialRelations(occurrence2)
3533: stepName = "occurrence2.PutTransform"
3534: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
3535: stepName = "doc.Relations3d.AddGround"
3536: ground3 = doc.Relations3d.AddGround(occurrence2)
3537: stepName = "helpers.Dependency"
3538: filename4 = Dependency("P02a")
3539: stepName = "doc.Occurrences.AddByFilename"
3540: occurrence5 = doc.Occurrences.AddByFilename(filename4)
3541: stepName = "helpers.ClearInitialRelations"
3542: ClearInitialRelations(occurrence5)
3543: stepName = "occurrence5.PutTransform"
3544: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
            Case "A07b"
3546: stepName = "helpers.Dependency"
3547: filename1 = Dependency("P01a")
3548: stepName = "doc.Occurrences.AddByFilename"
3549: occurrence2 = doc.Occurrences.AddByFilename(filename1)
3550: stepName = "helpers.ClearInitialRelations"
3551: ClearInitialRelations(occurrence2)
3552: stepName = "occurrence2.PutTransform"
3553: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
3554: stepName = "doc.Relations3d.AddGround"
3555: ground3 = doc.Relations3d.AddGround(occurrence2)
3556: stepName = "helpers.Dependency"
3557: filename4 = Dependency("P02a")
3558: stepName = "doc.Occurrences.AddByFilename"
3559: occurrence5 = doc.Occurrences.AddByFilename(filename4)
3560: stepName = "helpers.ClearInitialRelations"
3561: ClearInitialRelations(occurrence5)
3562: stepName = "occurrence5.PutTransform"
3563: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
            Case Else
3565: Throw New Exception("No emitted design: " & id)
        End Select
        Catch ex As Exception
3568: If flangeDiagnosticText <> "" Then LogMessage(id & ": " & flangeDiagnosticText)
3569: If Not ex.Data.Contains("FixtureLine") Then ex.Data("FixtureLine") = Erl()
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
3580: Return ConvertLibrary(DirectCast(library, System.Runtime.InteropServices.ComTypes.ITypeLib))
    End Function
    Public Shared Function ConvertLibrary(ByVal library As System.Runtime.InteropServices.ComTypes.ITypeLib) As System.Reflection.Assembly
3583: Dim name As String = System.Runtime.InteropServices.Marshal.GetTypeLibName(library)
3584: If Cache.ContainsKey(name) Then Return Cache(name)
3585: Dim converter As New System.Runtime.InteropServices.TypeLibConverter()
3586: Dim result As System.Reflection.Assembly = converter.ConvertTypeLibToAssembly(library, "Interop." & name & ".dll", System.Runtime.InteropServices.TypeLibImporterFlags.None, New InteropSink(), Nothing, Nothing, "Interop." & name, Nothing)
        Cache.Add(name, result)
3588: Return result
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
