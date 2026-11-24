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
    Public Const BuilderVersion As String = "2026.11.24.1"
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
    Private Function ExtrudeTwoSided(ByVal doc As Object, ByVal profile As Object, ByVal up As Double, ByVal down As Double) As Object
        Try
        ' Measured on Solid Edge 2026 (z87): the general extrusion call takes both directions' extents; 10 up and 4 down
        ' gave z -4 to 10 and volume 8400.
143: Dim finite As Object = CInt(ApiConstant("FeaturePropertyConstants", "igFinite"))
144: Dim none As Object = CInt(ApiConstant("TreatmentTypeConstants", "seTreatmentNone"))
145: Dim noDraft As Object = CInt(ApiConstant("DraftSideConstants", "seDraftNone"))
146: Dim method As System.Reflection.MethodInfo = ApiType("Models").GetMethod("AddExtrudedProtrusion")
147: Dim values As Object() = New Object() {1, TypedArray("Profile", New Object() {profile}), 1, finite, 2, up, Nothing, 0, Nothing, 0, 0.0, none, noDraft, 0.0, 0, 0, 0, 0.0, 0.0, finite, 1, down, Nothing, 0, Nothing, 0, 0.0, none, noDraft, 0.0, 0, 0, 0, 0.0, 0.0}
148: Return method.Invoke(doc.Models, BindFlangeArguments(method, values))
        Catch ex As Exception
150: If Not ex.Data.Contains("FixtureLine") Then ex.Data("FixtureLine") = Erl()
            Throw
        End Try
    End Function
    Private Sub TaperExtrusion(ByVal doc As Object, ByVal feature As Object, ByVal angle As Double, ByVal inside As Boolean)
        Try
        ' Measured on z87: a draft treatment applied to the first direction; the inside side narrows the block as it rises.
157: Dim side As Object = CInt(ApiConstant("DraftSideConstants", If(inside, "seDraftInside", "seDraftOutside")))
        feature.ApplyDirection1Treatment(CInt(ApiConstant("TreatmentTypeConstants", "seTreatmentDraft")), side, angle, 0, 0, 0, 0.0, 0.0)
        Catch ex As Exception
160: If Not ex.Data.Contains("FixtureLine") Then ex.Data("FixtureLine") = Erl()
            Throw
        End Try
    End Sub
    Private Sub NewBody(ByVal doc As Object, ByVal name As String)
        Try
        ' Measured on z87: a protrusion after Models.AddBody is a second separate solid body (an ordinary one joins).
        doc.Models.AddBody(CInt(ApiConstant("AddBodyTypeConstants", "igPartType")), name)
        Catch ex As Exception
169: If Not ex.Data.Contains("FixtureLine") Then ex.Data("FixtureLine") = Erl()
            Throw
        End Try
    End Sub
    Private Sub IntersectBodies(ByVal doc As Object, ByVal keep As Integer, ByVal tool As Integer)
        Try
        ' Measured on z87: Intersects.Add (fail on non-manifold, one general body) keeps only the overlap of two bodies.
176: Dim method As System.Reflection.MethodInfo = ApiType("Intersects").GetMethod("Add")
177: Dim target As Object = doc.Models.Item(keep).Body
178: Dim cutter As Object = doc.Models.Item(tool).Body
179: Dim values As Object() = New Object() {1, TypedArray("Object", New Object() {target}), 1, TypedArray("Object", New Object() {cutter}), 1, 1}
        method.Invoke(doc.Models.Item(keep).Intersects, BindFlangeArguments(method, values))
        Catch ex As Exception
182: If Not ex.Data.Contains("FixtureLine") Then ex.Data("FixtureLine") = Erl()
            Throw
        End Try
    End Sub
    Private Function SplitBody(ByVal doc As Object, ByVal model As Object, ByVal tool As Object) As Object
        Try
        ' Measured on z87: Splits.Add with the body as target and a reference plane as tool makes two bodies.
189: Dim method As System.Reflection.MethodInfo = ApiType("Splits").GetMethod("Add")
190: Dim values As Object() = New Object() {1, TypedArray("Object", New Object() {model.Body}), 1, TypedArray("Object", New Object() {tool}), 0, 0}
191: Dim before As Integer = CInt(doc.Models.Count)
192: Dim made As Object = method.Invoke(model.Splits, BindFlangeArguments(method, values))
193: If CInt(doc.Models.Count) <= before Then Throw New Exception("Split made no second body: " & CStr(before) & " bodies before, " & CStr(doc.Models.Count) & " after")
194: Return made
        Catch ex As Exception
196: If Not ex.Data.Contains("FixtureLine") Then ex.Data("FixtureLine") = Erl()
            Throw
        End Try
    End Function
    Private Function FromToFace(ByVal model As Object, ByVal kind As String, ByVal profile As Object, ByVal fromPlane As Object, ByVal face As Object, ByVal side As Integer) As Object
        Try
202: Dim features As Object = CallByName(model, kind, CallType.Get)
        Try
204: Return features.AddFromTo(profile, 1, fromPlane, face)
        Catch ex As System.Runtime.InteropServices.COMException
            ' Measured on z87: the from-to call reports E_FAIL when the end face is the curved face of an arc profile.
            ' A finite extrusion that ends inside the body gives the same solid: it runs from the profile plane to the
            ' middle of the end face's range, which lies inside the material.
            LogMessage("AddFromTo to a curved face failed (" & SafeError(ex) & "); using a finite extrusion to the middle of the face")
210: Dim root(2), normal(2), low(2), high(2) As Double
            fromPlane.GetRootPoint(root)
            fromPlane.GetNormal(normal)
213: face.GetRange(low, high)
214: Dim depth As Double = 0
            For k As Integer = 0 To 2
                depth += ((low(k) + high(k)) / 2 - root(k)) * normal(k)
            Next
218: Return features.AddFinite(profile, 1, side, Math.Abs(depth))
        End Try
        Catch ex As Exception
221: If Not ex.Data.Contains("FixtureLine") Then ex.Data("FixtureLine") = Erl()
            Throw
        End Try
    End Function
    Private Sub TrimBody(ByVal model As Object, ByVal tool As Object, ByVal side As Integer)
        Try
227: Dim method As System.Reflection.MethodInfo = ApiType("BooleanFeatures").GetMethod("Add")
        method.Invoke(model.BooleanFeatures, BindFlangeArguments(method, New Object() {1, TypedArray("Object", New Object() {tool}), CInt(ApiConstant("BooleanFeatureConstants", "seBooleanSubtract")), side}))
        Catch ex As Exception
230: If Not ex.Data.Contains("FixtureLine") Then ex.Data("FixtureLine") = Erl()
            Throw
        End Try
    End Sub
    Private Sub SplitFaceBy(ByVal model As Object, ByVal face As Object, ByVal tool As Object)
        Try
236: Dim before As Integer = CInt(model.Body.Faces(ApiConstant("FeatureTopologyQueryTypeConstants", "igQueryAll")).Count)
237: Dim method As System.Reflection.MethodInfo = ApiType("SplitFaces").GetMethod("Add")
        method.Invoke(model.SplitFaces, BindFlangeArguments(method, New Object() {1, TypedArray("Object", New Object() {face}), 1, TypedArray("Object", New Object() {tool})}))
239: Dim after As Integer = CInt(model.Body.Faces(ApiConstant("FeatureTopologyQueryTypeConstants", "igQueryAll")).Count)
240: If after <= before Then Throw New Exception("Split Face did not add a face: " & CStr(before) & " before, " & CStr(after) & " after")
        Catch ex As Exception
242: If Not ex.Data.Contains("FixtureLine") Then ex.Data("FixtureLine") = Erl()
            Throw
        End Try
    End Sub
    Private Sub CheckHolePattern(ByVal model As Object, ByVal diameter As Double, ByVal minX As Double, ByVal maxX As Double, ByVal minY As Double, ByVal maxY As Double)
        Try
        ' The hole circles are the edges as wide as the hole in both directions and flat in z.
249: Dim edges As Object = model.Body.Edges(ApiConstant("FeatureTopologyQueryTypeConstants", "igQueryAll"))
250: Dim found As Integer = 0
251: Dim lowX As Double = Double.PositiveInfinity, highX As Double = Double.NegativeInfinity, lowY As Double = Double.PositiveInfinity, highY As Double = Double.NegativeInfinity
        For i As Integer = 1 To CInt(edges.Count)
253: Dim lo(2), hi(2) As Double
            edges.Item(i).GetRange(lo, hi)
255: If Math.Abs(hi(2) - lo(2)) < 0.0000001 AndAlso Math.Abs((hi(0) - lo(0)) - diameter) < 0.000001 AndAlso Math.Abs((hi(1) - lo(1)) - diameter) < 0.000001 Then
                found += 1
257: Dim cx As Double = (lo(0) + hi(0)) / 2, cy As Double = (lo(1) + hi(1)) / 2
                lowX = Math.Min(lowX, cx) : highX = Math.Max(highX, cx) : lowY = Math.Min(lowY, cy) : highY = Math.Max(highY, cy)
            End If
        Next
261: If found = 0 Then Throw New Exception("pattern: no hole circles found")
262: If Math.Abs(lowX - minX) > 0.000001 OrElse Math.Abs(highX - maxX) > 0.000001 OrElse Math.Abs(lowY - minY) > 0.000001 OrElse Math.Abs(highY - maxY) > 0.000001 Then
263: Dim ex As New Exception("pattern holes span x " & CStr(Math.Round(lowX * 1000, 3)) & " to " & CStr(Math.Round(highX * 1000, 3)) & ", y " & CStr(Math.Round(lowY * 1000, 3)) & " to " & CStr(Math.Round(highY * 1000, 3)) & " mm; expected x " & CStr(Math.Round(minX * 1000, 3)) & " to " & CStr(Math.Round(maxX * 1000, 3)) & ", y " & CStr(Math.Round(minY * 1000, 3)) & " to " & CStr(Math.Round(maxY * 1000, 3)))
            ex.Data("ExpectationMismatch") = True
            Throw ex
        End If
        Catch ex As Exception
268: If Not ex.Data.Contains("FixtureLine") Then ex.Data("FixtureLine") = Erl()
            Throw
        End Try
    End Sub
    Private Function SurfaceBody(ByVal doc As Object, ByVal profile As Object, ByVal side As Integer, ByVal depth As Double) As Object
        Try
        doc.Constructions.ExtrudedSurfaces.AddFinite(1, TypedArray("Profile", New Object() {profile}), side, depth, True)
275: Return doc.Constructions.Item(CInt(doc.Constructions.Count)).Body
        Catch ex As Exception
277: If Not ex.Data.Contains("FixtureLine") Then ex.Data("FixtureLine") = Erl()
            Throw
        End Try
    End Function
    Private Function ExactVolume(ByVal body As Object) As Double
        ' Body.Volume runs at a reduced default accuracy: on oblique curved geometry it is off by up to 0.2 percent
        ' (a 3D sweep read 300.25 against an exact 299.43). Full requested accuracy converges to the exact volume.
        Try
285: Dim volume, area, mass, achieved As Double, status As Integer
286: Dim cog(2), cov(2), moments(5), principal(2), axes(8), radii(2) As Double
            body.ComputePhysicalProperties(1.0, 1.0, volume, area, mass, cog, cov, moments, principal, axes, radii, achieved, status)
288: If status = 1 AndAlso volume > 0 AndAlso Not Double.IsNaN(volume) AndAlso Not Double.IsInfinity(volume) Then Return volume
            LogMessage("Exact volume status=" & CStr(status) & "; using Body.Volume")
        Catch ex As Exception
            LogMessage("Exact volume unavailable: " & SafeError(ex) & "; using Body.Volume")
        End Try
293: Return CDbl(body.Volume)
    End Function
    Private Function Path3D(ByVal doc As Object, ByVal points As Array) As Object
        Try
        ' One connected 3D polyline as locked lines; the sweep follows the composite curve derived from its edges.
298: Dim count As Integer = points.Length \ 3 - 1
299: If count < 1 Then Throw New Exception("A 3D path needs at least two points")
300: Dim sketch As Object = doc.Sketches3D.Add()
        sketch.Active = True
302: Dim lines(count - 1) As Object
        For i As Integer = 0 To count - 1
            lines(i) = sketch.Lines3D.Add(CDbl(points.GetValue(3 * i)), CDbl(points.GetValue(3 * i + 1)), CDbl(points.GetValue(3 * i + 2)), CDbl(points.GetValue(3 * i + 3)), CDbl(points.GetValue(3 * i + 4)), CDbl(points.GetValue(3 * i + 5)))
        Next
        For i As Integer = 0 To count - 1
            sketch.Sketch3DRelations.AddLock(lines(i))
        Next
        sketch.Active = False
310: Dim found As Object = sketch.Sketch3DFeature.Edges(ApiConstant("FeatureTopologyQueryTypeConstants", "igQueryAll"))
311: If CInt(found.Count) <> count Then Throw New Exception("3D path has " & CStr(found.Count) & " edges; expected " & CStr(count))
312: Dim items(count - 1) As Object
        For i As Integer = 0 To count - 1
            items(i) = found.Item(i + 1)
        Next
316: Dim derived As Object = doc.Constructions.DerivedCurves.Add(count, TypedArray("Edge", items), ApiConstant("DerivedCurveTypeConstants", "igDCComposite"))
317: Return derived.Edges(ApiConstant("FeatureTopologyQueryTypeConstants", "igQueryAll"))
        Catch ex As Exception
319: If Not ex.Data.Contains("FixtureLine") Then ex.Data("FixtureLine") = Erl()
            Throw
        End Try
    End Function
    Private Function Sweep3D(ByVal doc As Object, ByVal path As Object, ByVal section As Object) As Object
        Try
        ' Edge-based trace curve (49), one profile-based cross section (48), material side igLeft, no start/end extents.
326: Dim args As Object() = {1, TypedArray("Object", New Object() {path}), TypedArray("Int32", New Object() {ApiConstant("FeaturePropertyConstants", "igEdgeBasedCrossSection")}), 1, TypedArray("Profile", New Object() {section}), TypedArray("Int32", New Object() {ApiConstant("FeaturePropertyConstants", "igProfileBasedCrossSection")}), TypedArray("Object", New Object() {New Double() {0, 0}}), Nothing, ApiConstant("FeaturePropertyConstants", "igLeft"), ApiConstant("FeaturePropertyConstants", "igNone"), 0.0, Nothing, ApiConstant("FeaturePropertyConstants", "igNone"), 0.0, Nothing}
327: Return InvokeModels(doc.Models, "AddSweptProtrusion", args)
        Catch ex As Exception
329: If Not ex.Data.Contains("FixtureLine") Then ex.Data("FixtureLine") = Erl()
            Throw
        End Try
    End Function
    Private Function InvokeModels(ByVal models As Object, ByVal member As String, ByVal args As Object()) As Object
        ' Invoke the imported signature directly so Object parameters retain their VARIANT shape.
335: Dim method As System.Reflection.MethodInfo = ApiType("Models").GetMethod(member)
336: Dim parameters As System.Reflection.ParameterInfo() = method.GetParameters()
337: Dim actual(parameters.Length - 1) As Object
        For i As Integer = 0 To actual.Length - 1
            actual(i) = If(i < args.Length, args(Math.Min(i, args.Length - 1)), System.Reflection.Missing.Value)
        Next
341: Return method.Invoke(models, actual)
    End Function
    Private Function TrySectionShapes(ByVal models As Object, ByVal member As String, ByVal original As Object()) As Object
344: Dim section As Integer = If(member = "AddSweptProtrusion", 4, 1)
345: Dim origin As Integer = section + 2
346: Dim lastFailure As Exception = Nothing
347: Dim signatureLogged As Boolean = False
        LogMessage(member & " shapes: profiles 0=Profile[] 1=Object[]; types 0=Int32[] 1=Object[] of Int32 2=FeaturePropertyConstants[]; origins 0=Object[] of Double[2] 1=Double[n,2] 2=Nothing; maps 0=Nothing 1=empty Object[]")
        For profileKind As Integer = 0 To 1
        For typeKind As Integer = 0 To 2
        For originKind As Integer = 0 To 2
        For mapKind As Integer = 0 To 1
        For traceProfileKind As Integer = 0 To If(section = 4, 1, 0)
        For traceTypeKind As Integer = 0 To If(section = 4, 2, 0)
355: Dim args As Object() = DirectCast(original.Clone(), Object())
            args(section) = ArrayShape(DirectCast(original(section), Array), profileKind, False)
            args(section + 1) = ArrayShape(DirectCast(original(section + 1), Array), typeKind, True)
358: If section = 4 Then
                args(1) = ArrayShape(DirectCast(original(1), Array), traceProfileKind, False)
                args(2) = ArrayShape(DirectCast(original(2), Array), traceTypeKind, True)
            End If
362: If originKind = 1 Then
363: Dim pairs As Array = DirectCast(original(origin), Array)
364: Dim matrix(pairs.Length - 1, 1) As Double
                For i As Integer = 0 To pairs.Length - 1
366: Dim pair As Array = DirectCast(pairs.GetValue(i), Array)
                    matrix(i, 0) = CDbl(pair.GetValue(0))
                    matrix(i, 1) = CDbl(pair.GetValue(1))
                Next
                args(origin) = matrix
            ElseIf originKind = 2 Then
                args(origin) = Nothing
            End If
            args(origin + 1) = If(mapKind = 0, Nothing, New Object() {})
375: Dim shape As String = "profiles=" & profileKind & " types=" & typeKind & " origins=" & originKind & " maps=" & mapKind & " traceProfiles=" & traceProfileKind & " traceTypes=" & traceTypeKind
            Try
377: Dim result As Object = InvokeModels(models, member, args)
378: If result Is Nothing Then Throw New Exception(member & " returned Nothing")
                LogMessage(stepName & " accepted " & shape)
380: Return result
            Catch ex As Exception
382: If Not DispatchError(ex) Then Throw
383: If Not signatureLogged Then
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
396: Throw New Exception(member & " exhausted argument shapes", lastFailure)
    End Function
    Public Sub DiagnoseLoft(ByVal output As String)
399: Dim app As Object = System.Runtime.InteropServices.Marshal.GetActiveObject("SolidEdge.Application")
        Directory.CreateDirectory(output)
        RunFolder = output
402: Dim doc As Object = Nothing
403: Dim alerts As Boolean = CBool(app.DisplayAlerts)
        Try
            app.DisplayAlerts = False
406: doc = app.Documents.Add("SolidEdge.PartDocument")
407: doc.ModelingMode = 2
            InitializeInterop(app)
409: Dim first As Object = BasePlane(doc, "XY")
410: Dim second As Object = doc.RefPlanes.AddParallelByDistance(first, 0.02, ApiConstant("ReferenceElementConstants", "igNormalSide"))
411: Dim profiles As New List(Of Object)()
            For Each plane As Object In New Object() {first, second}
413: Dim profile As Object = doc.ProfileSets.Add().Profiles.Add(plane)
                profile.Circles2d.AddByCenterRadius(0.0, 0.0, 0.005)
415: If CInt(profile.End(1)) <> 0 Then Throw New Exception("Diagnostic circle validation failed")
                profiles.Add(profile)
            Next
418: stepName = "diagnose Models.AddLoftedProtrusion"
419: Dim none As Object = ApiConstant("FeaturePropertyConstants", "igNone")
420: Dim kinds As Array = TypedArray("Int32", New Object() {ApiConstant("FeaturePropertyConstants", "igProfileBasedCrossSection"), ApiConstant("FeaturePropertyConstants", "igProfileBasedCrossSection")})
421: Dim origins As Object() = {New Double() {0, 0}, New Double() {0, 0}}
422: Dim result As Object = TrySectionShapes(doc.Models, "AddLoftedProtrusion", New Object() {2, TypedArray("Profile", profiles.ToArray()), kinds, origins, Nothing, ApiConstant("FeaturePropertyConstants", "igLeft"), none, 0.0, Nothing, none, 0.0, Nothing, none, 0.0, none, 0.0})
            CheckFeature(doc, result, 0, "add", "diagnose Models.AddLoftedProtrusion", True)
            LogMessage("Diagnostic loft succeeded; volume=" & CStr(result.Body.Volume))
        Finally
            Try
427: If doc IsNot Nothing Then doc.Close(False, System.Reflection.Missing.Value, False)
            Finally
                app.DisplayAlerts = alerts
            End Try
        End Try
    End Sub

    Private Function DiagnosticBaseTab(ByVal app As Object, ByRef doc As Object) As Object
435: doc = app.Documents.Add("SolidEdge.SheetMetalDocument")
436: doc.ModelingMode = 2
        doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
        doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
        doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
440: Dim plane As Object = BasePlane(doc, "XY")
441: Dim profile As Object = doc.ProfileSets.Add().Profiles.Add(plane)
442: Dim points As Double(,) = {{0, 0}, {0.1, 0}, {0.1, 0.06}, {0, 0.06}}
        For i As Integer = 0 To 3
444: Dim j As Integer = (i + 1) Mod 4
            profile.Lines2d.AddBy2Points(Coordinate(profile, points(i, 0), points(i, 1), 0, 0), Coordinate(profile, points(i, 0), points(i, 1), 0, 1), Coordinate(profile, points(j, 0), points(j, 1), 0, 0), Coordinate(profile, points(j, 0), points(j, 1), 0, 1))
        Next
        ' Join the corners like the builder's own profiles (line end = 1 to the next line's start = 0).
        For i As Integer = 1 To 4
            profile.Relations2d.AddKeypoint(profile.Lines2d.Item(i), 1, profile.Lines2d.Item((i Mod 4) + 1), 0)
        Next
451: If CInt(profile.End(1)) <> 0 Then Throw New Exception("Diagnostic tab profile invalid")
452: Dim model As Object = doc.Models.AddBaseTab(profile, PlaneSide(plane, 2, 2))
        CheckFeature(doc, model, 0, "add", "diagnostic base tab", True)
454: Return model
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
473: Dim x1, y1, z1, x2, y2, z2 As Double
            flange.Range(x1, y1, z1, x2, y2, z2)
            LogMessage(phase & " returned.Range(m)=" & String.Join(",", New String() {CStr(x1), CStr(y1), CStr(z1), CStr(x2), CStr(y2), CStr(z2)}))
        Catch ex As Exception
            LogMessage(phase & " returned.Range unavailable: " & SafeError(ex))
        End Try
    End Sub
    Private Function DiagnosticArguments(ByVal method As System.Reflection.MethodInfo, ByVal edge As Object, ByVal face As Object, ByVal matchPlane As Object, ByVal side As String, ByVal thickness As String) As Object()
481: Dim parameters As System.Reflection.ParameterInfo() = method.GetParameters()
482: Dim args(parameters.Length - 1) As Object
        For i As Integer = 0 To parameters.Length - 1
484: Dim p As System.Reflection.ParameterInfo = parameters(i)
485: Dim key As String = p.Name.ToLowerInvariant()
486: Dim v As Object = System.Reflection.Missing.Value
            Select Case key
                Case "plocatededge", "locatededge", "edge", "pedges", "edgearray" : v = edge
                Case "prefface", "referenceface", "matchface" : v = If(key = "matchface", matchPlane, face)
                Case "flangeside" : v = ApiConstant("FeaturePropertyConstants", side)
                Case "flangelength" : v = 0.02
                Case "thicknessside"
493: If thickness <> "missing" Then v = ApiConstant("FeaturePropertyConstants", thickness)
                Case "insideradius" : v = 0.001
                Case "neutralfactor" : v = 0.44
                Case "bendangle" : v = Math.PI / 2
                Case "flangetype" : v = ApiConstant("FeaturePropertyConstants", If(method.Name = "AddByMatchFace", "igFlangeMatchFace", "igFlangeFullEdge"))
                Case "offsettype", "matchfaceoffsettype" : v = ApiConstant("FeaturePropertyConstants", "igNone")
                Case "offsetvalue", "matchfaceoffsetvalue" : v = 0.0
                Case Else
501: If Not p.IsOptional Then
                        ' Deliberately log unmatched required inputs rather than inventing geometry.
                        LogMessage("UNBOUND required " & p.Name & ":" & p.ParameterType.ToString() & " supplied Nothing")
                        v = Nothing
                    End If
            End Select
            args(i) = v
508: Dim rendered As String = If(v Is System.Reflection.Missing.Value, "Missing", If(v Is Nothing, "Nothing", If(System.Runtime.InteropServices.Marshal.IsComObject(v), "COM geometry", Convert.ToString(v, Globalization.CultureInfo.InvariantCulture))))
            LogMessage("  " & p.Name & "=" & rendered)
        Next
511: Return BindFlangeArguments(method, args)
    End Function
    Private Function BindFlangeArguments(ByVal method As System.Reflection.MethodInfo, ByVal values As Object()) As Object()
514: Dim parameters As System.Reflection.ParameterInfo() = method.GetParameters()
515: If values.Length <> parameters.Length Then Throw New Exception("Flange argument count differs from installed signature")
516: Dim args(parameters.Length - 1) As Object
        For i As Integer = 0 To parameters.Length - 1
518: Dim p As System.Reflection.ParameterInfo = parameters(i)
519: Dim v As Object = values(i)
520: Dim target As Type = p.ParameterType
521: If target.IsByRef Then target = target.GetElementType()
522: If v IsNot Nothing AndAlso v IsNot System.Reflection.Missing.Value AndAlso target.IsEnum Then v = [Enum].ToObject(target, Convert.ToInt32(v))
            args(i) = v
        Next
525: Return args
    End Function
    Private Function InvokeMultiEdgeFlange(ByVal flanges As Object, ByVal values As Object()) As Object
528: Dim method As System.Reflection.MethodInfo = ApiType("MultiEdgeFlanges").GetMethod("Add")
529: If method Is Nothing Then Throw New Exception("Installed MultiEdgeFlanges.Add signature missing")
530: Return method.Invoke(flanges, BindFlangeArguments(method, values))
    End Function
    Private Function EdgeStartsLow(ByVal edge As Object) As Boolean
533: Dim start(2), finish(2) As Double
        edge.StartVertex.GetPointData(start)
        edge.EndVertex.GetPointData(finish)
536: Dim axis As Integer = 0
        For k As Integer = 1 To 2
538: If Math.Abs(finish(k) - start(k)) > Math.Abs(finish(axis) - start(axis)) Then axis = k
        Next
540: Return start(axis) < finish(axis)
    End Function
    ' Real run on z87 (2026-11-22): the from-end flange extents count from the edge's own start vertex (type 138) or end
    ' vertex (139); the two-offset type (140) takes the start-vertex offset first. The recipes count from the low end.
    Private Function FlangeExtent(ByVal edge As Object, ByVal kind As String) As Integer
545: If kind = "offset" Then Return CInt(ApiConstant("FeaturePropertyConstants", "igFlangeFromBothEndsOfEdge"))
546: Return CInt(ApiConstant("FeaturePropertyConstants", If(EdgeStartsLow(edge), "igFlangeStartFromEndEdge", "igFlangeEndFromEndEdge")))
    End Function
    Private Function FlangeWidth1(ByVal edge As Object, ByVal kind As String, ByVal first As Double, ByVal second As Double) As Double
549: If kind = "offset" AndAlso Not EdgeStartsLow(edge) Then Return second
550: Return first
    End Function
    Private Function FlangeWidth2(ByVal edge As Object, ByVal kind As String, ByVal first As Double, ByVal second As Double) As Double
553: If kind = "offset" AndAlso Not EdgeStartsLow(edge) Then Return first
554: Return second
    End Function
    Private Function InvokeFlange(ByVal flanges As Object, ByVal values As Object()) As Object
557: Dim method As System.Reflection.MethodInfo = ApiType("Flanges").GetMethod("Add")
558: Return method.Invoke(flanges, BindFlangeArguments(method, values))
    End Function
    Public Sub DiagnoseFlange(ByVal output As String)
        Directory.CreateDirectory(output)
        RunFolder = output
563: Dim app As Object = System.Runtime.InteropServices.Marshal.GetActiveObject("SolidEdge.Application")
        InitializeInterop(app)
565: Dim alerts As Boolean = CBool(app.DisplayAlerts)
566: Dim methods As New List(Of System.Reflection.MethodInfo)()
        Try
            app.DisplayAlerts = False
            LogMessage("BEGIN flange diagnostic; volumes m^3; endpoints and ranges m; fresh document per attempt")
            ' Inventory first, including all creation members on Flanges and any flange member on Models.
            For Each owner As String In New String() {"Flanges", "Models", "EdgebarFeatures"}
                Try
573: Dim found As Integer = 0
                    For Each method As System.Reflection.MethodInfo In ApiType(owner).GetMethods()
575: If method.Name.IndexOf("Flange", StringComparison.OrdinalIgnoreCase) < 0 AndAlso Not (owner = "Flanges" AndAlso method.Name.StartsWith("Add")) Then Continue For
                        found += 1
577: Dim parameters As New List(Of String)()
                        For Each p As System.Reflection.ParameterInfo In method.GetParameters()
                            parameters.Add(p.Name & ":" & p.ParameterType.ToString() & If(p.IsOptional, " optional", " required"))
                        Next
                        LogMessage("INSTALLED " & owner & "." & method.Name & "(" & String.Join(", ", parameters.ToArray()) & ") -> " & method.ReturnType.ToString())
582: If method.Name.StartsWith("Add") Then methods.Add(method)
                    Next
                    LogMessage(owner & " matching methods=" & CStr(found))
                Catch ex As Exception
                    LogMessage(owner & " inventory unavailable: " & SafeError(ex))
                End Try
            Next
            ' Eight straight perimeter edges: four at z=.002 and four at z=0.
590: Dim corners As Double(,) = {{0, 0}, {0.1, 0}, {0.1, 0.06}, {0, 0.06}}
591: Dim attempt As Integer = 0
            For Each method As System.Reflection.MethodInfo In methods
            For Each z As Double In New Double() {0.002, 0.0}
            For edgeIndex As Integer = 0 To 3
            For Each side As String In New String() {"igLeft", "igRight"}
            For Each thickness As String In New String() {"igLeft", "igRight", "missing"}
            For Each recompute As Boolean In New Boolean() {False, True}
                attempt += 1
599: Dim doc As Object = Nothing, model As Object = Nothing, flange As Object = Nothing
600: Dim label As String = "case=" & CStr(attempt) & " " & method.DeclaringType.Name & "." & method.Name & " edge=" & CStr(edgeIndex) & " z=" & CStr(z) & " side=" & side & " thickness=" & thickness & " recompute=" & CStr(recompute)
                LogMessage(label)
                Try
                    model = DiagnosticBaseTab(app, doc)
                    DiagnosticReadings(doc, model, Nothing, "before")
605: Dim j As Integer = (edgeIndex + 1) Mod 4
606: Dim x As Double = (corners(edgeIndex, 0) + corners(j, 0)) / 2
607: Dim y As Double = (corners(edgeIndex, 1) + corners(j, 1)) / 2
608: Dim edge As Object = EdgeAt(model, x, y, z, If(edgeIndex Mod 2 = 0, 0, 1))
609: Dim a(2), b(2) As Double
                    edge.StartVertex.GetPointData(a)
                    edge.EndVertex.GetPointData(b)
                    LogMessage("selected endpoints(m)=" & String.Join(",", Array.ConvertAll(a, Function(v) CStr(v))) & " -> " & String.Join(",", Array.ConvertAll(b, Function(v) CStr(v))))
613: Dim face As Object = FaceAt(model, x, y, z, 0, 0, If(z > 0, 1, -1))
614: Dim matchPlane As Object = Nothing
615: If method.Name = "AddByMatchFace" Then
616: Dim axis As Integer = If(edgeIndex Mod 2 = 0, 1, 0)
617: Dim base As Object = BasePlane(doc, If(axis = 1, "XZ", "YZ"))
618: Dim location As Double = If(axis = 1, y, x)
619: Dim sign As Integer = If(edgeIndex = 0 OrElse edgeIndex = 3, -1, 1)
620: Dim offset As Double = location + sign * 0.02
                        matchPlane = doc.RefPlanes.AddParallelByDistance(base, Math.Abs(offset), PlaneSide(base, axis, If(offset >= 0, 2, 1)))
                        LogMessage("MatchFace reference plane offset(m)=" & CStr(offset))
                    End If
624: Dim owner As Object = Nothing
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
636: Dim args As Object() = DiagnosticArguments(method, edge, face, matchPlane, side, thickness)
                    Try
                        flange = method.Invoke(owner, args)
                        LogMessage("creation returned " & If(flange Is Nothing, "Nothing", "object"))
                    Catch ex As Exception
                        LogMessage("creation failed: " & SafeError(ex))
                    End Try
643: If recompute Then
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
655: If doc IsNot Nothing Then
                        Try
657: doc.Close(False, System.Reflection.Missing.Value, False)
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
677: Dim normal(2), root(2) As Double
678: Dim plane As Object = planes.GetValue(i)
679: plane.GetNormal(normal)
680: plane.GetRootPoint(root)
            LogMessage("Loft section " & CStr(i) & " root(m)=" & String.Join(",", Array.ConvertAll(root, Function(v) CStr(v))) & " normal=" & String.Join(",", Array.ConvertAll(normal, Function(v) CStr(v))))
            For j As Integer = 0 To i - 1
683: Dim otherNormal(2), otherRoot(2) As Double
684: Dim other As Object = planes.GetValue(j)
                other.GetNormal(otherNormal)
                other.GetRootPoint(otherRoot)
687: Dim dot As Double = 0, distance As Double = 0
                For k As Integer = 0 To 2
                    dot += normal(k) * otherNormal(k)
                    distance += normal(k) * (root(k) - otherRoot(k))
                Next
692: If Math.Abs(dot) > 0.999999 AndAlso Math.Abs(distance) < 0.0000001 Then Throw New Exception("Coincident loft section planes")
            Next
        Next
    End Sub

    Private Function BodyVolume(ByVal doc As Object) As Double
698: Dim total As Double = 0
        For i As Integer = 1 To doc.Models.Count
700: Dim volume As Double
            Try
                volume = CDbl(doc.Models.Item(i).Body.Volume)
            Catch readFailure As System.Runtime.InteropServices.COMException
                ' Measured on z87: after an intersect the consumed tool body stays in the model list but has no readable body.
                Continue For
            End Try
707: If Double.IsNaN(volume) OrElse Double.IsInfinity(volume) OrElse volume <= 0 Then Throw New Exception("Invalid body volume")
            total += volume
        Next
710: Return total
    End Function
    Private Sub CheckFeature(ByVal doc As Object, ByVal feature As Object, ByVal before As Double, ByVal effect As String, ByVal label As String, ByVal isModel As Boolean)
        ' Real Solid Edge 2026: reading Status (or a Model's Features) on a good feature can raise E_FAIL, and
        ' Status codes vary by feature type. The volume change is the dependable signal: a feature that leaves
        ' the body unchanged (or an additive one that does not add) is a silent failure.
716: If feature Is Nothing Then Throw New Exception(label & ": returned no feature")
717: Dim after As Double = BodyVolume(doc)
718: Dim tolerance As Double = Math.Max(0.000000000000001, Math.Abs(before) * 0.000000001)
719: If Math.Abs(after - before) <= tolerance OrElse (effect = "add" AndAlso after <= before + tolerance) Then Throw New Exception(label & ": feature changed nothing or did not add material; volume before=" & CStr(before) & " after=" & CStr(after) & " m^3")
720: If label = "model.MultiEdgeFlanges.Add" OrElse label = "model.Flanges.Add" Then
721: Dim low(2), high(2) As Double
            doc.Models.Item(1).Body.GetRange(low, high)
723: If (flangeDirection = "+Z" AndAlso high(2) <= flangeBeforeHigh(2) + 0.0000001) OrElse (flangeDirection = "-Z" AndAlso low(2) >= flangeBeforeLow(2) - 0.0000001) Then Throw New Exception(label & ": flange did not grow in requested direction " & flangeDirection)
        End If
    End Sub
    Private flangeBeforeLow(2), flangeBeforeHigh(2) As Double
    Private flangeDirection As String
    Private Function FlangeDiagnostic(ByVal model As Object, ByVal direction As String, ByVal edge As Object, ByVal side As Object, ByVal height As Double, ByVal radius As Double, ByVal neutral As Double, ByVal angle As Double) As Object
729: Dim start(2), finish(2) As Double
        flangeDirection = direction
        model.Body.GetRange(flangeBeforeLow, flangeBeforeHigh)
        edge.StartVertex.GetPointData(start)
        edge.EndVertex.GetPointData(finish)
        flangeDiagnosticText = "MultiEdgeFlanges.Add endpoints(m)=(" & String.Join(",", Array.ConvertAll(Of Double, String)(start, Function(v As Double) v.ToString("R", Globalization.CultureInfo.InvariantCulture))) & ") -> (" & String.Join(",", Array.ConvertAll(Of Double, String)(finish, Function(v As Double) v.ToString("R", Globalization.CultureInfo.InvariantCulture))) & "); side=" & CStr(side) & ", length(m)=" & CStr(height) & ", radius and neutral factor taken from the document rules (" & CStr(radius) & ", " & CStr(neutral) & "), angle(rad)=" & CStr(angle) & ", one edge"
735: Dim method As System.Reflection.MethodInfo = ApiType("MultiEdgeFlanges").GetMethod("Add")
736: If method Is Nothing Then Throw New Exception("Installed MultiEdgeFlanges.Add signature missing")
737: If method.GetParameters().Length <> 26 Then Throw New Exception("Installed MultiEdgeFlanges.Add has " & CStr(method.GetParameters().Length) & " parameters; expected 26")
738: If height <= 0 Then Throw New Exception("FlangeLength must be positive metres")
739: Return Nothing
    End Function
    Private Function PlaneSide(ByVal plane As Object, ByVal axis As Integer, ByVal side As Integer) As Integer
        Try
743: If side = 3 Then Return side
744: Dim normal(2) As Double
745: plane.GetNormal(normal)
746: If Math.Abs(normal(axis)) < 0.999999 Then Throw New Exception("Extrusion/offset axis is not normal to sketch plane")
747: Return If(normal(axis) < 0, 3-side, side)
        Catch ex As Exception
749: If Not ex.Data.Contains("FixtureLine") Then ex.Data("FixtureLine") = Erl()
            Throw
        End Try
    End Function
    Private Function Coordinate(ByVal profile As Object, ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal index As Integer) As Double
        Try
755: Dim u, v As Double
756: profile.Convert3DCoordinate(x, y, z, u, v)
757: Return If(index = 0, u, v)
        Catch ex As Exception
759: If Not ex.Data.Contains("FixtureLine") Then ex.Data("FixtureLine") = Erl()
            Throw
        End Try
    End Function
    Private Function BasePlane(ByVal doc As Object, ByVal name As String) As Object
        Try
        ' Identify defaults by measured normals, independent of template plane order.
766: Dim axis As Integer = If(name = "XY", 2, If(name = "XZ", 1, 0))
767: Dim matches As New List(Of Object)()
        For i As Integer = 1 To doc.RefPlanes.Count
769: Dim candidate As Object = doc.RefPlanes.Item(i)
770: Dim normal(2), root(2) As Double
771: candidate.GetNormal(normal)
772: candidate.GetRootPoint(root)
773: If Math.Abs(normal(axis)) > 0.999999 AndAlso Math.Abs(root(axis)) < 0.0000001 Then matches.Add(candidate)
        Next
775: If matches.Count <> 1 Then Throw New Exception("Expected one origin reference plane " & name & "; found " & matches.Count)
776: Return matches(0)
        Catch ex As Exception
778: If Not ex.Data.Contains("FixtureLine") Then ex.Data("FixtureLine") = Erl()
            Throw
        End Try
    End Function
    Private Function Unique(ByVal matches As List(Of Object), ByVal label As String) As Object
        Try
784: If matches.Count <> 1 Then Throw New Exception(label & " selector expected one match; found " & matches.Count)
785: Return matches(0)
        Catch ex As Exception
787: If Not ex.Data.Contains("FixtureLine") Then ex.Data("FixtureLine") = Erl()
            Throw
        End Try
    End Function
    Private Function FaceAt(ByVal model As Object, ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal nx As Double, ByVal ny As Double, ByVal nz As Double) As Object
        Try
793: Dim matches As New List(Of Object)()
794: Dim faces As Object = model.Body.Faces(ApiConstant("FeatureTopologyQueryTypeConstants", "igQueryAll"))
        For i As Integer = 1 To faces.Count
796: Dim face As Object = faces.Item(i)
797: Dim low(2), high(2) As Double
798: Dim points() As Double = {x, y, z}
799: face.GetRange(low, high)
800: Dim inside As Boolean = True
            For k As Integer = 0 To 2
802: If points(k) < low(k) - 0.0000001 OrElse points(k) > high(k) + 0.0000001 Then inside = False
            Next
804: If inside Then
805: Dim guess(1), deviations(0), parameters(1), normal(2), evaluated(2) As Double
                deviations(0) = 0.0000001
807: Dim flags(0) As Integer
808: Dim onFace(0) As Boolean
809: face.GetParamAtPoint(1, points, guess, deviations, parameters, flags)
810: face.GetNormal(1, parameters, normal)
811: face.GetPointAtParam(1, parameters, evaluated)
812: face.GetParamOnFace(1, parameters, onFace)
813: Dim distance As Double = Math.Sqrt((evaluated(0)-x)^2 + (evaluated(1)-y)^2 + (evaluated(2)-z)^2)
814: If onFace(0) AndAlso flags(0) = 0 AndAlso distance < 0.0000001 AndAlso normal(0) * nx + normal(1) * ny + normal(2) * nz > 0.999999 Then matches.Add(face)
            End If
        Next
817: Return Unique(matches, "face")
        Catch ex As Exception
819: If Not ex.Data.Contains("FixtureLine") Then ex.Data("FixtureLine") = Erl()
            Throw
        End Try
    End Function
    Private Function EdgeAt(ByVal model As Object, ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal axis As Integer) As Object
        Try
825: Dim matches As New List(Of Object)()
826: Dim edges As Object = model.Body.Edges(ApiConstant("FeatureTopologyQueryTypeConstants", "igQueryAll"))
        For i As Integer = 1 To edges.Count
828: Dim edge As Object = edges.Item(i)
829: Dim low(2), high(2) As Double
830: Dim point() As Double = {x, y, z}
831: edge.GetRange(low, high)
832: Dim fits As Boolean = high(axis) - low(axis) > 0.0000001
            For k As Integer = 0 To 2
834: If point(k) < low(k) - 0.0000001 OrElse point(k) > high(k) + 0.0000001 Then fits = False
835: If k <> axis AndAlso high(k) - low(k) > 0.0000001 Then fits = False
            Next
837: If fits Then matches.Add(edge)
        Next
839: Return Unique(matches, "straight edge")
        Catch ex As Exception
841: If Not ex.Data.Contains("FixtureLine") Then ex.Data("FixtureLine") = Erl()
            Throw
        End Try
    End Function
    Private Function VertexAt(ByVal edge As Object, ByVal x As Double, ByVal y As Double, ByVal z As Double) As Object
        Try
847: Dim matches As New List(Of Object)()
        For Each vertex As Object In New Object() {edge.StartVertex, edge.EndVertex}
849: Dim p(2) As Double
850: vertex.GetPointData(p)
851: If Math.Abs(p(0)-x) + Math.Abs(p(1)-y) + Math.Abs(p(2)-z) < 0.0000001 Then matches.Add(vertex)
        Next
853: Return Unique(matches, "vertex")
        Catch ex As Exception
855: If Not ex.Data.Contains("FixtureLine") Then ex.Data("FixtureLine") = Erl()
            Throw
        End Try
    End Function
    Private Function AdjacentFaces(ByVal model As Object, ByVal edge As Object) As List(Of Object)
860: Dim matches As New List(Of Object)()
861: Dim faces As Object = model.Body.Faces(ApiConstant("FeatureTopologyQueryTypeConstants", "igQueryAll"))
        For i As Integer = 1 To faces.Count
863: Dim face As Object = faces.Item(i)
864: Dim edges As Object = face.Edges
            For j As Integer = 1 To edges.Count
866: If CStr(edges.Item(j).ID) = CStr(edge.ID) Then
                    matches.Add(face)
                    Exit For
                End If
            Next
        Next
872: Return matches
    End Function

    Private Function ChamferFace(ByVal model As Object, ByVal edge As Object, ByVal flip As Boolean) As Object
        Try
        ' Canonical order by world-space bounds, rather than transient face indices.
878: Dim faces As List(Of Object) = AdjacentFaces(model, edge)
879: If faces.Count <> 2 Then Throw New Exception("Chamfer edge must have two adjacent faces")
880: Dim a As Object = faces.Item(0), b As Object = faces.Item(1)
881: Dim sa As String = FaceKey(a), sb As String = FaceKey(b)
882: If sa = sb Then Throw New Exception("Cannot order adjacent chamfer faces")
883: Return If((String.CompareOrdinal(sa, sb) < 0) Xor flip, a, b)
        Catch ex As Exception
885: If Not ex.Data.Contains("FixtureLine") Then ex.Data("FixtureLine") = Erl()
            Throw
        End Try
    End Function
    Private Function FaceKey(ByVal face As Object) As String
        Try
891: Dim low(2), high(2) As Double
892: face.GetRange(low, high)
893: Return String.Join(",", Array.ConvertAll(low, Function(v) v.ToString("R", Globalization.CultureInfo.InvariantCulture))) & ";" & String.Join(",", Array.ConvertAll(high, Function(v) v.ToString("R", Globalization.CultureInfo.InvariantCulture)))
        Catch ex As Exception
895: If Not ex.Data.Contains("FixtureLine") Then ex.Data("FixtureLine") = Erl()
            Throw
        End Try
    End Function
    Private Function OtherFace(ByVal model As Object, ByVal edge As Object, ByVal face As Object) As Object
        Try
901: Dim faces As List(Of Object) = AdjacentFaces(model, edge)
902: If faces.Count <> 2 Then Throw New Exception("Chamfer edge must have two adjacent faces")
903: If CStr(faces.Item(0).ID) <> CStr(face.ID) AndAlso CStr(faces.Item(1).ID) <> CStr(face.ID) Then Throw New Exception("Reference face is not adjacent to chamfer edge")
        For i As Integer = 0 To 1
905: If CStr(faces.Item(i).ID) <> CStr(face.ID) Then Return faces.Item(i)
        Next
907: Throw New Exception("No opposite chamfer face")
        Catch ex As Exception
909: If Not ex.Data.Contains("FixtureLine") Then ex.Data("FixtureLine") = Erl()
            Throw
        End Try
    End Function

    Private jointRecords As New List(Of Object)()
    Private Sub CheckJoint(ByVal relation As Object, ByVal kind As String, ByVal offset As Double, ByVal angle As Double, ByVal aligned As Boolean)
916: Dim status As Integer=CInt(relation.Status), detailed As Integer=CInt(relation.DetailedStatus)
917: Dim record As New Dictionary(Of String,Object) From {{"kind",kind},{"status",status},{"detailed_status",detailed}}
        jointRecords.Add(record)
919: Dim misses As New List(Of String)()
        CompareNumber(misses,"joint status",status,ApiConstant("Relation3dStatusConstants","igRelation3dStatusSolved"),0)
        CompareNumber(misses,"joint detailed status",detailed,ApiConstant("Relation3dDetailedStatusConstants","igRelation3dDetailedStatusSolved"),0)
922: Dim topology1 As Boolean=False,topology2 As Boolean=False
923: Dim element1 As Object=relation.GetElement1(topology1),element2 As Object=relation.GetElement2(topology2)
        record("references")=New Boolean(){element1 IsNot Nothing,element2 IsNot Nothing}
925: If element1 Is Nothing OrElse element2 Is Nothing OrElse relation.Occurrence1 Is Nothing OrElse relation.Occurrence2 Is Nothing Then misses.Add("joint must retain two occurrence geometry references")
926: If kind="planar" Then
            record("offset_mm")=CDbl(relation.Offset)*1000
            record("normals_aligned")=CBool(relation.NormalsAligned)
            CompareNumber(misses,"joint offset mm",record("offset_mm"),offset*1000,LengthTolerance)
930: If CBool(record("normals_aligned"))<>aligned Then misses.Add("joint normal alignment: measured " & CStr(record("normals_aligned")) & ", expected " & CStr(aligned))
        ElseIf kind="angular" Then
            record("angle_deg")=CDbl(relation.Angle)*180/Math.PI
            CompareNumber(misses,"joint angle deg",record("angle_deg"),angle*180/Math.PI,0.01)
        End If
935: If misses.Count>0 Then
936: Dim ex As New Exception(String.Join("; ",misses.ToArray()))
            ex.Data("ExpectationMismatch")=True
            Throw ex
        End If
    End Sub
    ' Fusion joints of the F10 recipes: a pin (bottom centre at its origin) on the top-face centre of a block (z 0..10), axis Z.
    ' Measured on z87 (2026-11-23, Solid Edge 2026): the block's own base coordinate system gives the axis the block has no
    ' feature for (CoordinateSystems.Item(1).Axis(3) is an edge AddAxial accepts), so the parts stay as the recipe makes them.
    '   rigid    = planar mate pin bottom / block top (offset) + pin YZ flush block YZ + pin XZ flush block XZ
    '   revolute = axial pin Z axis / block Z axis with FixedRotate False (it defaults to True, which locks the turn) + the mate
    '   slider   = the two flush plane pairs (Z stays free)
    ' Occurrence.Move and Rotate raise E_FAIL on every occurrence, so the freedom is proved with PutTransform: a locked
    ' coordinate snaps back to the solved pose, a free one keeps the new value.
    Private Function ComponentFile(ByVal doc As Object, ByVal partId As String) As String
950: Dim keep As String = currentRecipe
        Try
            DBuildPart(doc.Application, partId)
        Finally
            currentRecipe = keep
        End Try
956: Return Dependency(partId)
    End Function
    Private Function OccurrenceFaceZ(ByVal occurrence As Object, ByVal z As Double, ByVal halfWidth As Double) As Object
959: Dim faces As Object = occurrence.OccurrenceDocument.Models.Item(1).Body.Faces(ApiConstant("FeatureTopologyQueryTypeConstants", "igQueryAll"))
960: Dim found As New List(Of Object)()
        For i As Integer = 1 To CInt(faces.Count)
962: Dim f As Object = faces.Item(i)
963: Dim lo(2), hi(2) As Double
            f.GetRange(lo, hi)
965: If Math.Abs(hi(2) - lo(2)) < 0.0000001 AndAlso Math.Abs(lo(2) - z) < 0.000001 AndAlso (halfWidth = 0 OrElse Math.Abs(hi(0) - halfWidth) < 0.000001) Then found.Add(f)
        Next
967: Return Unique(found, "planar face at z " & CStr(z * 1000) & " mm")
    End Function
    Private Function JointPlanar(ByVal doc As Object, ByVal a As Object, ByVal b As Object, ByVal aligned As Boolean, ByVal offset As Double, ByVal pa As Double(), ByVal pb As Double()) As Object
970: Dim relation As Object = doc.Relations3d.AddPlanar(a, b, aligned, pa, pb)
        relation.FixedOffset = True
        relation.Offset = offset
        relation.NormalsAligned = aligned
974: Return relation
    End Function
    Private Function PoseOf(ByVal occurrence As Object) As Double()
977: Dim x, y, z, ax, ay, az As Double
        occurrence.GetTransform(x, y, z, ax, ay, az)
979: Return New Double() {x, y, z, ax, ay, az}
    End Function
    Private Sub FusionJoint(ByVal doc As Object, ByVal block As Object, ByVal pin As Object, ByVal kind As String, ByVal offset As Double)
982: stepName = "joint " & kind
983: Dim z0 As Double = 0.01 + offset
        ' Start the pin away from the joint so the solver has to pull it in (a slider keeps its height, so it starts at the joint height).
        pin.PutTransform(0.03, 0.02, If(kind = "slider", z0, 0.05), 0, 0, 0)
986: Dim top As Object = doc.CreateReference(block, OccurrenceFaceZ(block, 0.01, 0))
987: Dim bottom As Object = doc.CreateReference(pin, OccurrenceFaceZ(pin, 0, 0.0025))
988: Dim mid As Double() = {0, 0, 0.005}
989: If kind = "revolute" Then
990: Dim axial As Object = doc.Relations3d.AddAxial(doc.CreateReference(pin, pin.OccurrenceDocument.CoordinateSystems.Item(1).Axis(3)), doc.CreateReference(block, block.OccurrenceDocument.CoordinateSystems.Item(1).Axis(3)), True)
            axial.FixedRotate = False
            CheckJoint(axial, "axial", 0, 0, False)
        Else
            For Each name As String In New String() {"YZ", "XZ"}
                CheckJoint(JointPlanar(doc, doc.CreateReference(pin, BasePlane(pin.OccurrenceDocument, name)), doc.CreateReference(block, BasePlane(block.OccurrenceDocument, name)), True, 0, mid, mid), "planar", 0, 0, True)
            Next
        End If
998: If kind <> "slider" Then CheckJoint(JointPlanar(doc, bottom, top, False, offset, New Double() {0, 0, 0}, New Double() {0, 0, 0.01}), "planar", offset, 0, False)
999: Dim pose As Double() = PoseOf(pin)
1000: Dim misses As New List(Of String)()
        CompareNumber(misses, "joint pin x mm", pose(0) * 1000, 0, LengthTolerance)
        CompareNumber(misses, "joint pin y mm", pose(1) * 1000, 0, LengthTolerance)
        CompareNumber(misses, "joint pin z mm", pose(2) * 1000, z0 * 1000, LengthTolerance)
        ' name, coordinate index, delta, free for this joint
1005: Dim tests As Object()() = {New Object() {"z +7 mm", 2, 0.007, kind = "slider"}, New Object() {"x +3 mm", 0, 0.003, False}, New Object() {"y +3 mm", 1, 0.003, False},
                                   New Object() {"turn about z +40", 5, 40 * Math.PI / 180, kind = "revolute"}, New Object() {"tilt about x +10", 3, 10 * Math.PI / 180, False}}
1007: Dim freedom As New List(Of String)()
        For Each t As Object() In tests
1009: Dim k As Integer = CInt(t(1)), target As Double() = CType(pose.Clone(), Double())
            target(k) += CDbl(t(2))
            pin.PutTransform(target(0), target(1), target(2), target(3), target(4), target(5))
1012: Dim got As Double() = PoseOf(pin)
1013: Dim kept As Boolean = Math.Abs(got(k) - target(k)) < 0.000001
1014: Dim back As Boolean = Math.Abs(got(k) - pose(k)) < 0.000001
            freedom.Add(CStr(t(0)) & If(kept, " free", If(back, " locked", " moved elsewhere")))
1016: If CBool(t(3)) AndAlso Not kept Then misses.Add("joint " & kind & ": " & CStr(t(0)) & " should stay free but went to " & CStr(got(k)))
1017: If Not CBool(t(3)) AndAlso Not back Then misses.Add("joint " & kind & ": " & CStr(t(0)) & " should be locked but read " & CStr(got(k)))
            pin.PutTransform(pose(0), pose(1), pose(2), pose(3), pose(4), pose(5))
        Next
        LogMessage("joint " & kind & ": " & String.Join(", ", freedom.ToArray()))
1021: If misses.Count > 0 Then
1022: Dim ex As New Exception(String.Join("; ", misses.ToArray()))
            ex.Data("ExpectationMismatch") = True
            Throw ex
        End If
    End Sub
    ' Drive a slider (distance up from the joint) or a revolute (angle about Z) without capturing the position: the pin is
    ' moved along its free direction and must stay there (measured on z87: the relations stay solved and the pose persists).
    Private Sub DriveJoint(ByVal pin As Object, ByVal kind As String, ByVal distance As Double, ByVal angleDeg As Double)
1030: stepName = "drive joint " & kind
1031: Dim pose As Double() = PoseOf(pin)
1032: Dim k As Integer = If(kind = "slider", 2, 5)
1033: Dim target As Double = If(kind = "slider", 0.01 + distance, angleDeg * Math.PI / 180)
        pose(k) = target
        pin.PutTransform(pose(0), pose(1), pose(2), pose(3), pose(4), pose(5))
1036: Dim got As Double() = PoseOf(pin)
1037: If Math.Abs(got(k) - target) > 0.000001 Then
1038: Dim ex As New Exception("driven " & kind & " did not stay: expected " & CStr(target) & ", read " & CStr(got(k)))
            ex.Data("ExpectationMismatch") = True
            Throw ex
        End If
    End Sub
    Private Sub CheckAssembly(ByVal doc As Object, ByVal components As Integer, ByVal relations As Integer, ByVal joints As Integer)
1044: Dim misses As New List(Of String)()
1045: If components >= 0 Then CompareNumber(misses,"assembly components",doc.Occurrences.Count,components,0)
        CompareNumber(misses,"assembly relationships",doc.Relations3d.Count,relations,0)
        CompareNumber(misses,"assembly joints",jointRecords.Count,joints,0)
1048: If misses.Count>0 Then
1049: Dim ex As New Exception(String.Join("; ",misses.ToArray()))
            ex.Data("ExpectationMismatch")=True
            Throw ex
        End If
    End Sub

    Private Function CurvedEdgeAt(ByVal model As Object, ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal tx As Double, ByVal ty As Double, ByVal tz As Double) As Object
1056: Dim matches As New List(Of Object)()
1057: Dim edges As Object=model.Body.Edges(ApiConstant("FeatureTopologyQueryTypeConstants","igQueryAll"))
        For i As Integer=1 To CInt(edges.Count)
1059: Dim edge As Object=edges.Item(i)
1060: If Not CBool(edge.IsClosed) Then Continue For
1061: Dim points() As Double={x,y,z}, guess(0), deviations(0), parameters(0), evaluated(2), tangent(2) As Double
1062: Dim flags(0) As Integer
            deviations(0)=0.0000001
1064: edge.GetParamAtPoint(1,points,guess,deviations,parameters,flags)
1065: edge.GetPointAtParam(1,parameters,evaluated)
1066: edge.GetTangent(1,parameters,tangent)
1067: Dim distance As Double=Math.Sqrt((evaluated(0)-x)^2+(evaluated(1)-y)^2+(evaluated(2)-z)^2)
1068: Dim norm As Double=Math.Sqrt(tangent(0)^2+tangent(1)^2+tangent(2)^2)*Math.Sqrt(tx^2+ty^2+tz^2)
1069: If flags(0)=0 AndAlso distance<0.0000001 AndAlso norm>0 AndAlso Math.Abs(tangent(0)*tx+tangent(1)*ty+tangent(2)*tz)/norm>0.999999 Then matches.Add(edge)
        Next
1071: Return Unique(matches,"closed curved edge")
    End Function
    ' ---- Assemblies A11 and up (booklet v1.80). Every route below was measured on z87 (Solid Edge 2026, 2026-11-23, own
    ' hidden instance, probe logs seb-a9feas2..8); see builders/docs/solidedge-api.md, "Assemblies A11 and up".
    Private cardNotes As New List(Of String)()
    Private Sub CardNote(ByVal text As String)
1077: If Not cardNotes.Contains(text) Then cardNotes.Add(text)
    End Sub
    Private Function Mismatch(ByVal text As String) As Exception
1080: Dim ex As New Exception(text)
        ex.Data("ExpectationMismatch") = True
1082: Return ex
    End Function
    Private Function InvokeByRef(ByVal iface As String, ByVal target As Object, ByVal member As String, ByVal args() As Object) As Object
        ' Members with ByRef or typed array arguments (SetSuppressComponent, AssemblyPatterns.Create, MirrorParts.AddByBodies)
        ' raise a type mismatch through late binding; the installed interface takes them.
1087: Return ApiType(iface).GetMethod(member).Invoke(target, args)
    End Function
    ' A failed build must not leave a half-built file that a later design would reuse, so closing and deleting never throw here.
    Private Sub CloseQuietly(ByVal document As Object)
1091: If document Is Nothing Then Return
        Try
            document.Close(False, System.Reflection.Missing.Value, False)
        Catch ex As Exception
            LogMessage(currentRecipe & " close after failure: " & SafeError(ex))
        End Try
    End Sub
    Private Sub DeleteQuietly(ByVal filename As String)
        Try
1100: If File.Exists(filename) Then File.Delete(filename)
        Catch ex As Exception
            LogMessage(currentRecipe & " cleanup " & Path.GetFileName(filename) & ": " & SafeError(ex))
        End Try
    End Sub
    ' A subassembly: its own case <design>/<name>, saved once per run as <name>.asm beside the assembly that places it.
    Private Function SubAssemblyFile(ByVal doc As Object, ByVal caseId As String, ByVal name As String) As String
1107: Dim target As String = Path.Combine(RunFolder, name & ".asm")
1108: If File.Exists(target) Then Return target
1109: Dim keepRecipe As String = currentRecipe
1110: Dim keepJoints As New List(Of Object)(jointRecords)
1111: Dim subDoc As Object = Nothing
1112: Dim done As Boolean = False
        Try
1114: stepName = "subassembly " & name
            subDoc = doc.Application.Documents.Add("SolidEdge.AssemblyDocument")
1116: BlankProperties(subDoc)
            subDoc.SaveAs(target)
1118: BuildDesign(subDoc, caseId)
1119: BlankProperties(subDoc)
            subDoc.Save()
            done = True
        Finally
            CloseQuietly(subDoc)
1124: If Not done Then DeleteQuietly(target)
            jointRecords.Clear()
            jointRecords.AddRange(keepJoints)
            currentRecipe = keepRecipe
        End Try
1129: Return target
    End Function
    ' Family of Parts (A26): a w x d x h block plus a top step of the extra height; "Default" suppresses the step, "Tall" keeps it.
    Private Function FamilyPartFile(ByVal doc As Object, ByVal name As String, ByVal w As Double, ByVal d As Double, ByVal h As Double, ByVal extra As Double) As String
1133: Dim target As String = Path.Combine(RunFolder, name & ".par")
1134: If File.Exists(target) Then Return target
1135: Dim part As Object = Nothing
1136: Dim done As Boolean = False
        Try
1138: stepName = "family part " & name
            part = doc.Application.Documents.Add("SolidEdge.PartDocument")
            part.ModelingMode = 2
1141: Dim xy As Object = BasePlane(part, "XY")
1142: Dim stepFeature As Object = Nothing
            For Each level As Integer In New Integer() {0, 1}
1144: Dim plane As Object = If(level = 0, xy, part.RefPlanes.AddParallelByDistance(xy, h, ApiConstant("ReferenceElementConstants", "igNormalSide"), False, False, True))
1145: Dim profile As Object = part.ProfileSets.Add().Profiles.Add(plane)
1146: Dim corners As Double()() = {New Double() {-w / 2, -d / 2}, New Double() {w / 2, -d / 2}, New Double() {w / 2, d / 2}, New Double() {-w / 2, d / 2}}
1147: Dim lines(3) As Object
                For i As Integer = 0 To 3
1149: Dim a As Double() = corners(i), b As Double() = corners((i + 1) Mod 4)
                    lines(i) = profile.Lines2d.AddBy2Points(Coordinate(profile, a(0), a(1), 0, 0), Coordinate(profile, a(0), a(1), 0, 1), Coordinate(profile, b(0), b(1), 0, 0), Coordinate(profile, b(0), b(1), 0, 1))
                Next
                For i As Integer = 0 To 3
                    profile.Relations2d.AddKeypoint(lines(i), 1, lines((i + 1) Mod 4), 0)
                Next
1155: If CInt(profile.[End](1)) <> 0 Then Throw New Exception("family part profile did not close")
                profile.Visible = False
1157: If level = 0 Then
1158: Dim profiles As Array = Array.CreateInstance(ApiType("Profile"), 1)
                    profiles.SetValue(profile, 0)
                    part.Models.AddFiniteExtrudedProtrusion(1, profiles, 2, h)
                Else
                    stepFeature = part.Models.Item(1).ExtrudedProtrusions.AddFinite(profile, 2, 2, extra)
                End If
            Next
1165: BlankProperties(part)
            part.SaveAs(target)
1167: Dim members As Object = part.FamilyMembers
1168: Dim tall As Object = members.Add("Tall")
1169: Dim normal As Object = members.Add("Default")
            normal.AddSuppressedFeature(stepFeature)
1171: Dim lo(2), hi(2) As Double
            normal.Apply()
            part.Models.Item(1).Body.GetExactRange(lo, hi)
1174: If Math.Abs(hi(2) - h) > 0.0000001 Then Throw New Exception("family member Default is " & CStr(hi(2) * 1000) & " mm high, expected " & CStr(h * 1000))
            ' Each member's own file (<name>_<member>.par), written by Populate: an assembly places the member file
            ' (measured on z87: AddFamilyByFilename(master, member) places the master's active state, 12 high for Default).
            For Each member As Object In New Object() {normal, tall}
                member.DocumentName = Path.Combine(RunFolder, name & "_" & CStr(member.Name) & ".par")
                member.Populate()
1180: If Not File.Exists(CStr(member.DocumentName)) Then Throw New Exception("family member file " & CStr(member.DocumentName) & " was not written")
            Next
            tall.Apply()
            part.Models.Item(1).Body.GetExactRange(lo, hi)
1184: If Math.Abs(hi(2) - h - extra) > 0.0000001 Then Throw New Exception("family member Tall is " & CStr(hi(2) * 1000) & " mm high, expected " & CStr((h + extra) * 1000))
1185: BlankProperties(part)
            part.Save()
            done = True
        Finally
            CloseQuietly(part)
1190: If Not done Then
                DeleteQuietly(target)
                For Each member As String In New String() {"Default", "Tall"}
                    DeleteQuietly(Path.Combine(RunFolder, name & "_" & member & ".par"))
                Next
            End If
        End Try
1197: Return target
    End Function
    ' Occurrences.AddFamilyByFilename places the named member (switching an existing occurrence to the other member
    ' fails: SwapFamilyMember E_FAIL, Replace leaves it unchanged), so each twin places its member directly.
    Private Function PlaceFamilyMember(ByVal doc As Object, ByVal filename As String, ByVal member As String) As Object
1202: Dim memberFile As String = Path.Combine(Path.GetDirectoryName(filename), Path.GetFileNameWithoutExtension(filename) & "_" & member & ".par")
1203: Dim occurrence As Object = doc.Occurrences.AddByFilename(memberFile)
1204: If Not CBool(occurrence.IsFamilyOfParts) Then Throw Mismatch("placed member " & member & " is not a family member")
1205: Return occurrence
    End Function
    Private Function CopyPartFile(ByVal source As String, ByVal name As String) As String
1208: Dim target As String = Path.Combine(RunFolder, name & ".par")
        File.Copy(source, target, True)
1210: Return target
    End Function
    ' The source part edited in place after the assembly references it (A23c): its first extrusion set to the height,
    ' saved, and the assembly then shows the new height.
    Private Sub EditPartHeight(ByVal doc As Object, ByVal occurrence As Object, ByVal height As Double)
1215: stepName = "edit source part"
        doc.Save()
1217: Dim filename As String = CStr(occurrence.OccurrenceFileName)
1218: Dim part As Object = doc.Application.Documents.Open(filename)
        Try
1220: Dim lo0(2), hi0(2) As Double
        part.Models.Item(1).Body.GetExactRange(lo0, hi0)
1222: Dim extrusion As Object = part.Models.Item(1).ExtrudedProtrusions.Item(1)
        ' Measured on z87: ExtrudedProtrusion has no Get/SetDistanceExtent; its finite extent is the Depth property.
        extrusion.Depth = height
        part.Models.Item(1).Recompute()
1226: Dim lo1(2), hi1(2) As Double
        part.Models.Item(1).Body.GetExactRange(lo1, hi1)
1228: If Math.Abs(hi1(2) - lo1(2) - height) > 0.0000001 Then Throw Mismatch("edited source part is " & CStr((hi1(2) - lo1(2)) * 1000) & " mm high, expected " & CStr(height * 1000))
1229: BlankProperties(part)
        part.Save()
        Finally
            part.Close(False, System.Reflection.Missing.Value, False)
        End Try
1234: Dim lo(2), hi(2) As Double
        occurrence.OccurrenceDocument.Models.Item(1).Body.GetExactRange(lo, hi)
1236: If Math.Abs(hi(2) - lo(2) - height) > 0.0000001 Then Throw Mismatch("the assembly still shows the source part " & CStr((hi(2) - lo(2)) * 1000) & " mm high after the edit")
    End Sub
    ' A new mirrored part file (A20c): the source design rebuilt, then Mirror Part of its body about a base plane, the original removed.
    Private Function MirroredPartFile(ByVal doc As Object, ByVal sourceId As String, ByVal name As String, ByVal plane As String) As String
1240: Dim target As String = Path.Combine(RunFolder, name & ".par")
1241: If File.Exists(target) Then Return target
1242: Dim keepRecipe As String = currentRecipe
1243: Dim keepJoints As New List(Of Object)(jointRecords)
1244: Dim part As Object = Nothing
1245: Dim done As Boolean = False
        Try
1247: stepName = "mirrored part " & name
            part = doc.Application.Documents.Add("SolidEdge.PartDocument")
            part.ModelingMode = 2
1250: BuildDesign(part, sourceId)
1251: Dim model As Object = part.Models.Item(1)
1252: Dim before As Double = ExactVolume(model.Body)
1253: Dim lo(2), hi(2) As Double
            model.Body.GetExactRange(lo, hi)
1255: Dim owner As Object = Nothing
            Try
                owner = model.MirrorParts
            Catch
                owner = part.MirrorParts
            End Try
1261: Dim bodies() As Object = {model.Body}
            InvokeByRef("MirrorParts", owner, "AddByBodies", New Object() {BasePlane(part, plane), 1, bodies, True})
            model = part.Models.Item(1)
1264: Dim after As Double = ExactVolume(model.Body)
1265: Dim lo2(2), hi2(2) As Double
            model.Body.GetExactRange(lo2, hi2)
1267: Dim k As Integer = If(plane = "YZ", 0, If(plane = "XZ", 1, 2))
1268: If Math.Abs(after - before) > before * 0.000001 OrElse Math.Abs(lo2(k) + hi(k)) > 0.0000001 OrElse Math.Abs(hi2(k) + lo(k)) > 0.0000001 Then
                Throw Mismatch("mirrored part: volume " & CStr(after * 1.0E9) & " (was " & CStr(before * 1.0E9) & ") mm3, range on the mirror axis " & CStr(lo2(k) * 1000) & ".." & CStr(hi2(k) * 1000) & " mm")
            End If
1271: BlankProperties(part)
            part.SaveAs(target)
1273: BlankProperties(part)
            part.SaveAs(Path.ChangeExtension(target, ".step"))
            done = True
        Finally
            CloseQuietly(part)
1278: If Not done Then
                DeleteQuietly(target)
                DeleteQuietly(Path.ChangeExtension(target, ".step"))
            End If
            jointRecords.Clear()
            jointRecords.AddRange(keepJoints)
            currentRecipe = keepRecipe
        End Try
1286: Return target
    End Function
    ' The assembly's own base plane normal to an axis (X -> the YZ plane), found by its normal like BasePlane.
    Private Function AsmBasePlane(ByVal doc As Object, ByVal axisName As String) As Object
1290: Dim axis As Integer = "XYZ".IndexOf(axisName)
1291: Dim matches As New List(Of Object)()
        Try
            For i As Integer = 1 To 3
1294: Dim candidate As Object = doc.AsmRefPlanes.Item(i)
1295: Dim normal(2), root(2) As Double
1296: candidate.GetNormal(normal)
1297: candidate.GetRootPoint(root)
1298: If Math.Abs(normal(axis)) > 0.999999 AndAlso Math.Abs(root(axis)) < 0.0000001 Then matches.Add(candidate)
            Next
        Catch ex As Exception
            ' Measured order of a new assembly's base planes: 1 = XY (top), 2 = YZ (right), 3 = XZ (front).
            matches.Clear()
            matches.Add(doc.AsmRefPlanes.Item(If(axis = 2, 1, If(axis = 0, 2, 3))))
        End Try
1305: If matches.Count <> 1 Then Throw New Exception("Expected one assembly base plane normal to " & axisName & "; found " & matches.Count)
1306: Return matches(0)
    End Function
    ' Occurrence.Mirror makes a new instance of the same file, turned 180 degrees about an axis in the plane (no
    ' reflection: AssemblyMirrors has no Add). Its box must be the original's mirrored across the plane.
    Private Function MirrorOccurrence(ByVal doc As Object, ByVal occurrence As Object, ByVal axisName As String, ByVal offset As Double) As Object
1311: Dim count As Integer = CInt(doc.Occurrences.Count)
1312: Dim basePlane As Object = AsmBasePlane(doc, axisName)
1313: Dim normal(2) As Double
1314: Dim side As Double = 1
        Try
            basePlane.GetNormal(normal)
            side = Math.Sign(normal("XYZ".IndexOf(axisName)))
        Catch
        End Try
        ' Measured on z87: the assembly XZ base plane's normal is -Y, so the offset is taken along the plane's own normal.
1321: Dim plane As Object = doc.AsmRefPlanes.AddParallelByDistance(basePlane, offset * side, ApiConstant("ReferenceElementConstants", "igNormalSide"), False, False)
        occurrence.Mirror(plane)
1323: If CInt(doc.Occurrences.Count) <> count + 1 Then Throw Mismatch("Mirror added " & CStr(CInt(doc.Occurrences.Count) - count) & " occurrences, expected 1")
1324: Dim made As Object = doc.Occurrences.Item(CInt(doc.Occurrences.Count))
1325: Dim lo(2), hi(2), lo2(2), hi2(2) As Double
        occurrence.GetRangeBox(lo, hi)
        made.GetRangeBox(lo2, hi2)
1328: Dim k As Integer = "XYZ".IndexOf(axisName)
        For i As Integer = 0 To 2
1330: Dim wantLo As Double = If(i = k, 2 * offset - hi(i), lo(i)), wantHi As Double = If(i = k, 2 * offset - lo(i), hi(i))
1331: If Math.Abs(lo2(i) - wantLo) > 0.000001 OrElse Math.Abs(hi2(i) - wantHi) > 0.000001 Then Throw Mismatch("mirrored occurrence box axis " & CStr(i) & ": " & CStr(lo2(i) * 1000) & ".." & CStr(hi2(i) * 1000) & " mm, expected " & CStr(wantLo * 1000) & ".." & CStr(wantHi * 1000))
        Next
        For i As Integer = CInt(made.Relations3d.Count) To 1 Step -1
            made.Relations3d.Item(i).Delete()
        Next
1336: Return made
    End Function
    ' Pattern Parts on an occurrence (a part or a subassembly): a Layout sketch on the assembly XY plane holds a circle at
    ' the occurrence and a rectangular or circular sketch pattern of it; AssemblyPatterns.Create copies the occurrence.
    Private Sub PatternOccurrence(ByVal doc As Object, ByVal occurrence As Object, ByVal kind As String, ByVal count As Integer, ByVal stepValue As Double, ByVal direction As String)
1341: stepName = "pattern " & kind
1342: Dim x, y, z, ax, ay, az As Double
        occurrence.GetTransform(x, y, z, ax, ay, az)
1344: Dim layout As Object = doc.Layouts.Add(AsmBasePlane(doc, "Z"))
1345: Dim profile As Object = layout.Profile
1346: Dim circle As Object
1347: Dim sketchPattern As Object
1348: Dim items(0) As Object
1349: If kind = "linear" Then
1350: Dim px As Double = Coordinate(profile, x, y, 0, 0), py As Double = Coordinate(profile, x, y, 0, 1)
            circle = profile.Circles2d.AddByCenterRadius(px, py, 0.002)
            items(0) = circle
1353: Dim span As Double = stepValue * (count - 1)
            ' Fixed offset: the spacing is used as given (fit spreads the count over the span, which lost a copy for 2 and off-origin masters).
1355: If direction = "X" Then
                sketchPattern = profile.RectangularPatterns2d.AddEx(items, 1, px, py, span, 0.01, 0, ApiConstant("PatternOffsetTypeConstants", "sePatternFixedOffset"), count, 1, stepValue, 0.01)
            Else
                sketchPattern = profile.RectangularPatterns2d.AddEx(items, 1, px, py, 0.01, span, 0, ApiConstant("PatternOffsetTypeConstants", "sePatternFixedOffset"), 1, count, 0.01, stepValue)
            End If
        Else
1361: Dim px As Double = Coordinate(profile, x, y, 0, 0), py As Double = Coordinate(profile, x, y, 0, 1)
            circle = profile.Circles2d.AddByCenterRadius(px, py, 0.002)
            items(0) = circle
            sketchPattern = profile.CircularPatterns2d.AddByCircleEx(items, 1, 0, 0, Math.Sqrt(x * x + y * y), Math.Atan2(py, px), ApiConstant("Geom2dOrientationConstants", "igGeom2dOrientCounterClockwise"), ApiConstant("PatternOffsetTypeConstants", "sePatternFixedOffset"), count, stepValue)
        End If
        Try
            profile.[End](1)
        Catch ex As Exception
            LogMessage(currentRecipe & " pattern layout End: " & SafeError(ex))
        End Try
1371: Dim masters(0) As Object
        masters(0) = occurrence
1373: Dim before As Integer = CInt(doc.AssemblyPatterns.Count)
1374: Dim occurrencesBefore As Integer = CInt(doc.Occurrences.Count)
        InvokeByRef("AssemblyPatterns", doc.AssemblyPatterns, "Create", New Object() {"Pattern" & CStr(before + 1), masters, sketchPattern, circle})
1376: Dim made As Object = doc.AssemblyPatterns.Item(before + 1)
        LogMessage(currentRecipe & " pattern " & kind & ": " & CStr(made.Count) & " pattern items, occurrences " & CStr(occurrencesBefore) & " -> " & CStr(doc.Occurrences.Count))
        ' AssemblyPattern.Count is not the copy count (measured on z87: 1 for a two-instance pattern whose copy is placed);
        ' the placement check proves the copies.
    End Sub
    ' A flexible ("adjustable") subassembly: its parts move in this occurrence only. Reads False until the file is reopened.
    Private Sub SetFlexible(ByVal doc As Object, ByVal occurrence As Object)
        ' Measured on z87: the parts of the occurrence move only after the assembly is saved with Adjustable set.
        occurrence.Adjustable = True
        For attempt As Integer = 1 To 3
            Try
                doc.Save()
                Exit For
            Catch ex As Exception
                LogMessage(currentRecipe & " flexible: save attempt " & CStr(attempt) & ": " & SafeError(ex))
1391: If attempt = 3 Then Throw
                System.Threading.Thread.Sleep(2000)
            End Try
        Next
    End Sub
    ' Move a part inside a flexible subassembly occurrence (SubOccurrence matrices are in the top assembly frame).
    Private Sub MoveSubOccurrence(ByVal occurrence As Object, ByVal index As Integer, ByVal dx As Double, ByVal dy As Double, ByVal dz As Double)
1398: stepName = "move in flexible subassembly"
1399: Dim child As Object = occurrence.SubOccurrences.Item(index)
1400: Dim m(15) As Double
        child.GetMatrix(m)
1402: Dim want As Double() = {m(12) + dx, m(13) + dy, m(14) + dz}
        m(12) = want(0) : m(13) = want(1) : m(14) = want(2)
1404: Dim got(15) As Double
        child.PutMatrix(m, True)
        occurrence.SubOccurrences.Item(index).GetMatrix(got)
        For i As Integer = 0 To 2
1408: If Math.Abs(got(12 + i) - want(i)) > 0.000001 Then Throw Mismatch("part in the flexible subassembly is at " & CStr(got(12) * 1000) & ", " & CStr(got(13) * 1000) & ", " & CStr(got(14) * 1000) & " mm after the move")
        Next
    End Sub
    Private Sub SuppressRelation(ByVal relation As Object)
        relation.Suppress = True
1413: If Not CBool(relation.Suppress) Then Throw Mismatch("relationship suppression did not stay")
    End Sub
    ' Axial align of the two parts' base coordinate-system Z axes; FixedRotate False leaves the turn about it free (it defaults to True).
    Private Function AxialZ(ByVal doc As Object, ByVal a As Object, ByVal b As Object, ByVal free As Boolean) As Object
1417: Dim relation As Object = doc.Relations3d.AddAxial(doc.CreateReference(a, a.OccurrenceDocument.CoordinateSystems.Item(1).Axis(3)), doc.CreateReference(b, b.OccurrenceDocument.CoordinateSystems.Item(1).Axis(3)), True)
        relation.FixedRotate = Not free
1419: If CBool(relation.FixedRotate) = free Then Throw Mismatch("axial FixedRotate did not stay " & CStr(Not free))
1420: Return relation
    End Function
    ' Planar align of two base reference planes, flush or opposed, at a fixed offset or with a travel range (RangedOffset,
    ' RangeLow/RangeHigh: measured to clamp the travel and to stay after reopening).
    Private Function PlaneAlign(ByVal doc As Object, ByVal a As Object, ByVal planeA As String, ByVal b As Object, ByVal planeB As String, ByVal aligned As Boolean, ByVal offset As Double, ByVal low As Double, ByVal high As Double, ByVal ranged As Boolean) As Object
1425: Dim origin As Double() = {0, 0, 0}
1426: Dim relation As Object = doc.Relations3d.AddPlanar(doc.CreateReference(a, BasePlane(a.OccurrenceDocument, planeA)), doc.CreateReference(b, BasePlane(b.OccurrenceDocument, planeB)), aligned, origin, origin)
        relation.NormalsAligned = aligned
1428: If ranged Then
            relation.FixedOffset = False
            relation.RangedOffset = True
            relation.RangeLow = low
            relation.RangeHigh = high
1433: If Not CBool(relation.RangedOffset) OrElse Math.Abs(CDbl(relation.RangeLow) - low) > 0.0000001 OrElse Math.Abs(CDbl(relation.RangeHigh) - high) > 0.0000001 Then Throw Mismatch("travel range did not stay")
        Else
            relation.FixedOffset = True
            relation.Offset = offset
        End If
1438: Return relation
    End Function
    ' Ball (A19): the pin's origin point (the centre of its bottom circle edge) held on the block's top face and on its
    ' YZ and XZ base planes: three point-on-plane connects leave the three turns free and lock the translation.
    Private Sub BallJoint(ByVal doc As Object, ByVal pin As Object, ByVal block As Object, ByVal ex As Double, ByVal ey As Double, ByVal ez As Double, ByVal px As Double, ByVal py As Double, ByVal pz As Double)
1443: stepName = "ball joint"
1444: Dim circle As Object = CurvedEdgeAt(pin.OccurrenceDocument.Models.Item(1), ex, ey, ez, 0, 1, 0)
1445: Dim centre As Object = ApiConstant("Relation3dGeometryConstants", "igRelation3dCenterPoint")
1446: Dim onPlane As Object = ApiConstant("Relation3dGeometryConstants", "igRelation3dGeometryPlane")
1447: Dim top As Object = FaceAt(block.OccurrenceDocument.Models.Item(1), px, py, pz, 0, 0, 1)
1448: Dim names As String() = {"top face", "YZ", "XZ"}
1449: Dim targets As Object() = {top, BasePlane(block.OccurrenceDocument, "YZ"), BasePlane(block.OccurrenceDocument, "XZ")}
1450: Dim assemblyPlanes As Object() = {Nothing, AsmBasePlane(doc, "X"), AsmBasePlane(doc, "Y")}
        For i As Integer = 0 To 2
1452: Dim relation As Object = Nothing
1453: Dim tries As New List(Of String)()
            ' Measured on z87 (seb-b3): AddPoint solves only with the connect key point left out (Missing); every typed
            ' value, as an enum or an integer, raises E_FAIL.
1456: Dim candidates As New List(Of Object()) From {New Object() {"part reference", doc.CreateReference(block, targets(i))}}
1457: If assemblyPlanes(i) IsNot Nothing Then candidates.Add(New Object() {"assembly plane", assemblyPlanes(i)})
            For Each candidate As Object In candidates
1459: Dim c As Object() = CType(candidate, Object())
                Try
                    relation = doc.Relations3d.AddPoint(doc.CreateReference(pin, circle), centre, c(1), System.Reflection.Missing.Value)
                    tries.Add(CStr(c(0)) & " ok")
                    Exit For
                Catch failure As Exception
                    tries.Add(CStr(c(0)) & " " & SafeError(failure))
                End Try
            Next
            LogMessage(currentRecipe & " ball " & names(i) & ": " & String.Join("; ", tries.ToArray()))
1469: If relation Is Nothing Then Throw New Exception("ball: no point-on-plane connect to the " & names(i))
            CheckJoint(relation, "point", 0, 0, False)
        Next
    End Sub
    ' Free motion, proved like the F10 joints: each coordinate of the pose is moved both ways with PutTransform; a free one
    ' keeps a new pose (a limited one at least one way), a locked one snaps back. rot/trans name the free world axes.
    Private Function SamePose(ByVal a As Double(), ByVal b As Double()) As Boolean
        For i As Integer = 0 To 5
1477: Dim d As Double = Math.Abs(a(i) - b(i))
1478: If i >= 3 Then d = Math.Min(d, Math.Abs(d - 2 * Math.PI))
1479: If d > If(i < 3, 0.000001, 0.00001) Then Return False
        Next
1481: Return True
    End Function
    Private Sub CheckFree(ByVal occurrence As Object, ByVal name As String, ByVal rot As String, ByVal trans As String)
1484: stepName = "free motion " & name
1485: Dim pose As Double() = PoseOf(occurrence)
1486: Dim original(15) As Double
        occurrence.GetMatrix(original)
        ' At a 90 degree turn about Y the X and Z turns are one Euler freedom: there a turn counts as free when the matrix changes.
1489: Dim gimbal As Boolean = Math.Abs(Math.Cos(pose(4))) < 0.000001
1490: Dim misses As New List(Of String)()
1491: Dim found As New List(Of String)()
        For k As Integer = 0 To 5
1493: Dim axisName As String = "XYZ".Substring(k Mod 3, 1)
1494: Dim free As Boolean = If(k < 3, trans, rot).Contains(axisName)
1495: Dim kept As Boolean = False
1496: Dim result As String = ""
            For Each sign As Double In New Double() {1, -1}
1498: Dim target As Double() = CType(pose.Clone(), Double())
                target(k) += sign * If(k < 3, 0.003, 10 * Math.PI / 180)
                occurrence.PutTransform(target(0), target(1), target(2), target(3), target(4), target(5))
1501: Dim got As Double() = PoseOf(occurrence)
1502: Dim now(15) As Double
                occurrence.GetMatrix(now)
1504: Dim changed As Boolean = False
                For i As Integer = 0 To 15
1506: If Math.Abs(now(i) - original(i)) * If(i >= 12, 1000, 1) > 0.001 Then changed = True
                Next
1508: If SamePose(got, target) OrElse (gimbal AndAlso k <> 4 AndAlso k >= 3 AndAlso changed) Then kept = True
                result &= If(sign > 0, "+", "-") & If(SamePose(got, target), "kept", If(changed, "elsewhere", "back")) & " "
                occurrence.PutTransform(pose(0), pose(1), pose(2), pose(3), pose(4), pose(5))
            Next
            found.Add(If(k < 3, "move ", "turn ") & axisName & If(kept, " free", " locked") & " (" & result.Trim() & ")")
1513: If kept <> free Then misses.Add(name & ": " & If(k < 3, "move along ", "turn about ") & axisName & " should be " & If(free, "free", "locked") & " but is " & If(kept, "free", "locked"))
        Next
1515: If Not SamePose(PoseOf(occurrence), pose) Then misses.Add(name & ": did not return to its saved pose after the free-motion check")
        LogMessage(currentRecipe & " " & name & ": " & String.Join(", ", found.ToArray()))
1517: If misses.Count > 0 Then Throw Mismatch(String.Join("; ", misses.ToArray()))
    End Sub
    Private Sub CollectLeaves(ByVal occurrence As Object, ByVal leaves As List(Of Double()), ByVal seen As HashSet(Of String))
1520: Dim children As Object = Nothing
        Try
            children = occurrence.SubOccurrences
        Catch
        End Try
1525: If children IsNot Nothing AndAlso CInt(children.Count) > 0 Then
            For i As Integer = 1 To CInt(children.Count)
                CollectLeaves(children.Item(i), leaves, seen)
            Next
            Return
        End If
1531: Dim m(15) As Double
        occurrence.GetMatrix(m)
        ' world point = R * local + t; m holds the columns of R (images of the local X, Y, Z axes), then t in metres
1534: Dim leaf As Double() = {m(12) * 1000, m(13) * 1000, m(14) * 1000, m(0), m(4), m(8), m(1), m(5), m(9), m(2), m(6), m(10)}
1535: Dim key As String = ""
        Try
            key = System.Text.RegularExpressions.Regex.Replace(CStr(occurrence.Name), ":\d+\z", "") & "|"
        Catch
            Try
                key = CStr(occurrence.OccurrenceFileName) & "|"
            Catch
            End Try
        End Try
        For Each v As Double In leaf
            key &= Math.Round(v, 4).ToString("0.0000", System.Globalization.CultureInfo.InvariantCulture) & ";"
        Next
        ' Measured on z87: Occurrences lists every pattern copy twice; a placement is counted once.
1548: If seen.Add(key) Then leaves.Add(leaf)
    End Sub
    ' Every leaf part's placement in the top assembly against the answer key: per expected leaf t(3), R(9) row-major and
    ' two flags (check t, check R). Leaves are matched as a set (Solid Edge does not keep the recipe's names).
    Private Sub CheckPlacements(ByVal doc As Object, ByVal expected As Array)
1553: stepName = "placements"
1554: Dim leaves As New List(Of Double())()
1555: Dim seen As New HashSet(Of String)()
        For i As Integer = 1 To CInt(doc.Occurrences.Count)
            CollectLeaves(doc.Occurrences.Item(i), leaves, seen)
        Next
1559: Dim count As Integer = expected.Length \ 14
1560: Dim used(leaves.Count - 1) As Boolean
1561: Dim misses As New List(Of String)()
        ' Leaves with a scored rotation are matched first, so a leaf whose rotation is not scored (a ring or pin at the same
        ' place) cannot take the occurrence another leaf needs.
1564: Dim order As New List(Of Integer)()
        For pass As Integer = 0 To 1
            For e As Integer = 0 To count - 1
1567: If (CDbl(expected.GetValue(e * 14 + 13)) <> 0) = (pass = 0) Then order.Add(e)
            Next
        Next
        For Each e As Integer In order
1571: Dim checkT As Boolean = CDbl(expected.GetValue(e * 14 + 12)) <> 0, checkR As Boolean = CDbl(expected.GetValue(e * 14 + 13)) <> 0
1572: Dim hit As Integer = -1
            For l As Integer = 0 To leaves.Count - 1
1574: If used(l) Then Continue For
1575: Dim ok As Boolean = True
                For j As Integer = 0 To 11
1577: If (j < 3 AndAlso checkT AndAlso Math.Abs(leaves(l)(j) - CDbl(expected.GetValue(e * 14 + j))) > 0.01) OrElse (j >= 3 AndAlso checkR AndAlso Math.Abs(leaves(l)(j) - CDbl(expected.GetValue(e * 14 + j))) > 0.00001) Then ok = False
                Next
1579: If ok Then
                    hit = l
                    Exit For
                End If
            Next
1584: If hit < 0 Then
                misses.Add("no part placed at t=(" & CStr(expected.GetValue(e * 14)) & ", " & CStr(expected.GetValue(e * 14 + 1)) & ", " & CStr(expected.GetValue(e * 14 + 2)) & ")" & If(checkR, " with the expected rotation", ""))
            Else
                used(hit) = True
            End If
        Next
1590: Dim text As New List(Of String)()
        For Each leaf As Double() In leaves
1592: Dim parts As New List(Of String)()
            For Each v As Double In leaf
                parts.Add(Math.Round(v, 4).ToString(System.Globalization.CultureInfo.InvariantCulture))
            Next
            text.Add("[" & String.Join(",", parts.ToArray()) & "]")
        Next
        LogMessage(currentRecipe & " placements: " & String.Join(" ", text.ToArray()))
1599: If leaves.Count <> count Then misses.Add(CStr(leaves.Count) & " part placements, expected " & CStr(count))
1600: If misses.Count > 0 Then Throw Mismatch(String.Join("; ", misses.ToArray()))
    End Sub
    Private Sub SuppressOccurrence(ByVal occurrence As Object, ByVal suppress As Boolean)
1603: Dim variable As Object=If(CBool(occurrence.HasSuppressionVariable()),occurrence.GetSuppressionVariable(),occurrence.AddSuppressionVariable())
        variable.Suppress=suppress
1605: If CBool(variable.Suppress)<>suppress Then Throw New Exception("Occurrence suppression did not persist")
    End Sub
    Private Sub AssemblyState(ByVal doc As Object, ByVal occurrences As Array, ByVal name As String, ByVal active As String, ByVal modelState As Boolean)
1608: BlankProperties(doc)
        doc.Save()
1610: If modelState Then
            stepName="CreateFamilyFile"
            doc.CreateFamilyFile("master",name,False)
1613: Dim members As Object=doc.AssemblyFamilyMembers
            stepName="Family.ActivateMember/second"
            members.ActivateMember(name)
            For Each occurrence As Object In occurrences
                stepName="Family.ExcludeObject"
                members.Item(name).ExcludeObject(occurrence)
            Next
            stepName="Family.ActivateMember/final"
            members.ActivateMember(active)
1622: If CStr(members.ActiveMember)<>active Then Throw New Exception("Assembly member activation did not persist")
        Else
            ' Measured on Solid Edge 2026 (z87, 2026-11-23): Configurations.Apply changes the occurrences' display state only when Solid Edge
            ' has a visible window. Hidden (Application.Visible = False) every occurrence stays Visible = True after Apply, so the view
            ' representation cannot be applied and read back; the recipe is then reported as not scripted, never as built.
1627: If Not CBool(doc.Application.Visible) Then
1628: Dim hidden As New Exception("View representations need a visible Solid Edge window: with Application.Visible = False, Configurations.Apply leaves every occurrence Visible = True (measured on Solid Edge 2026), so the hidden view cannot be applied and read back. Start Solid Edge visibly to build this recipe")
                hidden.Data("NotScripted")=True
                Throw hidden
            End If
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
1644: If CBool(occurrence.Visible)<>(active="Default") Then Throw New Exception("View representation visibility did not persist")
            Next
        End If
    End Sub

    Private Function MultiFlange(ByVal doc As Object, ByVal model As Object, ByVal payload As String, ByVal thickness As Double, ByVal radius As Double, ByVal neutral As Double) As Object
1650: Dim serializer As New JavaScriptSerializer(),settings As Object=serializer.DeserializeObject(payload)
1651: Dim originalLow(2),originalHigh(2) As Double:model.Body.GetExactRange(originalLow,originalHigh)
1652: If settings.ContainsKey("bend_radius") Then radius=CDbl(settings("bend_radius"))/1000
        For Each selector As Object In settings("edges")
            stepName="multi-edge MultiEdgeFlanges.Add"
1655: Dim geometry As Object=selector("edge"),point As Object=geometry("through")
1656: Dim edge As Object=EdgeAt(model,CDbl(point(0))/1000,CDbl(point(1))/1000,CDbl(point(2))/1000,"XYZ".IndexOf(CStr(geometry("dir"))))
1657: Dim before As Double=BodyVolume(doc),m As Object=System.Reflection.Missing.Value
1658: Dim feature As Object=InvokeMultiEdgeFlange(model.MultiEdgeFlanges,New Object(){1,New Object(){edge},If(CStr(settings("direction"))="+Z",2,1),CDbl(settings("height"))/1000,m,m,ApiConstant("FeaturePropertyConstants","igOutsideDimension"),m,m,m,m,m,m,m,m,CDbl(settings("angle"))*Math.PI/180,134,m,m,m,m,m,m,m,m,m})
            CheckFeature(doc,feature,before,"add","multi flange edge",False)
1660: Dim grownLow(2),grownHigh(2) As Double:model.Body.GetExactRange(grownLow,grownHigh)
1661: Dim z1 As Double=grownLow(2),z2 As Double=grownHigh(2)
1662: If CStr(settings("direction"))="+Z" AndAlso (z2<=originalHigh(2)+0.0000001 OrElse z1<originalLow(2)-0.0000001) Then Throw New Exception("Multi-edge flange direction differs from +Z")
1663: Dim relief As String=If(settings.ContainsKey("bend_relief"),CStr(settings("bend_relief")),"default")
1664: Dim width As Double=-1
1665: If settings.ContainsKey("bend_relief_width") AndAlso Not TypeOf settings("bend_relief_width") Is String Then width=CDbl(settings("bend_relief_width"))/1000
1666: If relief<>"default" OrElse width>=0 Then FlangeRelief(feature,relief,width,-1)
        Next
        stepName="CloseCorners.Add/base thickness edge"
1669: Dim input As Object=EdgeAt(model,originalHigh(0)-radius-thickness,originalHigh(1)-radius-thickness,(originalLow(2)+originalHigh(2))/2,2)
1670: Dim treatment As Integer
        Select Case CStr(settings("corner_relief"))
        Case "round":treatment=5
        Case "square":treatment=8
        Case "tear":treatment=4
        Case Else:Throw New Exception("Unknown corner relief shape")
        End Select
1677: Dim size As Double=CDbl(settings("corner_relief_size"))/1000,gap As Double=CDbl(settings("corner_gap"))/1000
1678: Dim previous As Double=BodyVolume(doc)
1679: Dim corner As Object=ApiType("CloseCorners").GetMethod("Add").Invoke(model.CloseCorners,New Object(){input,1,treatment,size,gap,0.5,0.0,size,Math.PI/4})
1680: If CInt(corner.Status)<>ApiConstant("FeatureStatusConstants","igFeatureOK") Then Throw New Exception("Corner relief Status=" & corner.Status)
        CheckFeature(doc,corner,previous,"change","corner relief",False)
1682: If CInt(corner.TreatmentType)<>treatment OrElse Math.Abs(CDbl(corner.CornerGap)-gap)>0.000000001 Then Throw New Exception("Corner relief type/gap differs from recipe")
1683: If treatment=5 AndAlso Math.Abs(CDbl(corner.TreatmentDiameter)-size)>0.000000001 Then Throw New Exception("Corner relief diameter differs from recipe")
1684: If treatment=8 AndAlso Math.Abs(CDbl(corner.SquareSize)-size)>0.000000001 Then Throw New Exception("Square corner relief size differs from recipe")
1685: Return corner
    End Function

    Private Function MakeHem(ByVal doc As Object, ByVal model As Object, ByVal kind As String, ByVal direction As String, ByVal gap As Double, ByVal length As Double, ByVal thickness As Double, ByVal neutral As Double) As Object
        stepName="Hems.Add"
1690: Dim low(2),high(2) As Double:model.Body.GetExactRange(low,high)
1691: Dim y As Double=If(direction="-Y",high(1)-thickness,high(1))
1692: Dim edge As Object=EdgeAt(model,(low(0)+high(0))/2,y,high(2),0)
1693: Dim radius As Double,straight As Double,hemType As Integer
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
1705: Throw New Exception("Unknown hem type " & kind)
        End Select
1707: If radius<=0 OrElse straight<=0 Then Throw New Exception("Invalid hem radius or straight length")
1708: Dim method As System.Reflection.MethodInfo=ApiType("Hems").GetMethod("Add")
1709: Dim args As Object()={edge,hemType,radius,straight,9,11,14,thickness/2,4*thickness,1.5*Math.PI,0.0,thickness,thickness,neutral}
1710: Dim feature As Object=method.Invoke(model.Hems,BindFlangeArguments(method,args))
1711: If CInt(feature.Status)<>ApiConstant("FeatureStatusConstants","igFeatureOK") Then Throw New Exception("Hem feature Status=" & feature.Status & "; type=" & hemType & ", radius=" & radius & ", straight=" & straight)
1712: Dim afterLow(2),afterHigh(2) As Double:model.Body.GetExactRange(afterLow,afterHigh)
1713: If direction="-Y" AndAlso afterHigh(1)>high(1)+0.0000001 Then Throw New Exception("Hem grew in +Y; expected -Y")
1714: If direction="+Y" AndAlso afterHigh(1)<=high(1)+0.0000001 Then Throw New Exception("Hem did not grow in +Y")
1715: Return feature
    End Function

    Private Function UpperFlangeBounds(ByVal model As Object) As Double()
1719: Dim bodyLow(2),bodyHigh(2) As Double
        model.Body.GetExactRange(bodyLow,bodyHigh)
1721: Dim matches As New List(Of Double())(),faces As Object=model.Body.Faces(ApiConstant("FeatureTopologyQueryTypeConstants","igQueryAll"))
        For i As Integer=1 To CInt(faces.Count)
1723: Dim low(2),high(2) As Double
            faces.Item(i).GetRange(low,high)
1725: If Math.Abs(low(1)-bodyHigh(1))<0.0000001 AndAlso Math.Abs(high(1)-bodyHigh(1))<0.0000001 AndAlso high(2)>0.01 AndAlso high(0)-low(0)>0.0000001 Then matches.Add(New Double(){low(0),high(0)})
        Next
1727: If matches.Count<>1 Then Throw New Exception("Partial flange outer face expected one match; measured " & matches.Count)
1728: Return matches(0)
    End Function
    Private Sub PartialFlange(ByVal doc As Object, ByVal model As Object, ByVal firstOffset As Double, ByVal width As Double, ByVal secondOffset As Double)
        stepName="partial flange extent"
        ' The extent was set in the MultiEdgeFlanges.Add call (this edge type has no editable width variables); read it
        ' back from the faces of the body: the flange's outer face must span the requested x range.
1734: Dim low(2),high(2) As Double:model.Body.GetExactRange(low,high)
1735: Dim span As Double=high(0)-low(0)
1736: Dim wantedHigh As Double=If(width>=0,firstOffset+width,span-secondOffset)
1737: Dim actual() As Double=UpperFlangeBounds(model)
1738: If Math.Abs(actual(0)-(low(0)+firstOffset))>0.0000001 OrElse Math.Abs(actual(1)-(low(0)+wantedHigh))>0.0000001 Then Throw New Exception("Partial flange X bounds: measured " & actual(0)*1000 & "," & actual(1)*1000 & "; expected " & (low(0)+firstOffset)*1000 & "," & (low(0)+wantedHigh)*1000 & " mm")
        ' CheckFeature already gated the Status and the volume. Installed 2026 CE sometimes raises E_FAIL when a feature's
        ' Status is read right after the add, so this second read is best effort: the face bounds above are the gate.
1741: Dim healthy As Integer = -1
        For attempt As Integer = 1 To 3
            Try
                healthy = CInt(model.MultiEdgeFlanges.Item(model.MultiEdgeFlanges.Count).Status)
                Exit For
            Catch ex As Exception
                LogMessage("Partial flange Status unreadable (attempt " & CStr(attempt) & "): " & SafeError(ex))
                System.Threading.Thread.Sleep(300)
            End Try
        Next
1751: If healthy <> -1 AndAlso healthy <> CInt(ApiConstant("FeatureStatusConstants","igFeatureOK")) Then Throw New Exception("Partial flange edit left an unhealthy feature")
    End Sub
    Private Sub MakeFlatPattern(ByVal doc As Object, ByVal model As Object)
        stepName="FlatPatternModels.Add"
1755: Dim flat As Object=doc.FlatPatternModels.Add(model)
1756: Dim edge As Object=EdgeAt(model,0.05,0,0,0)
1757: Dim face As Object=FaceAt(model,0.05,0.03,0.002,0,0,1)
1758: Dim method As System.Reflection.MethodInfo=ApiType("FlatPatterns").GetMethod("Add")
        stepName="FlatPatterns.Add"
1760: Dim feature As Object=method.Invoke(flat.FlatPatterns,New Object(){edge,face,edge.StartVertex,0})
1761: If CInt(feature.Status)<>ApiConstant("FeatureStatusConstants","igFeatureOK") Then Throw New Exception("Flat pattern feature Status=" & feature.Status)
1762: Dim low(2),high(2) As Double
        flat.Body.GetExactRange(low,high)
1764: If (high(0)-low(0))*(high(1)-low(1))*(high(2)-low(2))<=0 Then Throw New Exception("Flat pattern has no solid bounds")
        model.MakeActive()
1766: If Not CBool(model.IsModelActive) Then Throw New Exception("Folded model did not reactivate")
    End Sub

    Private contourNote As String = ""
    Private Function InvokeTyped(ByVal owner As Object, ByVal typeName As String, ByVal member As String, ByVal values As Object()) As Object
1771: Dim method As System.Reflection.MethodInfo = ApiType(typeName).GetMethod(member)
1772: If method Is Nothing Then Throw New Exception("Installed " & typeName & "." & member & " signature missing")
1773: If method.GetParameters().Length <> values.Length Then Throw New Exception(typeName & "." & member & " has " & CStr(method.GetParameters().Length) & " parameters; expected " & CStr(values.Length))
1774: Return method.Invoke(owner, BindFlangeArguments(method, values))
    End Function
    ' Contour flange as the first feature. The L profile is the outer face when the thickness goes to the inside of the
    ' corner and the inner face when it goes to the outside; both cross sections are computed here from the legs, the
    ' bend radius and the thickness, and the measured volume and bounds must equal one of them. Real z87 run
    ' (2026-11-22): thickness inside gave 6171.327 mm3 and bounds x 0..50, z 0..30; outside 6491.327 and z -2..30, x to 52.
    Private Sub CheckContourBase(ByVal doc As Object, ByVal model As Object, ByVal legA As Double, ByVal legB As Double, ByVal width As Double, ByVal thickness As Double, ByVal radius As Double)
        stepName="contour flange geometry"
1782: Dim measured As Double=ExactVolume(model.Body)
1783: Dim bend As Double=(Math.PI/2)*(radius+thickness/2)
1784: Dim inside As Double=width*thickness*((legA-radius-thickness)+(legB-radius-thickness)+bend)
1785: Dim outside As Double=width*thickness*((legA-radius)+(legB-radius)+bend)
1786: Dim low(2),high(2) As Double:model.Body.GetExactRange(low,high)
1787: Dim insideBox As Boolean=Math.Abs(low(2))<0.0000001 AndAlso Math.Abs(high(0)-legA)<0.0000001
1788: Dim outsideBox As Boolean=Math.Abs(low(2)+thickness)<0.0000001 AndAlso Math.Abs(high(0)-legA-thickness)<0.0000001
1789: If insideBox AndAlso Math.Abs(measured-inside)<=inside*0.0001 Then
            contourNote="thickness inside the corner"
        ElseIf outsideBox AndAlso Math.Abs(measured-outside)<=outside*0.0001 Then
            contourNote="thickness outside the corner"
        Else
1794: Throw New Exception("Contour flange volume " & CStr(measured*1000000000.0) & " mm3 matches neither side of the L: inside " & CStr(inside*1000000000.0) & ", outside " & CStr(outside*1000000000.0))
        End If
1796: If Math.Abs(high(1)-low(1)-width)>0.0000001 Then Throw New Exception("Contour flange width " & CStr((high(1)-low(1))*1000) & " mm; expected " & CStr(width*1000))
        LogMessage("Contour flange: " & contourNote)
    End Sub
    ' The flange's bend: the first of its two cylindrical faces (inner and outer). Unbends.Add takes one bend face and
    ' unfolds the whole bend (real run: S11a volume 15390.619, flat y to 76.953).
    Private Function BendFace(ByVal model As Object) As Object
        stepName="bend face lookup"
1803: Dim found As New List(Of Object)()
1804: Dim faces As Object=model.Body.Faces(ApiConstant("FeatureTopologyQueryTypeConstants","igQueryAll"))
        For i As Integer=1 To CInt(faces.Count)
1806: Dim face As Object=faces.Item(i)
1807: If IsBendFace(face) Then found.Add(face)
        Next
1809: If found.Count<>2 Then Throw New Exception("Expected the inner and outer bend face of one bend; found " & CStr(found.Count))
1810: Return found(0)
    End Function
    ' The flat face of an unfolded bend zone: a planar face on the top plane (z = thickness) that is narrower than 10 mm along y.
    ' Rebends.Add takes this one face and folds the whole bend back (real run on Solid Edge 2026).
    Private Function FlatBendFace(ByVal model As Object, ByVal thickness As Double) As Object
        stepName="flat bend face lookup"
1816: Dim found As New List(Of Object)()
1817: Dim faces As Object=model.Body.Faces(ApiConstant("FeatureTopologyQueryTypeConstants","igQueryAll"))
        For i As Integer=1 To CInt(faces.Count)
1819: Dim face As Object=faces.Item(i)
1820: Dim low(2),high(2) As Double
1821: face.GetRange(low,high)
1822: If high(2)-low(2)<0.0000001 AndAlso Math.Abs(low(2)-thickness)<0.0000001 AndAlso high(1)-low(1)>0.0001 AndAlso high(1)-low(1)<0.01 Then found.Add(face)
        Next
1824: If found.Count=0 Then Throw New Exception("No flat bend face on the unfolded sheet")
1825: Return found(0)
    End Function
    Private Function IsBendFace(ByVal face As Object) As Boolean
1828: Dim low(2),high(2) As Double
1829: face.GetRange(low,high)
1830: Dim spans As Integer=0
        For k As Integer=0 To 2
1832: If high(k)-low(k)>0.0000001 Then spans+=1
        Next
        ' a planar face of this part is flat in one axis; a bend face is curved in two
1835: Dim a1 As Double=high(1)-low(1),a2 As Double=high(2)-low(2),a0 As Double=high(0)-low(0)
1836: Return spans=3 OrElse (spans=2 AndAlso a0>0.0000001 AndAlso a1>0.0000001 AndAlso a2>0.0000001)
    End Function

    Private Function ParametricPlate(ByVal doc As Object, ByVal name As String, ByVal width As Double, ByVal height As Double, ByVal distance As Double, ByVal expression As String) As Object
        stepName="Variables.Add/plate_w"
1841: Dim variable As Object=doc.Variables.Add(name,width.ToString("R",Globalization.CultureInfo.InvariantCulture) & " mm",1)
1842: Dim profile As Object=doc.ProfileSets.Add().Profiles.Add(BasePlane(doc,"XY"))
1843: Dim points As Double(,)={{-width/2000,-height/2000},{width/2000,-height/2000},{width/2000,height/2000},{-width/2000,height/2000}}
1844: Dim lines(3) As Object
        For i As Integer=0 To 3
1846: Dim j As Integer=(i+1) Mod 4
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
1858: Dim dimension As Object=profile.Dimensions.AddLength(lines(0))
        dimension.Value=width/1000
        dimension.Formula=name
1861: If CInt(profile.End(1))<>0 Then Throw New Exception("Parametric rectangle invalid")
1862: Dim profiles As Array=TypedArray("Profile",New Object(){profile})
1863: Dim model As Object=doc.Models.AddFiniteExtrudedProtrusion(1,profiles,PlaneSide(profile.Plane,2,2),distance/1000)
        stepName="depth variable query"
1865: Dim variables As Object=doc.Variables.Query("*")
1866: Dim bound As Integer=0
        For i As Integer=1 To CInt(variables.Count)
1868: Dim candidate As Object=variables.Item(i)
            Try
1870: Dim variableName As String=CStr(doc.Variables.GetName(candidate))
1871: If variableName<>name AndAlso Math.Abs(CDbl(candidate.Value)-distance/1000)<0.000000001 Then
1872: candidate.Formula=expression
1873: If CStr(candidate.Formula).Replace(" ","").ToLowerInvariant()<>expression.Replace(" ","").ToLowerInvariant() Then Throw New Exception("Depth formula did not persist")
                    bound+=1
                End If
            Catch ex As System.MissingMemberException
                ' Query can include non-numeric table rows; those cannot be depth dimensions.
            End Try
        Next
1880: If bound<>1 Then Throw New Exception("Depth expression expected one dimension; bound " & bound)
1881: If Math.Abs(CDbl(variable.Value)-width/1000)>0.000000001 OrElse CStr(dimension.Formula).ToLowerInvariant()<>name.ToLowerInvariant() Then Throw New Exception("Native width parameter binding differs from recipe")
1882: Return model
    End Function

    Private Sub FlangeRelief(ByVal feature As Object, ByVal relief As String, ByVal width As Double, ByVal depth As Double)
1886: If relief<>"default" Then
1887: Dim value As Integer=ApiConstant("FlangeFeatureConstants",If(relief="round","seFlangeBendReliefRound","seFlangeBendReliefSquare"))
            stepName="FlangeRelief/Type"
            feature.BendReliefType=value
1890: If CInt(feature.BendReliefType)<>value Then Throw New Exception("Flange relief type did not persist")
        End If
1892: If width>=0 Then
            stepName="FlangeRelief/UseGlobalWidth"
            feature.UseGlobalBendReliefWidth=False
            stepName="FlangeRelief/Width"
            feature.BendReliefWidth=width
1897: If Math.Abs(CDbl(feature.BendReliefWidth)-width)>0.00000001 Then Throw New Exception("Flange relief width did not persist")
        End If
1899: If depth>=0 Then
            feature.UseGlobalBendReliefDepth=False
            stepName="FlangeRelief/Depth"
            feature.BendReliefDepth=depth
1903: If Math.Abs(CDbl(feature.BendReliefDepth)-depth)>0.00000001 Then Throw New Exception("Flange relief depth did not persist")
        End If
1905: If CInt(feature.Status)<>ApiConstant("FeatureStatusConstants","igFeatureOK") Then Throw New Exception("Flange relief edit left unhealthy feature Status=" & feature.Status)
    End Sub

    Private Sub ApplyAppearance(ByVal doc As Object, ByVal target As Object, ByVal color As String, ByVal kind As String)
        stepName="FaceStyles.Add"
1910: Dim parent As String = ""
1911: Dim style As Object=Nothing
        Try
            style=doc.FaceStyles.Item("FixtureBuilderSE_" & color)
        Catch ex As Exception
            style=doc.FaceStyles.Add("FixtureBuilderSE_" & color,parent)
        End Try
1917: Dim red As Single = If(color = "red", CSng(1), CSng(0)), blue As Single = If(color = "blue", CSng(1), CSng(0))
1918: Dim green As Single = If(color = "green", CSng(1), CSng(0))
        stepName="FaceStyle.SetDiffuse"
        style.SetDiffuse(red, green, blue)
        stepName="ApplyAppearance/" & kind
1922: If kind = "model" Then
            ApiType("Body").GetProperty("Style").SetValue(target.Body, style, Nothing)
        ElseIf kind = "occurrence" Then
            ApiType("Occurrence").GetProperty("FaceStyle").SetValue(target, style, Nothing)
        Else
            ApiType("Face").GetProperty("Style").SetValue(target, style, Nothing)
        End If
1929: Dim assigned As Object
1930: If kind="model" Then
            assigned=ApiType("Body").GetProperty("Style").GetValue(target.Body,Nothing)
        ElseIf kind="occurrence" Then
            assigned=ApiType("Occurrence").GetProperty("FaceStyle").GetValue(target,Nothing)
        Else
            assigned=ApiType("Face").GetProperty("Style").GetValue(target,Nothing)
        End If
1937: Dim r, g, b As Single
        assigned.GetDiffuse(r,g,b)
1939: If Math.Abs(r-red) > 0.00001 OrElse Math.Abs(g-green) > 0.00001 OrElse Math.Abs(b-blue) > 0.00001 Then Throw New Exception("Appearance did not retain requested RGB")
    End Sub

    Private Function Dependency(ByVal id As String) As String
        Try
1944: Dim filename As String = Path.Combine(RunFolder, id & ".par")
1945: If Not File.Exists(filename) Then Throw New Exception("Missing successful native dependency " & id)
1946: Return filename
        Catch ex As Exception
1948: If Not ex.Data.Contains("FixtureLine") Then ex.Data("FixtureLine") = Erl()
            Throw
        End Try
    End Function
    Private Sub ClearInitialRelations(ByVal occurrence As Object)
        Try
        ' Newly inserted occurrence has no user relations; remove automatic ground.
        For i As Integer = occurrence.Relations3d.Count To 1 Step -1
1956: occurrence.Relations3d.Item(i).Delete()
        Next
        Catch ex As Exception
1959: If Not ex.Data.Contains("FixtureLine") Then ex.Data("FixtureLine") = Erl()
            Throw
        End Try
    End Sub
    Private Function SafeError(ByVal ex As Exception) As String
        While ex.InnerException IsNot Nothing
            ex = ex.InnerException
        End While
1967: Dim message As String = ex.Message
        message = System.Text.RegularExpressions.Regex.Replace(message, "(?i)[A-Z]:\\[^\r\n""<>|]*|\\\\[^\r\n""<>|]+", "<path>")
        message = System.Text.RegularExpressions.Regex.Replace(message, "/(?:[^\s/]+/)+[^\s]*", "<path>")
        For Each value As String In New String() {Environment.UserName, Environment.MachineName}
1971: If value.Length > 0 Then message = System.Text.RegularExpressions.Regex.Replace(message, "(?i)\b" & System.Text.RegularExpressions.Regex.Escape(value) & "\b", "<private>")
        Next
1973: Return message
    End Function

    Private Sub BlankProperties(ByVal doc As Object)
1977: Dim sets As Object = doc.Properties
1978: Dim summary As Object = doc.SummaryInfo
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
1993: If prop Is Nothing Then Continue For
                Try
1995: Dim key As String = CStr(prop.Name).Replace(" ", "").Replace("-", "").ToLowerInvariant()
1996: If New List(Of String)(New String() {"author", "company", "lastauthor", "lastsavedby", "manager", "username", "hardware"}).Contains(key) Then prop.Value = ""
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
2008: Dim low() As Double = {Double.PositiveInfinity, Double.PositiveInfinity, Double.PositiveInfinity}
2009: Dim high() As Double = {Double.NegativeInfinity, Double.NegativeInfinity, Double.NegativeInfinity}
2010: Dim volume As Double = 0, bodies As Integer = 0, faces As Integer = 0, edges As Integer = 0
2011: Dim vertices As New SortedSet(Of String)()
2012: Dim readable As New List(Of Object)()
        For i As Integer = 1 To CInt(doc.Models.Count)
            Try
2015: Dim candidate As Object = doc.Models.Item(i).Body
2016: Dim probe(2), probe2(2) As Double
2017: candidate.GetExactRange(probe, probe2)
                readable.Add(candidate)
            Catch readFailure As System.Runtime.InteropServices.COMException
                LogMessage("model " & CStr(i) & " has no readable body; skipped in the measurement")
            End Try
        Next
        For Each body As Object In readable
2024: Dim a(2), b(2) As Double
            body.GetExactRange(a, b)
            ' Measured on z87: with several bodies the exact physical-properties call reports the whole part for each body,
            ' so each body is read with its own Body.Volume (exact for planar and cylindrical solids) instead.
            volume += If(readable.Count > 1, CDbl(body.Volume), ExactVolume(body)) * 1000000000.0
            bodies += 1
            faces += CInt(body.Faces(ApiConstant("FeatureTopologyQueryTypeConstants", "igQueryAll")).Count)
            edges += CInt(body.Edges(ApiConstant("FeatureTopologyQueryTypeConstants", "igQueryAll")).Count)
            For j As Integer=1 To CInt(body.Vertices.Count)
2033: Dim point(2) As Double
                body.Vertices.Item(j).GetPointData(point)
                vertices.Add(String.Join(",",Array.ConvertAll(point,Function(v) Math.Round(v*1000,6).ToString("F6",Globalization.CultureInfo.InvariantCulture))))
            Next
            For k As Integer = 0 To 2
                low(k) = Math.Min(low(k), a(k) * 1000.0)
                high(k) = Math.Max(high(k), b(k) * 1000.0)
            Next
        Next
2042: If bodies = 0 OrElse Double.IsNaN(volume) OrElse Double.IsInfinity(volume) OrElse volume <= 0 Then Throw New Exception("Invalid measured solid volume")
        For k As Integer = 0 To 2
2044: If Double.IsNaN(low(k)) OrElse Double.IsInfinity(low(k)) OrElse Double.IsNaN(high(k)) OrElse Double.IsInfinity(high(k)) OrElse low(k) > high(k) Then Throw New Exception("Invalid measured bounds")
        Next
2046: Dim fingerprint As String
        Using hash As System.Security.Cryptography.SHA256=System.Security.Cryptography.SHA256.Create()
            fingerprint=Convert.ToBase64String(hash.ComputeHash(System.Text.Encoding.UTF8.GetBytes(String.Join(";",vertices))))
        End Using
2050: Return New Dictionary(Of String, Object) From {{"vertex_fingerprint",fingerprint},{"volume", volume}, {"bbox", New Object() {low, high}}, {"size", New Double() {high(0)-low(0), high(1)-low(1), high(2)-low(2)}}, {"bodies", bodies}, {"faces", faces}, {"edges", edges}}
    End Function
    Private acceptedMeasurements As New Dictionary(Of String,Dictionary(Of String,Object))()
    Private Sub MeasureSheet(ByVal doc As Object, ByVal measured As Dictionary(Of String,Object))
2054: Dim settings As New Dictionary(Of String,Object)()
        For Each entry As String() In New String()(){New String(){"thickness","seSheetMetalGlobalMaterialThickness"},New String(){"bend_radius","seSheetMetalGlobalBendRadius"},New String(){"k_factor","seSheetMetalGlobalNeutralFactor"}}
2056: Dim value As Object=Nothing
            doc.GetGlobalParameter(ApiConstant("SheetMetalGlobalConstants",entry(1)),value)
            settings(entry(0))=CDbl(value)*If(entry(0)="k_factor",1,1000)
        Next
        measured("solidworks_sheet")=settings
2061: If CInt(doc.FlatPatternModels.Count)>0 Then
2062: Dim low(2),high(2) As Double
            doc.FlatPatternModels.Item(1).Body.GetExactRange(low,high)
2064: Dim sizes() As Double={(high(0)-low(0))*1000,(high(1)-low(1))*1000,(high(2)-low(2))*1000}
            Array.Sort(sizes)
            measured("flat")=New Double(){sizes(2),sizes(1)}
        End If
    End Sub
    Private Sub CompareTwin(ByVal id As String, ByVal measured As Dictionary(Of String,Object), ByVal expected As Object, ByVal misses As List(Of String))
2070: Dim baseId As String=Nothing
2071: If expected.ContainsKey("differs_from") Then baseId=id.Substring(0,id.Length-1) & CStr(expected("differs_from"))
2072: If expected.ContainsKey("manual") AndAlso (id="P05d" OrElse id="P05f") Then baseId=If(id="P05d","P05c","P05e")
2073: If baseId Is Nothing Then Return
2074: If Not acceptedMeasurements.ContainsKey(baseId) Then
            misses.Add("differs_from: measured missing successful " & baseId & ", expected own base measurement")
            Return
        End If
2078: Dim previous As Dictionary(Of String,Object)=acceptedMeasurements(baseId)
2079: Dim same As Boolean=CDbl(previous("faces"))=CDbl(measured("faces")) AndAlso Math.Abs(CDbl(previous("volume"))-CDbl(measured("volume")))<=Math.Abs(CDbl(previous("volume")))*VolumeTolerance
        For i As Integer=0 To 1
            For k As Integer=0 To 2
2082: If Math.Abs(CDbl(previous("bbox")(i)(k))-CDbl(measured("bbox")(i)(k)))>LengthTolerance Then same=False
            Next
        Next
2085: If CStr(previous("vertex_fingerprint"))<>CStr(measured("vertex_fingerprint")) Then same=False
2086: If same Then misses.Add("differs_from " & baseId & ": measured identical volume=" & measured("volume") & ", faces=" & measured("faces") & " and bounds/vertices; expected changed geometry")
    End Sub

    Private Sub CompareNumber(ByVal misses As List(Of String), ByVal label As String, ByVal actual As Object, ByVal expected As Object, ByVal tolerance As Double)
2090: If expected Is Nothing Then Return
2091: Dim a As Double = CDbl(actual), b As Double = CDbl(expected)
2092: If Double.IsNaN(a) OrElse Double.IsInfinity(a) OrElse Math.Abs(a-b) > tolerance Then misses.Add(label & ": measured " & a.ToString("R", Globalization.CultureInfo.InvariantCulture) & ", expected " & b.ToString("R", Globalization.CultureInfo.InvariantCulture))
    End Sub
    Private Function ImportTemplate(ByVal pattern As String) As String
        ' STEP import needs a template; any installed metric template of the right kind works, ANSI Metric preferred.
2096: Dim root As String = Path.Combine(Path.GetDirectoryName(programFolder), "Template")
2097: If Not Directory.Exists(root) Then Return Nothing
2098: Dim found As New List(Of String)(Directory.GetFiles(root, pattern, SearchOption.AllDirectories))
        found.Sort(StringComparer.OrdinalIgnoreCase)
        For Each candidate As String In found
2101: If candidate.IndexOf("ANSI Metric", StringComparison.OrdinalIgnoreCase) >= 0 Then Return candidate
        Next
2103: Return If(found.Count > 0, found(0), Nothing)
    End Function
    Private Function BytesContain(ByVal data As Byte(), ByVal needle As Byte()) As Boolean
        For i As Integer = 0 To data.Length - needle.Length
2107: If data(i) = needle(0) Then
2108: Dim j As Integer = 1
                While j < needle.Length AndAlso data(i + j) = needle(j)
                    j += 1
                End While
2112: If j = needle.Length Then Return True
            End If
        Next
2115: Return False
    End Function
    Private Function StepSolidCount(ByVal stepPath As String) As Integer
2118: Return System.Text.RegularExpressions.Regex.Matches(File.ReadAllText(stepPath), "=\s*MANIFOLD_SOLID_BREP\s*\(").Count
    End Function
    ' Measured on z87 (Solid Edge 2026): the STEP export of a part split into two bodies writes only one of them (E03a holds
    ' 42000 + 18000 mm3; its STEP held one 18000 solid; the Parasolid export holds both; hiding, activating, renaming or
    ' recomputing a body changes nothing). When the STEP holds fewer solids than the part has bodies, every body is exported
    ' on its own (Model.SaveBody to Parasolid, re-entered through the metric part template, saved as STEP by Solid Edge) and
    ' those solids are joined into one shape representation of one STEP file.
    Private Sub CompleteStepBodies(ByVal app As Object, ByVal doc As Object, ByVal id As String, ByVal row As Dictionary(Of String, Object))
        ' The bodies are the models MeasurePart counts: a model whose body has no readable range (the tool body an
        ' intersect consumed, E02d) is not a body of the part.
2128: Dim models As New List(Of Object)()
        For i As Integer = 1 To CInt(doc.Models.Count)
            Try
2131: Dim probe(2), probe2(2) As Double
                doc.Models.Item(i).Body.GetExactRange(probe, probe2)
                models.Add(doc.Models.Item(i))
            Catch unreadable As System.Runtime.InteropServices.COMException
            End Try
        Next
2137: Dim bodies As Integer = models.Count
2138: Dim stepPath As String = Path.Combine(RunFolder, id & ".step")
2139: If bodies <= 1 OrElse StepSolidCount(stepPath) >= bodies Then Return
2140: stepName = "STEP/each body"
2141: Dim written As Integer = StepSolidCount(stepPath)
2142: Dim template As String = ImportTemplate("*metric part.par")
2143: If template Is Nothing Then Throw New Exception("the STEP holds " & CStr(written) & " of " & CStr(bodies) & " bodies, and no installed metric part template can re-enter one body")
2144: Dim pieces As New List(Of String)()
2145: Dim scratch As New List(Of String)()
        Try
            For i As Integer = 1 To bodies
2148: Dim stem As String = Path.Combine(RunFolder, id & "-body" & CStr(i))
                models(i - 1).SaveBody(stem, System.Reflection.Missing.Value, System.Reflection.Missing.Value)
2150: Dim xt As String = stem & ".x_t"
2151: If Not File.Exists(xt) Then xt = stem
2152: If Not File.Exists(xt) Then Throw New Exception("Model.SaveBody wrote no Parasolid file for body " & CStr(i))
                scratch.Add(xt)
                scratch.Add(stem & ".log")
                scratch.Add(stem & ".step")
2156: Dim one As Object = app.Documents.OpenWithTemplate(xt, template, False)
                Try
2158: BlankProperties(one)
                    one.SaveAs(stem & ".step")
                Finally
                    one.Close(False, System.Reflection.Missing.Value, False)
                End Try
2163: If StepSolidCount(stem & ".step") <> 1 Then Throw New Exception("the STEP of body " & CStr(i) & " alone holds " & CStr(StepSolidCount(stem & ".step")) & " solids")
                pieces.Add(File.ReadAllText(stem & ".step"))
            Next
            File.WriteAllText(stepPath, MergeStepSolids(pieces), New System.Text.UTF8Encoding(False))
        Finally
            For Each f As String In scratch
                Try
2170: If File.Exists(f) Then File.Delete(f)
                Catch
                End Try
            Next
        End Try
2175: If StepSolidCount(stepPath) <> bodies Then Throw New Exception("the joined STEP holds " & CStr(StepSolidCount(stepPath)) & " solids, expected " & CStr(bodies))
        row("step_note") = "Solid Edge's STEP export wrote " & CStr(written) & " of the " & CStr(bodies) & " bodies; the STEP joins each body's own Solid Edge STEP"
        LogMessage(id & ": " & CStr(row("step_note")))
    End Sub
    ' Joins the solids of several STEP files written by Solid Edge into the first file: every entity reachable from each
    ' further MANIFOLD_SOLID_BREP is renumbered past the first file's numbers and appended, and the solids are added to the
    ' first file's ADVANCED_BREP_SHAPE_REPRESENTATION. Units and context are the first file's (every piece is a metric part).
    Private Function MergeStepSolids(ByVal texts As List(Of String)) As String
2183: Dim entityPattern As New System.Text.RegularExpressions.Regex("#(\d+)\s*=\s*(.*?);\s*(?=#\d+\s*=|ENDSEC\s*;)", System.Text.RegularExpressions.RegexOptions.Singleline)
2184: Dim refPattern As New System.Text.RegularExpressions.Regex("#(\d+)")
2185: Dim baseText As String = texts(0)
2186: Dim maxId As Integer = 0
        For Each m As System.Text.RegularExpressions.Match In entityPattern.Matches(baseText)
            maxId = Math.Max(maxId, CInt(m.Groups(1).Value))
        Next
2190: Dim added As New System.Text.StringBuilder()
2191: Dim newSolids As New List(Of String)()
        For t As Integer = 1 To texts.Count - 1
2193: Dim entities As New Dictionary(Of Integer, String)()
            For Each m As System.Text.RegularExpressions.Match In entityPattern.Matches(texts(t))
                entities(CInt(m.Groups(1).Value)) = m.Groups(2).Value
            Next
2197: Dim keep As New SortedSet(Of Integer)()
2198: Dim todo As New Stack(Of Integer)()
            For Each kv As KeyValuePair(Of Integer, String) In entities
2200: If System.Text.RegularExpressions.Regex.IsMatch(kv.Value, "^MANIFOLD_SOLID_BREP\s*\(") Then
                    todo.Push(kv.Key)
                    newSolids.Add("#" & CStr(kv.Key + maxId))
                End If
            Next
2205: If todo.Count = 0 Then Throw New Exception("a body's STEP holds no MANIFOLD_SOLID_BREP")
            While todo.Count > 0
2207: Dim n As Integer = todo.Pop()
2208: If keep.Contains(n) Then Continue While
2209: If Not entities.ContainsKey(n) Then Throw New Exception("a body's STEP refers to #" & CStr(n) & ", which it does not define")
                keep.Add(n)
                For Each r As System.Text.RegularExpressions.Match In refPattern.Matches(entities(n))
                    todo.Push(CInt(r.Groups(1).Value))
                Next
            End While
2215: Dim offset As Integer = maxId
            For Each n As Integer In keep
2217: Dim body As String = refPattern.Replace(entities(n), Function(r As System.Text.RegularExpressions.Match) "#" & CStr(CInt(r.Groups(1).Value) + offset))
                added.Append("#" & CStr(n + offset) & "=" & body & ";" & vbLf)
            Next
            For Each kv As KeyValuePair(Of Integer, String) In entities
                maxId = Math.Max(maxId, offset + kv.Key)
            Next
        Next
2224: Dim shape As New System.Text.RegularExpressions.Regex("(=\s*ADVANCED_BREP_SHAPE_REPRESENTATION\s*\(\s*'[^']*'\s*,\s*\()([^)]*)(\))")
2225: If shape.Matches(baseText).Count <> 1 Then Throw New Exception("the first body's STEP has " & CStr(shape.Matches(baseText).Count) & " ADVANCED_BREP_SHAPE_REPRESENTATION entities, expected 1")
2226: Dim merged As String = shape.Replace(baseText, Function(m As System.Text.RegularExpressions.Match) m.Groups(1).Value & m.Groups(2).Value & "," & String.Join(",", newSolids.ToArray()) & m.Groups(3).Value)
2227: Dim dataEnd As Integer = merged.LastIndexOf("ENDSEC;")
2228: If dataEnd < 0 Then Throw New Exception("the first body's STEP has no ENDSEC")
2229: Return merged.Substring(0, dataEnd) & added.ToString() & merged.Substring(dataEnd)
    End Function
    Private Sub Readback(ByVal app As Object, ByVal id As String, ByVal nativeSuffix As String, ByVal row As Dictionary(Of String, Object))
        ' Reopen what was just saved (native, then the STEP translated back in) and compare with the pre-save measurement.
2233: Dim measured As Dictionary(Of String, Object) = CType(row("measured"), Dictionary(Of String, Object))
2234: Dim report As New Dictionary(Of String, Object)()
        For Each suffix As String In New String() {nativeSuffix, ".step"}
2236: Dim doc As Object = Nothing
2237: Dim misses As New List(Of String)()
2238: Dim kind As String = If(suffix = ".step", "STEP", "native")
            Try
2240: stepName = "readback/open " & kind
2241: Dim target As String = Path.Combine(RunFolder, id & suffix)
2242: If suffix <> ".step" AndAlso nativeSuffix <> ".asm" Then
                    ' A saved part or sheet metal file always carries its solid in the PARASOLID storage (stream STREAM0.P_B, stored as UTF-16 names in the
                    ' directory). A file without it opens as an empty part (a loft once saved that way), so it never counts as built.
2245: If Not BytesContain(File.ReadAllBytes(target), System.Text.Encoding.Unicode.GetBytes("STREAM0.P_B")) Then Throw New Exception(id & " saved native file has no solid body stream (PARASOLID/STREAM0.P_B)")
                End If
2247: If suffix = ".step" Then
2248: Dim template As String = ImportTemplate(If(nativeSuffix = ".asm", "*metric assembly.asm", "*metric part.par"))
2249: If template Is Nothing Then
                        report(kind) = "skipped: no installed metric template for STEP import"
                        Continue For
                    End If
2253: doc = app.Documents.OpenWithTemplate(target, template, False)
                Else
2255: doc = app.Documents.Open(target)
                End If
2257: stepName = "readback/measure " & kind
2258: If nativeSuffix = ".asm" Then
                    ' A suppressed or excluded occurrence is not counted by the live session but is stored in the file, so a
                    ' reopened assembly may hold more occurrences, never fewer.
2261: If CInt(doc.Occurrences.Count) < CInt(measured("components")) Then misses.Add(id & " " & kind & " components: measured " & CStr(doc.Occurrences.Count) & ", expected at least " & CStr(measured("components")))
2262: If suffix <> ".step" Then CompareNumber(misses, id & " native relationships", doc.Relations3d.Count, measured("relationships"), 0)
                    report(kind) = New Dictionary(Of String, Object) From {{"components", CInt(doc.Occurrences.Count)}}
                Else
2265: Dim got As Dictionary(Of String, Object) = MeasurePart(doc)
2266: If suffix = ".step" AndAlso CInt(measured("bodies")) > 1 Then
                        ' Measured on z87: Solid Edge re-enters a STEP of several bodies as one body (Import Boolean Solids joins them), so the
                        ' reopened STEP only has to be a solid no bigger than the part; the file itself must hold one solid per body.
2269: Dim solids As Integer = StepSolidCount(target)
2270: If solids <> CInt(measured("bodies")) Then misses.Add(id & " STEP solids: " & CStr(solids) & " in the file, expected " & CStr(measured("bodies")))
2271: If CDbl(got("volume")) <= 0 OrElse CDbl(got("volume")) > CDbl(measured("volume")) * 1.0001 Then misses.Add(id & " STEP volume: measured " & CStr(got("volume")) & ", expected a solid of at most " & CStr(measured("volume")))
                        report(kind) = New Dictionary(Of String, Object) From {{"volume", got("volume")}, {"bbox", got("bbox")}, {"faces", got("faces")}, {"solids", solids}, {"note", "several-body part: the file holds one solid per body; Solid Edge re-enters it as one body, so only a size bound is checked on the reopened STEP"}}
2273: If misses.Count > 0 Then Throw New Exception("saved " & kind & " readback differs: " & String.Join("; ", misses.ToArray()))
                        Continue For
                    End If
                    CompareNumber(misses, id & " " & kind & " volume", got("volume"), measured("volume"), Math.Abs(CDbl(measured("volume"))) * 0.0001)
2277: Dim lowGot As Double() = DirectCast(DirectCast(got("bbox"), Object())(0), Double()), highGot As Double() = DirectCast(DirectCast(got("bbox"), Object())(1), Double())
2278: Dim lowWant As Double() = DirectCast(DirectCast(measured("bbox"), Object())(0), Double()), highWant As Double() = DirectCast(DirectCast(measured("bbox"), Object())(1), Double())
                    For k As Integer = 0 To 2
                        CompareNumber(misses, id & " " & kind & " bbox low[" & CStr(k) & "]", lowGot(k), lowWant(k), 0.01)
                        CompareNumber(misses, id & " " & kind & " bbox high[" & CStr(k) & "]", highGot(k), highWant(k), 0.01)
                    Next
2283: If suffix <> ".step" Then CompareNumber(misses, id & " native faces", got("faces"), measured("faces"), 0)
                    report(kind) = New Dictionary(Of String, Object) From {{"volume", got("volume")}, {"bbox", got("bbox")}, {"faces", got("faces")}}
                End If
            Finally
2287: If doc IsNot Nothing Then doc.Close(False, System.Reflection.Missing.Value, False)
            End Try
2289: If misses.Count > 0 Then Throw New Exception("saved " & kind & " readback differs: " & String.Join("; ", misses.ToArray()))
        Next
        row("readback") = report
    End Sub
    Private Function CompareExpected(ByVal measured As Dictionary(Of String, Object), ByVal expected As Object) As List(Of String)
2294: Dim misses As New List(Of String)()
2295: If expected.ContainsKey("volume") AndAlso expected("volume") IsNot Nothing Then CompareNumber(misses, "volume", measured("volume"), expected("volume"), Math.Abs(CDbl(expected("volume"))) * VolumeTolerance)
2296: If expected.ContainsKey("bbox") AndAlso expected("bbox") IsNot Nothing Then
            For i As Integer = 0 To 1
                For k As Integer = 0 To 2
                    CompareNumber(misses, "bbox[" & i & "][" & k & "]", measured("bbox")(i)(k), expected("bbox")(i)(k), LengthTolerance)
                Next
            Next
        End If
2303: If expected.ContainsKey("size") AndAlso expected("size") IsNot Nothing Then
            For k As Integer = 0 To 2
                CompareNumber(misses, "size[" & k & "]", measured("size")(k), expected("size")(k), LengthTolerance)
            Next
        End If
        For Each key As String In New String() {"bodies", "faces", "edges"}
2309: If expected.ContainsKey(key) Then CompareNumber(misses, key, measured(key), expected(key), 0)
        Next
2311: If expected.ContainsKey("solidworks_sheet") Then
2312: If Not measured.ContainsKey("solidworks_sheet") Then
                misses.Add("sheet settings: measured missing, expected native sheet settings")
            Else
                For Each key As String In New String(){"thickness","bend_radius","k_factor"}
2316: If expected("solidworks_sheet").ContainsKey(key) Then CompareNumber(misses,"sheet." & key,measured("solidworks_sheet")(key),expected("solidworks_sheet")(key),If(key="k_factor",0.00000001,LengthTolerance))
                Next
            End If
        End If
2320: If expected.ContainsKey("flat") AndAlso expected("flat") IsNot Nothing Then
2321: If Not measured.ContainsKey("flat") Then
                misses.Add("flat: measured missing, expected flat dimensions")
            Else
                For k As Integer=0 To 1
                    CompareNumber(misses,"flat[" & k & "]",measured("flat")(k),expected("flat")(k),LengthTolerance)
                Next
            End If
        End If
2329: Return misses
    End Function

    ' ---- Drawings (Draft documents). Everything below is read by the emitter from solidedge_draft.vb. Lengths are metres in the API.
    Private draftDims As New List(Of Object)()

    Private Function DNum(ByVal v As Object) As Double
2336: Return Convert.ToDouble(v, Globalization.CultureInfo.InvariantCulture)
    End Function
    Private Function DDict(ByVal v As Object) As Dictionary(Of String, Object)
2339: Return CType(v, Dictionary(Of String, Object))
    End Function
    Private Function DList(ByVal v As Object) As Object()
2342: If v Is Nothing Then Return New Object() {}
2343: Return CType(v, Object())
    End Function
    Private Function DHas(ByVal d As Dictionary(Of String, Object), ByVal key As String) As Boolean
2346: Return d.ContainsKey(key) AndAlso d(key) IsNot Nothing
    End Function
    Private Function DScale(ByVal text As Object) As Double
2349: If text Is Nothing Then Return 1.0
2350: Dim p As String() = CStr(text).Split(":"c)
2351: Return DNum(p(0)) / DNum(p(1))
    End Function
    Private Function DSheetCode(ByVal size As String, ByVal orientation As String) As Integer
2354: Dim tall As Boolean = orientation.StartsWith("portrait")
2355: If size = "A4" Then Return If(tall, 28, 29)
2356: If size = "A3" Then Return If(tall, 30, 31)
2357: If size = "Letter" Then Return If(tall, 12, 13)
2358: Throw New Exception("Sheet size " & size & " is not mapped")
    End Function
    Private Function DTemplate() As String
2361: Dim p As String = Path.Combine(Path.GetDirectoryName(programFolder), "Template", "ISO Metric", "iso metric draft.dft")
2362: If Not File.Exists(p) Then Throw New Exception("The installed Solid Edge has no ISO Metric draft template")
2363: Return p
    End Function
    Private Sub DBuildPart(ByVal app As Object, ByVal partId As String)
2366: Dim target As String = Path.Combine(RunFolder, partId & ".par")
2367: If File.Exists(target) Then Return
2368: Dim doc As Object = Nothing
        Try
2370: stepName = "draft model " & partId
            currentRecipe = partId
2372: doc = app.Documents.Add("SolidEdge.PartDocument")
2373: doc.ModelingMode = 2
            InitializeInterop(app)
2375: BuildDesign(doc, partId)
2376: BlankProperties(doc)
2377: doc.SaveAs(target)
            ' The STEP copy is the reference a reader's result is compared with, as for every other recipe.
2379: stepName = "draft model STEP " & partId
2380: BlankProperties(doc)
2381: doc.SaveAs(Path.ChangeExtension(target, ".step"))
        Finally
            currentRecipe = ""
2384: If doc IsNot Nothing Then doc.Close(False, System.Reflection.Missing.Value, False)
        End Try
    End Sub
    Private Sub DBuildModel(ByVal app As Object, ByVal model As Dictionary(Of String, Object))
        For Each part As Object In DList(model("parts"))
            DBuildPart(app, CStr(DDict(part)("id")))
        Next
2391: If CStr(model("kind")) <> "assembly" Then Return
2392: Dim target As String = Path.Combine(RunFolder, CStr(model("file")))
2393: If File.Exists(target) Then Return
2394: Dim doc As Object = Nothing
        Try
2396: stepName = "draft assembly " & CStr(model("name"))
2397: doc = app.Documents.Add("SolidEdge.AssemblyDocument")
2398: BlankProperties(doc)
2399: doc.SaveAs(target)
            For Each c As Object In DList(model("components"))
2401: Dim comp As Dictionary(Of String, Object) = DDict(c)
2402: Dim occ As Object = doc.Occurrences.AddByFilename(Dependency(Path.GetFileNameWithoutExtension(CStr(comp("file")))))
                ClearInitialRelations(occ)
2404: Dim at As Object() = DList(comp("at"))
                occ.PutTransform(DNum(at(0)) / 1000, DNum(at(1)) / 1000, DNum(at(2)) / 1000, 0, 0, 0)
2406: If CBool(comp("grounded")) Then doc.Relations3d.AddGround(occ)
            Next
2408: BlankProperties(doc)
2409: doc.SaveAs(target)
2410: stepName = "draft assembly STEP " & CStr(model("name"))
2411: BlankProperties(doc)
2412: doc.SaveAs(Path.ChangeExtension(target, ".step"))
        Finally
2414: If doc IsNot Nothing Then doc.Close(False, System.Reflection.Missing.Value, False)
        End Try
    End Sub
    Private Function DLines(ByVal view As Object) As List(Of Double())
        ' straight edges of a view: x1,y1,x2,y2 in metres in the view's own sheet frame
2419: Dim result As New List(Of Double())()
2420: Dim lines As Object = view.DVLines2d
        For i As Integer = 1 To CInt(lines.Count)
2422: Dim x1, y1, x2, y2 As Double
            lines.Item(i).GetStartPoint(x1, y1)
            lines.Item(i).GetEndPoint(x2, y2)
            result.Add(New Double() {x1, y1, x2, y2})
        Next
2427: Return result
    End Function
    Private Function DLineIndex(ByVal view As Object, ByVal horizontal As Boolean, ByVal length As Double, ByVal pick As String) As Integer
        ' index (1 based) of the horizontal or vertical edge of the wanted length; pick = min/max of the cross coordinate
2431: Dim best As Integer = 0, bestCross As Double = 0
2432: Dim all As List(Of Double()) = DLines(view)
        For i As Integer = 0 To all.Count - 1
2434: Dim l As Double() = all(i)
2435: Dim len As Double = Math.Sqrt((l(2) - l(0)) ^ 2 + (l(3) - l(1)) ^ 2)
2436: Dim isH As Boolean = Math.Abs(l(3) - l(1)) < 0.0000001
2437: Dim isV As Boolean = Math.Abs(l(2) - l(0)) < 0.0000001
2438: If Math.Abs(len - length) > 0.00001 Then Continue For
2439: If horizontal AndAlso Not isH Then Continue For
2440: If Not horizontal AndAlso Not isV Then Continue For
2441: Dim cross As Double = If(horizontal, l(1), l(0))
2442: If best = 0 OrElse (pick = "min" AndAlso cross < bestCross) OrElse (pick = "max" AndAlso cross > bestCross) Then
                best = i + 1
                bestCross = cross
            End If
        Next
2447: If best = 0 Then Throw New Exception("no " & If(horizontal, "horizontal", "vertical") & " edge of length " & CStr(Math.Round(length * 1000, 3)) & " mm in the view")
2448: Return best
    End Function
    Private Function DDump(ByVal view As Object) As String
2451: Dim parts As New List(Of String)()
        For Each l As Double() In DLines(view)
            parts.Add("(" & CStr(Math.Round(l(0) * 1000, 2)) & "," & CStr(Math.Round(l(1) * 1000, 2)) & ")-(" & CStr(Math.Round(l(2) * 1000, 2)) & "," & CStr(Math.Round(l(3) * 1000, 2)) & ")")
        Next
2455: Dim circles As Object = view.DVCircles2d
        For i As Integer = 1 To CInt(circles.Count)
2457: Dim cx, cy As Double
            circles.Item(i).GetCenterPoint(cx, cy)
            parts.Add("circle@" & CStr(Math.Round(cx * 1000, 2)) & "," & CStr(Math.Round(cy * 1000, 2)))
        Next
2461: Return String.Join(" ", parts.ToArray())
    End Function
    Private Function DDimValue(ByVal d As Object) As Double
2464: Return CDbl(d.Value)
    End Function
    Private Sub DMakeHoleCenterline(ByVal sh As Object, ByVal view As Object)
        ' The centerline of a hole seen in section: Centerlines.AddBetweenTwoParallelLines on the two wall edges (the two vertical edges closest to the view centre line).
2468: Dim all As List(Of Double()) = DLines(view)
2469: Dim first As Integer = 0, second As Integer = 0
        For i As Integer = 0 To all.Count - 1
2471: If Math.Abs(all(i)(2) - all(i)(0)) < 0.0000001 AndAlso Math.Abs(all(i)(3) - all(i)(1)) > 0.0000001 Then
2472: If first = 0 OrElse Math.Abs(all(i)(0)) < Math.Abs(all(first - 1)(0)) - 0.0000001 Then
                    second = first
                    first = i + 1
                ElseIf second = 0 OrElse Math.Abs(all(i)(0)) < Math.Abs(all(second - 1)(0)) - 0.0000001 Then
                    second = i + 1
                End If
            End If
        Next
2480: If first = 0 OrElse second = 0 Then Throw New Exception("the section view shows no pair of hole wall edges for a centerline")
        ' Measured on Solid Edge 2026: AddBetweenTwoParallelLines, AddBetweenTwoLines, AddByStart(End) and CenterMarks all raise the TabletPC
        ' inking error and leave the document unsaveable; Add with two points saves and reads back. The line runs along the hole axis (the middle
        ' of the two walls), 2 mm past the walls at both ends, in sheet coordinates (the edge lists are relative to the view origin).
2484: Dim ox, oy As Double
        view.GetOrigin(ox, oy)
2486: Dim axisX As Double = (all(first - 1)(0) + all(second - 1)(0)) / 2
2487: Dim lowY As Double = Math.Min(Math.Min(all(first - 1)(1), all(first - 1)(3)), Math.Min(all(second - 1)(1), all(second - 1)(3)))
2488: Dim highY As Double = Math.Max(Math.Max(all(first - 1)(1), all(first - 1)(3)), Math.Max(all(second - 1)(1), all(second - 1)(3)))
        sh.CenterLines.Add(ox + axisX, oy + lowY - 0.002, 0, ox + axisX, oy + highY + 0.002, 0)
    End Sub
    Private Function DMakeDimension(ByVal sh As Object, ByVal views As List(Of Object), ByVal spec As Dictionary(Of String, Object), ByVal model As String) As Dictionary(Of String, Object)
2492: Dim kind As String = CStr(spec("type"))
2493: stepName = "dimension " & kind & If(DHas(spec, "across"), " across the hole", If(DHas(spec, "between"), " between points", ""))
2494: Dim want As Double = If(DHas(spec, "value"), DNum(spec("value")), 0.0)
2495: Dim view As Object = views(0)
2496: Dim d As Object = Nothing
2497: Dim record As New Dictionary(Of String, Object) From {{"type", kind}, {"want", want}}
2498: If DHas(spec, "view") AndAlso views.Count > 1 Then view = views(views.Count - 1)
2499: If DHas(spec, "across") Then
            ' distance between the two wall edges of the hole in the section view
2501: Dim verticals As New List(Of Integer)()
2502: Dim all As List(Of Double()) = DLines(view)
            For i As Integer = 0 To all.Count - 1
2504: If Math.Abs(all(i)(2) - all(i)(0)) < 0.0000001 AndAlso Math.Abs(Math.Abs(all(i)(3) - all(i)(1)) - 0.01) < 0.00001 AndAlso Math.Abs(all(i)(0)) < want / 1000 * 0.51 Then verticals.Add(i + 1)
            Next
2506: If verticals.Count < 2 Then Throw New Exception("the section view shows " & CStr(verticals.Count) & " hole wall edges, expected 2")
2507: Dim a As Object = view.DVLines2d.Item(verticals(0)), b As Object = view.DVLines2d.Item(verticals(1))
            ' Measured on Solid Edge 2026: with keyPoint False the call reads the whole 10 mm height of the walls, not the gap between them;
            ' with keyPoint True on the lower end point of each wall it reads the gap (5 mm).
2510: Dim xa, ya, xb, yb, xe, ye As Double
            a.GetStartPoint(xa, ya)
            a.GetEndPoint(xe, ye)
2513: If ye < ya Then
                xa = xe
                ya = ye
            End If
            b.GetStartPoint(xb, yb)
            b.GetEndPoint(xe, ye)
2519: If ye < yb Then
                xb = xe
                yb = ye
            End If
            d = sh.Dimensions.AddDistanceBetweenObjects(a, xa, ya, 0, True, b, xb, yb, 0, True)
        ElseIf kind = "radius" Then
            For Each candidate As Object In views
2526: If CInt(candidate.DVCircles2d.Count) > 0 Then view = candidate
            Next
2528: Dim circles As Object = view.DVCircles2d
2529: If CInt(circles.Count) < 1 Then Throw New Exception("the view shows no circle for a radius dimension")
            d = sh.Dimensions.AddRadius(circles.Item(1))
        ElseIf kind = "angle" Then
2532: Dim all As List(Of Double()) = DLines(view)
2533: Dim topIdx As Integer = 0, slopeIdx As Integer = 0
            For i As Integer = 0 To all.Count - 1
2535: Dim l As Double() = all(i)
2536: If Math.Abs(l(3) - l(1)) < 0.0000001 AndAlso (topIdx = 0 OrElse l(1) > all(topIdx - 1)(1)) Then topIdx = i + 1
2537: If Math.Abs(l(3) - l(1)) > 0.0000001 AndAlso Math.Abs(l(2) - l(0)) > 0.0000001 Then slopeIdx = i + 1
            Next
2539: If topIdx = 0 OrElse slopeIdx = 0 Then Throw New Exception("the view has no sloped edge or top edge for an angle")
2540: Dim t As Object = view.DVLines2d.Item(topIdx), s As Object = view.DVLines2d.Item(slopeIdx)
2541: Dim tx, ty, sx, sy As Double
            t.GetStartPoint(tx, ty)
            s.GetEndPoint(sx, sy)
            d = sh.Dimensions.AddAngleBetweenObjects(t, tx, ty, 0, False, s, sx, sy, 0, False)
        ElseIf kind = "aligned" Then
2546: Dim all As List(Of Double()) = DLines(view)
2547: Dim idx As Integer = 0
            For i As Integer = 0 To all.Count - 1
2549: Dim l As Double() = all(i)
2550: If Math.Abs(l(3) - l(1)) > 0.0000001 AndAlso Math.Abs(l(2) - l(0)) > 0.0000001 Then idx = i + 1
            Next
2552: If idx = 0 Then Throw New Exception("the view shows no sloped edge")
            d = sh.Dimensions.AddLength(view.DVLines2d.Item(idx))
        ElseIf DHas(spec, "between") Then
2555: Dim p As Object() = DList(spec("between"))
2556: Dim p0 As Object() = DList(p(0)), p1 As Object() = DList(p(1))
2557: Dim dx As Double = Math.Abs(DNum(p1(0)) - DNum(p0(0))), dy As Double = Math.Abs(DNum(p1(1)) - DNum(p0(1))), dz As Double = Math.Abs(DNum(p1(2)) - DNum(p0(2)))
2558: If model = "D04a" AndAlso Math.Abs(DNum(p0(1)) - 15) < 0.001 AndAlso Math.Abs(DNum(p1(1)) - 15) < 0.001 Then
                For Each candidate As Object In views
2560: If CInt(candidate.DVCircles2d.Count) > 0 Then view = candidate
                Next
                ' hole centre from the back face (x = 0): in the top view, the left edge to the circle centre. Measured on Solid Edge 2026: keyPoint True on both
                ' objects reads the horizontal distance (25); keyPoint False on the edge reads 15 (the distance to the far edge).
2564: Dim circles As Object = view.DVCircles2d
2565: If CInt(circles.Count) < 1 Then Throw New Exception("the view shows no hole circle")
2566: Dim cx, cy As Double
                circles.Item(1).GetCenterPoint(cx, cy)
2568: Dim all As List(Of Double()) = DLines(view)
2569: Dim li As Integer = 0
                For i As Integer = 0 To all.Count - 1
2571: If Math.Abs(all(i)(2) - all(i)(0)) < 0.0000001 AndAlso (li = 0 OrElse all(i)(0) < all(li - 1)(0)) Then li = i + 1
                Next
2573: Dim le As Object = view.DVLines2d.Item(li)
2574: Dim lx, ly As Double
                le.GetStartPoint(lx, ly)
                d = sh.Dimensions.AddDistanceBetweenObjects(le, lx, cy, 0, True, circles.Item(1), cx, cy, 0, True)
            Else
                ' an edge of the model: pick the horizontal / vertical edge of that length, in the view that shows it
2579: Dim horizontal As Boolean = (dx > dz)
2580: Dim length As Double = Math.Max(dx, dz) / 1000
2581: Dim pickView As Object = view
2582: Dim index As Integer = 0
                For Each candidate As Object In views
                    Try
                        index = DLineIndex(candidate, horizontal, length, If(horizontal, "min", If(dz > 0 AndAlso Math.Abs(DNum(p0(0))) < 0.001, "min", "max")))
                        pickView = candidate
                        Exit For
                    Catch
                    End Try
                Next
2591: If index = 0 Then Throw New Exception("no view shows an edge of " & CStr(Math.Max(dx, dz)) & " mm")
                d = sh.Dimensions.AddLength(pickView.DVLines2d.Item(index))
            End If
        Else
            ' linear: width (horizontal) or height (vertical) of the view; without an axis, the bottom horizontal edge of that length
2596: Dim horizontal As Boolean = (Not DHas(spec, "axis")) OrElse (CStr(spec("axis")) = "width")
2597: Dim index As Integer = DLineIndex(view, horizontal, want / 1000, "min")
            d = sh.Dimensions.AddLength(view.DVLines2d.Item(index))
        End If
2600: Dim got As Double = DDimValue(d)
2601: If kind = "angle" Then
            record("got") = got * 180.0 / Math.PI
            record("unit") = "deg"
        Else
            record("got") = got * 1000
            record("unit") = "mm"
        End If
2608: Dim wantCmp As Double = want
2609: If kind = "angle" Then
            ' between the top edge and the sloped edge of the plate: 135 degrees inside the part (45 as the supplement)
2611: Dim g As Double = CDbl(record("got"))
            record("want") = 135.0
2613: If Math.Abs(g - 135.0) > 0.05 AndAlso Math.Abs(g - 45.0) > 0.05 Then Throw New Exception("angle dimension reads " & CStr(Math.Round(g, 4)) & " degrees, expected 135 (or 45)")
        Else
2615: If Math.Abs(CDbl(record("got")) - want) > 0.01 Then Throw New Exception(kind & " dimension reads " & CStr(Math.Round(CDbl(record("got")), 4)) & " mm, expected " & CStr(want) & "; view edges " & DDump(view))
        End If
2617: Return record
    End Function

    Private Sub DDraftRun(ByVal app As Object, ByVal id As String, ByVal data As Dictionary(Of String, Object), ByVal row As Dictionary(Of String, Object))
2621: Dim notes As New List(Of String)()
2622: Dim models As New Dictionary(Of String, Dictionary(Of String, Object))()
        For Each m As Object In DList(data("models"))
2624: Dim md As Dictionary(Of String, Object) = DDict(m)
            models(CStr(md("name"))) = md
            DBuildModel(app, md)
        Next
2628: Dim dft As Object = Nothing
2629: Dim sheetsData As Object() = DList(data("sheets"))
2630: Dim dftPath As String = Path.Combine(RunFolder, id & ".dft")
2631: Dim pdfPath As String = Path.Combine(RunFolder, id & ".pdf")
2632: Dim files As New List(Of String)()
2633: Dim dimRecords As New List(Of Object)()
2634: Dim viewCounts As New List(Of Object)()
2635: Dim extentBefore As String = ""
        Try
2637: stepName = "Documents.Add draft"
            dft = app.Documents.Add("SolidEdge.DraftDocument", DTemplate())
2639: Dim links As New Dictionary(Of String, Object)()
2640: Dim projection As String = ""
            Try
2642: Dim pv As Integer = CInt(dft.FilePreferences.DVProjectionAngle)
                projection = Convert.ToString([Enum].GetName(ApiType("DrawingViewProjectionAngleConstants"), pv)) & "=" & CStr(pv)
            Catch ex As Exception
                projection = "unknown"
            End Try
            notes.Add("projection angle " & projection)
2648: Dim firstAngle As Boolean = projection.ToLowerInvariant().Contains("first")
2649: Dim number As Integer = 0
            For Each s As Object In sheetsData
                number += 1
2652: Dim sd As Dictionary(Of String, Object) = DDict(s)
2653: stepName = "sheet " & CStr(number)
2654: Dim sh As Object
2655: If number = 1 Then
                    sh = dft.ActiveSheet
                Else
                    sh = dft.Sheets.Add("Sheet" & CStr(number), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value)
                    sh.Activate()
                End If
                sh.SheetSetup.SheetSizeOption = DSheetCode(CStr(sd("size")), CStr(sd("orientation")))
2662: Dim w As Double = CDbl(sh.SheetSetup.SheetWidth), h As Double = CDbl(sh.SheetSetup.SheetHeight)
2663: Dim modelName As String = CStr(sd("model"))
2664: Dim model As Dictionary(Of String, Object) = models(modelName)
2665: Dim modelPath As String = Path.Combine(RunFolder, CStr(model("file")))
2666: If Not links.ContainsKey(modelPath) Then links(modelPath) = dft.ModelLinks.Add(modelPath)
2667: Dim ml As Object = links(modelPath)
2668: Dim isAssembly As Boolean = (CStr(model("kind")) = "assembly")
2669: Dim viewObjs As New List(Of Object)()
2670: Dim baseView As Object = Nothing
2671: Dim baseScale As Double = 1.0
2672: Dim bw As Double = 0, bh As Double = 0
2673: Dim bx As Double = 0, by As Double = h * 0.5
                For Each vv As Object In DList(sd("views"))
2675: Dim v As Dictionary(Of String, Object) = DDict(vv)
2676: Dim t As String = CStr(v("type"))
2677: stepName = "sheet " & CStr(number) & " view " & t
2678: Dim scale As Double = If(DHas(v, "scale"), DScale(v("scale")), baseScale)
2679: Dim dv As Object = Nothing
2680: If t = "base" Then
2681: Dim orient As Integer = 4
2682: If DHas(v, "orientation") Then
2683: Dim o As String = CStr(v("orientation"))
2684: If o = "Top" Then orient = 1
2685: If o = "Front" Then orient = 4
                        ElseIf modelName = "D06a" Then
                            orient = 1
                        End If
                        bx = 0.05 + 0.04
2690: If baseView Is Nothing AndAlso viewObjs.Count = 0 Then
                            bx = If(w > 0.25, w * 0.30, w * 0.38)
                        End If
2693: If isAssembly Then
                            dv = sh.DrawingViews.AddAssemblyView(ml, orient, scale, bx, by, 0, "", False, 0)
                        Else
                            dv = sh.DrawingViews.AddPartView(ml, orient, scale, bx, by, 0)
                        End If
2698: If baseView Is Nothing Then
                            baseView = dv
                            baseScale = scale
                        End If
2702: Dim x0, y0, x1, y1 As Double
                        dv.Range(x0, y0, x1, y1)
                        bw = x1 - x0
                        bh = y1 - y0
                    ElseIf t = "projected" Then
2707: If baseView Is Nothing Then Throw New Exception("a projected view needs a base view")
2708: Dim ratio As Double = scale / baseScale
2709: Dim fold As Integer
2710: Dim px As Double, py As Double
2711: Dim dir As String = If(DHas(v, "direction"), CStr(v("direction")), If(CStr(v("orientation")) = "Top", "vertical", If(CStr(v("orientation")) = "Right", "beside", "iso")))
2712: If dir = "iso" Then
                            dv = sh.DrawingViews.AddPartView(ml, 9, scale, w * 0.75, h * 0.62, 0)
                        Else
2715: Dim wantTop As Boolean = (dir = "vertical")
2716: If wantTop Then
                                fold = If(firstAngle AndAlso DHas(v, "orientation"), 2, 1)
                                px = bx
                                py = by + If(fold = 1, 1, -1) * (bh / 2 + Math.Max(bw, bh) * ratio / 2 + 0.02)
                            Else
                                fold = If(firstAngle AndAlso DHas(v, "orientation"), 4, 3)
                                px = bx + If(fold = 3, 1, -1) * (bw / 2 + Math.Max(bw, bh) * ratio / 2 + 0.02)
                                py = by
                            End If
                            dv = sh.DrawingViews.AddByFold(baseView, fold, px, py)
2726: If Math.Abs(ratio - 1.0) > 0.000001 Then
                                dv.ScaleFactor = scale
                            End If
                        End If
                    ElseIf t = "section" Then
2731: Dim cp As Object = baseView.CuttingPlanes.Add()
2732: Dim bx0, by0 As Double
                        baseView.GetOrigin(bx0, by0)
2734: Dim lx As Double = bx0 + DNum(DDict(v("line"))("x")) / 1000 * baseScale
                        cp.Profile.Lines2d.AddBy2Points(lx, by0 - bh / 2 - 0.01, lx, by0 + bh / 2 + 0.01)
                        cp.Caption = "A"
                        dv = cp.CreateView(0)
                        dv.SetOrigin(bx0 + bw / 2 + 0.04 + bw / 2, by0)
                    ElseIf t = "detail" Then
2740: Dim bx0, by0 As Double
                        baseView.GetOrigin(bx0, by0)
2742: Dim radius As Double = DNum(v("diameter")) / 2000 * baseScale
2743: Dim cx As Double = bx0 + bw / 2, cy As Double = by0 + bh / 2
                        dv = sh.DrawingViews.AddDetailView(baseView, cx, cy, radius, scale, bx0 + bw / 2 + 0.05, by0 + bh / 2 + 0.03, False)
                    Else
2746: Throw New Exception("view type " & t)
                    End If
                    viewObjs.Add(dv)
2749: If DHas(v, "labels") AndAlso CBool(v("labels")) Then
                        Try
                            dv.DisplayCaption = True
                        Catch ex As Exception
                            notes.Add("view label not settable: " & ex.Message)
                        End Try
                    End If
                Next
                viewCounts.Add(viewObjs.Count)
                Try
                    dft.UpdateAll(True)
                Catch ex As Exception
                    notes.Add("UpdateAll: " & ex.Message)
                End Try
                For Each dd As Object In DList(sd("dimensions"))
2764: stepName = "sheet " & CStr(number) & " dimension"
2765: Dim spec As Dictionary(Of String, Object) = DDict(dd)
2766: Dim target As New List(Of Object)()
2767: If DHas(spec, "view") AndAlso viewObjs.Count > 1 Then target.Add(viewObjs(0))
                    target.Add(viewObjs(If(DHas(spec, "view") AndAlso viewObjs.Count > 1, viewObjs.Count - 1, 0)))
2769: If Not DHas(spec, "view") Then
                        target.Clear()
                        For Each vo As Object In viewObjs
                            target.Add(vo)
                        Next
                    End If
                    dimRecords.Add(DMakeDimension(sh, target, spec, modelName))
                Next
                For Each cc As Object In DList(sd("centerlines"))
2778: stepName = "sheet " & CStr(number) & " centerline"
2779: Dim cview As Object = viewObjs(viewObjs.Count - 1)
                    DMakeHoleCenterline(sh, cview)
                Next
2782: If DHas(sd, "note") Then
2783: stepName = "sheet " & CStr(number) & " note"
2784: Dim note As Dictionary(Of String, Object) = DDict(sd("note"))
2785: Dim x0, y0, x1, y1 As Double
                    baseView.Range(x0, y0, x1, y1)
2787: Dim topIdx As Integer = 0
2788: Dim allLines As List(Of Double()) = DLines(baseView)
                    For i As Integer = 0 To allLines.Count - 1
2790: If Math.Abs(allLines(i)(3) - allLines(i)(1)) < 0.0000001 AndAlso (topIdx = 0 OrElse allLines(i)(1) > allLines(topIdx - 1)(1)) Then topIdx = i + 1
                    Next
2792: If topIdx = 0 Then Throw New Exception("the base view has no horizontal top edge")
2793: Dim tl As Object = baseView.DVLines2d.Item(topIdx)
2794: Dim tx, ty As Double
                    tl.GetStartPoint(tx, ty)
                    ' The note: a rectangle balloon whose text is the note and whose leader ends on the top edge. Measured on Solid Edge 2026:
                    ' Leaders.Add leaves the document unsaveable (TabletPC inking error), the rectangle balloon saves, exports to PDF and reads back.
2798: Dim balloonTypes As Type = ApiType("DimBalloonTypeConstants")
2799: Dim calloutType As Object = [Enum].Parse(balloonTypes, "igDimBalloonRectangle")
                    notes.Add("note drawn as a rectangle balloon with a leader to the top edge")
2801: Dim bal As Object = sh.Balloons.AddByTerminator(tl, (x0 + x1) / 2, ty, 0, True)
                    bal.BalloonType = CInt(calloutType)
                    bal.BalloonText = CStr(note("text"))
                    bal.SetFreeSpacePoint(x1 + 0.03, y1 + 0.02, 0)
                End If
2806: If DHas(sd, "parts_list") Then
2807: stepName = "sheet " & CStr(number) & " parts list"
2808: Dim pls As Object = Nothing
2809: Dim last As String = ""
                    For Each holder As Object In New Object() {dft, sh, baseView}
                        Try
                            pls = holder.PartsLists
2813: If pls IsNot Nothing Then Exit For
                        Catch ex As Exception
                            last = ex.Message
                        End Try
                    Next
2818: If pls Is Nothing Then Throw New Exception("no PartsLists collection on the draft document, sheet or view: " & last)
2819: Dim balloons As Integer = If(DList(sd("balloons")).Length > 0, 1, 0)
2820: Dim pl As Object = pls.Add(baseView, "", balloons, 1)
                    pl.SetOrigin(w - 0.12, h - 0.03)
                    pl.Update()
                End If
            Next
2825: If DHas(data, "edit") Then
2826: stepName = "edit the part and update the drawing"
2827: Dim edit As Dictionary(Of String, Object) = DDict(data("edit"))
2828: Dim v1 As Object = dft.Sheets.Item(1).DrawingViews.Item(1)
2829: Dim a0, b0, a1, b1 As Double
                v1.Range(a0, b0, a1, b1)
                extentBefore = CStr(Math.Round((a1 - a0) * 1000, 3)) & " x " & CStr(Math.Round((b1 - b0) * 1000, 3))
2832: Dim partFile As String = Path.Combine(RunFolder, CStr(DDict(DList(data("models"))(0))("file")))
2833: Dim partDoc As Object = app.Documents.Open(partFile)
                Try
2835: Dim ext As Object = partDoc.Models.Item(1).ExtrudedProtrusions.Item(1)
                    Try
                        ext.Depth = DNum(edit("distance")) / 1000
                    Catch ex As Exception
2839: Dim names As New List(Of String)()
                        For Each mi As System.Reflection.MemberInfo In ApiType("ExtrudedProtrusion").GetMembers()
2841: If System.Text.RegularExpressions.Regex.IsMatch(mi.Name, "Depth|Length|Distance|Extent|Dimension|Offset") Then names.Add(mi.Name)
                        Next
2843: Throw New Exception("ExtrudedProtrusion length not settable (" & ex.Message & "); members: " & String.Join(" ", names.ToArray()))
                    End Try
2845: BlankProperties(partDoc)
                    partDoc.Save()
                    ' The part's STEP copy follows the edit, so it stays the reference for the saved part.
2848: BlankProperties(partDoc)
                    partDoc.SaveAs(Path.ChangeExtension(partFile, ".step"))
                Finally
                    partDoc.Close(False, System.Reflection.Missing.Value, False)
                End Try
                Try
                    dft.ModelLinks.Item(1).UpdateViews()
                Catch ex As Exception
                    notes.Add("ModelLink.UpdateViews: " & ex.Message)
                End Try
                dft.UpdateAll(True)
                v1 = dft.Sheets.Item(1).DrawingViews.Item(1)
                v1.Range(a0, b0, a1, b1)
2861: Dim extentAfter As String = CStr(Math.Round((a1 - a0) * 1000, 3)) & " x " & CStr(Math.Round((b1 - b0) * 1000, 3))
                notes.Add("view extent before the part edit " & extentBefore & " mm, after " & extentAfter & " mm")
2863: If extentBefore = extentAfter Then Throw New Exception("the drawing view did not change when its part was edited (" & extentBefore & " mm)")
            End If
            ' title block fields: the recipe's own values; author and company are the fixed builder identity
2866: stepName = "title block"
2867: BlankProperties(dft)
            dft.SummaryInfo.Author = "Fixture Builder"
            dft.SummaryInfo.Company = "Fixture Builder"
2870: Dim tb2 As Object = data("title_block")
2871: If TypeOf tb2 Is Dictionary(Of String, Object) Then
2872: Dim t2 As Dictionary(Of String, Object) = DDict(tb2)
2873: If DHas(t2, "title") Then dft.SummaryInfo.Title = CStr(t2("title"))
2874: If DHas(t2, "part_number") Then dft.SummaryInfo.DocumentNumber = CStr(t2("part_number"))
2875: If DHas(t2, "designer") Then dft.SummaryInfo.Manager = CStr(t2("designer"))
            End If
2877: stepName = "SaveAs draft"
            dft.SaveAs(dftPath)
            files.Add(id & ".dft")
2880: stepName = "SaveAs PDF"
            dft.SaveAs(pdfPath)
            files.Add(id & ".pdf")
2883: If DHas(data, "export") Then
2884: stepName = "export DXF"
                files.AddRange(DExportDxf(dft, id, sheetsData.Length))
            End If
        Finally
2888: If dft IsNot Nothing Then dft.Close(False, System.Reflection.Missing.Value, False)
        End Try
2890: stepName = "draft readback"
2891: Dim problems As List(Of String) = DReadback(app, id, dftPath, data, dimRecords, notes, pdfPath)
2892: Dim pdfInfo As New FileInfo(pdfPath)
2893: If Not pdfInfo.Exists OrElse pdfInfo.Length < 600 Then problems.Add("the exported PDF is empty (" & CStr(If(pdfInfo.Exists, pdfInfo.Length, -1)) & " bytes)")
        row("measured") = New Dictionary(Of String, Object) From {{"sheets", sheetsData.Length}, {"views", viewCounts.ToArray()}, {"dimensions", dimRecords.ToArray()}, {"pdf_bytes", pdfInfo.Length}}
        row("observations") = notes.ToArray()
2896: If problems.Count > 0 Then
            row("status") = "fail"
            row("mismatches") = problems
2899: Throw New Exception(String.Join("; ", problems.ToArray()))
        End If
        For Each m As Object In DList(data("models"))
2902: Dim md As Dictionary(Of String, Object) = DDict(m)
            For Each part As Object In DList(md("parts"))
                files.Add(CStr(DDict(part)("id")) & ".par")
2905: If File.Exists(Path.Combine(RunFolder, CStr(DDict(part)("id")) & ".step")) Then files.Add(CStr(DDict(part)("id")) & ".step")
            Next
2907: If CStr(md("kind")) = "assembly" Then
                files.Add(CStr(md("file")))
2909: If File.Exists(Path.Combine(RunFolder, Path.ChangeExtension(CStr(md("file")), ".step"))) Then files.Add(Path.ChangeExtension(CStr(md("file")), ".step"))
            End If
        Next
        row("files") = files.ToArray()
    End Sub
    Private Function DExportDxf(ByVal dft As Object, ByVal id As String, ByVal sheetCount As Integer) As List(Of String)
2915: Dim made As New List(Of String)()
2916: If sheetCount <= 1 Then
            dft.SaveCopyAs(Path.Combine(RunFolder, id & ".dxf"))
            made.Add(id & ".dxf")
        Else
2920: Dim folder As String = Path.Combine(RunFolder, id & "-dxf")
            Directory.CreateDirectory(folder)
            For n As Integer = 1 To sheetCount
                dft.Sheets.Item(n).Activate()
                dft.SaveCopyAs(Path.Combine(folder, id & "-sheet" & CStr(n) & ".dxf"))
            Next
2926: Dim asm As System.Reflection.Assembly = System.Reflection.Assembly.Load("System.IO.Compression.FileSystem, Version=4.0.0.0, Culture=neutral, PublicKeyToken=b77a5c561934e089")
2927: Dim zipType As Type = asm.GetType("System.IO.Compression.ZipFile")
            zipType.GetMethod("CreateFromDirectory", New Type() {GetType(String), GetType(String)}).Invoke(Nothing, New Object() {folder, Path.Combine(RunFolder, id & ".zip")})
            made.Add(id & ".zip")
        End If
        For Each f As String In made
2932: If New FileInfo(Path.Combine(RunFolder, f)).Length = 0 Then Throw New Exception("export " & f & " is empty")
        Next
2934: Return made
    End Function
    Private Function DReadback(ByVal app As Object, ByVal id As String, ByVal path As String, ByVal data As Dictionary(Of String, Object), ByVal dimRecords As List(Of Object), ByVal notes As List(Of String), ByVal pdfPath As String) As List(Of String)
2937: Dim problems As New List(Of String)()
2938: Dim doc As Object = Nothing
        Try
2940: doc = app.Documents.Open(path)
2941: Dim sheetsData As Object() = DList(data("sheets"))
2942: Dim sheetCount As Integer = CInt(doc.Sheets.Count)
2943: Dim workSheets As New List(Of Object)()
            For i As Integer = 1 To sheetCount
2945: Dim sh As Object = doc.Sheets.Item(i)
2946: If CInt(sh.SectionType) = 0 Then workSheets.Add(sh)
            Next
2948: If workSheets.Count <> sheetsData.Length Then problems.Add("sheets: read back " & CStr(workSheets.Count) & ", expected " & CStr(sheetsData.Length))
2949: Dim dimsTotal As Integer = 0
            For i As Integer = 0 To Math.Min(workSheets.Count, sheetsData.Length) - 1
2951: Dim sh As Object = workSheets(i)
2952: Dim sd As Dictionary(Of String, Object) = DDict(sheetsData(i))
2953: Dim expectViews As Integer = DList(sd("views")).Length
2954: Dim gotViews As Integer = CInt(sh.DrawingViews.Count)
2955: If gotViews <> expectViews Then problems.Add("sheet " & CStr(i + 1) & " views: read back " & CStr(gotViews) & ", expected " & CStr(expectViews))
2956: Dim code As Integer = DSheetCode(CStr(sd("size")), CStr(sd("orientation")))
2957: If CInt(sh.SheetSetup.SheetSizeOption) <> code Then problems.Add("sheet " & CStr(i + 1) & " size code: read back " & CStr(sh.SheetSetup.SheetSizeOption) & ", expected " & CStr(code))
2958: Dim types As New List(Of String)()
                For k As Integer = 1 To gotViews
2960: Dim vw As Object = sh.DrawingViews.Item(k)
2961: Dim cap As String = ""
2962: If CInt(vw.DrawingViewType) = 4 Then
                        Try
                            cap = " caption " & CStr(vw.CaptionDisplayedTextPrimary)
                        Catch ex As Exception
                        End Try
                    End If
                    types.Add(CStr(CInt(vw.DrawingViewType)) & "@" & CStr(Math.Round(CDbl(vw.ScaleFactor), 4)) & cap)
                Next
                notes.Add("sheet " & CStr(i + 1) & " " & CStr(sd("size")) & " " & CStr(sd("orientation")) & " " & CStr(Math.Round(CDbl(sh.SheetSetup.SheetWidth) * 1000, 1)) & "x" & CStr(Math.Round(CDbl(sh.SheetSetup.SheetHeight) * 1000, 1)) & " mm, view type@scale: " & String.Join(", ", types.ToArray()))
2971: Dim expectScales As New List(Of Double)()
2972: Dim baseScale As Double = 1.0
                For Each vv As Object In DList(sd("views"))
2974: Dim v As Dictionary(Of String, Object) = DDict(vv)
2975: If DHas(v, "scale") Then
                        expectScales.Add(DScale(v("scale")))
2977: If CStr(v("type")) = "base" Then baseScale = DScale(v("scale"))
                    ElseIf CStr(v("type")) = "projected" OrElse CStr(v("type")) = "section" Then
                        expectScales.Add(baseScale)
                    End If
                Next
2982: Dim expectCenterlines As Integer = DList(sd("centerlines")).Length
2983: If expectCenterlines > 0 AndAlso CInt(sh.CenterLines.Count) <> expectCenterlines Then problems.Add("sheet " & CStr(i + 1) & " centerlines: read back " & CStr(sh.CenterLines.Count) & ", expected " & CStr(expectCenterlines))
2984: Dim gotDims As Integer = CInt(sh.Dimensions.Count)
                dimsTotal += gotDims
2986: Dim expectDims As Integer = DList(sd("dimensions")).Length
2987: If gotDims <> expectDims Then problems.Add("sheet " & CStr(i + 1) & " dimensions: read back " & CStr(gotDims) & ", expected " & CStr(expectDims))
2988: If DHas(sd, "note") Then
2989: Dim found As Boolean = False
                    For k As Integer = 1 To CInt(sh.Balloons.Count)
2991: If CStr(sh.Balloons.Item(k).BalloonText).Contains(CStr(DDict(sd("note"))("text"))) Then found = True
                    Next
2993: If Not found Then problems.Add("note text " & CStr(DDict(sd("note"))("text")) & " not found on the reopened sheet")
                End If
2995: If DHas(sd, "parts_list") Then
2996: Dim plc As Integer = 0
                    For Each holder As Object In New Object() {doc, sh}
                        Try
                            plc = Math.Max(plc, CInt(holder.PartsLists.Count))
                        Catch ex As Exception
                        End Try
                    Next
3003: If plc < 1 Then problems.Add("parts list missing after reopen")
3004: Dim expectBalloons As Integer = DList(sd("balloons")).Length
3005: If expectBalloons > 0 Then
3006: Dim bc As Integer = CInt(sh.Balloons.Count)
3007: If bc < expectBalloons Then problems.Add("balloons: read back " & CStr(bc) & ", expected " & CStr(expectBalloons))
                    End If
                End If
                ' dimension values as stored
3011: Dim stored As New List(Of String)()
                For k As Integer = 1 To gotDims
3013: Dim dm As Object = sh.Dimensions.Item(k)
                    stored.Add(CStr(Math.Round(CDbl(dm.Value) * 1000, 4)))
                Next
                notes.Add("sheet " & CStr(i + 1) & " dimension values as stored (m x 1000; an angle is in radians x 1000): " & String.Join(", ", stored.ToArray()))
3017: Dim recorded As Integer = 0
                For Each rec As Object In dimRecords
                    recorded += 1
                Next
            Next
3022: Dim tbd As Object = data("title_block")
3023: If TypeOf tbd Is Dictionary(Of String, Object) Then
3024: Dim t2 As Dictionary(Of String, Object) = DDict(tbd)
3025: If DHas(t2, "title") AndAlso CStr(doc.SummaryInfo.Title) <> CStr(t2("title")) Then problems.Add("title: read back " & CStr(doc.SummaryInfo.Title) & ", expected " & CStr(t2("title")))
3026: If DHas(t2, "part_number") AndAlso CStr(doc.SummaryInfo.DocumentNumber) <> CStr(t2("part_number")) Then problems.Add("part number: read back " & CStr(doc.SummaryInfo.DocumentNumber) & ", expected " & CStr(t2("part_number")))
3027: If DHas(t2, "designer") AndAlso CStr(doc.SummaryInfo.Manager) <> CStr(t2("designer")) Then problems.Add("designer: read back " & CStr(doc.SummaryInfo.Manager) & ", expected " & CStr(t2("designer")))
            End If
            notes.Add("author/company read back: " & CStr(doc.SummaryInfo.Author) & " / " & CStr(doc.SummaryInfo.Company))
3030: If DHas(data, "edit") Then
                ' Measured on Solid Edge 2026: a PDF saved from the drawing in the session that updated it after a part edit is 16 bytes;
                ' the same export from the reopened drawing is the full page.
                doc.UpdateAll(True)
3034: doc.SaveAs(pdfPath)
            End If
        Finally
3037: If doc IsNot Nothing Then doc.Close(False, System.Reflection.Missing.Value, False)
        End Try
3039: Return problems
    End Function

    Public Sub Run(ByVal output As String, ByVal payload As String)
3043: Dim app As Object = System.Runtime.InteropServices.Marshal.GetActiveObject("SolidEdge.Application")
3044: Dim oldAlerts As Boolean = CBool(app.DisplayAlerts)
3045: Dim serializer As New JavaScriptSerializer()
        serializer.MaxJsonLength = Integer.MaxValue
3047: Dim rows As New List(Of Object)()
        acceptedMeasurements.Clear()
        Try
            app.DisplayAlerts = False
3051: Dim version As String = CStr(app.Version)
3052: Dim parts As String() = version.Split("."c)
3053: If parts.Length <> 4 Then Throw New Exception("Expected Solid Edge aa.bb.cc.dd version")
3054: Dim build As String = parts(2) & "." & parts(3)
            ' Never reuse, empty or overwrite an existing folder: take the first free build_solidedge-<version>[-n].
3056: Dim stem As String = "build_solidedge-SolidEdge-" & BuilderVersion
3057: Dim attempt As Integer = 1
            Do
                RunFolder = Path.Combine(output, If(attempt = 1, stem, stem & "-" & CStr(attempt)))
3060: If Not Directory.Exists(RunFolder) AndAlso Not File.Exists(RunFolder) AndAlso Not File.Exists(RunFolder & ".zip") Then Exit Do
                attempt += 1
            Loop
            Directory.CreateDirectory(RunFolder)
            RunFolder = Path.GetFullPath(RunFolder)
            LogMessage("Output folder: " & RunFolder)
            For Each design As Object In CType(serializer.DeserializeObject(payload), Object())
3067: Dim id As String = CStr(design("id"))
                currentRecipe=id
                cardNotes.Clear()
3070: Dim row As New Dictionary(Of String, Object) From {{"id", id}, {"app", "SolidEdge"}, {"version", version}, {"build", build}, {"output", System.IO.Path.GetFileName(RunFolder)}, {"status", "not_scripted"}, {"error", CStr(design("why_not"))}, {"files", New String() {}}, {"seconds", 0.0}}
3071: Dim nativeSuffix As String = CStr(design("suffix"))
3072: Dim clock As System.Diagnostics.Stopwatch = System.Diagnostics.Stopwatch.StartNew()
3073: Dim doc As Object = Nothing
                Try
3075: If CBool(design("scripted")) AndAlso design.ContainsKey("draft") Then
                        DDraftRun(app, id, CType(design("draft"), Dictionary(Of String, Object)), row)
                        row("status") = "ok"
                        row("error") = ""
                    ElseIf CBool(design("scripted")) Then
3080: stepName = "Documents.Add"
3081: doc = app.Documents.Add(CStr(design("progid")))
3082: stepName = "ModelingMode"
3083: If CStr(design("suffix")) <> ".asm" Then doc.ModelingMode = 2
3084: stepName = "runtime interop"
                        InitializeInterop(app)
3086: If nativeSuffix=".asm" Then
                            stepName="privacy/initial assembly save"
3088: BlankProperties(doc)
3089: doc.SaveAs(Path.Combine(RunFolder,id & nativeSuffix))
                        End If
3091: BuildDesign(doc, id)
3092: If nativeSuffix=".asm" Then row("measured")=New Dictionary(Of String,Object) From {{"components",CInt(doc.Occurrences.Count)},{"relationships",CInt(doc.Relations3d.Count)},{"joints",jointRecords.ToArray()}}
3093: If cardNotes.Count>0 Then row("notes")=cardNotes.ToArray()
3094: stepName = "measure/expect"
3095: If nativeSuffix <> ".asm" Then
3096: Dim measured As Dictionary(Of String, Object) = MeasurePart(doc)
3097: If nativeSuffix=".psm" Then MeasureSheet(doc,measured)
                            row("measured") = measured
3099: Dim misses As List(Of String) = CompareExpected(measured, design("expect"))
                            CompareTwin(id,measured,design("expect"),misses)
                            row("mismatches") = misses
3102: If misses.Count > 0 Then
                                row("status") = "fail"
3104: Throw New Exception(String.Join("; ", misses.ToArray()))
                            End If
                        End If
3107: stepName = "privacy/native"
3108: BlankProperties(doc)
3109: stepName = "SaveAs/native"
3110: doc.SaveAs(Path.Combine(RunFolder, id & nativeSuffix))
3111: stepName = "privacy/STEP"
3112: BlankProperties(doc)
3113: stepName = "SaveAs/STEP"
3114: doc.SaveAs(Path.Combine(RunFolder, id & ".step"))
3115: If nativeSuffix <> ".asm" Then CompleteStepBodies(app, doc, id, row)
                        For Each suffix As String In New String() {nativeSuffix, ".step"}
3117: Dim saved As New FileInfo(Path.Combine(RunFolder, id & suffix))
3118: If Not saved.Exists OrElse saved.Length = 0 Then Throw New Exception("Save did not produce " & id & suffix)
                        Next
                        row("status") = "ok"
                        row("error") = ""
                        row("files") = New String() {id & nativeSuffix, id & ".step"}
3123: If nativeSuffix<>".asm" Then acceptedMeasurements(id)=CType(row("measured"),Dictionary(Of String,Object))
                    End If
                Catch ex As Exception
                    LogDispatchFailure(ex, stepName)
3127: Dim location As Integer = Erl()
3128: If ex.Data.Contains("FixtureLine") Then location = CInt(ex.Data("FixtureLine"))
3129: Dim errorText As String = id & ": " & stepName & ": line " & CStr(location) & ": " & SafeError(ex)
                    File.AppendAllText(Path.Combine(RunFolder, "FixtureBuilder.log"), errorText & Environment.NewLine)
3131: If CStr(row("status")) <> "fail" Then row("status") = If(ex.Data.Contains("ExpectationMismatch"),"fail",If(ex.Data.Contains("NotScripted"),"not_scripted","failed"))
3132: If nativeSuffix=".asm" Then row("joints")=jointRecords.ToArray()
                    row("error") = If(ex.Data.Contains("NotScripted"), SafeError(ex), errorText)
                Finally
3135: If doc IsNot Nothing Then
                        Try
3137: stepName = "Close"
3138: doc.Close(False, System.Reflection.Missing.Value, False)
                        Catch ex As Exception
3140: Dim errorText As String = id & ": Close: line " & CStr(Erl()) & ": " & SafeError(ex)
                            File.AppendAllText(Path.Combine(RunFolder, "FixtureBuilder.log"), errorText & Environment.NewLine)
                            row("status") = "failed"
                            row("error") = If(CStr(row("error")) = "", errorText, CStr(row("error")) & "; " & errorText)
                        End Try
                    End If
3146: If CStr(row("status")) = "ok" AndAlso nativeSuffix <> ".dft" Then
                        Try
                            Readback(app, id, nativeSuffix, row)
                        Catch ex As Exception
3150: Dim location As Integer = Erl()
3151: If ex.Data.Contains("FixtureLine") Then location = CInt(ex.Data("FixtureLine"))
3152: Dim errorText As String = id & ": " & stepName & ": line " & CStr(location) & ": " & SafeError(ex)
                            File.AppendAllText(Path.Combine(RunFolder, "FixtureBuilder.log"), errorText & Environment.NewLine)
                            row("status") = "failed"
                            row("error") = errorText
                        End Try
                    End If
3158: If CStr(row("status")) = "failed" OrElse CStr(row("status")) = "fail" OrElse (CStr(row("status")) = "not_scripted" AndAlso CBool(design("scripted"))) Then
                        ' Close first: Windows may lock a partially saved document.
                        For Each suffix As String In New String() {nativeSuffix, ".step", ".pdf", ".dxf", ".zip"}
                            Try
                                File.Delete(Path.Combine(RunFolder, id & suffix))
                            Catch ex As Exception
3164: Dim errorText As String = id & ": cleanup: line " & CStr(Erl()) & ": " & SafeError(ex)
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
3186: Dim arc10, arc6, arc8, axial18, axial6, axis12, axis7, axisline11, axisline6, bend18, bend21, bend34, chamfer14, chamfer15, chamfer16, circle10, circle14, circle15, circle16, circle4, circle5, componentmodel10, componentmodel12, componentmodel13, componentmodel15, componentmodel16, componentmodel19, componentmodel20, componentmodel22, componentmodel23, componentmodel6, componentmodel7, componentmodel9, corner13, diagnostic13, diagnostic16, dimension11, dimension12, dimension13, dimension14, dimension15, dimension16, dimension17, dimension18, dimension19, dimension20, dimension21, dimension22, dimension24, dimension25, dimension28, dimension29, dimension5, dimension6, dimension7, dimension8, dimension9, edge10, edge12, edge13, edge14, edge15, edge16, edge23, edge26, edge27, edge28, edge29, edge7, extent13, face10, face11, face12, face13, face14, face15, face16, face17, face19, face20, face21, face22, face23, face24, face7, face8, face9, feature10, feature12, feature14, feature16, feature18, feature19, feature20, feature22, feature24, feature25, feature27, feature31, feature7, feature8, feature9, filename1, filename13, filename2, filename4, filename5, flange14, flange17, ground15, ground3, ground4, ground5, ground6, hem17, hole16, hole19, hole20, hole24, hole26, holedata15, holedata18, holedata19, holedata23, holedata25, line10, line11, line12, line13, line14, line15, line16, line17, line18, line19, line20, line21, line22, line23, line24, line25, line26, line27, line4, line5, line6, line7, line8, line9, mirror20, mirror27, mirror28, mirror33, model, occurrence14, occurrence2, occurrence3, occurrence4, occurrence5, occurrence6, path1, pattern19, pattern22, pattern23, plane1, plane10, plane11, plane12, plane13, plane14, plane15, plane16, plane17, plane18, plane19, plane2, plane20, plane21, plane22, plane24, plane25, plane26, plane27, plane3, plane32, plane4, plane5, point13, point16, point17, point21, point23, profile12, profile13, profile14, profile15, profile16, profile17, profile19, profile20, profile22, profile23, profile3, profile4, profile7, ps11, ps12, ps13, ps14, ps15, ps16, ps18, ps19, ps2, ps21, ps22, ps3, ps6, rebend20, rebend33, reference11, reference12, reference14, reference15, reference17, reference18, reference21, reference22, reference24, reference25, reference8, reference9, relation12, relation13, relation14, relation19, relation25, relation26, relation7, round13, round14, round15, round16, round17, round30, spline4, surface21, thinwall13, unbend16, validation10, validation12, validation14, validation16, validation17, validation18, validation20, validation21, validation22, validation23, validation24, validation26, validation30, validation5, validation6, validation7, validation8, vertex14, vertex15, volume11, volume12, volume13, volume14, volume15, volume16, volume17, volume18, volume19, volume20, volume21, volume22, volume23, volume24, volume25, volume26, volume27, volume28, volume29, volume31, volume32, volume34, volume35, volume6, volume7, volume8, volume9, width114, width215 As Object
3187: Dim array1, array10, array100, array101, array102, array103, array104, array105, array106, array107, array108, array109, array11, array110, array111, array112, array113, array114, array115, array116, array117, array118, array119, array12, array120, array121, array122, array123, array124, array125, array126, array127, array128, array129, array13, array130, array131, array132, array133, array134, array135, array136, array137, array138, array139, array14, array140, array141, array142, array143, array144, array145, array146, array147, array148, array149, array15, array150, array151, array152, array153, array154, array155, array156, array157, array158, array159, array16, array160, array161, array162, array163, array164, array165, array166, array167, array168, array169, array17, array170, array171, array172, array173, array174, array175, array176, array177, array178, array179, array18, array180, array181, array182, array183, array184, array185, array186, array187, array188, array189, array19, array190, array191, array192, array193, array194, array195, array196, array197, array198, array199, array2, array20, array200, array201, array202, array203, array204, array205, array206, array207, array208, array209, array21, array210, array211, array212, array213, array214, array215, array216, array217, array218, array219, array22, array220, array221, array222, array223, array224, array225, array226, array227, array228, array229, array23, array230, array231, array232, array233, array234, array235, array236, array237, array238, array239, array24, array240, array241, array242, array243, array244, array245, array246, array247, array248, array249, array25, array250, array251, array252, array253, array254, array255, array256, array257, array258, array259, array26, array260, array261, array262, array263, array264, array265, array266, array267, array268, array269, array27, array270, array271, array272, array273, array274, array275, array276, array277, array278, array279, array28, array280, array281, array282, array283, array284, array285, array286, array287, array288, array289, array29, array290, array291, array292, array293, array294, array295, array296, array297, array298, array299, array3, array30, array300, array301, array302, array303, array304, array305, array306, array307, array308, array309, array31, array310, array311, array312, array313, array314, array315, array316, array317, array318, array319, array32, array320, array321, array322, array323, array324, array325, array326, array327, array328, array329, array33, array330, array331, array34, array35, array36, array37, array38, array39, array4, array40, array41, array42, array43, array44, array45, array46, array47, array48, array49, array5, array50, array51, array52, array53, array54, array55, array56, array57, array58, array59, array6, array60, array61, array62, array63, array64, array65, array66, array67, array68, array69, array7, array70, array71, array72, array73, array74, array75, array76, array77, array78, array79, array8, array80, array81, array82, array83, array84, array85, array86, array87, array88, array89, array9, array90, array91, array92, array93, array94, array95, array96, array97, array98, array99 As Array
        Try
        flangeDiagnosticText = ""
        jointRecords.Clear()
        Select Case id
            Case "P01a"
3193: stepName = "helpers.BasePlane"
3194: plane1 = BasePlane(doc, "XY")
3195: stepName = "doc.ProfileSets.Add"
3196: ps2 = doc.ProfileSets.Add()
3197: stepName = "ps2.Profiles.Add"
3198: profile3 = ps2.Profiles.Add(plane1)
3199: stepName = "profile3.Lines2d.AddBy2Points"
3200: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
3201: stepName = "profile3.Lines2d.AddBy2Points"
3202: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
3203: stepName = "profile3.Lines2d.AddBy2Points"
3204: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
3205: stepName = "profile3.Lines2d.AddBy2Points"
3206: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
3207: stepName = "profile3.Relations2d.AddKeypoint"
3208: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
3209: stepName = "profile3.Relations2d.AddKeypoint"
3210: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
3211: stepName = "profile3.Relations2d.AddKeypoint"
3212: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
3213: stepName = "profile3.Relations2d.AddKeypoint"
3214: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
3215: stepName = "profile3.Relations2d.AddFix"
3216: profile3.Relations2d.AddFix(line4)
3217: stepName = "profile3.Relations2d.AddFix"
3218: profile3.Relations2d.AddFix(line6)
3219: stepName = "profile3.Dimensions.Constraint"
3220: profile3.Dimensions.Constraint = False
3221: stepName = "profile3.Dimensions.AddLength"
3222: dimension8 = profile3.Dimensions.AddLength(line4)
3223: stepName = "profile3.Dimensions.AddLength"
3224: dimension9 = profile3.Dimensions.AddLength(line5)
3225: stepName = "profile3.End"
3226: validation10 = profile3.[End](12)
3227: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
3228: stepName = "profile3.Visible"
3229: profile3.Visible = False
3230: stepName = "helpers.BodyVolume"
3231: volume11 = BodyVolume(doc)
3232: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
3233: array1 = TypedArray("Profile", New Object() {profile3})
3234: model = doc.Models.AddFiniteExtrudedProtrusion(1, array1, PlaneSide(plane1, 2, 2), 0.01)
3235: stepName = "helpers.CheckFeature"
3236: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
3237: stepName = "model.ExtrudedProtrusions.Item"
3238: feature12 = model.ExtrudedProtrusions.Item(1)
            Case "P01b"
3240: stepName = "helpers.BasePlane"
3241: plane1 = BasePlane(doc, "XY")
3242: stepName = "doc.ProfileSets.Add"
3243: ps2 = doc.ProfileSets.Add()
3244: stepName = "ps2.Profiles.Add"
3245: profile3 = ps2.Profiles.Add(plane1)
3246: stepName = "profile3.Lines2d.AddBy2Points"
3247: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
3248: stepName = "profile3.Lines2d.AddBy2Points"
3249: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
3250: stepName = "profile3.Lines2d.AddBy2Points"
3251: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
3252: stepName = "profile3.Lines2d.AddBy2Points"
3253: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
3254: stepName = "profile3.Relations2d.AddKeypoint"
3255: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
3256: stepName = "profile3.Relations2d.AddKeypoint"
3257: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
3258: stepName = "profile3.Relations2d.AddKeypoint"
3259: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
3260: stepName = "profile3.Relations2d.AddKeypoint"
3261: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
3262: stepName = "profile3.Relations2d.AddFix"
3263: profile3.Relations2d.AddFix(line4)
3264: stepName = "profile3.Relations2d.AddFix"
3265: profile3.Relations2d.AddFix(line6)
3266: stepName = "profile3.Dimensions.Constraint"
3267: profile3.Dimensions.Constraint = False
3268: stepName = "profile3.Dimensions.AddLength"
3269: dimension8 = profile3.Dimensions.AddLength(line4)
3270: stepName = "profile3.Dimensions.AddLength"
3271: dimension9 = profile3.Dimensions.AddLength(line5)
3272: stepName = "profile3.End"
3273: validation10 = profile3.[End](12)
3274: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
3275: stepName = "profile3.Visible"
3276: profile3.Visible = False
3277: stepName = "helpers.BodyVolume"
3278: volume11 = BodyVolume(doc)
3279: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
3280: array2 = TypedArray("Profile", New Object() {profile3})
3281: model = doc.Models.AddFiniteExtrudedProtrusion(1, array2, PlaneSide(plane1, 2, 2), 0.012)
3282: stepName = "helpers.CheckFeature"
3283: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
3284: stepName = "model.ExtrudedProtrusions.Item"
3285: feature12 = model.ExtrudedProtrusions.Item(1)
            Case "P02a"
3287: stepName = "helpers.BasePlane"
3288: plane1 = BasePlane(doc, "XZ")
3289: stepName = "doc.ProfileSets.Add"
3290: ps2 = doc.ProfileSets.Add()
3291: stepName = "ps2.Profiles.Add"
3292: profile3 = ps2.Profiles.Add(plane1)
3293: stepName = "profile3.Lines2d.AddBy2Points"
3294: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1))
3295: stepName = "profile3.Lines2d.AddBy2Points"
3296: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.04, 0), Coordinate(profile3, 0.03, 0.0, 0.04, 1))
3297: stepName = "profile3.Lines2d.AddBy2Points"
3298: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.0, 0.04, 0), Coordinate(profile3, 0.03, 0.0, 0.04, 1), Coordinate(profile3, 0.02, 0.0, 0.04, 0), Coordinate(profile3, 0.02, 0.0, 0.04, 1))
3299: stepName = "profile3.Lines2d.AddBy2Points"
3300: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.0, 0.04, 0), Coordinate(profile3, 0.02, 0.0, 0.04, 1), Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1))
3301: stepName = "profile3.Relations2d.AddKeypoint"
3302: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
3303: stepName = "profile3.Relations2d.AddKeypoint"
3304: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
3305: stepName = "profile3.Relations2d.AddKeypoint"
3306: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
3307: stepName = "profile3.Relations2d.AddKeypoint"
3308: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
3309: stepName = "profile3.Relations2d.AddFix"
3310: profile3.Relations2d.AddFix(line4)
3311: stepName = "profile3.Relations2d.AddFix"
3312: profile3.Relations2d.AddFix(line6)
3313: stepName = "profile3.Dimensions.Constraint"
3314: profile3.Dimensions.Constraint = False
3315: stepName = "profile3.Dimensions.AddLength"
3316: dimension8 = profile3.Dimensions.AddLength(line4)
3317: stepName = "profile3.Dimensions.AddLength"
3318: dimension9 = profile3.Dimensions.AddLength(line5)
3319: stepName = "profile3.End"
3320: validation10 = profile3.[End](12)
3321: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
3322: stepName = "profile3.Visible"
3323: profile3.Visible = False
3324: stepName = "profile3.Lines2d.AddBy2Points"
3325: axisline11 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.1, 0), Coordinate(profile3, 0.0, 0.0, 0.1, 1))
3326: stepName = "profile3.SetAxisOfRevolution"
3327: axis12 = profile3.SetAxisOfRevolution(axisline11)
3328: stepName = "helpers.BodyVolume"
3329: volume13 = BodyVolume(doc)
3330: stepName = "doc.Models.AddFiniteRevolvedProtrusion"
3331: array3 = TypedArray("Profile", New Object() {profile3})
3332: model = doc.Models.AddFiniteRevolvedProtrusion(1, array3, axis12, 2, 6.283185307179586)
3333: stepName = "helpers.CheckFeature"
3334: CheckFeature(doc, model, volume13, "add", "doc.Models.AddFiniteRevolvedProtrusion", True)
3335: stepName = "model.RevolvedProtrusions.Item"
3336: feature14 = model.RevolvedProtrusions.Item(1)
            Case "P02b"
3338: stepName = "helpers.BasePlane"
3339: plane1 = BasePlane(doc, "XZ")
3340: stepName = "doc.ProfileSets.Add"
3341: ps2 = doc.ProfileSets.Add()
3342: stepName = "ps2.Profiles.Add"
3343: profile3 = ps2.Profiles.Add(plane1)
3344: stepName = "profile3.Lines2d.AddBy2Points"
3345: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1))
3346: stepName = "profile3.Lines2d.AddBy2Points"
3347: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.04, 0), Coordinate(profile3, 0.03, 0.0, 0.04, 1))
3348: stepName = "profile3.Lines2d.AddBy2Points"
3349: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.0, 0.04, 0), Coordinate(profile3, 0.03, 0.0, 0.04, 1), Coordinate(profile3, 0.02, 0.0, 0.04, 0), Coordinate(profile3, 0.02, 0.0, 0.04, 1))
3350: stepName = "profile3.Lines2d.AddBy2Points"
3351: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.0, 0.04, 0), Coordinate(profile3, 0.02, 0.0, 0.04, 1), Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1))
3352: stepName = "profile3.Relations2d.AddKeypoint"
3353: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
3354: stepName = "profile3.Relations2d.AddKeypoint"
3355: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
3356: stepName = "profile3.Relations2d.AddKeypoint"
3357: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
3358: stepName = "profile3.Relations2d.AddKeypoint"
3359: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
3360: stepName = "profile3.Relations2d.AddFix"
3361: profile3.Relations2d.AddFix(line4)
3362: stepName = "profile3.Relations2d.AddFix"
3363: profile3.Relations2d.AddFix(line6)
3364: stepName = "profile3.Dimensions.Constraint"
3365: profile3.Dimensions.Constraint = False
3366: stepName = "profile3.Dimensions.AddLength"
3367: dimension8 = profile3.Dimensions.AddLength(line4)
3368: stepName = "profile3.Dimensions.AddLength"
3369: dimension9 = profile3.Dimensions.AddLength(line5)
3370: stepName = "profile3.End"
3371: validation10 = profile3.[End](12)
3372: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
3373: stepName = "profile3.Visible"
3374: profile3.Visible = False
3375: stepName = "profile3.Lines2d.AddBy2Points"
3376: axisline11 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.1, 0), Coordinate(profile3, 0.0, 0.0, 0.1, 1))
3377: stepName = "profile3.SetAxisOfRevolution"
3378: axis12 = profile3.SetAxisOfRevolution(axisline11)
3379: stepName = "helpers.BodyVolume"
3380: volume13 = BodyVolume(doc)
3381: stepName = "doc.Models.AddFiniteRevolvedProtrusion"
3382: array4 = TypedArray("Profile", New Object() {profile3})
3383: model = doc.Models.AddFiniteRevolvedProtrusion(1, array4, axis12, 2, 4.71238898038469)
3384: stepName = "helpers.CheckFeature"
3385: CheckFeature(doc, model, volume13, "add", "doc.Models.AddFiniteRevolvedProtrusion", True)
3386: stepName = "model.RevolvedProtrusions.Item"
3387: feature14 = model.RevolvedProtrusions.Item(1)
            Case "P03a"
3389: stepName = "helpers.BasePlane"
3390: plane1 = BasePlane(doc, "XY")
3391: stepName = "doc.ProfileSets.Add"
3392: ps2 = doc.ProfileSets.Add()
3393: stepName = "ps2.Profiles.Add"
3394: profile3 = ps2.Profiles.Add(plane1)
3395: stepName = "profile3.Lines2d.AddBy2Points"
3396: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
3397: stepName = "profile3.Lines2d.AddBy2Points"
3398: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
3399: stepName = "profile3.Lines2d.AddBy2Points"
3400: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
3401: stepName = "profile3.Lines2d.AddBy2Points"
3402: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
3403: stepName = "profile3.Relations2d.AddKeypoint"
3404: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
3405: stepName = "profile3.Relations2d.AddKeypoint"
3406: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
3407: stepName = "profile3.Relations2d.AddKeypoint"
3408: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
3409: stepName = "profile3.Relations2d.AddKeypoint"
3410: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
3411: stepName = "profile3.Relations2d.AddFix"
3412: profile3.Relations2d.AddFix(line4)
3413: stepName = "profile3.Relations2d.AddFix"
3414: profile3.Relations2d.AddFix(line6)
3415: stepName = "profile3.Dimensions.Constraint"
3416: profile3.Dimensions.Constraint = False
3417: stepName = "profile3.Dimensions.AddLength"
3418: dimension8 = profile3.Dimensions.AddLength(line4)
3419: stepName = "profile3.Dimensions.AddLength"
3420: dimension9 = profile3.Dimensions.AddLength(line5)
3421: stepName = "profile3.End"
3422: validation10 = profile3.[End](12)
3423: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
3424: stepName = "profile3.Visible"
3425: profile3.Visible = False
3426: stepName = "helpers.BodyVolume"
3427: volume11 = BodyVolume(doc)
3428: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
3429: array5 = TypedArray("Profile", New Object() {profile3})
3430: model = doc.Models.AddFiniteExtrudedProtrusion(1, array5, PlaneSide(plane1, 2, 2), 0.01)
3431: stepName = "helpers.CheckFeature"
3432: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
3433: stepName = "model.ExtrudedProtrusions.Item"
3434: feature12 = model.ExtrudedProtrusions.Item(1)
3435: stepName = "helpers.FaceAt"
3436: face13 = FaceAt(model, 0.0, 0.0, 0.01, 0, 0, 1)
3437: stepName = "doc.RefPlanes.AddParallelByDistance"
3438: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
3439: stepName = "doc.ProfileSets.Add"
3440: ps15 = doc.ProfileSets.Add()
3441: stepName = "ps15.Profiles.Add"
3442: profile16 = ps15.Profiles.Add(plane14)
3443: stepName = "profile16.Holes2d.Add"
3444: point17 = profile16.Holes2d.Add(Coordinate(profile16, 0.0, 0.0, 0.01, 0), Coordinate(profile16, 0.0, 0.0, 0.01, 1))
3445: stepName = "profile16.End"
3446: validation18 = profile16.[End](1)
3447: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
3448: stepName = "profile16.Visible"
3449: profile16.Visible = False
3450: stepName = "doc.HoleDataCollection.Add"
3451: holedata19 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.005, 0.0, 0.0, 0.0, 0.0, 0)
3452: stepName = "helpers.BodyVolume"
3453: volume21 = BodyVolume(doc)
3454: stepName = "model.Holes.AddThroughAll"
3455: hole20 = model.Holes.AddThroughAll(profile16, 1, holedata19)
3456: stepName = "helpers.CheckFeature"
3457: CheckFeature(doc, hole20, volume21, "change", "model.Holes.AddThroughAll", False)
            Case "P03b"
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
3499: array6 = TypedArray("Profile", New Object() {profile3})
3500: model = doc.Models.AddFiniteExtrudedProtrusion(1, array6, PlaneSide(plane1, 2, 2), 0.01)
3501: stepName = "helpers.CheckFeature"
3502: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
3503: stepName = "model.ExtrudedProtrusions.Item"
3504: feature12 = model.ExtrudedProtrusions.Item(1)
3505: stepName = "helpers.FaceAt"
3506: face13 = FaceAt(model, 0.0, 0.0, 0.01, 0, 0, 1)
3507: stepName = "doc.RefPlanes.AddParallelByDistance"
3508: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
3509: stepName = "doc.ProfileSets.Add"
3510: ps15 = doc.ProfileSets.Add()
3511: stepName = "ps15.Profiles.Add"
3512: profile16 = ps15.Profiles.Add(plane14)
3513: stepName = "profile16.Holes2d.Add"
3514: point17 = profile16.Holes2d.Add(Coordinate(profile16, 0.0, 0.0, 0.01, 0), Coordinate(profile16, 0.0, 0.0, 0.01, 1))
3515: stepName = "profile16.End"
3516: validation18 = profile16.[End](1)
3517: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
3518: stepName = "profile16.Visible"
3519: profile16.Visible = False
3520: stepName = "doc.HoleDataCollection.Add"
3521: holedata19 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igCounterboreHole"), 0.005, 0.009, 0.003, 0.0, 0.0, 0)
3522: stepName = "helpers.BodyVolume"
3523: volume21 = BodyVolume(doc)
3524: stepName = "model.Holes.AddThroughAll"
3525: hole20 = model.Holes.AddThroughAll(profile16, 1, holedata19)
3526: stepName = "helpers.CheckFeature"
3527: CheckFeature(doc, hole20, volume21, "change", "model.Holes.AddThroughAll", False)
            Case "P04a"
3529: stepName = "helpers.BasePlane"
3530: plane1 = BasePlane(doc, "XY")
3531: stepName = "doc.ProfileSets.Add"
3532: ps2 = doc.ProfileSets.Add()
3533: stepName = "ps2.Profiles.Add"
3534: profile3 = ps2.Profiles.Add(plane1)
3535: stepName = "profile3.Lines2d.AddBy2Points"
3536: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
3537: stepName = "profile3.Lines2d.AddBy2Points"
3538: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
3539: stepName = "profile3.Lines2d.AddBy2Points"
3540: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
3541: stepName = "profile3.Lines2d.AddBy2Points"
3542: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
3543: stepName = "profile3.Relations2d.AddKeypoint"
3544: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
3545: stepName = "profile3.Relations2d.AddKeypoint"
3546: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
3547: stepName = "profile3.Relations2d.AddKeypoint"
3548: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
3549: stepName = "profile3.Relations2d.AddKeypoint"
3550: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
3551: stepName = "profile3.Relations2d.AddFix"
3552: profile3.Relations2d.AddFix(line4)
3553: stepName = "profile3.Relations2d.AddFix"
3554: profile3.Relations2d.AddFix(line6)
3555: stepName = "profile3.Dimensions.Constraint"
3556: profile3.Dimensions.Constraint = False
3557: stepName = "profile3.Dimensions.AddLength"
3558: dimension8 = profile3.Dimensions.AddLength(line4)
3559: stepName = "profile3.Dimensions.AddLength"
3560: dimension9 = profile3.Dimensions.AddLength(line5)
3561: stepName = "profile3.End"
3562: validation10 = profile3.[End](12)
3563: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
3564: stepName = "profile3.Visible"
3565: profile3.Visible = False
3566: stepName = "helpers.BodyVolume"
3567: volume11 = BodyVolume(doc)
3568: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
3569: array7 = TypedArray("Profile", New Object() {profile3})
3570: model = doc.Models.AddFiniteExtrudedProtrusion(1, array7, PlaneSide(plane1, 2, 2), 0.01)
3571: stepName = "helpers.CheckFeature"
3572: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
3573: stepName = "model.ExtrudedProtrusions.Item"
3574: feature12 = model.ExtrudedProtrusions.Item(1)
3575: stepName = "helpers.EdgeAt"
3576: edge13 = EdgeAt(model, 0.01, 0.015, 0.005, 2)
3577: stepName = "helpers.BodyVolume"
3578: volume15 = BodyVolume(doc)
3579: stepName = "model.Rounds.Add"
3580: array8 = TypedArray("Edge", New Object() {edge13})
3581: array9 = TypedArray("Double", New Object() {0.002})
3582: round14 = model.Rounds.Add(1, array8, array9)
3583: stepName = "helpers.CheckFeature"
3584: CheckFeature(doc, round14, volume15, "change", "model.Rounds.Add", False)
            Case "P04b"
3586: stepName = "helpers.BasePlane"
3587: plane1 = BasePlane(doc, "XY")
3588: stepName = "doc.ProfileSets.Add"
3589: ps2 = doc.ProfileSets.Add()
3590: stepName = "ps2.Profiles.Add"
3591: profile3 = ps2.Profiles.Add(plane1)
3592: stepName = "profile3.Lines2d.AddBy2Points"
3593: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
3594: stepName = "profile3.Lines2d.AddBy2Points"
3595: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
3596: stepName = "profile3.Lines2d.AddBy2Points"
3597: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
3598: stepName = "profile3.Lines2d.AddBy2Points"
3599: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
3600: stepName = "profile3.Relations2d.AddKeypoint"
3601: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
3602: stepName = "profile3.Relations2d.AddKeypoint"
3603: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
3604: stepName = "profile3.Relations2d.AddKeypoint"
3605: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
3606: stepName = "profile3.Relations2d.AddKeypoint"
3607: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
3608: stepName = "profile3.Relations2d.AddFix"
3609: profile3.Relations2d.AddFix(line4)
3610: stepName = "profile3.Relations2d.AddFix"
3611: profile3.Relations2d.AddFix(line6)
3612: stepName = "profile3.Dimensions.Constraint"
3613: profile3.Dimensions.Constraint = False
3614: stepName = "profile3.Dimensions.AddLength"
3615: dimension8 = profile3.Dimensions.AddLength(line4)
3616: stepName = "profile3.Dimensions.AddLength"
3617: dimension9 = profile3.Dimensions.AddLength(line5)
3618: stepName = "profile3.End"
3619: validation10 = profile3.[End](12)
3620: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
3621: stepName = "profile3.Visible"
3622: profile3.Visible = False
3623: stepName = "helpers.BodyVolume"
3624: volume11 = BodyVolume(doc)
3625: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
3626: array10 = TypedArray("Profile", New Object() {profile3})
3627: model = doc.Models.AddFiniteExtrudedProtrusion(1, array10, PlaneSide(plane1, 2, 2), 0.01)
3628: stepName = "helpers.CheckFeature"
3629: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
3630: stepName = "model.ExtrudedProtrusions.Item"
3631: feature12 = model.ExtrudedProtrusions.Item(1)
3632: stepName = "helpers.EdgeAt"
3633: edge13 = EdgeAt(model, 0.01, 0.015, 0.005, 2)
3634: stepName = "helpers.BodyVolume"
3635: volume15 = BodyVolume(doc)
3636: stepName = "model.Rounds.Add"
3637: array11 = TypedArray("Edge", New Object() {edge13})
3638: array12 = TypedArray("Double", New Object() {0.003})
3639: round14 = model.Rounds.Add(1, array11, array12)
3640: stepName = "helpers.CheckFeature"
3641: CheckFeature(doc, round14, volume15, "change", "model.Rounds.Add", False)
            Case "P04c"
3643: stepName = "helpers.BasePlane"
3644: plane1 = BasePlane(doc, "XY")
3645: stepName = "doc.ProfileSets.Add"
3646: ps2 = doc.ProfileSets.Add()
3647: stepName = "ps2.Profiles.Add"
3648: profile3 = ps2.Profiles.Add(plane1)
3649: stepName = "profile3.Lines2d.AddBy2Points"
3650: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
3651: stepName = "profile3.Lines2d.AddBy2Points"
3652: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
3653: stepName = "profile3.Lines2d.AddBy2Points"
3654: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
3655: stepName = "profile3.Lines2d.AddBy2Points"
3656: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
3657: stepName = "profile3.Relations2d.AddKeypoint"
3658: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
3659: stepName = "profile3.Relations2d.AddKeypoint"
3660: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
3661: stepName = "profile3.Relations2d.AddKeypoint"
3662: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
3663: stepName = "profile3.Relations2d.AddKeypoint"
3664: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
3665: stepName = "profile3.Relations2d.AddFix"
3666: profile3.Relations2d.AddFix(line4)
3667: stepName = "profile3.Relations2d.AddFix"
3668: profile3.Relations2d.AddFix(line6)
3669: stepName = "profile3.Dimensions.Constraint"
3670: profile3.Dimensions.Constraint = False
3671: stepName = "profile3.Dimensions.AddLength"
3672: dimension8 = profile3.Dimensions.AddLength(line4)
3673: stepName = "profile3.Dimensions.AddLength"
3674: dimension9 = profile3.Dimensions.AddLength(line5)
3675: stepName = "profile3.End"
3676: validation10 = profile3.[End](12)
3677: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
3678: stepName = "profile3.Visible"
3679: profile3.Visible = False
3680: stepName = "helpers.BodyVolume"
3681: volume11 = BodyVolume(doc)
3682: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
3683: array13 = TypedArray("Profile", New Object() {profile3})
3684: model = doc.Models.AddFiniteExtrudedProtrusion(1, array13, PlaneSide(plane1, 2, 2), 0.01)
3685: stepName = "helpers.CheckFeature"
3686: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
3687: stepName = "model.ExtrudedProtrusions.Item"
3688: feature12 = model.ExtrudedProtrusions.Item(1)
3689: stepName = "helpers.EdgeAt"
3690: edge13 = EdgeAt(model, 0.01, 0.015, 0.005, 2)
3691: stepName = "helpers.EdgeAt"
3692: edge14 = EdgeAt(model, -0.01, 0.015, 0.005, 2)
3693: stepName = "helpers.BodyVolume"
3694: volume16 = BodyVolume(doc)
3695: stepName = "model.Rounds.Add"
3696: array14 = TypedArray("Edge", New Object() {edge13, edge14})
3697: array15 = TypedArray("Double", New Object() {0.002, 0.002})
3698: round15 = model.Rounds.Add(2, array14, array15)
3699: stepName = "helpers.CheckFeature"
3700: CheckFeature(doc, round15, volume16, "change", "model.Rounds.Add", False)
            Case "P04d"
3702: stepName = "helpers.BasePlane"
3703: plane1 = BasePlane(doc, "XY")
3704: stepName = "doc.ProfileSets.Add"
3705: ps2 = doc.ProfileSets.Add()
3706: stepName = "ps2.Profiles.Add"
3707: profile3 = ps2.Profiles.Add(plane1)
3708: stepName = "profile3.Lines2d.AddBy2Points"
3709: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
3710: stepName = "profile3.Lines2d.AddBy2Points"
3711: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
3712: stepName = "profile3.Lines2d.AddBy2Points"
3713: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
3714: stepName = "profile3.Lines2d.AddBy2Points"
3715: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
3716: stepName = "profile3.Relations2d.AddKeypoint"
3717: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
3718: stepName = "profile3.Relations2d.AddKeypoint"
3719: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
3720: stepName = "profile3.Relations2d.AddKeypoint"
3721: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
3722: stepName = "profile3.Relations2d.AddKeypoint"
3723: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
3724: stepName = "profile3.Relations2d.AddFix"
3725: profile3.Relations2d.AddFix(line4)
3726: stepName = "profile3.Relations2d.AddFix"
3727: profile3.Relations2d.AddFix(line6)
3728: stepName = "profile3.Dimensions.Constraint"
3729: profile3.Dimensions.Constraint = False
3730: stepName = "profile3.Dimensions.AddLength"
3731: dimension8 = profile3.Dimensions.AddLength(line4)
3732: stepName = "profile3.Dimensions.AddLength"
3733: dimension9 = profile3.Dimensions.AddLength(line5)
3734: stepName = "profile3.End"
3735: validation10 = profile3.[End](12)
3736: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
3737: stepName = "profile3.Visible"
3738: profile3.Visible = False
3739: stepName = "helpers.BodyVolume"
3740: volume11 = BodyVolume(doc)
3741: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
3742: array16 = TypedArray("Profile", New Object() {profile3})
3743: model = doc.Models.AddFiniteExtrudedProtrusion(1, array16, PlaneSide(plane1, 2, 2), 0.01)
3744: stepName = "helpers.CheckFeature"
3745: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
3746: stepName = "model.ExtrudedProtrusions.Item"
3747: feature12 = model.ExtrudedProtrusions.Item(1)
3748: stepName = "helpers.EdgeAt"
3749: edge13 = EdgeAt(model, 0.01, 0.015, 0.005, 2)
3750: stepName = "helpers.VertexAt"
3751: vertex14 = VertexAt(edge13, 0.01, 0.015, 0.0)
3752: stepName = "helpers.VertexAt"
3753: vertex15 = VertexAt(edge13, 0.01, 0.015, 0.01)
3754: stepName = "helpers.BodyVolume"
3755: volume17 = BodyVolume(doc)
3756: stepName = "model.Rounds.AddVariable"
3757: array17 = TypedArray("Edge", New Object() {edge13})
3758: array18 = TypedArray("Vertex", New Object() {vertex14, vertex15})
3759: array19 = TypedArray("Double", New Object() {0.001, 0.003})
3760: round16 = model.Rounds.AddVariable(1, array17, 2, array18, array19)
3761: stepName = "helpers.CheckFeature"
3762: CheckFeature(doc, round16, volume17, "change", "model.Rounds.AddVariable", False)
            Case "P04e"
3764: stepName = "helpers.BasePlane"
3765: plane1 = BasePlane(doc, "XY")
3766: stepName = "doc.ProfileSets.Add"
3767: ps2 = doc.ProfileSets.Add()
3768: stepName = "ps2.Profiles.Add"
3769: profile3 = ps2.Profiles.Add(plane1)
3770: stepName = "profile3.Lines2d.AddBy2Points"
3771: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
3772: stepName = "profile3.Lines2d.AddBy2Points"
3773: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
3774: stepName = "profile3.Lines2d.AddBy2Points"
3775: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
3776: stepName = "profile3.Lines2d.AddBy2Points"
3777: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
3778: stepName = "profile3.Relations2d.AddKeypoint"
3779: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
3780: stepName = "profile3.Relations2d.AddKeypoint"
3781: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
3782: stepName = "profile3.Relations2d.AddKeypoint"
3783: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
3784: stepName = "profile3.Relations2d.AddKeypoint"
3785: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
3786: stepName = "profile3.Relations2d.AddFix"
3787: profile3.Relations2d.AddFix(line4)
3788: stepName = "profile3.Relations2d.AddFix"
3789: profile3.Relations2d.AddFix(line6)
3790: stepName = "profile3.Dimensions.Constraint"
3791: profile3.Dimensions.Constraint = False
3792: stepName = "profile3.Dimensions.AddLength"
3793: dimension8 = profile3.Dimensions.AddLength(line4)
3794: stepName = "profile3.Dimensions.AddLength"
3795: dimension9 = profile3.Dimensions.AddLength(line5)
3796: stepName = "profile3.End"
3797: validation10 = profile3.[End](12)
3798: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
3799: stepName = "profile3.Visible"
3800: profile3.Visible = False
3801: stepName = "helpers.BodyVolume"
3802: volume11 = BodyVolume(doc)
3803: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
3804: array20 = TypedArray("Profile", New Object() {profile3})
3805: model = doc.Models.AddFiniteExtrudedProtrusion(1, array20, PlaneSide(plane1, 2, 2), 0.01)
3806: stepName = "helpers.CheckFeature"
3807: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
3808: stepName = "model.ExtrudedProtrusions.Item"
3809: feature12 = model.ExtrudedProtrusions.Item(1)
3810: stepName = "helpers.EdgeAt"
3811: edge13 = EdgeAt(model, 0.01, 0.015, 0.005, 2)
3812: stepName = "helpers.VertexAt"
3813: vertex14 = VertexAt(edge13, 0.01, 0.015, 0.0)
3814: stepName = "helpers.VertexAt"
3815: vertex15 = VertexAt(edge13, 0.01, 0.015, 0.01)
3816: stepName = "helpers.BodyVolume"
3817: volume17 = BodyVolume(doc)
3818: stepName = "model.Rounds.AddVariable"
3819: array21 = TypedArray("Edge", New Object() {edge13})
3820: array22 = TypedArray("Vertex", New Object() {vertex14, vertex15})
3821: array23 = TypedArray("Double", New Object() {0.003, 0.001})
3822: round16 = model.Rounds.AddVariable(1, array21, 2, array22, array23)
3823: stepName = "helpers.CheckFeature"
3824: CheckFeature(doc, round16, volume17, "change", "model.Rounds.AddVariable", False)
            Case "P05a"
3826: stepName = "helpers.BasePlane"
3827: plane1 = BasePlane(doc, "XY")
3828: stepName = "doc.ProfileSets.Add"
3829: ps2 = doc.ProfileSets.Add()
3830: stepName = "ps2.Profiles.Add"
3831: profile3 = ps2.Profiles.Add(plane1)
3832: stepName = "profile3.Lines2d.AddBy2Points"
3833: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
3834: stepName = "profile3.Lines2d.AddBy2Points"
3835: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
3836: stepName = "profile3.Lines2d.AddBy2Points"
3837: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
3838: stepName = "profile3.Lines2d.AddBy2Points"
3839: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
3840: stepName = "profile3.Relations2d.AddKeypoint"
3841: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
3842: stepName = "profile3.Relations2d.AddKeypoint"
3843: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
3844: stepName = "profile3.Relations2d.AddKeypoint"
3845: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
3846: stepName = "profile3.Relations2d.AddKeypoint"
3847: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
3848: stepName = "profile3.Relations2d.AddFix"
3849: profile3.Relations2d.AddFix(line4)
3850: stepName = "profile3.Relations2d.AddFix"
3851: profile3.Relations2d.AddFix(line6)
3852: stepName = "profile3.Dimensions.Constraint"
3853: profile3.Dimensions.Constraint = False
3854: stepName = "profile3.Dimensions.AddLength"
3855: dimension8 = profile3.Dimensions.AddLength(line4)
3856: stepName = "profile3.Dimensions.AddLength"
3857: dimension9 = profile3.Dimensions.AddLength(line5)
3858: stepName = "profile3.End"
3859: validation10 = profile3.[End](12)
3860: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
3861: stepName = "profile3.Visible"
3862: profile3.Visible = False
3863: stepName = "helpers.BodyVolume"
3864: volume11 = BodyVolume(doc)
3865: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
3866: array24 = TypedArray("Profile", New Object() {profile3})
3867: model = doc.Models.AddFiniteExtrudedProtrusion(1, array24, PlaneSide(plane1, 2, 2), 0.01)
3868: stepName = "helpers.CheckFeature"
3869: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
3870: stepName = "model.ExtrudedProtrusions.Item"
3871: feature12 = model.ExtrudedProtrusions.Item(1)
3872: stepName = "helpers.EdgeAt"
3873: edge13 = EdgeAt(model, 0.0, 0.015, 0.01, 0)
3874: stepName = "helpers.BodyVolume"
3875: volume15 = BodyVolume(doc)
3876: stepName = "model.Chamfers.AddEqualSetback"
3877: array25 = TypedArray("Edge", New Object() {edge13})
3878: chamfer14 = model.Chamfers.AddEqualSetback(1, array25, 0.001)
3879: stepName = "helpers.CheckFeature"
3880: CheckFeature(doc, chamfer14, volume15, "change", "model.Chamfers.AddEqualSetback", False)
            Case "P05b"
3882: stepName = "helpers.BasePlane"
3883: plane1 = BasePlane(doc, "XY")
3884: stepName = "doc.ProfileSets.Add"
3885: ps2 = doc.ProfileSets.Add()
3886: stepName = "ps2.Profiles.Add"
3887: profile3 = ps2.Profiles.Add(plane1)
3888: stepName = "profile3.Lines2d.AddBy2Points"
3889: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
3890: stepName = "profile3.Lines2d.AddBy2Points"
3891: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
3892: stepName = "profile3.Lines2d.AddBy2Points"
3893: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
3894: stepName = "profile3.Lines2d.AddBy2Points"
3895: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
3896: stepName = "profile3.Relations2d.AddKeypoint"
3897: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
3898: stepName = "profile3.Relations2d.AddKeypoint"
3899: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
3900: stepName = "profile3.Relations2d.AddKeypoint"
3901: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
3902: stepName = "profile3.Relations2d.AddKeypoint"
3903: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
3904: stepName = "profile3.Relations2d.AddFix"
3905: profile3.Relations2d.AddFix(line4)
3906: stepName = "profile3.Relations2d.AddFix"
3907: profile3.Relations2d.AddFix(line6)
3908: stepName = "profile3.Dimensions.Constraint"
3909: profile3.Dimensions.Constraint = False
3910: stepName = "profile3.Dimensions.AddLength"
3911: dimension8 = profile3.Dimensions.AddLength(line4)
3912: stepName = "profile3.Dimensions.AddLength"
3913: dimension9 = profile3.Dimensions.AddLength(line5)
3914: stepName = "profile3.End"
3915: validation10 = profile3.[End](12)
3916: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
3917: stepName = "profile3.Visible"
3918: profile3.Visible = False
3919: stepName = "helpers.BodyVolume"
3920: volume11 = BodyVolume(doc)
3921: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
3922: array26 = TypedArray("Profile", New Object() {profile3})
3923: model = doc.Models.AddFiniteExtrudedProtrusion(1, array26, PlaneSide(plane1, 2, 2), 0.01)
3924: stepName = "helpers.CheckFeature"
3925: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
3926: stepName = "model.ExtrudedProtrusions.Item"
3927: feature12 = model.ExtrudedProtrusions.Item(1)
3928: stepName = "helpers.EdgeAt"
3929: edge13 = EdgeAt(model, 0.0, 0.015, 0.01, 0)
3930: stepName = "helpers.BodyVolume"
3931: volume15 = BodyVolume(doc)
3932: stepName = "model.Chamfers.AddEqualSetback"
3933: array27 = TypedArray("Edge", New Object() {edge13})
3934: chamfer14 = model.Chamfers.AddEqualSetback(1, array27, 0.0015)
3935: stepName = "helpers.CheckFeature"
3936: CheckFeature(doc, chamfer14, volume15, "change", "model.Chamfers.AddEqualSetback", False)
            Case "P05c"
3938: stepName = "helpers.BasePlane"
3939: plane1 = BasePlane(doc, "XY")
3940: stepName = "doc.ProfileSets.Add"
3941: ps2 = doc.ProfileSets.Add()
3942: stepName = "ps2.Profiles.Add"
3943: profile3 = ps2.Profiles.Add(plane1)
3944: stepName = "profile3.Lines2d.AddBy2Points"
3945: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
3946: stepName = "profile3.Lines2d.AddBy2Points"
3947: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
3948: stepName = "profile3.Lines2d.AddBy2Points"
3949: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
3950: stepName = "profile3.Lines2d.AddBy2Points"
3951: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
3952: stepName = "profile3.Relations2d.AddKeypoint"
3953: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
3954: stepName = "profile3.Relations2d.AddKeypoint"
3955: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
3956: stepName = "profile3.Relations2d.AddKeypoint"
3957: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
3958: stepName = "profile3.Relations2d.AddKeypoint"
3959: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
3960: stepName = "profile3.Relations2d.AddFix"
3961: profile3.Relations2d.AddFix(line4)
3962: stepName = "profile3.Relations2d.AddFix"
3963: profile3.Relations2d.AddFix(line6)
3964: stepName = "profile3.Dimensions.Constraint"
3965: profile3.Dimensions.Constraint = False
3966: stepName = "profile3.Dimensions.AddLength"
3967: dimension8 = profile3.Dimensions.AddLength(line4)
3968: stepName = "profile3.Dimensions.AddLength"
3969: dimension9 = profile3.Dimensions.AddLength(line5)
3970: stepName = "profile3.End"
3971: validation10 = profile3.[End](12)
3972: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
3973: stepName = "profile3.Visible"
3974: profile3.Visible = False
3975: stepName = "helpers.BodyVolume"
3976: volume11 = BodyVolume(doc)
3977: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
3978: array28 = TypedArray("Profile", New Object() {profile3})
3979: model = doc.Models.AddFiniteExtrudedProtrusion(1, array28, PlaneSide(plane1, 2, 2), 0.01)
3980: stepName = "helpers.CheckFeature"
3981: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
3982: stepName = "model.ExtrudedProtrusions.Item"
3983: feature12 = model.ExtrudedProtrusions.Item(1)
3984: stepName = "helpers.EdgeAt"
3985: edge13 = EdgeAt(model, 0.0, 0.015, 0.01, 0)
3986: stepName = "helpers.ChamferFace"
3987: face14 = ChamferFace(model, edge13, False)
3988: stepName = "helpers.BodyVolume"
3989: volume16 = BodyVolume(doc)
3990: stepName = "model.Chamfers.AddUnequalSetback"
3991: array29 = TypedArray("Edge", New Object() {edge13})
3992: chamfer15 = model.Chamfers.AddUnequalSetback(face14, 1, array29, 0.001, 0.002)
3993: stepName = "helpers.CheckFeature"
3994: CheckFeature(doc, chamfer15, volume16, "change", "model.Chamfers.AddUnequalSetback", False)
            Case "P05d"
3996: stepName = "helpers.BasePlane"
3997: plane1 = BasePlane(doc, "XY")
3998: stepName = "doc.ProfileSets.Add"
3999: ps2 = doc.ProfileSets.Add()
4000: stepName = "ps2.Profiles.Add"
4001: profile3 = ps2.Profiles.Add(plane1)
4002: stepName = "profile3.Lines2d.AddBy2Points"
4003: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
4004: stepName = "profile3.Lines2d.AddBy2Points"
4005: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
4006: stepName = "profile3.Lines2d.AddBy2Points"
4007: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
4008: stepName = "profile3.Lines2d.AddBy2Points"
4009: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
4010: stepName = "profile3.Relations2d.AddKeypoint"
4011: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
4012: stepName = "profile3.Relations2d.AddKeypoint"
4013: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
4014: stepName = "profile3.Relations2d.AddKeypoint"
4015: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
4016: stepName = "profile3.Relations2d.AddKeypoint"
4017: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
4018: stepName = "profile3.Relations2d.AddFix"
4019: profile3.Relations2d.AddFix(line4)
4020: stepName = "profile3.Relations2d.AddFix"
4021: profile3.Relations2d.AddFix(line6)
4022: stepName = "profile3.Dimensions.Constraint"
4023: profile3.Dimensions.Constraint = False
4024: stepName = "profile3.Dimensions.AddLength"
4025: dimension8 = profile3.Dimensions.AddLength(line4)
4026: stepName = "profile3.Dimensions.AddLength"
4027: dimension9 = profile3.Dimensions.AddLength(line5)
4028: stepName = "profile3.End"
4029: validation10 = profile3.[End](12)
4030: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
4031: stepName = "profile3.Visible"
4032: profile3.Visible = False
4033: stepName = "helpers.BodyVolume"
4034: volume11 = BodyVolume(doc)
4035: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
4036: array30 = TypedArray("Profile", New Object() {profile3})
4037: model = doc.Models.AddFiniteExtrudedProtrusion(1, array30, PlaneSide(plane1, 2, 2), 0.01)
4038: stepName = "helpers.CheckFeature"
4039: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
4040: stepName = "model.ExtrudedProtrusions.Item"
4041: feature12 = model.ExtrudedProtrusions.Item(1)
4042: stepName = "helpers.EdgeAt"
4043: edge13 = EdgeAt(model, 0.0, 0.015, 0.01, 0)
4044: stepName = "helpers.ChamferFace"
4045: face14 = ChamferFace(model, edge13, True)
4046: stepName = "helpers.BodyVolume"
4047: volume16 = BodyVolume(doc)
4048: stepName = "model.Chamfers.AddUnequalSetback"
4049: array31 = TypedArray("Edge", New Object() {edge13})
4050: chamfer15 = model.Chamfers.AddUnequalSetback(face14, 1, array31, 0.001, 0.002)
4051: stepName = "helpers.CheckFeature"
4052: CheckFeature(doc, chamfer15, volume16, "change", "model.Chamfers.AddUnequalSetback", False)
            Case "P05e"
4054: stepName = "helpers.BasePlane"
4055: plane1 = BasePlane(doc, "XY")
4056: stepName = "doc.ProfileSets.Add"
4057: ps2 = doc.ProfileSets.Add()
4058: stepName = "ps2.Profiles.Add"
4059: profile3 = ps2.Profiles.Add(plane1)
4060: stepName = "profile3.Lines2d.AddBy2Points"
4061: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
4062: stepName = "profile3.Lines2d.AddBy2Points"
4063: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
4064: stepName = "profile3.Lines2d.AddBy2Points"
4065: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
4066: stepName = "profile3.Lines2d.AddBy2Points"
4067: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
4068: stepName = "profile3.Relations2d.AddKeypoint"
4069: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
4070: stepName = "profile3.Relations2d.AddKeypoint"
4071: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
4072: stepName = "profile3.Relations2d.AddKeypoint"
4073: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
4074: stepName = "profile3.Relations2d.AddKeypoint"
4075: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
4076: stepName = "profile3.Relations2d.AddFix"
4077: profile3.Relations2d.AddFix(line4)
4078: stepName = "profile3.Relations2d.AddFix"
4079: profile3.Relations2d.AddFix(line6)
4080: stepName = "profile3.Dimensions.Constraint"
4081: profile3.Dimensions.Constraint = False
4082: stepName = "profile3.Dimensions.AddLength"
4083: dimension8 = profile3.Dimensions.AddLength(line4)
4084: stepName = "profile3.Dimensions.AddLength"
4085: dimension9 = profile3.Dimensions.AddLength(line5)
4086: stepName = "profile3.End"
4087: validation10 = profile3.[End](12)
4088: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
4089: stepName = "profile3.Visible"
4090: profile3.Visible = False
4091: stepName = "helpers.BodyVolume"
4092: volume11 = BodyVolume(doc)
4093: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
4094: array32 = TypedArray("Profile", New Object() {profile3})
4095: model = doc.Models.AddFiniteExtrudedProtrusion(1, array32, PlaneSide(plane1, 2, 2), 0.01)
4096: stepName = "helpers.CheckFeature"
4097: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
4098: stepName = "model.ExtrudedProtrusions.Item"
4099: feature12 = model.ExtrudedProtrusions.Item(1)
4100: stepName = "helpers.EdgeAt"
4101: edge13 = EdgeAt(model, 0.0, 0.015, 0.01, 0)
4102: stepName = "helpers.FaceAt"
4103: face14 = FaceAt(model, 0.0, 0.0, 0.01, 0, 0, 1)
4104: stepName = "helpers.BodyVolume"
4105: volume16 = BodyVolume(doc)
4106: stepName = "model.Chamfers.AddSetbackAngle"
4107: array33 = TypedArray("Edge", New Object() {edge13})
4108: chamfer15 = model.Chamfers.AddSetbackAngle(face14, 1, array33, 0.002, 0.5235987755982988)
4109: stepName = "helpers.CheckFeature"
4110: CheckFeature(doc, chamfer15, volume16, "change", "model.Chamfers.AddSetbackAngle", False)
            Case "P05f"
4112: stepName = "helpers.BasePlane"
4113: plane1 = BasePlane(doc, "XY")
4114: stepName = "doc.ProfileSets.Add"
4115: ps2 = doc.ProfileSets.Add()
4116: stepName = "ps2.Profiles.Add"
4117: profile3 = ps2.Profiles.Add(plane1)
4118: stepName = "profile3.Lines2d.AddBy2Points"
4119: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
4120: stepName = "profile3.Lines2d.AddBy2Points"
4121: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
4122: stepName = "profile3.Lines2d.AddBy2Points"
4123: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
4124: stepName = "profile3.Lines2d.AddBy2Points"
4125: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
4126: stepName = "profile3.Relations2d.AddKeypoint"
4127: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
4128: stepName = "profile3.Relations2d.AddKeypoint"
4129: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
4130: stepName = "profile3.Relations2d.AddKeypoint"
4131: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
4132: stepName = "profile3.Relations2d.AddKeypoint"
4133: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
4134: stepName = "profile3.Relations2d.AddFix"
4135: profile3.Relations2d.AddFix(line4)
4136: stepName = "profile3.Relations2d.AddFix"
4137: profile3.Relations2d.AddFix(line6)
4138: stepName = "profile3.Dimensions.Constraint"
4139: profile3.Dimensions.Constraint = False
4140: stepName = "profile3.Dimensions.AddLength"
4141: dimension8 = profile3.Dimensions.AddLength(line4)
4142: stepName = "profile3.Dimensions.AddLength"
4143: dimension9 = profile3.Dimensions.AddLength(line5)
4144: stepName = "profile3.End"
4145: validation10 = profile3.[End](12)
4146: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
4147: stepName = "profile3.Visible"
4148: profile3.Visible = False
4149: stepName = "helpers.BodyVolume"
4150: volume11 = BodyVolume(doc)
4151: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
4152: array34 = TypedArray("Profile", New Object() {profile3})
4153: model = doc.Models.AddFiniteExtrudedProtrusion(1, array34, PlaneSide(plane1, 2, 2), 0.01)
4154: stepName = "helpers.CheckFeature"
4155: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
4156: stepName = "model.ExtrudedProtrusions.Item"
4157: feature12 = model.ExtrudedProtrusions.Item(1)
4158: stepName = "helpers.EdgeAt"
4159: edge13 = EdgeAt(model, 0.0, 0.015, 0.01, 0)
4160: stepName = "helpers.FaceAt"
4161: face14 = FaceAt(model, 0.0, 0.0, 0.01, 0, 0, 1)
4162: stepName = "helpers.OtherFace"
4163: face15 = OtherFace(model, edge13, face14)
4164: stepName = "helpers.BodyVolume"
4165: volume17 = BodyVolume(doc)
4166: stepName = "model.Chamfers.AddSetbackAngle"
4167: array35 = TypedArray("Edge", New Object() {edge13})
4168: chamfer16 = model.Chamfers.AddSetbackAngle(face15, 1, array35, 0.002, 0.5235987755982988)
4169: stepName = "helpers.CheckFeature"
4170: CheckFeature(doc, chamfer16, volume17, "change", "model.Chamfers.AddSetbackAngle", False)
            Case "P06a"
4172: stepName = "helpers.BasePlane"
4173: plane1 = BasePlane(doc, "XY")
4174: stepName = "doc.ProfileSets.Add"
4175: ps2 = doc.ProfileSets.Add()
4176: stepName = "ps2.Profiles.Add"
4177: profile3 = ps2.Profiles.Add(plane1)
4178: stepName = "profile3.Lines2d.AddBy2Points"
4179: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
4180: stepName = "profile3.Lines2d.AddBy2Points"
4181: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
4182: stepName = "profile3.Lines2d.AddBy2Points"
4183: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
4184: stepName = "profile3.Lines2d.AddBy2Points"
4185: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
4186: stepName = "profile3.Relations2d.AddKeypoint"
4187: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
4188: stepName = "profile3.Relations2d.AddKeypoint"
4189: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
4190: stepName = "profile3.Relations2d.AddKeypoint"
4191: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
4192: stepName = "profile3.Relations2d.AddKeypoint"
4193: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
4194: stepName = "profile3.Relations2d.AddFix"
4195: profile3.Relations2d.AddFix(line4)
4196: stepName = "profile3.Relations2d.AddFix"
4197: profile3.Relations2d.AddFix(line6)
4198: stepName = "profile3.Dimensions.Constraint"
4199: profile3.Dimensions.Constraint = False
4200: stepName = "profile3.Dimensions.AddLength"
4201: dimension8 = profile3.Dimensions.AddLength(line4)
4202: stepName = "profile3.Dimensions.AddLength"
4203: dimension9 = profile3.Dimensions.AddLength(line5)
4204: stepName = "profile3.End"
4205: validation10 = profile3.[End](12)
4206: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
4207: stepName = "profile3.Visible"
4208: profile3.Visible = False
4209: stepName = "helpers.BodyVolume"
4210: volume11 = BodyVolume(doc)
4211: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
4212: array36 = TypedArray("Profile", New Object() {profile3})
4213: model = doc.Models.AddFiniteExtrudedProtrusion(1, array36, PlaneSide(plane1, 2, 2), 0.01)
4214: stepName = "helpers.CheckFeature"
4215: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
4216: stepName = "model.ExtrudedProtrusions.Item"
4217: feature12 = model.ExtrudedProtrusions.Item(1)
4218: stepName = "helpers.FaceAt"
4219: face14 = FaceAt(model, 0.0, 0.0, 0.01, 0, 0, 1)
4220: stepName = "helpers.BodyVolume"
4221: volume15 = BodyVolume(doc)
4222: stepName = "model.Thinwalls.Add"
4223: array37 = TypedArray("Face", New Object() {face14})
4224: thinwall13 = model.Thinwalls.Add(ApiConstant("FeaturePropertyConstants", "igInside"), 0.0015, array37)
4225: stepName = "helpers.CheckFeature"
4226: CheckFeature(doc, thinwall13, volume15, "change", "model.Thinwalls.Add", False)
            Case "P06b"
4228: stepName = "helpers.BasePlane"
4229: plane1 = BasePlane(doc, "XY")
4230: stepName = "doc.ProfileSets.Add"
4231: ps2 = doc.ProfileSets.Add()
4232: stepName = "ps2.Profiles.Add"
4233: profile3 = ps2.Profiles.Add(plane1)
4234: stepName = "profile3.Lines2d.AddBy2Points"
4235: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
4236: stepName = "profile3.Lines2d.AddBy2Points"
4237: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
4238: stepName = "profile3.Lines2d.AddBy2Points"
4239: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
4240: stepName = "profile3.Lines2d.AddBy2Points"
4241: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
4242: stepName = "profile3.Relations2d.AddKeypoint"
4243: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
4244: stepName = "profile3.Relations2d.AddKeypoint"
4245: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
4246: stepName = "profile3.Relations2d.AddKeypoint"
4247: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
4248: stepName = "profile3.Relations2d.AddKeypoint"
4249: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
4250: stepName = "profile3.Relations2d.AddFix"
4251: profile3.Relations2d.AddFix(line4)
4252: stepName = "profile3.Relations2d.AddFix"
4253: profile3.Relations2d.AddFix(line6)
4254: stepName = "profile3.Dimensions.Constraint"
4255: profile3.Dimensions.Constraint = False
4256: stepName = "profile3.Dimensions.AddLength"
4257: dimension8 = profile3.Dimensions.AddLength(line4)
4258: stepName = "profile3.Dimensions.AddLength"
4259: dimension9 = profile3.Dimensions.AddLength(line5)
4260: stepName = "profile3.End"
4261: validation10 = profile3.[End](12)
4262: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
4263: stepName = "profile3.Visible"
4264: profile3.Visible = False
4265: stepName = "helpers.BodyVolume"
4266: volume11 = BodyVolume(doc)
4267: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
4268: array38 = TypedArray("Profile", New Object() {profile3})
4269: model = doc.Models.AddFiniteExtrudedProtrusion(1, array38, PlaneSide(plane1, 2, 2), 0.01)
4270: stepName = "helpers.CheckFeature"
4271: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
4272: stepName = "model.ExtrudedProtrusions.Item"
4273: feature12 = model.ExtrudedProtrusions.Item(1)
4274: stepName = "helpers.FaceAt"
4275: face14 = FaceAt(model, 0.0, 0.0, 0.01, 0, 0, 1)
4276: stepName = "helpers.BodyVolume"
4277: volume15 = BodyVolume(doc)
4278: stepName = "model.Thinwalls.Add"
4279: array39 = TypedArray("Face", New Object() {face14})
4280: thinwall13 = model.Thinwalls.Add(ApiConstant("FeaturePropertyConstants", "igInside"), 0.002, array39)
4281: stepName = "helpers.CheckFeature"
4282: CheckFeature(doc, thinwall13, volume15, "change", "model.Thinwalls.Add", False)
            Case "P07a"
4284: stepName = "helpers.BasePlane"
4285: plane1 = BasePlane(doc, "XY")
4286: stepName = "doc.ProfileSets.Add"
4287: ps2 = doc.ProfileSets.Add()
4288: stepName = "ps2.Profiles.Add"
4289: profile3 = ps2.Profiles.Add(plane1)
4290: stepName = "profile3.Lines2d.AddBy2Points"
4291: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.06, 0.0, 0.0, 0), Coordinate(profile3, 0.06, 0.0, 0.0, 1))
4292: stepName = "profile3.Lines2d.AddBy2Points"
4293: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.06, 0.0, 0.0, 0), Coordinate(profile3, 0.06, 0.0, 0.0, 1), Coordinate(profile3, 0.06, 0.04, 0.0, 0), Coordinate(profile3, 0.06, 0.04, 0.0, 1))
4294: stepName = "profile3.Lines2d.AddBy2Points"
4295: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.06, 0.04, 0.0, 0), Coordinate(profile3, 0.06, 0.04, 0.0, 1), Coordinate(profile3, 0.0, 0.04, 0.0, 0), Coordinate(profile3, 0.0, 0.04, 0.0, 1))
4296: stepName = "profile3.Lines2d.AddBy2Points"
4297: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.04, 0.0, 0), Coordinate(profile3, 0.0, 0.04, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
4298: stepName = "profile3.Relations2d.AddKeypoint"
4299: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
4300: stepName = "profile3.Relations2d.AddKeypoint"
4301: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
4302: stepName = "profile3.Relations2d.AddKeypoint"
4303: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
4304: stepName = "profile3.Relations2d.AddKeypoint"
4305: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
4306: stepName = "profile3.Relations2d.AddFix"
4307: profile3.Relations2d.AddFix(line4)
4308: stepName = "profile3.Relations2d.AddFix"
4309: profile3.Relations2d.AddFix(line6)
4310: stepName = "profile3.Dimensions.Constraint"
4311: profile3.Dimensions.Constraint = False
4312: stepName = "profile3.Dimensions.AddLength"
4313: dimension8 = profile3.Dimensions.AddLength(line4)
4314: stepName = "profile3.Dimensions.AddLength"
4315: dimension9 = profile3.Dimensions.AddLength(line5)
4316: stepName = "profile3.End"
4317: validation10 = profile3.[End](12)
4318: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
4319: stepName = "profile3.Visible"
4320: profile3.Visible = False
4321: stepName = "helpers.BodyVolume"
4322: volume11 = BodyVolume(doc)
4323: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
4324: array40 = TypedArray("Profile", New Object() {profile3})
4325: model = doc.Models.AddFiniteExtrudedProtrusion(1, array40, PlaneSide(plane1, 2, 2), 0.005)
4326: stepName = "helpers.CheckFeature"
4327: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
4328: stepName = "model.ExtrudedProtrusions.Item"
4329: feature12 = model.ExtrudedProtrusions.Item(1)
4330: stepName = "helpers.FaceAt"
4331: face13 = FaceAt(model, 0.005, 0.005, 0.005, 0, 0, 1)
4332: stepName = "doc.RefPlanes.AddParallelByDistance"
4333: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
4334: stepName = "doc.ProfileSets.Add"
4335: ps15 = doc.ProfileSets.Add()
4336: stepName = "ps15.Profiles.Add"
4337: profile16 = ps15.Profiles.Add(plane14)
4338: stepName = "profile16.Holes2d.Add"
4339: point17 = profile16.Holes2d.Add(Coordinate(profile16, 0.005, 0.005, 0.005, 0), Coordinate(profile16, 0.005, 0.005, 0.005, 1))
4340: stepName = "profile16.End"
4341: validation18 = profile16.[End](1)
4342: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
4343: stepName = "profile16.Visible"
4344: profile16.Visible = False
4345: stepName = "doc.HoleDataCollection.Add"
4346: holedata19 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.004, 0.0, 0.0, 0.0, 0.0, 0)
4347: stepName = "helpers.BodyVolume"
4348: volume21 = BodyVolume(doc)
4349: stepName = "model.Holes.AddThroughAll"
4350: hole20 = model.Holes.AddThroughAll(profile16, 1, holedata19)
4351: stepName = "helpers.CheckFeature"
4352: CheckFeature(doc, hole20, volume21, "change", "model.Holes.AddThroughAll", False)
4353: stepName = "helpers.BasePlane"
4354: plane22 = BasePlane(doc, "XY")
4355: stepName = "helpers.BodyVolume"
4356: volume24 = BodyVolume(doc)
4357: stepName = "model.Patterns.AddByRectangular"
4358: array41 = TypedArray("Hole", New Object() {hole20})
4359: pattern23 = model.Patterns.AddByRectangular(1, array41, plane22, 3, 2, 0.01, 0.01, 0, ApiConstant("PatternOffsetTypeConstants", "sePatternFixedOffset"), 0)
4360: stepName = "helpers.CheckFeature"
4361: CheckFeature(doc, pattern23, volume24, "change", "model.Patterns.AddByRectangular", False)
            Case "P07b"
4363: stepName = "helpers.BasePlane"
4364: plane1 = BasePlane(doc, "XY")
4365: stepName = "doc.ProfileSets.Add"
4366: ps2 = doc.ProfileSets.Add()
4367: stepName = "ps2.Profiles.Add"
4368: profile3 = ps2.Profiles.Add(plane1)
4369: stepName = "profile3.Lines2d.AddBy2Points"
4370: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.06, 0.0, 0.0, 0), Coordinate(profile3, 0.06, 0.0, 0.0, 1))
4371: stepName = "profile3.Lines2d.AddBy2Points"
4372: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.06, 0.0, 0.0, 0), Coordinate(profile3, 0.06, 0.0, 0.0, 1), Coordinate(profile3, 0.06, 0.04, 0.0, 0), Coordinate(profile3, 0.06, 0.04, 0.0, 1))
4373: stepName = "profile3.Lines2d.AddBy2Points"
4374: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.06, 0.04, 0.0, 0), Coordinate(profile3, 0.06, 0.04, 0.0, 1), Coordinate(profile3, 0.0, 0.04, 0.0, 0), Coordinate(profile3, 0.0, 0.04, 0.0, 1))
4375: stepName = "profile3.Lines2d.AddBy2Points"
4376: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.04, 0.0, 0), Coordinate(profile3, 0.0, 0.04, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
4377: stepName = "profile3.Relations2d.AddKeypoint"
4378: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
4379: stepName = "profile3.Relations2d.AddKeypoint"
4380: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
4381: stepName = "profile3.Relations2d.AddKeypoint"
4382: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
4383: stepName = "profile3.Relations2d.AddKeypoint"
4384: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
4385: stepName = "profile3.Relations2d.AddFix"
4386: profile3.Relations2d.AddFix(line4)
4387: stepName = "profile3.Relations2d.AddFix"
4388: profile3.Relations2d.AddFix(line6)
4389: stepName = "profile3.Dimensions.Constraint"
4390: profile3.Dimensions.Constraint = False
4391: stepName = "profile3.Dimensions.AddLength"
4392: dimension8 = profile3.Dimensions.AddLength(line4)
4393: stepName = "profile3.Dimensions.AddLength"
4394: dimension9 = profile3.Dimensions.AddLength(line5)
4395: stepName = "profile3.End"
4396: validation10 = profile3.[End](12)
4397: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
4398: stepName = "profile3.Visible"
4399: profile3.Visible = False
4400: stepName = "helpers.BodyVolume"
4401: volume11 = BodyVolume(doc)
4402: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
4403: array42 = TypedArray("Profile", New Object() {profile3})
4404: model = doc.Models.AddFiniteExtrudedProtrusion(1, array42, PlaneSide(plane1, 2, 2), 0.005)
4405: stepName = "helpers.CheckFeature"
4406: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
4407: stepName = "model.ExtrudedProtrusions.Item"
4408: feature12 = model.ExtrudedProtrusions.Item(1)
4409: stepName = "helpers.FaceAt"
4410: face13 = FaceAt(model, 0.005, 0.005, 0.005, 0, 0, 1)
4411: stepName = "doc.RefPlanes.AddParallelByDistance"
4412: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
4413: stepName = "doc.ProfileSets.Add"
4414: ps15 = doc.ProfileSets.Add()
4415: stepName = "ps15.Profiles.Add"
4416: profile16 = ps15.Profiles.Add(plane14)
4417: stepName = "profile16.Holes2d.Add"
4418: point17 = profile16.Holes2d.Add(Coordinate(profile16, 0.005, 0.005, 0.005, 0), Coordinate(profile16, 0.005, 0.005, 0.005, 1))
4419: stepName = "profile16.End"
4420: validation18 = profile16.[End](1)
4421: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
4422: stepName = "profile16.Visible"
4423: profile16.Visible = False
4424: stepName = "doc.HoleDataCollection.Add"
4425: holedata19 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.004, 0.0, 0.0, 0.0, 0.0, 0)
4426: stepName = "helpers.BodyVolume"
4427: volume21 = BodyVolume(doc)
4428: stepName = "model.Holes.AddThroughAll"
4429: hole20 = model.Holes.AddThroughAll(profile16, 1, holedata19)
4430: stepName = "helpers.CheckFeature"
4431: CheckFeature(doc, hole20, volume21, "change", "model.Holes.AddThroughAll", False)
4432: stepName = "helpers.BasePlane"
4433: plane22 = BasePlane(doc, "XY")
4434: stepName = "helpers.BodyVolume"
4435: volume24 = BodyVolume(doc)
4436: stepName = "model.Patterns.AddByRectangular"
4437: array43 = TypedArray("Hole", New Object() {hole20})
4438: pattern23 = model.Patterns.AddByRectangular(1, array43, plane22, 4, 2, 0.01, 0.01, 0, ApiConstant("PatternOffsetTypeConstants", "sePatternFixedOffset"), 0)
4439: stepName = "helpers.CheckFeature"
4440: CheckFeature(doc, pattern23, volume24, "change", "model.Patterns.AddByRectangular", False)
            Case "P08a"
4442: stepName = "helpers.BasePlane"
4443: plane1 = BasePlane(doc, "XY")
4444: stepName = "doc.ProfileSets.Add"
4445: ps2 = doc.ProfileSets.Add()
4446: stepName = "ps2.Profiles.Add"
4447: profile3 = ps2.Profiles.Add(plane1)
4448: stepName = "profile3.Circles2d.AddByCenterRadius"
4449: circle4 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), 0.03)
4450: stepName = "profile3.Relations2d.AddFix"
4451: profile3.Relations2d.AddFix(circle4)
4452: stepName = "profile3.Dimensions.Constraint"
4453: profile3.Dimensions.Constraint = False
4454: stepName = "profile3.Dimensions.AddCircularDiameter"
4455: dimension5 = profile3.Dimensions.AddCircularDiameter(circle4)
4456: stepName = "profile3.End"
4457: validation6 = profile3.[End](12)
4458: If CInt(validation6) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation6))
4459: stepName = "profile3.Visible"
4460: profile3.Visible = False
4461: stepName = "helpers.BodyVolume"
4462: volume7 = BodyVolume(doc)
4463: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
4464: array44 = TypedArray("Profile", New Object() {profile3})
4465: model = doc.Models.AddFiniteExtrudedProtrusion(1, array44, PlaneSide(plane1, 2, 2), 0.005)
4466: stepName = "helpers.CheckFeature"
4467: CheckFeature(doc, model, volume7, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
4468: stepName = "model.ExtrudedProtrusions.Item"
4469: feature8 = model.ExtrudedProtrusions.Item(1)
4470: stepName = "helpers.FaceAt"
4471: face9 = FaceAt(model, 0.02, 0.0, 0.005, 0, 0, 1)
4472: stepName = "doc.RefPlanes.AddParallelByDistance"
4473: plane10 = doc.RefPlanes.AddParallelByDistance(face9, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
4474: stepName = "doc.ProfileSets.Add"
4475: ps11 = doc.ProfileSets.Add()
4476: stepName = "ps11.Profiles.Add"
4477: profile12 = ps11.Profiles.Add(plane10)
4478: stepName = "profile12.Holes2d.Add"
4479: point13 = profile12.Holes2d.Add(Coordinate(profile12, 0.02, 0.0, 0.005, 0), Coordinate(profile12, 0.02, 0.0, 0.005, 1))
4480: stepName = "profile12.End"
4481: validation14 = profile12.[End](1)
4482: If CInt(validation14) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation14))
4483: stepName = "profile12.Visible"
4484: profile12.Visible = False
4485: stepName = "doc.HoleDataCollection.Add"
4486: holedata15 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.006, 0.0, 0.0, 0.0, 0.0, 0)
4487: stepName = "helpers.BodyVolume"
4488: volume17 = BodyVolume(doc)
4489: stepName = "model.Holes.AddThroughAll"
4490: hole16 = model.Holes.AddThroughAll(profile12, 1, holedata15)
4491: stepName = "helpers.CheckFeature"
4492: CheckFeature(doc, hole16, volume17, "change", "model.Holes.AddThroughAll", False)
4493: stepName = "helpers.BasePlane"
4494: plane18 = BasePlane(doc, "XY")
4495: stepName = "helpers.BodyVolume"
4496: volume20 = BodyVolume(doc)
4497: stepName = "model.Patterns.AddByCircular"
4498: array45 = TypedArray("Hole", New Object() {hole16})
4499: array46 = TypedArray("Double", New Object() {0, 0, 0})
4500: pattern19 = model.Patterns.AddByCircular(1, array45, plane18, 6, 1.0471975511965976, array46, ApiConstant("PatternOffsetTypeConstants", "sePatternFixedOffset"), ApiConstant("PatternCurveAnchorSideConstants", "sePatternCurveLeftSide"), False)
4501: stepName = "helpers.CheckFeature"
4502: CheckFeature(doc, pattern19, volume20, "change", "model.Patterns.AddByCircular", False)
            Case "P08b"
4504: stepName = "helpers.BasePlane"
4505: plane1 = BasePlane(doc, "XY")
4506: stepName = "doc.ProfileSets.Add"
4507: ps2 = doc.ProfileSets.Add()
4508: stepName = "ps2.Profiles.Add"
4509: profile3 = ps2.Profiles.Add(plane1)
4510: stepName = "profile3.Circles2d.AddByCenterRadius"
4511: circle4 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), 0.03)
4512: stepName = "profile3.Relations2d.AddFix"
4513: profile3.Relations2d.AddFix(circle4)
4514: stepName = "profile3.Dimensions.Constraint"
4515: profile3.Dimensions.Constraint = False
4516: stepName = "profile3.Dimensions.AddCircularDiameter"
4517: dimension5 = profile3.Dimensions.AddCircularDiameter(circle4)
4518: stepName = "profile3.End"
4519: validation6 = profile3.[End](12)
4520: If CInt(validation6) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation6))
4521: stepName = "profile3.Visible"
4522: profile3.Visible = False
4523: stepName = "helpers.BodyVolume"
4524: volume7 = BodyVolume(doc)
4525: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
4526: array47 = TypedArray("Profile", New Object() {profile3})
4527: model = doc.Models.AddFiniteExtrudedProtrusion(1, array47, PlaneSide(plane1, 2, 2), 0.005)
4528: stepName = "helpers.CheckFeature"
4529: CheckFeature(doc, model, volume7, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
4530: stepName = "model.ExtrudedProtrusions.Item"
4531: feature8 = model.ExtrudedProtrusions.Item(1)
4532: stepName = "helpers.FaceAt"
4533: face9 = FaceAt(model, 0.02, 0.0, 0.005, 0, 0, 1)
4534: stepName = "doc.RefPlanes.AddParallelByDistance"
4535: plane10 = doc.RefPlanes.AddParallelByDistance(face9, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
4536: stepName = "doc.ProfileSets.Add"
4537: ps11 = doc.ProfileSets.Add()
4538: stepName = "ps11.Profiles.Add"
4539: profile12 = ps11.Profiles.Add(plane10)
4540: stepName = "profile12.Holes2d.Add"
4541: point13 = profile12.Holes2d.Add(Coordinate(profile12, 0.02, 0.0, 0.005, 0), Coordinate(profile12, 0.02, 0.0, 0.005, 1))
4542: stepName = "profile12.End"
4543: validation14 = profile12.[End](1)
4544: If CInt(validation14) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation14))
4545: stepName = "profile12.Visible"
4546: profile12.Visible = False
4547: stepName = "doc.HoleDataCollection.Add"
4548: holedata15 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.006, 0.0, 0.0, 0.0, 0.0, 0)
4549: stepName = "helpers.BodyVolume"
4550: volume17 = BodyVolume(doc)
4551: stepName = "model.Holes.AddThroughAll"
4552: hole16 = model.Holes.AddThroughAll(profile12, 1, holedata15)
4553: stepName = "helpers.CheckFeature"
4554: CheckFeature(doc, hole16, volume17, "change", "model.Holes.AddThroughAll", False)
4555: stepName = "helpers.BasePlane"
4556: plane18 = BasePlane(doc, "XY")
4557: stepName = "helpers.BodyVolume"
4558: volume20 = BodyVolume(doc)
4559: stepName = "model.Patterns.AddByCircular"
4560: array48 = TypedArray("Hole", New Object() {hole16})
4561: array49 = TypedArray("Double", New Object() {0, 0, 0})
4562: pattern19 = model.Patterns.AddByCircular(1, array48, plane18, 8, 0.7853981633974483, array49, ApiConstant("PatternOffsetTypeConstants", "sePatternFixedOffset"), ApiConstant("PatternCurveAnchorSideConstants", "sePatternCurveLeftSide"), False)
4563: stepName = "helpers.CheckFeature"
4564: CheckFeature(doc, pattern19, volume20, "change", "model.Patterns.AddByCircular", False)
            Case "P09a"
4566: stepName = "helpers.BasePlane"
4567: plane1 = BasePlane(doc, "XY")
4568: stepName = "doc.ProfileSets.Add"
4569: ps2 = doc.ProfileSets.Add()
4570: stepName = "ps2.Profiles.Add"
4571: profile3 = ps2.Profiles.Add(plane1)
4572: stepName = "profile3.Lines2d.AddBy2Points"
4573: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
4574: stepName = "profile3.Lines2d.AddBy2Points"
4575: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
4576: stepName = "profile3.Lines2d.AddBy2Points"
4577: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
4578: stepName = "profile3.Lines2d.AddBy2Points"
4579: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
4580: stepName = "profile3.Relations2d.AddKeypoint"
4581: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
4582: stepName = "profile3.Relations2d.AddKeypoint"
4583: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
4584: stepName = "profile3.Relations2d.AddKeypoint"
4585: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
4586: stepName = "profile3.Relations2d.AddKeypoint"
4587: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
4588: stepName = "profile3.Relations2d.AddFix"
4589: profile3.Relations2d.AddFix(line4)
4590: stepName = "profile3.Relations2d.AddFix"
4591: profile3.Relations2d.AddFix(line6)
4592: stepName = "profile3.Dimensions.Constraint"
4593: profile3.Dimensions.Constraint = False
4594: stepName = "profile3.Dimensions.AddLength"
4595: dimension8 = profile3.Dimensions.AddLength(line4)
4596: stepName = "profile3.Dimensions.AddLength"
4597: dimension9 = profile3.Dimensions.AddLength(line5)
4598: stepName = "profile3.End"
4599: validation10 = profile3.[End](12)
4600: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
4601: stepName = "profile3.Visible"
4602: profile3.Visible = False
4603: stepName = "helpers.BodyVolume"
4604: volume11 = BodyVolume(doc)
4605: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
4606: array50 = TypedArray("Profile", New Object() {profile3})
4607: model = doc.Models.AddFiniteExtrudedProtrusion(1, array50, PlaneSide(plane1, 2, 2), 0.01)
4608: stepName = "helpers.CheckFeature"
4609: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
4610: stepName = "model.ExtrudedProtrusions.Item"
4611: feature12 = model.ExtrudedProtrusions.Item(1)
4612: stepName = "helpers.FaceAt"
4613: face13 = FaceAt(model, 0.0, 0.015, 0.005, 0, 1, 0)
4614: stepName = "doc.RefPlanes.AddParallelByDistance"
4615: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
4616: stepName = "doc.ProfileSets.Add"
4617: ps15 = doc.ProfileSets.Add()
4618: stepName = "ps15.Profiles.Add"
4619: profile16 = ps15.Profiles.Add(plane14)
4620: stepName = "profile16.Lines2d.AddBy2Points"
4621: line17 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, -0.0025, 0.015, 0.0025, 0), Coordinate(profile16, -0.0025, 0.015, 0.0025, 1), Coordinate(profile16, 0.0025, 0.015, 0.0025, 0), Coordinate(profile16, 0.0025, 0.015, 0.0025, 1))
4622: stepName = "profile16.Lines2d.AddBy2Points"
4623: line18 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, 0.0025, 0.015, 0.0025, 0), Coordinate(profile16, 0.0025, 0.015, 0.0025, 1), Coordinate(profile16, 0.0025, 0.015, 0.0075, 0), Coordinate(profile16, 0.0025, 0.015, 0.0075, 1))
4624: stepName = "profile16.Lines2d.AddBy2Points"
4625: line19 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, 0.0025, 0.015, 0.0075, 0), Coordinate(profile16, 0.0025, 0.015, 0.0075, 1), Coordinate(profile16, -0.0025, 0.015, 0.0075, 0), Coordinate(profile16, -0.0025, 0.015, 0.0075, 1))
4626: stepName = "profile16.Lines2d.AddBy2Points"
4627: line20 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, -0.0025, 0.015, 0.0075, 0), Coordinate(profile16, -0.0025, 0.015, 0.0075, 1), Coordinate(profile16, -0.0025, 0.015, 0.0025, 0), Coordinate(profile16, -0.0025, 0.015, 0.0025, 1))
4628: stepName = "profile16.Relations2d.AddKeypoint"
4629: profile16.Relations2d.AddKeypoint(line17, 1, line18, 0)
4630: stepName = "profile16.Relations2d.AddKeypoint"
4631: profile16.Relations2d.AddKeypoint(line18, 1, line19, 0)
4632: stepName = "profile16.Relations2d.AddKeypoint"
4633: profile16.Relations2d.AddKeypoint(line19, 1, line20, 0)
4634: stepName = "profile16.Relations2d.AddKeypoint"
4635: profile16.Relations2d.AddKeypoint(line20, 1, line17, 0)
4636: stepName = "profile16.Relations2d.AddFix"
4637: profile16.Relations2d.AddFix(line17)
4638: stepName = "profile16.Relations2d.AddFix"
4639: profile16.Relations2d.AddFix(line19)
4640: stepName = "profile16.Dimensions.Constraint"
4641: profile16.Dimensions.Constraint = False
4642: stepName = "profile16.Dimensions.AddLength"
4643: dimension21 = profile16.Dimensions.AddLength(line17)
4644: stepName = "profile16.Dimensions.AddLength"
4645: dimension22 = profile16.Dimensions.AddLength(line18)
4646: stepName = "profile16.End"
4647: validation23 = profile16.[End](1)
4648: If CInt(validation23) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation23))
4649: stepName = "profile16.Visible"
4650: profile16.Visible = False
4651: stepName = "helpers.BodyVolume"
4652: volume25 = BodyVolume(doc)
4653: stepName = "model.ExtrudedProtrusions.AddFinite"
4654: feature24 = model.ExtrudedProtrusions.AddFinite(profile16, 1, PlaneSide(plane14, 1, 2), 0.005)
4655: stepName = "helpers.CheckFeature"
4656: CheckFeature(doc, feature24, volume25, "add", "model.ExtrudedProtrusions.AddFinite", False)
4657: stepName = "helpers.BasePlane"
4658: plane26 = BasePlane(doc, "XZ")
4659: stepName = "helpers.BodyVolume"
4660: volume28 = BodyVolume(doc)
4661: stepName = "model.MirrorCopies.Add"
4662: array51 = TypedArray("ExtrudedProtrusion", New Object() {feature24})
4663: mirror27 = model.MirrorCopies.Add(plane26, 1, array51)
4664: stepName = "helpers.CheckFeature"
4665: CheckFeature(doc, mirror27, volume28, "add", "model.MirrorCopies.Add", False)
            Case "P09b"
4667: stepName = "helpers.BasePlane"
4668: plane1 = BasePlane(doc, "XY")
4669: stepName = "doc.ProfileSets.Add"
4670: ps2 = doc.ProfileSets.Add()
4671: stepName = "ps2.Profiles.Add"
4672: profile3 = ps2.Profiles.Add(plane1)
4673: stepName = "profile3.Lines2d.AddBy2Points"
4674: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
4675: stepName = "profile3.Lines2d.AddBy2Points"
4676: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
4677: stepName = "profile3.Lines2d.AddBy2Points"
4678: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
4679: stepName = "profile3.Lines2d.AddBy2Points"
4680: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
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
4704: stepName = "helpers.BodyVolume"
4705: volume11 = BodyVolume(doc)
4706: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
4707: array52 = TypedArray("Profile", New Object() {profile3})
4708: model = doc.Models.AddFiniteExtrudedProtrusion(1, array52, PlaneSide(plane1, 2, 2), 0.01)
4709: stepName = "helpers.CheckFeature"
4710: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
4711: stepName = "model.ExtrudedProtrusions.Item"
4712: feature12 = model.ExtrudedProtrusions.Item(1)
4713: stepName = "helpers.FaceAt"
4714: face13 = FaceAt(model, 0.0, 0.015, 0.005, 0, 1, 0)
4715: stepName = "doc.RefPlanes.AddParallelByDistance"
4716: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
4717: stepName = "doc.ProfileSets.Add"
4718: ps15 = doc.ProfileSets.Add()
4719: stepName = "ps15.Profiles.Add"
4720: profile16 = ps15.Profiles.Add(plane14)
4721: stepName = "profile16.Lines2d.AddBy2Points"
4722: line17 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, -0.003, 0.015, 0.0025, 0), Coordinate(profile16, -0.003, 0.015, 0.0025, 1), Coordinate(profile16, 0.003, 0.015, 0.0025, 0), Coordinate(profile16, 0.003, 0.015, 0.0025, 1))
4723: stepName = "profile16.Lines2d.AddBy2Points"
4724: line18 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, 0.003, 0.015, 0.0025, 0), Coordinate(profile16, 0.003, 0.015, 0.0025, 1), Coordinate(profile16, 0.003, 0.015, 0.0075, 0), Coordinate(profile16, 0.003, 0.015, 0.0075, 1))
4725: stepName = "profile16.Lines2d.AddBy2Points"
4726: line19 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, 0.003, 0.015, 0.0075, 0), Coordinate(profile16, 0.003, 0.015, 0.0075, 1), Coordinate(profile16, -0.003, 0.015, 0.0075, 0), Coordinate(profile16, -0.003, 0.015, 0.0075, 1))
4727: stepName = "profile16.Lines2d.AddBy2Points"
4728: line20 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, -0.003, 0.015, 0.0075, 0), Coordinate(profile16, -0.003, 0.015, 0.0075, 1), Coordinate(profile16, -0.003, 0.015, 0.0025, 0), Coordinate(profile16, -0.003, 0.015, 0.0025, 1))
4729: stepName = "profile16.Relations2d.AddKeypoint"
4730: profile16.Relations2d.AddKeypoint(line17, 1, line18, 0)
4731: stepName = "profile16.Relations2d.AddKeypoint"
4732: profile16.Relations2d.AddKeypoint(line18, 1, line19, 0)
4733: stepName = "profile16.Relations2d.AddKeypoint"
4734: profile16.Relations2d.AddKeypoint(line19, 1, line20, 0)
4735: stepName = "profile16.Relations2d.AddKeypoint"
4736: profile16.Relations2d.AddKeypoint(line20, 1, line17, 0)
4737: stepName = "profile16.Relations2d.AddFix"
4738: profile16.Relations2d.AddFix(line17)
4739: stepName = "profile16.Relations2d.AddFix"
4740: profile16.Relations2d.AddFix(line19)
4741: stepName = "profile16.Dimensions.Constraint"
4742: profile16.Dimensions.Constraint = False
4743: stepName = "profile16.Dimensions.AddLength"
4744: dimension21 = profile16.Dimensions.AddLength(line17)
4745: stepName = "profile16.Dimensions.AddLength"
4746: dimension22 = profile16.Dimensions.AddLength(line18)
4747: stepName = "profile16.End"
4748: validation23 = profile16.[End](1)
4749: If CInt(validation23) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation23))
4750: stepName = "profile16.Visible"
4751: profile16.Visible = False
4752: stepName = "helpers.BodyVolume"
4753: volume25 = BodyVolume(doc)
4754: stepName = "model.ExtrudedProtrusions.AddFinite"
4755: feature24 = model.ExtrudedProtrusions.AddFinite(profile16, 1, PlaneSide(plane14, 1, 2), 0.005)
4756: stepName = "helpers.CheckFeature"
4757: CheckFeature(doc, feature24, volume25, "add", "model.ExtrudedProtrusions.AddFinite", False)
4758: stepName = "helpers.BasePlane"
4759: plane26 = BasePlane(doc, "XZ")
4760: stepName = "helpers.BodyVolume"
4761: volume28 = BodyVolume(doc)
4762: stepName = "model.MirrorCopies.Add"
4763: array53 = TypedArray("ExtrudedProtrusion", New Object() {feature24})
4764: mirror27 = model.MirrorCopies.Add(plane26, 1, array53)
4765: stepName = "helpers.CheckFeature"
4766: CheckFeature(doc, mirror27, volume28, "add", "model.MirrorCopies.Add", False)
            Case "P10a"
4768: stepName = "helpers.BasePlane"
4769: plane1 = BasePlane(doc, "XY")
4770: stepName = "doc.ProfileSets.Add"
4771: ps2 = doc.ProfileSets.Add()
4772: stepName = "ps2.Profiles.Add"
4773: profile3 = ps2.Profiles.Add(plane1)
4774: stepName = "profile3.Lines2d.AddBy2Points"
4775: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1))
4776: stepName = "profile3.Dimensions.Constraint"
4777: profile3.Dimensions.Constraint = False
4778: stepName = "profile3.Dimensions.AddLength"
4779: dimension5 = profile3.Dimensions.AddLength(line4)
4780: stepName = "profile3.Arcs2d.AddByCenterStartEnd"
4781: arc6 = profile3.Arcs2d.AddByCenterStartEnd(Coordinate(profile3, 0.03, 0.01, 0.0, 0), Coordinate(profile3, 0.03, 0.01, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1), Coordinate(profile3, 0.04, 0.01, 0.0, 0), Coordinate(profile3, 0.04, 0.01, 0.0, 1))
4782: stepName = "profile3.Dimensions.Constraint"
4783: profile3.Dimensions.Constraint = False
4784: stepName = "profile3.Dimensions.AddCircularDiameter"
4785: dimension7 = profile3.Dimensions.AddCircularDiameter(arc6)
4786: stepName = "profile3.Lines2d.AddBy2Points"
4787: line8 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.04, 0.01, 0.0, 0), Coordinate(profile3, 0.04, 0.01, 0.0, 1), Coordinate(profile3, 0.04, 0.03, 0.0, 0), Coordinate(profile3, 0.04, 0.03, 0.0, 1))
4788: stepName = "profile3.Dimensions.Constraint"
4789: profile3.Dimensions.Constraint = False
4790: stepName = "profile3.Dimensions.AddLength"
4791: dimension9 = profile3.Dimensions.AddLength(line8)
4792: stepName = "profile3.Relations2d.AddKeypoint"
4793: profile3.Relations2d.AddKeypoint(line4, 1, arc6, 1)
4794: stepName = "profile3.Relations2d.AddKeypoint"
4795: profile3.Relations2d.AddKeypoint(arc6, 2, line8, 0)
4796: stepName = "profile3.Relations2d.AddFix"
4797: profile3.Relations2d.AddFix(line4)
4798: stepName = "profile3.End"
4799: validation10 = profile3.[End](12)
4800: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
4801: stepName = "profile3.Visible"
4802: profile3.Visible = False
4803: stepName = "helpers.BasePlane"
4804: plane11 = BasePlane(doc, "YZ")
4805: stepName = "doc.ProfileSets.Add"
4806: ps12 = doc.ProfileSets.Add()
4807: stepName = "ps12.Profiles.Add"
4808: profile13 = ps12.Profiles.Add(plane11)
4809: stepName = "profile13.Circles2d.AddByCenterRadius"
4810: circle14 = profile13.Circles2d.AddByCenterRadius(Coordinate(profile13, 0.0, 0.0, 0.0, 0), Coordinate(profile13, 0.0, 0.0, 0.0, 1), 0.002)
4811: stepName = "profile13.Relations2d.AddFix"
4812: profile13.Relations2d.AddFix(circle14)
4813: stepName = "profile13.Dimensions.Constraint"
4814: profile13.Dimensions.Constraint = False
4815: stepName = "profile13.Dimensions.AddCircularDiameter"
4816: dimension15 = profile13.Dimensions.AddCircularDiameter(circle14)
4817: stepName = "profile13.End"
4818: validation16 = profile13.[End](1)
4819: If CInt(validation16) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation16))
4820: stepName = "profile13.Visible"
4821: profile13.Visible = False
4822: stepName = "helpers.BodyVolume"
4823: volume17 = BodyVolume(doc)
4824: stepName = "doc.Models.AddSweptProtrusion"
4825: array54 = TypedArray("Profile", New Object() {profile3})
4826: array55 = TypedArray("Int32", New Object() {ApiConstant("FeaturePropertyConstants", "igProfileBasedCrossSection")})
4827: array56 = TypedArray("Profile", New Object() {profile13})
4828: array57 = TypedArray("Int32", New Object() {ApiConstant("FeaturePropertyConstants", "igProfileBasedCrossSection")})
4829: array58 = TypedArray("Object", New Object() {TypedArray("Double", New Object() {0, 0})})
4830: model = TrySectionShapes(doc.Models, "AddSweptProtrusion", New Object() {1, array54, array55, 1, array56, array57, array58, Nothing, ApiConstant("FeaturePropertyConstants", "igLeft"), ApiConstant("FeaturePropertyConstants", "igNone"), 0, Nothing, ApiConstant("FeaturePropertyConstants", "igNone"), 0, Nothing})
4831: stepName = "helpers.CheckFeature"
4832: CheckFeature(doc, model, volume17, "add", "doc.Models.AddSweptProtrusion", True)
4833: stepName = "model.SweptProtrusions.Item"
4834: feature18 = model.SweptProtrusions.Item(1)
            Case "P10b"
4836: stepName = "helpers.BasePlane"
4837: plane1 = BasePlane(doc, "XY")
4838: stepName = "doc.ProfileSets.Add"
4839: ps2 = doc.ProfileSets.Add()
4840: stepName = "ps2.Profiles.Add"
4841: profile3 = ps2.Profiles.Add(plane1)
4842: stepName = "profile3.Lines2d.AddBy2Points"
4843: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1))
4844: stepName = "profile3.Dimensions.Constraint"
4845: profile3.Dimensions.Constraint = False
4846: stepName = "profile3.Dimensions.AddLength"
4847: dimension5 = profile3.Dimensions.AddLength(line4)
4848: stepName = "profile3.Arcs2d.AddByCenterStartEnd"
4849: arc6 = profile3.Arcs2d.AddByCenterStartEnd(Coordinate(profile3, 0.03, 0.01, 0.0, 0), Coordinate(profile3, 0.03, 0.01, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1), Coordinate(profile3, 0.04, 0.01, 0.0, 0), Coordinate(profile3, 0.04, 0.01, 0.0, 1))
4850: stepName = "profile3.Dimensions.Constraint"
4851: profile3.Dimensions.Constraint = False
4852: stepName = "profile3.Dimensions.AddCircularDiameter"
4853: dimension7 = profile3.Dimensions.AddCircularDiameter(arc6)
4854: stepName = "profile3.Lines2d.AddBy2Points"
4855: line8 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.04, 0.01, 0.0, 0), Coordinate(profile3, 0.04, 0.01, 0.0, 1), Coordinate(profile3, 0.04, 0.03, 0.0, 0), Coordinate(profile3, 0.04, 0.03, 0.0, 1))
4856: stepName = "profile3.Dimensions.Constraint"
4857: profile3.Dimensions.Constraint = False
4858: stepName = "profile3.Dimensions.AddLength"
4859: dimension9 = profile3.Dimensions.AddLength(line8)
4860: stepName = "profile3.Relations2d.AddKeypoint"
4861: profile3.Relations2d.AddKeypoint(line4, 1, arc6, 1)
4862: stepName = "profile3.Relations2d.AddKeypoint"
4863: profile3.Relations2d.AddKeypoint(arc6, 2, line8, 0)
4864: stepName = "profile3.Relations2d.AddFix"
4865: profile3.Relations2d.AddFix(line4)
4866: stepName = "profile3.End"
4867: validation10 = profile3.[End](12)
4868: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
4869: stepName = "profile3.Visible"
4870: profile3.Visible = False
4871: stepName = "helpers.BasePlane"
4872: plane11 = BasePlane(doc, "YZ")
4873: stepName = "doc.ProfileSets.Add"
4874: ps12 = doc.ProfileSets.Add()
4875: stepName = "ps12.Profiles.Add"
4876: profile13 = ps12.Profiles.Add(plane11)
4877: stepName = "profile13.Circles2d.AddByCenterRadius"
4878: circle14 = profile13.Circles2d.AddByCenterRadius(Coordinate(profile13, 0.0, 0.0, 0.0, 0), Coordinate(profile13, 0.0, 0.0, 0.0, 1), 0.0025)
4879: stepName = "profile13.Relations2d.AddFix"
4880: profile13.Relations2d.AddFix(circle14)
4881: stepName = "profile13.Dimensions.Constraint"
4882: profile13.Dimensions.Constraint = False
4883: stepName = "profile13.Dimensions.AddCircularDiameter"
4884: dimension15 = profile13.Dimensions.AddCircularDiameter(circle14)
4885: stepName = "profile13.End"
4886: validation16 = profile13.[End](1)
4887: If CInt(validation16) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation16))
4888: stepName = "profile13.Visible"
4889: profile13.Visible = False
4890: stepName = "helpers.BodyVolume"
4891: volume17 = BodyVolume(doc)
4892: stepName = "doc.Models.AddSweptProtrusion"
4893: array59 = TypedArray("Profile", New Object() {profile3})
4894: array60 = TypedArray("Int32", New Object() {ApiConstant("FeaturePropertyConstants", "igProfileBasedCrossSection")})
4895: array61 = TypedArray("Profile", New Object() {profile13})
4896: array62 = TypedArray("Int32", New Object() {ApiConstant("FeaturePropertyConstants", "igProfileBasedCrossSection")})
4897: array63 = TypedArray("Object", New Object() {TypedArray("Double", New Object() {0, 0})})
4898: model = TrySectionShapes(doc.Models, "AddSweptProtrusion", New Object() {1, array59, array60, 1, array61, array62, array63, Nothing, ApiConstant("FeaturePropertyConstants", "igLeft"), ApiConstant("FeaturePropertyConstants", "igNone"), 0, Nothing, ApiConstant("FeaturePropertyConstants", "igNone"), 0, Nothing})
4899: stepName = "helpers.CheckFeature"
4900: CheckFeature(doc, model, volume17, "add", "doc.Models.AddSweptProtrusion", True)
4901: stepName = "model.SweptProtrusions.Item"
4902: feature18 = model.SweptProtrusions.Item(1)
            Case "P11a"
4904: stepName = "helpers.BasePlane"
4905: plane1 = BasePlane(doc, "XY")
4906: stepName = "doc.ProfileSets.Add"
4907: ps2 = doc.ProfileSets.Add()
4908: stepName = "ps2.Profiles.Add"
4909: profile3 = ps2.Profiles.Add(plane1)
4910: stepName = "profile3.Lines2d.AddBy2Points"
4911: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.01, 0.0, 0), Coordinate(profile3, -0.01, -0.01, 0.0, 1), Coordinate(profile3, 0.01, -0.01, 0.0, 0), Coordinate(profile3, 0.01, -0.01, 0.0, 1))
4912: stepName = "profile3.Lines2d.AddBy2Points"
4913: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.01, 0.0, 0), Coordinate(profile3, 0.01, -0.01, 0.0, 1), Coordinate(profile3, 0.01, 0.01, 0.0, 0), Coordinate(profile3, 0.01, 0.01, 0.0, 1))
4914: stepName = "profile3.Lines2d.AddBy2Points"
4915: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.01, 0.0, 0), Coordinate(profile3, 0.01, 0.01, 0.0, 1), Coordinate(profile3, -0.01, 0.01, 0.0, 0), Coordinate(profile3, -0.01, 0.01, 0.0, 1))
4916: stepName = "profile3.Lines2d.AddBy2Points"
4917: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.01, 0.0, 0), Coordinate(profile3, -0.01, 0.01, 0.0, 1), Coordinate(profile3, -0.01, -0.01, 0.0, 0), Coordinate(profile3, -0.01, -0.01, 0.0, 1))
4918: stepName = "profile3.Relations2d.AddKeypoint"
4919: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
4920: stepName = "profile3.Relations2d.AddKeypoint"
4921: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
4922: stepName = "profile3.Relations2d.AddKeypoint"
4923: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
4924: stepName = "profile3.Relations2d.AddKeypoint"
4925: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
4926: stepName = "profile3.Relations2d.AddFix"
4927: profile3.Relations2d.AddFix(line4)
4928: stepName = "profile3.Relations2d.AddFix"
4929: profile3.Relations2d.AddFix(line6)
4930: stepName = "profile3.Dimensions.Constraint"
4931: profile3.Dimensions.Constraint = False
4932: stepName = "profile3.Dimensions.AddLength"
4933: dimension8 = profile3.Dimensions.AddLength(line4)
4934: stepName = "profile3.Dimensions.AddLength"
4935: dimension9 = profile3.Dimensions.AddLength(line5)
4936: stepName = "profile3.End"
4937: validation10 = profile3.[End](1)
4938: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
4939: stepName = "profile3.Visible"
4940: profile3.Visible = False
4941: stepName = "helpers.BasePlane"
4942: plane11 = BasePlane(doc, "XY")
4943: stepName = "doc.RefPlanes.AddParallelByDistance"
4944: plane12 = doc.RefPlanes.AddParallelByDistance(plane11, 0.03, PlaneSide(plane11, 2, 2))
4945: stepName = "doc.ProfileSets.Add"
4946: ps13 = doc.ProfileSets.Add()
4947: stepName = "ps13.Profiles.Add"
4948: profile14 = ps13.Profiles.Add(plane12)
4949: stepName = "profile14.Circles2d.AddByCenterRadius"
4950: circle15 = profile14.Circles2d.AddByCenterRadius(Coordinate(profile14, 0.0, 0.0, 0.03, 0), Coordinate(profile14, 0.0, 0.0, 0.03, 1), 0.005)
4951: stepName = "profile14.Relations2d.AddFix"
4952: profile14.Relations2d.AddFix(circle15)
4953: stepName = "profile14.Dimensions.Constraint"
4954: profile14.Dimensions.Constraint = False
4955: stepName = "profile14.Dimensions.AddCircularDiameter"
4956: dimension16 = profile14.Dimensions.AddCircularDiameter(circle15)
4957: stepName = "profile14.End"
4958: validation17 = profile14.[End](1)
4959: If CInt(validation17) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation17))
4960: stepName = "profile14.Visible"
4961: profile14.Visible = False
4962: stepName = "helpers.ValidateLoftSections"
4963: array64 = TypedArray("Profile", New Object() {profile3, profile14})
4964: array65 = TypedArray("Object", New Object() {plane1, plane12})
4965: ValidateLoftSections(array64, array65)
4966: stepName = "helpers.BodyVolume"
4967: volume18 = BodyVolume(doc)
4968: stepName = "doc.Models.AddLoftedProtrusion"
4969: array66 = TypedArray("Profile", New Object() {profile3, profile14})
4970: array67 = TypedArray("Int32", New Object() {ApiConstant("FeaturePropertyConstants", "igProfileBasedCrossSection"), ApiConstant("FeaturePropertyConstants", "igProfileBasedCrossSection")})
4971: array68 = TypedArray("Object", New Object() {TypedArray("Double", New Object() {Coordinate(profile3, -0.01, -0.01, 0.0, 0), Coordinate(profile3, -0.01, -0.01, 0.0, 1)}), TypedArray("Double", New Object() {0, 0})})
4972: model = TrySectionShapes(doc.Models, "AddLoftedProtrusion", New Object() {2, array66, array67, array68, Nothing, ApiConstant("FeaturePropertyConstants", "igLeft"), ApiConstant("FeaturePropertyConstants", "igNone"), 0, Nothing, ApiConstant("FeaturePropertyConstants", "igNone"), 0, Nothing, ApiConstant("FeaturePropertyConstants", "igNone"), 0, ApiConstant("FeaturePropertyConstants", "igNone"), 0})
4973: stepName = "helpers.CheckFeature"
4974: CheckFeature(doc, model, volume18, "add", "doc.Models.AddLoftedProtrusion", True)
4975: stepName = "model.LoftedProtrusions.Item"
4976: feature19 = model.LoftedProtrusions.Item(1)
            Case "P11b"
4978: stepName = "helpers.BasePlane"
4979: plane1 = BasePlane(doc, "XY")
4980: stepName = "doc.ProfileSets.Add"
4981: ps2 = doc.ProfileSets.Add()
4982: stepName = "ps2.Profiles.Add"
4983: profile3 = ps2.Profiles.Add(plane1)
4984: stepName = "profile3.Lines2d.AddBy2Points"
4985: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.01, 0.0, 0), Coordinate(profile3, -0.01, -0.01, 0.0, 1), Coordinate(profile3, 0.01, -0.01, 0.0, 0), Coordinate(profile3, 0.01, -0.01, 0.0, 1))
4986: stepName = "profile3.Lines2d.AddBy2Points"
4987: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.01, 0.0, 0), Coordinate(profile3, 0.01, -0.01, 0.0, 1), Coordinate(profile3, 0.01, 0.01, 0.0, 0), Coordinate(profile3, 0.01, 0.01, 0.0, 1))
4988: stepName = "profile3.Lines2d.AddBy2Points"
4989: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.01, 0.0, 0), Coordinate(profile3, 0.01, 0.01, 0.0, 1), Coordinate(profile3, -0.01, 0.01, 0.0, 0), Coordinate(profile3, -0.01, 0.01, 0.0, 1))
4990: stepName = "profile3.Lines2d.AddBy2Points"
4991: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.01, 0.0, 0), Coordinate(profile3, -0.01, 0.01, 0.0, 1), Coordinate(profile3, -0.01, -0.01, 0.0, 0), Coordinate(profile3, -0.01, -0.01, 0.0, 1))
4992: stepName = "profile3.Relations2d.AddKeypoint"
4993: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
4994: stepName = "profile3.Relations2d.AddKeypoint"
4995: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
4996: stepName = "profile3.Relations2d.AddKeypoint"
4997: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
4998: stepName = "profile3.Relations2d.AddKeypoint"
4999: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
5000: stepName = "profile3.Relations2d.AddFix"
5001: profile3.Relations2d.AddFix(line4)
5002: stepName = "profile3.Relations2d.AddFix"
5003: profile3.Relations2d.AddFix(line6)
5004: stepName = "profile3.Dimensions.Constraint"
5005: profile3.Dimensions.Constraint = False
5006: stepName = "profile3.Dimensions.AddLength"
5007: dimension8 = profile3.Dimensions.AddLength(line4)
5008: stepName = "profile3.Dimensions.AddLength"
5009: dimension9 = profile3.Dimensions.AddLength(line5)
5010: stepName = "profile3.End"
5011: validation10 = profile3.[End](1)
5012: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
5013: stepName = "profile3.Visible"
5014: profile3.Visible = False
5015: stepName = "helpers.BasePlane"
5016: plane11 = BasePlane(doc, "XY")
5017: stepName = "doc.RefPlanes.AddParallelByDistance"
5018: plane12 = doc.RefPlanes.AddParallelByDistance(plane11, 0.04, PlaneSide(plane11, 2, 2))
5019: stepName = "doc.ProfileSets.Add"
5020: ps13 = doc.ProfileSets.Add()
5021: stepName = "ps13.Profiles.Add"
5022: profile14 = ps13.Profiles.Add(plane12)
5023: stepName = "profile14.Circles2d.AddByCenterRadius"
5024: circle15 = profile14.Circles2d.AddByCenterRadius(Coordinate(profile14, 0.0, 0.0, 0.04, 0), Coordinate(profile14, 0.0, 0.0, 0.04, 1), 0.005)
5025: stepName = "profile14.Relations2d.AddFix"
5026: profile14.Relations2d.AddFix(circle15)
5027: stepName = "profile14.Dimensions.Constraint"
5028: profile14.Dimensions.Constraint = False
5029: stepName = "profile14.Dimensions.AddCircularDiameter"
5030: dimension16 = profile14.Dimensions.AddCircularDiameter(circle15)
5031: stepName = "profile14.End"
5032: validation17 = profile14.[End](1)
5033: If CInt(validation17) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation17))
5034: stepName = "profile14.Visible"
5035: profile14.Visible = False
5036: stepName = "helpers.ValidateLoftSections"
5037: array69 = TypedArray("Profile", New Object() {profile3, profile14})
5038: array70 = TypedArray("Object", New Object() {plane1, plane12})
5039: ValidateLoftSections(array69, array70)
5040: stepName = "helpers.BodyVolume"
5041: volume18 = BodyVolume(doc)
5042: stepName = "doc.Models.AddLoftedProtrusion"
5043: array71 = TypedArray("Profile", New Object() {profile3, profile14})
5044: array72 = TypedArray("Int32", New Object() {ApiConstant("FeaturePropertyConstants", "igProfileBasedCrossSection"), ApiConstant("FeaturePropertyConstants", "igProfileBasedCrossSection")})
5045: array73 = TypedArray("Object", New Object() {TypedArray("Double", New Object() {Coordinate(profile3, -0.01, -0.01, 0.0, 0), Coordinate(profile3, -0.01, -0.01, 0.0, 1)}), TypedArray("Double", New Object() {0, 0})})
5046: model = TrySectionShapes(doc.Models, "AddLoftedProtrusion", New Object() {2, array71, array72, array73, Nothing, ApiConstant("FeaturePropertyConstants", "igLeft"), ApiConstant("FeaturePropertyConstants", "igNone"), 0, Nothing, ApiConstant("FeaturePropertyConstants", "igNone"), 0, Nothing, ApiConstant("FeaturePropertyConstants", "igNone"), 0, ApiConstant("FeaturePropertyConstants", "igNone"), 0})
5047: stepName = "helpers.CheckFeature"
5048: CheckFeature(doc, model, volume18, "add", "doc.Models.AddLoftedProtrusion", True)
5049: stepName = "model.LoftedProtrusions.Item"
5050: feature19 = model.LoftedProtrusions.Item(1)
            Case "P12a"
5052: stepName = "helpers.ParametricPlate"
5053: model = ParametricPlate(doc, "plate_w", 20, 30, 10, "plate_w/2")
5054: stepName = "helpers.CheckFeature"
5055: CheckFeature(doc, model, 0.0, "add", "parametric plate", True)
            Case "P12b"
5057: stepName = "helpers.ParametricPlate"
5058: model = ParametricPlate(doc, "plate_w", 25, 30, 12.5, "plate_w/2")
5059: stepName = "helpers.CheckFeature"
5060: CheckFeature(doc, model, 0.0, "add", "parametric plate", True)
            Case "P13a"
5062: stepName = "helpers.BasePlane"
5063: plane1 = BasePlane(doc, "XY")
5064: stepName = "doc.RefPlanes.AddParallelByDistance"
5065: plane2 = doc.RefPlanes.AddParallelByDistance(plane1, 0.015, PlaneSide(plane1, 2, 2))
5066: stepName = "doc.ProfileSets.Add"
5067: ps3 = doc.ProfileSets.Add()
5068: stepName = "ps3.Profiles.Add"
5069: profile4 = ps3.Profiles.Add(plane2)
5070: stepName = "profile4.Circles2d.AddByCenterRadius"
5071: circle5 = profile4.Circles2d.AddByCenterRadius(Coordinate(profile4, 0.0, 0.0, 0.015, 0), Coordinate(profile4, 0.0, 0.0, 0.015, 1), 0.005)
5072: stepName = "profile4.Relations2d.AddFix"
5073: profile4.Relations2d.AddFix(circle5)
5074: stepName = "profile4.Dimensions.Constraint"
5075: profile4.Dimensions.Constraint = False
5076: stepName = "profile4.Dimensions.AddCircularDiameter"
5077: dimension6 = profile4.Dimensions.AddCircularDiameter(circle5)
5078: stepName = "profile4.End"
5079: validation7 = profile4.[End](12)
5080: If CInt(validation7) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation7))
5081: stepName = "profile4.Visible"
5082: profile4.Visible = False
5083: stepName = "helpers.BodyVolume"
5084: volume8 = BodyVolume(doc)
5085: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
5086: array74 = TypedArray("Profile", New Object() {profile4})
5087: model = doc.Models.AddFiniteExtrudedProtrusion(1, array74, PlaneSide(plane2, 2, 2), 0.005)
5088: stepName = "helpers.CheckFeature"
5089: CheckFeature(doc, model, volume8, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
5090: stepName = "model.ExtrudedProtrusions.Item"
5091: feature9 = model.ExtrudedProtrusions.Item(1)
            Case "P13b"
5093: stepName = "helpers.BasePlane"
5094: plane1 = BasePlane(doc, "XY")
5095: stepName = "doc.RefPlanes.AddParallelByDistance"
5096: plane2 = doc.RefPlanes.AddParallelByDistance(plane1, 0.02, PlaneSide(plane1, 2, 2))
5097: stepName = "doc.ProfileSets.Add"
5098: ps3 = doc.ProfileSets.Add()
5099: stepName = "ps3.Profiles.Add"
5100: profile4 = ps3.Profiles.Add(plane2)
5101: stepName = "profile4.Circles2d.AddByCenterRadius"
5102: circle5 = profile4.Circles2d.AddByCenterRadius(Coordinate(profile4, 0.0, 0.0, 0.02, 0), Coordinate(profile4, 0.0, 0.0, 0.02, 1), 0.005)
5103: stepName = "profile4.Relations2d.AddFix"
5104: profile4.Relations2d.AddFix(circle5)
5105: stepName = "profile4.Dimensions.Constraint"
5106: profile4.Dimensions.Constraint = False
5107: stepName = "profile4.Dimensions.AddCircularDiameter"
5108: dimension6 = profile4.Dimensions.AddCircularDiameter(circle5)
5109: stepName = "profile4.End"
5110: validation7 = profile4.[End](12)
5111: If CInt(validation7) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation7))
5112: stepName = "profile4.Visible"
5113: profile4.Visible = False
5114: stepName = "helpers.BodyVolume"
5115: volume8 = BodyVolume(doc)
5116: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
5117: array75 = TypedArray("Profile", New Object() {profile4})
5118: model = doc.Models.AddFiniteExtrudedProtrusion(1, array75, PlaneSide(plane2, 2, 2), 0.005)
5119: stepName = "helpers.CheckFeature"
5120: CheckFeature(doc, model, volume8, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
5121: stepName = "model.ExtrudedProtrusions.Item"
5122: feature9 = model.ExtrudedProtrusions.Item(1)
            Case "P14a"
5124: stepName = "helpers.Path3D"
5125: array76 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 0.02, 0.0, 0.0, 0.02, 0.02, 0.01})
5126: path1 = Path3D(doc, array76)
5127: stepName = "helpers.BasePlane"
5128: plane2 = BasePlane(doc, "YZ")
5129: stepName = "doc.ProfileSets.Add"
5130: ps3 = doc.ProfileSets.Add()
5131: stepName = "ps3.Profiles.Add"
5132: profile4 = ps3.Profiles.Add(plane2)
5133: stepName = "profile4.Circles2d.AddByCenterRadius"
5134: circle5 = profile4.Circles2d.AddByCenterRadius(Coordinate(profile4, 0.0, 0.0, 0.0, 0), Coordinate(profile4, 0.0, 0.0, 0.0, 1), 0.0015)
5135: stepName = "profile4.Relations2d.AddFix"
5136: profile4.Relations2d.AddFix(circle5)
5137: stepName = "profile4.Dimensions.Constraint"
5138: profile4.Dimensions.Constraint = False
5139: stepName = "profile4.Dimensions.AddCircularDiameter"
5140: dimension6 = profile4.Dimensions.AddCircularDiameter(circle5)
5141: stepName = "profile4.End"
5142: validation7 = profile4.[End](1)
5143: If CInt(validation7) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation7))
5144: stepName = "profile4.Visible"
5145: profile4.Visible = False
5146: stepName = "helpers.BodyVolume"
5147: volume8 = BodyVolume(doc)
5148: stepName = "helpers.Sweep3D"
5149: model = Sweep3D(doc, path1, profile4)
5150: stepName = "helpers.CheckFeature"
5151: CheckFeature(doc, model, volume8, "add", "doc.Models.AddSweptProtrusion", True)
5152: stepName = "model.SweptProtrusions.Item"
5153: feature9 = model.SweptProtrusions.Item(1)
            Case "P14b"
5155: stepName = "helpers.Path3D"
5156: array77 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 0.02, 0.0, 0.0, 0.02, 0.02, 0.015})
5157: path1 = Path3D(doc, array77)
5158: stepName = "helpers.BasePlane"
5159: plane2 = BasePlane(doc, "YZ")
5160: stepName = "doc.ProfileSets.Add"
5161: ps3 = doc.ProfileSets.Add()
5162: stepName = "ps3.Profiles.Add"
5163: profile4 = ps3.Profiles.Add(plane2)
5164: stepName = "profile4.Circles2d.AddByCenterRadius"
5165: circle5 = profile4.Circles2d.AddByCenterRadius(Coordinate(profile4, 0.0, 0.0, 0.0, 0), Coordinate(profile4, 0.0, 0.0, 0.0, 1), 0.0015)
5166: stepName = "profile4.Relations2d.AddFix"
5167: profile4.Relations2d.AddFix(circle5)
5168: stepName = "profile4.Dimensions.Constraint"
5169: profile4.Dimensions.Constraint = False
5170: stepName = "profile4.Dimensions.AddCircularDiameter"
5171: dimension6 = profile4.Dimensions.AddCircularDiameter(circle5)
5172: stepName = "profile4.End"
5173: validation7 = profile4.[End](1)
5174: If CInt(validation7) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation7))
5175: stepName = "profile4.Visible"
5176: profile4.Visible = False
5177: stepName = "helpers.BodyVolume"
5178: volume8 = BodyVolume(doc)
5179: stepName = "helpers.Sweep3D"
5180: model = Sweep3D(doc, path1, profile4)
5181: stepName = "helpers.CheckFeature"
5182: CheckFeature(doc, model, volume8, "add", "doc.Models.AddSweptProtrusion", True)
5183: stepName = "model.SweptProtrusions.Item"
5184: feature9 = model.SweptProtrusions.Item(1)
            Case "P15a"
5186: stepName = "helpers.BasePlane"
5187: plane1 = BasePlane(doc, "XY")
5188: stepName = "doc.ProfileSets.Add"
5189: ps2 = doc.ProfileSets.Add()
5190: stepName = "ps2.Profiles.Add"
5191: profile3 = ps2.Profiles.Add(plane1)
5192: stepName = "profile3.Lines2d.AddBy2Points"
5193: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
5194: stepName = "profile3.Lines2d.AddBy2Points"
5195: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
5196: stepName = "profile3.Lines2d.AddBy2Points"
5197: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
5198: stepName = "profile3.Lines2d.AddBy2Points"
5199: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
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
5223: stepName = "helpers.BodyVolume"
5224: volume11 = BodyVolume(doc)
5225: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
5226: array78 = TypedArray("Profile", New Object() {profile3})
5227: model = doc.Models.AddFiniteExtrudedProtrusion(1, array78, PlaneSide(plane1, 2, 2), 0.01)
5228: stepName = "helpers.CheckFeature"
5229: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
5230: stepName = "model.ExtrudedProtrusions.Item"
5231: feature12 = model.ExtrudedProtrusions.Item(1)
5232: stepName = "helpers.ApplyAppearance"
5233: ApplyAppearance(doc, model, "red", "model")
            Case "P15b"
5235: stepName = "helpers.BasePlane"
5236: plane1 = BasePlane(doc, "XY")
5237: stepName = "doc.ProfileSets.Add"
5238: ps2 = doc.ProfileSets.Add()
5239: stepName = "ps2.Profiles.Add"
5240: profile3 = ps2.Profiles.Add(plane1)
5241: stepName = "profile3.Lines2d.AddBy2Points"
5242: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
5243: stepName = "profile3.Lines2d.AddBy2Points"
5244: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
5245: stepName = "profile3.Lines2d.AddBy2Points"
5246: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
5247: stepName = "profile3.Lines2d.AddBy2Points"
5248: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
5249: stepName = "profile3.Relations2d.AddKeypoint"
5250: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
5251: stepName = "profile3.Relations2d.AddKeypoint"
5252: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
5253: stepName = "profile3.Relations2d.AddKeypoint"
5254: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
5255: stepName = "profile3.Relations2d.AddKeypoint"
5256: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
5257: stepName = "profile3.Relations2d.AddFix"
5258: profile3.Relations2d.AddFix(line4)
5259: stepName = "profile3.Relations2d.AddFix"
5260: profile3.Relations2d.AddFix(line6)
5261: stepName = "profile3.Dimensions.Constraint"
5262: profile3.Dimensions.Constraint = False
5263: stepName = "profile3.Dimensions.AddLength"
5264: dimension8 = profile3.Dimensions.AddLength(line4)
5265: stepName = "profile3.Dimensions.AddLength"
5266: dimension9 = profile3.Dimensions.AddLength(line5)
5267: stepName = "profile3.End"
5268: validation10 = profile3.[End](12)
5269: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
5270: stepName = "profile3.Visible"
5271: profile3.Visible = False
5272: stepName = "helpers.BodyVolume"
5273: volume11 = BodyVolume(doc)
5274: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
5275: array79 = TypedArray("Profile", New Object() {profile3})
5276: model = doc.Models.AddFiniteExtrudedProtrusion(1, array79, PlaneSide(plane1, 2, 2), 0.01)
5277: stepName = "helpers.CheckFeature"
5278: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
5279: stepName = "model.ExtrudedProtrusions.Item"
5280: feature12 = model.ExtrudedProtrusions.Item(1)
5281: stepName = "helpers.ApplyAppearance"
5282: ApplyAppearance(doc, model, "red", "model")
5283: stepName = "helpers.ApplyAppearance"
5284: ApplyAppearance(doc, model, "red", "model")
5285: stepName = "helpers.FaceAt"
5286: face13 = FaceAt(model, 0.0, 0.0, 0.01, 0, 0, 1)
5287: stepName = "helpers.ApplyAppearance"
5288: ApplyAppearance(doc, face13, "blue", "face")
            Case "P16a"
5290: stepName = "helpers.BasePlane"
5291: plane1 = BasePlane(doc, "XY")
5292: stepName = "doc.ProfileSets.Add"
5293: ps2 = doc.ProfileSets.Add()
5294: stepName = "ps2.Profiles.Add"
5295: profile3 = ps2.Profiles.Add(plane1)
5296: stepName = "profile3.Circles2d.AddByCenterRadius"
5297: circle4 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), 0.0025)
5298: stepName = "profile3.Relations2d.AddFix"
5299: profile3.Relations2d.AddFix(circle4)
5300: stepName = "profile3.Dimensions.Constraint"
5301: profile3.Dimensions.Constraint = False
5302: stepName = "profile3.Dimensions.AddCircularDiameter"
5303: dimension5 = profile3.Dimensions.AddCircularDiameter(circle4)
5304: stepName = "profile3.End"
5305: validation6 = profile3.[End](12)
5306: If CInt(validation6) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation6))
5307: stepName = "profile3.Visible"
5308: profile3.Visible = False
5309: stepName = "helpers.BodyVolume"
5310: volume7 = BodyVolume(doc)
5311: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
5312: array80 = TypedArray("Profile", New Object() {profile3})
5313: model = doc.Models.AddFiniteExtrudedProtrusion(1, array80, PlaneSide(plane1, 2, 2), 0.02)
5314: stepName = "helpers.CheckFeature"
5315: CheckFeature(doc, model, volume7, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
5316: stepName = "model.ExtrudedProtrusions.Item"
5317: feature8 = model.ExtrudedProtrusions.Item(1)
            Case "S01a"
5319: stepName = "helpers.BasePlane"
5320: plane1 = BasePlane(doc, "XY")
5321: stepName = "doc.ProfileSets.Add"
5322: ps2 = doc.ProfileSets.Add()
5323: stepName = "ps2.Profiles.Add"
5324: profile3 = ps2.Profiles.Add(plane1)
5325: stepName = "profile3.Lines2d.AddBy2Points"
5326: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
5327: stepName = "profile3.Lines2d.AddBy2Points"
5328: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
5329: stepName = "profile3.Lines2d.AddBy2Points"
5330: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
5331: stepName = "profile3.Lines2d.AddBy2Points"
5332: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
5333: stepName = "profile3.Relations2d.AddKeypoint"
5334: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
5335: stepName = "profile3.Relations2d.AddKeypoint"
5336: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
5337: stepName = "profile3.Relations2d.AddKeypoint"
5338: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
5339: stepName = "profile3.Relations2d.AddKeypoint"
5340: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
5341: stepName = "profile3.Relations2d.AddFix"
5342: profile3.Relations2d.AddFix(line4)
5343: stepName = "profile3.Relations2d.AddFix"
5344: profile3.Relations2d.AddFix(line6)
5345: stepName = "profile3.Dimensions.Constraint"
5346: profile3.Dimensions.Constraint = False
5347: stepName = "profile3.Dimensions.AddLength"
5348: dimension8 = profile3.Dimensions.AddLength(line4)
5349: stepName = "profile3.Dimensions.AddLength"
5350: dimension9 = profile3.Dimensions.AddLength(line5)
5351: stepName = "profile3.End"
5352: validation10 = profile3.[End](12)
5353: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
5354: stepName = "profile3.Visible"
5355: profile3.Visible = False
5356: stepName = "doc.SetGlobalParameter"
5357: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
5358: stepName = "doc.SetGlobalParameter"
5359: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
5360: stepName = "doc.SetGlobalParameter"
5361: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
5362: stepName = "helpers.BodyVolume"
5363: volume11 = BodyVolume(doc)
5364: stepName = "doc.Models.AddBaseTab"
5365: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
5366: stepName = "helpers.CheckFeature"
5367: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
            Case "S01b"
5369: stepName = "helpers.BasePlane"
5370: plane1 = BasePlane(doc, "XY")
5371: stepName = "doc.ProfileSets.Add"
5372: ps2 = doc.ProfileSets.Add()
5373: stepName = "ps2.Profiles.Add"
5374: profile3 = ps2.Profiles.Add(plane1)
5375: stepName = "profile3.Lines2d.AddBy2Points"
5376: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
5377: stepName = "profile3.Lines2d.AddBy2Points"
5378: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
5379: stepName = "profile3.Lines2d.AddBy2Points"
5380: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
5381: stepName = "profile3.Lines2d.AddBy2Points"
5382: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
5383: stepName = "profile3.Relations2d.AddKeypoint"
5384: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
5385: stepName = "profile3.Relations2d.AddKeypoint"
5386: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
5387: stepName = "profile3.Relations2d.AddKeypoint"
5388: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
5389: stepName = "profile3.Relations2d.AddKeypoint"
5390: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
5391: stepName = "profile3.Relations2d.AddFix"
5392: profile3.Relations2d.AddFix(line4)
5393: stepName = "profile3.Relations2d.AddFix"
5394: profile3.Relations2d.AddFix(line6)
5395: stepName = "profile3.Dimensions.Constraint"
5396: profile3.Dimensions.Constraint = False
5397: stepName = "profile3.Dimensions.AddLength"
5398: dimension8 = profile3.Dimensions.AddLength(line4)
5399: stepName = "profile3.Dimensions.AddLength"
5400: dimension9 = profile3.Dimensions.AddLength(line5)
5401: stepName = "profile3.End"
5402: validation10 = profile3.[End](12)
5403: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
5404: stepName = "profile3.Visible"
5405: profile3.Visible = False
5406: stepName = "doc.SetGlobalParameter"
5407: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.0025)
5408: stepName = "doc.SetGlobalParameter"
5409: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
5410: stepName = "doc.SetGlobalParameter"
5411: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
5412: stepName = "helpers.BodyVolume"
5413: volume11 = BodyVolume(doc)
5414: stepName = "doc.Models.AddBaseTab"
5415: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
5416: stepName = "helpers.CheckFeature"
5417: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
            Case "S02a"
5419: stepName = "helpers.BasePlane"
5420: plane1 = BasePlane(doc, "XY")
5421: stepName = "doc.ProfileSets.Add"
5422: ps2 = doc.ProfileSets.Add()
5423: stepName = "ps2.Profiles.Add"
5424: profile3 = ps2.Profiles.Add(plane1)
5425: stepName = "profile3.Lines2d.AddBy2Points"
5426: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
5427: stepName = "profile3.Lines2d.AddBy2Points"
5428: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
5429: stepName = "profile3.Lines2d.AddBy2Points"
5430: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
5431: stepName = "profile3.Lines2d.AddBy2Points"
5432: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
5433: stepName = "profile3.Relations2d.AddKeypoint"
5434: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
5435: stepName = "profile3.Relations2d.AddKeypoint"
5436: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
5437: stepName = "profile3.Relations2d.AddKeypoint"
5438: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
5439: stepName = "profile3.Relations2d.AddKeypoint"
5440: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
5441: stepName = "profile3.Relations2d.AddFix"
5442: profile3.Relations2d.AddFix(line4)
5443: stepName = "profile3.Relations2d.AddFix"
5444: profile3.Relations2d.AddFix(line6)
5445: stepName = "profile3.Dimensions.Constraint"
5446: profile3.Dimensions.Constraint = False
5447: stepName = "profile3.Dimensions.AddLength"
5448: dimension8 = profile3.Dimensions.AddLength(line4)
5449: stepName = "profile3.Dimensions.AddLength"
5450: dimension9 = profile3.Dimensions.AddLength(line5)
5451: stepName = "profile3.End"
5452: validation10 = profile3.[End](12)
5453: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
5454: stepName = "profile3.Visible"
5455: profile3.Visible = False
5456: stepName = "doc.SetGlobalParameter"
5457: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
5458: stepName = "doc.SetGlobalParameter"
5459: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
5460: stepName = "doc.SetGlobalParameter"
5461: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
5462: stepName = "helpers.BodyVolume"
5463: volume11 = BodyVolume(doc)
5464: stepName = "doc.Models.AddBaseTab"
5465: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
5466: stepName = "helpers.CheckFeature"
5467: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
5468: stepName = "helpers.EdgeAt"
5469: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
5470: stepName = "helpers.FlangeDiagnostic"
5471: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
5472: stepName = "helpers.BodyVolume"
5473: volume15 = BodyVolume(doc)
5474: stepName = "model.MultiEdgeFlanges.Add"
5475: array81 = TypedArray("Object", New Object() {edge12})
5476: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array81, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
5477: stepName = "helpers.CheckFeature"
5478: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
            Case "S02b"
5480: stepName = "helpers.BasePlane"
5481: plane1 = BasePlane(doc, "XY")
5482: stepName = "doc.ProfileSets.Add"
5483: ps2 = doc.ProfileSets.Add()
5484: stepName = "ps2.Profiles.Add"
5485: profile3 = ps2.Profiles.Add(plane1)
5486: stepName = "profile3.Lines2d.AddBy2Points"
5487: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
5488: stepName = "profile3.Lines2d.AddBy2Points"
5489: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
5490: stepName = "profile3.Lines2d.AddBy2Points"
5491: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
5492: stepName = "profile3.Lines2d.AddBy2Points"
5493: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
5494: stepName = "profile3.Relations2d.AddKeypoint"
5495: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
5496: stepName = "profile3.Relations2d.AddKeypoint"
5497: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
5498: stepName = "profile3.Relations2d.AddKeypoint"
5499: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
5500: stepName = "profile3.Relations2d.AddKeypoint"
5501: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
5502: stepName = "profile3.Relations2d.AddFix"
5503: profile3.Relations2d.AddFix(line4)
5504: stepName = "profile3.Relations2d.AddFix"
5505: profile3.Relations2d.AddFix(line6)
5506: stepName = "profile3.Dimensions.Constraint"
5507: profile3.Dimensions.Constraint = False
5508: stepName = "profile3.Dimensions.AddLength"
5509: dimension8 = profile3.Dimensions.AddLength(line4)
5510: stepName = "profile3.Dimensions.AddLength"
5511: dimension9 = profile3.Dimensions.AddLength(line5)
5512: stepName = "profile3.End"
5513: validation10 = profile3.[End](12)
5514: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
5515: stepName = "profile3.Visible"
5516: profile3.Visible = False
5517: stepName = "doc.SetGlobalParameter"
5518: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
5519: stepName = "doc.SetGlobalParameter"
5520: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
5521: stepName = "doc.SetGlobalParameter"
5522: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
5523: stepName = "helpers.BodyVolume"
5524: volume11 = BodyVolume(doc)
5525: stepName = "doc.Models.AddBaseTab"
5526: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
5527: stepName = "helpers.CheckFeature"
5528: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
5529: stepName = "helpers.EdgeAt"
5530: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
5531: stepName = "helpers.FlangeDiagnostic"
5532: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.025, 0.001, 0.44, 1.5707963267948966)
5533: stepName = "helpers.BodyVolume"
5534: volume15 = BodyVolume(doc)
5535: stepName = "model.MultiEdgeFlanges.Add"
5536: array82 = TypedArray("Object", New Object() {edge12})
5537: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array82, 2, 0.025, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
5538: stepName = "helpers.CheckFeature"
5539: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
            Case "S02c"
5541: stepName = "helpers.BasePlane"
5542: plane1 = BasePlane(doc, "XY")
5543: stepName = "doc.ProfileSets.Add"
5544: ps2 = doc.ProfileSets.Add()
5545: stepName = "ps2.Profiles.Add"
5546: profile3 = ps2.Profiles.Add(plane1)
5547: stepName = "profile3.Lines2d.AddBy2Points"
5548: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
5549: stepName = "profile3.Lines2d.AddBy2Points"
5550: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
5551: stepName = "profile3.Lines2d.AddBy2Points"
5552: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
5553: stepName = "profile3.Lines2d.AddBy2Points"
5554: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
5555: stepName = "profile3.Relations2d.AddKeypoint"
5556: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
5557: stepName = "profile3.Relations2d.AddKeypoint"
5558: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
5559: stepName = "profile3.Relations2d.AddKeypoint"
5560: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
5561: stepName = "profile3.Relations2d.AddKeypoint"
5562: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
5563: stepName = "profile3.Relations2d.AddFix"
5564: profile3.Relations2d.AddFix(line4)
5565: stepName = "profile3.Relations2d.AddFix"
5566: profile3.Relations2d.AddFix(line6)
5567: stepName = "profile3.Dimensions.Constraint"
5568: profile3.Dimensions.Constraint = False
5569: stepName = "profile3.Dimensions.AddLength"
5570: dimension8 = profile3.Dimensions.AddLength(line4)
5571: stepName = "profile3.Dimensions.AddLength"
5572: dimension9 = profile3.Dimensions.AddLength(line5)
5573: stepName = "profile3.End"
5574: validation10 = profile3.[End](12)
5575: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
5576: stepName = "profile3.Visible"
5577: profile3.Visible = False
5578: stepName = "doc.SetGlobalParameter"
5579: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
5580: stepName = "doc.SetGlobalParameter"
5581: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
5582: stepName = "doc.SetGlobalParameter"
5583: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
5584: stepName = "helpers.BodyVolume"
5585: volume11 = BodyVolume(doc)
5586: stepName = "doc.Models.AddBaseTab"
5587: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
5588: stepName = "helpers.CheckFeature"
5589: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
5590: stepName = "helpers.EdgeAt"
5591: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
5592: stepName = "helpers.FlangeDiagnostic"
5593: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.0471975511965976)
5594: stepName = "helpers.BodyVolume"
5595: volume15 = BodyVolume(doc)
5596: stepName = "model.MultiEdgeFlanges.Add"
5597: array83 = TypedArray("Object", New Object() {edge12})
5598: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array83, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.0471975511965976, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
5599: stepName = "helpers.CheckFeature"
5600: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
            Case "S02d"
5602: stepName = "helpers.BasePlane"
5603: plane1 = BasePlane(doc, "XY")
5604: stepName = "doc.ProfileSets.Add"
5605: ps2 = doc.ProfileSets.Add()
5606: stepName = "ps2.Profiles.Add"
5607: profile3 = ps2.Profiles.Add(plane1)
5608: stepName = "profile3.Lines2d.AddBy2Points"
5609: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
5610: stepName = "profile3.Lines2d.AddBy2Points"
5611: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
5612: stepName = "profile3.Lines2d.AddBy2Points"
5613: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
5614: stepName = "profile3.Lines2d.AddBy2Points"
5615: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
5616: stepName = "profile3.Relations2d.AddKeypoint"
5617: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
5618: stepName = "profile3.Relations2d.AddKeypoint"
5619: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
5620: stepName = "profile3.Relations2d.AddKeypoint"
5621: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
5622: stepName = "profile3.Relations2d.AddKeypoint"
5623: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
5624: stepName = "profile3.Relations2d.AddFix"
5625: profile3.Relations2d.AddFix(line4)
5626: stepName = "profile3.Relations2d.AddFix"
5627: profile3.Relations2d.AddFix(line6)
5628: stepName = "profile3.Dimensions.Constraint"
5629: profile3.Dimensions.Constraint = False
5630: stepName = "profile3.Dimensions.AddLength"
5631: dimension8 = profile3.Dimensions.AddLength(line4)
5632: stepName = "profile3.Dimensions.AddLength"
5633: dimension9 = profile3.Dimensions.AddLength(line5)
5634: stepName = "profile3.End"
5635: validation10 = profile3.[End](12)
5636: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
5637: stepName = "profile3.Visible"
5638: profile3.Visible = False
5639: stepName = "doc.SetGlobalParameter"
5640: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
5641: stepName = "doc.SetGlobalParameter"
5642: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
5643: stepName = "doc.SetGlobalParameter"
5644: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
5645: stepName = "helpers.BodyVolume"
5646: volume11 = BodyVolume(doc)
5647: stepName = "doc.Models.AddBaseTab"
5648: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
5649: stepName = "helpers.CheckFeature"
5650: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
5651: stepName = "helpers.EdgeAt"
5652: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
5653: stepName = "helpers.FlangeDiagnostic"
5654: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
5655: stepName = "helpers.BodyVolume"
5656: volume15 = BodyVolume(doc)
5657: stepName = "model.MultiEdgeFlanges.Add"
5658: array84 = TypedArray("Object", New Object() {edge12})
5659: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array84, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igInsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
5660: stepName = "helpers.CheckFeature"
5661: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
            Case "S02e"
5663: stepName = "helpers.BasePlane"
5664: plane1 = BasePlane(doc, "XY")
5665: stepName = "doc.ProfileSets.Add"
5666: ps2 = doc.ProfileSets.Add()
5667: stepName = "ps2.Profiles.Add"
5668: profile3 = ps2.Profiles.Add(plane1)
5669: stepName = "profile3.Lines2d.AddBy2Points"
5670: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
5671: stepName = "profile3.Lines2d.AddBy2Points"
5672: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
5673: stepName = "profile3.Lines2d.AddBy2Points"
5674: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
5675: stepName = "profile3.Lines2d.AddBy2Points"
5676: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
5677: stepName = "profile3.Relations2d.AddKeypoint"
5678: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
5679: stepName = "profile3.Relations2d.AddKeypoint"
5680: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
5681: stepName = "profile3.Relations2d.AddKeypoint"
5682: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
5683: stepName = "profile3.Relations2d.AddKeypoint"
5684: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
5685: stepName = "profile3.Relations2d.AddFix"
5686: profile3.Relations2d.AddFix(line4)
5687: stepName = "profile3.Relations2d.AddFix"
5688: profile3.Relations2d.AddFix(line6)
5689: stepName = "profile3.Dimensions.Constraint"
5690: profile3.Dimensions.Constraint = False
5691: stepName = "profile3.Dimensions.AddLength"
5692: dimension8 = profile3.Dimensions.AddLength(line4)
5693: stepName = "profile3.Dimensions.AddLength"
5694: dimension9 = profile3.Dimensions.AddLength(line5)
5695: stepName = "profile3.End"
5696: validation10 = profile3.[End](12)
5697: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
5698: stepName = "profile3.Visible"
5699: profile3.Visible = False
5700: stepName = "doc.SetGlobalParameter"
5701: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
5702: stepName = "doc.SetGlobalParameter"
5703: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
5704: stepName = "doc.SetGlobalParameter"
5705: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
5706: stepName = "helpers.BodyVolume"
5707: volume11 = BodyVolume(doc)
5708: stepName = "doc.Models.AddBaseTab"
5709: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
5710: stepName = "helpers.CheckFeature"
5711: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
5712: stepName = "helpers.EdgeAt"
5713: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
5714: stepName = "helpers.FlangeDiagnostic"
5715: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
5716: stepName = "helpers.BodyVolume"
5717: volume15 = BodyVolume(doc)
5718: stepName = "model.MultiEdgeFlanges.Add"
5719: array85 = TypedArray("Object", New Object() {edge12})
5720: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array85, 2, 0.02, ApiConstant("FeaturePropertyConstants", "igOutside"), System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
5721: stepName = "helpers.CheckFeature"
5722: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
            Case "S02f"
5724: stepName = "helpers.BasePlane"
5725: plane1 = BasePlane(doc, "XY")
5726: stepName = "doc.ProfileSets.Add"
5727: ps2 = doc.ProfileSets.Add()
5728: stepName = "ps2.Profiles.Add"
5729: profile3 = ps2.Profiles.Add(plane1)
5730: stepName = "profile3.Lines2d.AddBy2Points"
5731: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
5732: stepName = "profile3.Lines2d.AddBy2Points"
5733: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
5734: stepName = "profile3.Lines2d.AddBy2Points"
5735: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
5736: stepName = "profile3.Lines2d.AddBy2Points"
5737: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
5738: stepName = "profile3.Relations2d.AddKeypoint"
5739: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
5740: stepName = "profile3.Relations2d.AddKeypoint"
5741: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
5742: stepName = "profile3.Relations2d.AddKeypoint"
5743: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
5744: stepName = "profile3.Relations2d.AddKeypoint"
5745: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
5746: stepName = "profile3.Relations2d.AddFix"
5747: profile3.Relations2d.AddFix(line4)
5748: stepName = "profile3.Relations2d.AddFix"
5749: profile3.Relations2d.AddFix(line6)
5750: stepName = "profile3.Dimensions.Constraint"
5751: profile3.Dimensions.Constraint = False
5752: stepName = "profile3.Dimensions.AddLength"
5753: dimension8 = profile3.Dimensions.AddLength(line4)
5754: stepName = "profile3.Dimensions.AddLength"
5755: dimension9 = profile3.Dimensions.AddLength(line5)
5756: stepName = "profile3.End"
5757: validation10 = profile3.[End](12)
5758: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
5759: stepName = "profile3.Visible"
5760: profile3.Visible = False
5761: stepName = "doc.SetGlobalParameter"
5762: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
5763: stepName = "doc.SetGlobalParameter"
5764: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
5765: stepName = "doc.SetGlobalParameter"
5766: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
5767: stepName = "helpers.BodyVolume"
5768: volume11 = BodyVolume(doc)
5769: stepName = "doc.Models.AddBaseTab"
5770: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
5771: stepName = "helpers.CheckFeature"
5772: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
5773: stepName = "helpers.EdgeAt"
5774: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
5775: stepName = "helpers.FlangeExtent"
5776: extent13 = FlangeExtent(edge12, "width")
5777: stepName = "helpers.FlangeWidth1"
5778: width114 = FlangeWidth1(edge12, "width", 0.02, 0.05)
5779: stepName = "helpers.FlangeWidth2"
5780: width215 = FlangeWidth2(edge12, "width", 0.02, 0.05)
5781: stepName = "helpers.FlangeDiagnostic"
5782: diagnostic16 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
5783: stepName = "helpers.BodyVolume"
5784: volume18 = BodyVolume(doc)
5785: stepName = "model.MultiEdgeFlanges.Add"
5786: array86 = TypedArray("Object", New Object() {edge12})
5787: flange17 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array86, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, extent13, width114, width215, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
5788: stepName = "helpers.CheckFeature"
5789: CheckFeature(doc, flange17, volume18, "add", "model.MultiEdgeFlanges.Add", False)
5790: stepName = "helpers.PartialFlange"
5791: PartialFlange(doc, model, 0.02, 0.05, -1.0)
            Case "S02g"
5793: stepName = "helpers.BasePlane"
5794: plane1 = BasePlane(doc, "XY")
5795: stepName = "doc.ProfileSets.Add"
5796: ps2 = doc.ProfileSets.Add()
5797: stepName = "ps2.Profiles.Add"
5798: profile3 = ps2.Profiles.Add(plane1)
5799: stepName = "profile3.Lines2d.AddBy2Points"
5800: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
5801: stepName = "profile3.Lines2d.AddBy2Points"
5802: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
5803: stepName = "profile3.Lines2d.AddBy2Points"
5804: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
5805: stepName = "profile3.Lines2d.AddBy2Points"
5806: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
5807: stepName = "profile3.Relations2d.AddKeypoint"
5808: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
5809: stepName = "profile3.Relations2d.AddKeypoint"
5810: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
5811: stepName = "profile3.Relations2d.AddKeypoint"
5812: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
5813: stepName = "profile3.Relations2d.AddKeypoint"
5814: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
5815: stepName = "profile3.Relations2d.AddFix"
5816: profile3.Relations2d.AddFix(line4)
5817: stepName = "profile3.Relations2d.AddFix"
5818: profile3.Relations2d.AddFix(line6)
5819: stepName = "profile3.Dimensions.Constraint"
5820: profile3.Dimensions.Constraint = False
5821: stepName = "profile3.Dimensions.AddLength"
5822: dimension8 = profile3.Dimensions.AddLength(line4)
5823: stepName = "profile3.Dimensions.AddLength"
5824: dimension9 = profile3.Dimensions.AddLength(line5)
5825: stepName = "profile3.End"
5826: validation10 = profile3.[End](12)
5827: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
5828: stepName = "profile3.Visible"
5829: profile3.Visible = False
5830: stepName = "doc.SetGlobalParameter"
5831: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
5832: stepName = "doc.SetGlobalParameter"
5833: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
5834: stepName = "doc.SetGlobalParameter"
5835: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
5836: stepName = "helpers.BodyVolume"
5837: volume11 = BodyVolume(doc)
5838: stepName = "doc.Models.AddBaseTab"
5839: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
5840: stepName = "helpers.CheckFeature"
5841: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
5842: stepName = "helpers.EdgeAt"
5843: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
5844: stepName = "helpers.FlangeExtent"
5845: extent13 = FlangeExtent(edge12, "offset")
5846: stepName = "helpers.FlangeWidth1"
5847: width114 = FlangeWidth1(edge12, "offset", 0.01, 0.03)
5848: stepName = "helpers.FlangeWidth2"
5849: width215 = FlangeWidth2(edge12, "offset", 0.01, 0.03)
5850: stepName = "helpers.FlangeDiagnostic"
5851: diagnostic16 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
5852: stepName = "helpers.BodyVolume"
5853: volume18 = BodyVolume(doc)
5854: stepName = "model.MultiEdgeFlanges.Add"
5855: array87 = TypedArray("Object", New Object() {edge12})
5856: flange17 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array87, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, extent13, width114, width215, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
5857: stepName = "helpers.CheckFeature"
5858: CheckFeature(doc, flange17, volume18, "add", "model.MultiEdgeFlanges.Add", False)
5859: stepName = "helpers.PartialFlange"
5860: PartialFlange(doc, model, 0.01, -1.0, 0.03)
            Case "S02h"
5862: stepName = "helpers.BasePlane"
5863: plane1 = BasePlane(doc, "XY")
5864: stepName = "doc.ProfileSets.Add"
5865: ps2 = doc.ProfileSets.Add()
5866: stepName = "ps2.Profiles.Add"
5867: profile3 = ps2.Profiles.Add(plane1)
5868: stepName = "profile3.Lines2d.AddBy2Points"
5869: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
5870: stepName = "profile3.Lines2d.AddBy2Points"
5871: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
5872: stepName = "profile3.Lines2d.AddBy2Points"
5873: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
5874: stepName = "profile3.Lines2d.AddBy2Points"
5875: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
5876: stepName = "profile3.Relations2d.AddKeypoint"
5877: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
5878: stepName = "profile3.Relations2d.AddKeypoint"
5879: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
5880: stepName = "profile3.Relations2d.AddKeypoint"
5881: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
5882: stepName = "profile3.Relations2d.AddKeypoint"
5883: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
5884: stepName = "profile3.Relations2d.AddFix"
5885: profile3.Relations2d.AddFix(line4)
5886: stepName = "profile3.Relations2d.AddFix"
5887: profile3.Relations2d.AddFix(line6)
5888: stepName = "profile3.Dimensions.Constraint"
5889: profile3.Dimensions.Constraint = False
5890: stepName = "profile3.Dimensions.AddLength"
5891: dimension8 = profile3.Dimensions.AddLength(line4)
5892: stepName = "profile3.Dimensions.AddLength"
5893: dimension9 = profile3.Dimensions.AddLength(line5)
5894: stepName = "profile3.End"
5895: validation10 = profile3.[End](12)
5896: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
5897: stepName = "profile3.Visible"
5898: profile3.Visible = False
5899: stepName = "doc.SetGlobalParameter"
5900: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
5901: stepName = "doc.SetGlobalParameter"
5902: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
5903: stepName = "doc.SetGlobalParameter"
5904: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
5905: stepName = "helpers.BodyVolume"
5906: volume11 = BodyVolume(doc)
5907: stepName = "doc.Models.AddBaseTab"
5908: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
5909: stepName = "helpers.CheckFeature"
5910: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
5911: stepName = "helpers.EdgeAt"
5912: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
5913: stepName = "helpers.FlangeDiagnostic"
5914: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
5915: stepName = "helpers.BodyVolume"
5916: volume15 = BodyVolume(doc)
5917: stepName = "model.MultiEdgeFlanges.Add"
5918: array88 = TypedArray("Object", New Object() {edge12})
5919: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array88, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
5920: stepName = "helpers.CheckFeature"
5921: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
5922: stepName = "helpers.FlangeRelief"
5923: FlangeRelief(flange14, "default", -1.0, 0.001)
            Case "S03a"
5925: stepName = "helpers.BasePlane"
5926: plane1 = BasePlane(doc, "XY")
5927: stepName = "doc.ProfileSets.Add"
5928: ps2 = doc.ProfileSets.Add()
5929: stepName = "ps2.Profiles.Add"
5930: profile3 = ps2.Profiles.Add(plane1)
5931: stepName = "profile3.Lines2d.AddBy2Points"
5932: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
5933: stepName = "profile3.Lines2d.AddBy2Points"
5934: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
5935: stepName = "profile3.Lines2d.AddBy2Points"
5936: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
5937: stepName = "profile3.Lines2d.AddBy2Points"
5938: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
5939: stepName = "profile3.Relations2d.AddKeypoint"
5940: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
5941: stepName = "profile3.Relations2d.AddKeypoint"
5942: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
5943: stepName = "profile3.Relations2d.AddKeypoint"
5944: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
5945: stepName = "profile3.Relations2d.AddKeypoint"
5946: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
5947: stepName = "profile3.Relations2d.AddFix"
5948: profile3.Relations2d.AddFix(line4)
5949: stepName = "profile3.Relations2d.AddFix"
5950: profile3.Relations2d.AddFix(line6)
5951: stepName = "profile3.Dimensions.Constraint"
5952: profile3.Dimensions.Constraint = False
5953: stepName = "profile3.Dimensions.AddLength"
5954: dimension8 = profile3.Dimensions.AddLength(line4)
5955: stepName = "profile3.Dimensions.AddLength"
5956: dimension9 = profile3.Dimensions.AddLength(line5)
5957: stepName = "profile3.End"
5958: validation10 = profile3.[End](12)
5959: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
5960: stepName = "profile3.Visible"
5961: profile3.Visible = False
5962: stepName = "doc.SetGlobalParameter"
5963: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
5964: stepName = "doc.SetGlobalParameter"
5965: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
5966: stepName = "doc.SetGlobalParameter"
5967: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
5968: stepName = "helpers.BodyVolume"
5969: volume11 = BodyVolume(doc)
5970: stepName = "doc.Models.AddBaseTab"
5971: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
5972: stepName = "helpers.CheckFeature"
5973: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
5974: stepName = "helpers.BodyVolume"
5975: volume12 = BodyVolume(doc)
5976: stepName = "helpers.MultiFlange"
5977: corner13 = MultiFlange(doc, model, "{""edges"":[{""edge"":{""through"":[50,60,2],""dir"":""X""}},{""edge"":{""through"":[100,30,2],""dir"":""Y""}}],""height"":20,""angle"":90,""direction"":""+Z"",""height_datum"":""default"",""bend_position"":""default"",""bend_radius"":1,""corner_relief"":""round"",""corner_relief_size"":4,""corner_gap"":0.5}", 0.002, 0.001, 0.44)
5978: stepName = "helpers.CheckFeature"
5979: CheckFeature(doc, corner13, volume12, "add", "multi-edge flange", False)
            Case "S03b"
5981: stepName = "helpers.BasePlane"
5982: plane1 = BasePlane(doc, "XY")
5983: stepName = "doc.ProfileSets.Add"
5984: ps2 = doc.ProfileSets.Add()
5985: stepName = "ps2.Profiles.Add"
5986: profile3 = ps2.Profiles.Add(plane1)
5987: stepName = "profile3.Lines2d.AddBy2Points"
5988: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
5989: stepName = "profile3.Lines2d.AddBy2Points"
5990: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
5991: stepName = "profile3.Lines2d.AddBy2Points"
5992: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
5993: stepName = "profile3.Lines2d.AddBy2Points"
5994: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
5995: stepName = "profile3.Relations2d.AddKeypoint"
5996: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
5997: stepName = "profile3.Relations2d.AddKeypoint"
5998: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
5999: stepName = "profile3.Relations2d.AddKeypoint"
6000: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
6001: stepName = "profile3.Relations2d.AddKeypoint"
6002: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
6003: stepName = "profile3.Relations2d.AddFix"
6004: profile3.Relations2d.AddFix(line4)
6005: stepName = "profile3.Relations2d.AddFix"
6006: profile3.Relations2d.AddFix(line6)
6007: stepName = "profile3.Dimensions.Constraint"
6008: profile3.Dimensions.Constraint = False
6009: stepName = "profile3.Dimensions.AddLength"
6010: dimension8 = profile3.Dimensions.AddLength(line4)
6011: stepName = "profile3.Dimensions.AddLength"
6012: dimension9 = profile3.Dimensions.AddLength(line5)
6013: stepName = "profile3.End"
6014: validation10 = profile3.[End](12)
6015: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
6016: stepName = "profile3.Visible"
6017: profile3.Visible = False
6018: stepName = "doc.SetGlobalParameter"
6019: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
6020: stepName = "doc.SetGlobalParameter"
6021: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
6022: stepName = "doc.SetGlobalParameter"
6023: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
6024: stepName = "helpers.BodyVolume"
6025: volume11 = BodyVolume(doc)
6026: stepName = "doc.Models.AddBaseTab"
6027: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
6028: stepName = "helpers.CheckFeature"
6029: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
6030: stepName = "helpers.BodyVolume"
6031: volume12 = BodyVolume(doc)
6032: stepName = "helpers.MultiFlange"
6033: corner13 = MultiFlange(doc, model, "{""edges"":[{""edge"":{""through"":[50,60,2],""dir"":""X""}},{""edge"":{""through"":[100,30,2],""dir"":""Y""}}],""height"":20,""angle"":90,""direction"":""+Z"",""height_datum"":""default"",""bend_position"":""default"",""bend_radius"":1,""corner_relief"":""square"",""corner_relief_size"":4,""corner_gap"":0.5}", 0.002, 0.001, 0.44)
6034: stepName = "helpers.CheckFeature"
6035: CheckFeature(doc, corner13, volume12, "add", "multi-edge flange", False)
            Case "S03c"
6037: stepName = "helpers.BasePlane"
6038: plane1 = BasePlane(doc, "XY")
6039: stepName = "doc.ProfileSets.Add"
6040: ps2 = doc.ProfileSets.Add()
6041: stepName = "ps2.Profiles.Add"
6042: profile3 = ps2.Profiles.Add(plane1)
6043: stepName = "profile3.Lines2d.AddBy2Points"
6044: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
6045: stepName = "profile3.Lines2d.AddBy2Points"
6046: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
6047: stepName = "profile3.Lines2d.AddBy2Points"
6048: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
6049: stepName = "profile3.Lines2d.AddBy2Points"
6050: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
6051: stepName = "profile3.Relations2d.AddKeypoint"
6052: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
6053: stepName = "profile3.Relations2d.AddKeypoint"
6054: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
6055: stepName = "profile3.Relations2d.AddKeypoint"
6056: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
6057: stepName = "profile3.Relations2d.AddKeypoint"
6058: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
6059: stepName = "profile3.Relations2d.AddFix"
6060: profile3.Relations2d.AddFix(line4)
6061: stepName = "profile3.Relations2d.AddFix"
6062: profile3.Relations2d.AddFix(line6)
6063: stepName = "profile3.Dimensions.Constraint"
6064: profile3.Dimensions.Constraint = False
6065: stepName = "profile3.Dimensions.AddLength"
6066: dimension8 = profile3.Dimensions.AddLength(line4)
6067: stepName = "profile3.Dimensions.AddLength"
6068: dimension9 = profile3.Dimensions.AddLength(line5)
6069: stepName = "profile3.End"
6070: validation10 = profile3.[End](12)
6071: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
6072: stepName = "profile3.Visible"
6073: profile3.Visible = False
6074: stepName = "doc.SetGlobalParameter"
6075: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
6076: stepName = "doc.SetGlobalParameter"
6077: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
6078: stepName = "doc.SetGlobalParameter"
6079: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
6080: stepName = "helpers.BodyVolume"
6081: volume11 = BodyVolume(doc)
6082: stepName = "doc.Models.AddBaseTab"
6083: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
6084: stepName = "helpers.CheckFeature"
6085: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
6086: stepName = "helpers.BodyVolume"
6087: volume12 = BodyVolume(doc)
6088: stepName = "helpers.MultiFlange"
6089: corner13 = MultiFlange(doc, model, "{""edges"":[{""edge"":{""through"":[50,60,2],""dir"":""X""}},{""edge"":{""through"":[100,30,2],""dir"":""Y""}}],""height"":20,""angle"":90,""direction"":""+Z"",""height_datum"":""default"",""bend_position"":""default"",""bend_radius"":1,""corner_relief"":""tear"",""corner_relief_size"":4,""corner_gap"":0.5}", 0.002, 0.001, 0.44)
6090: stepName = "helpers.CheckFeature"
6091: CheckFeature(doc, corner13, volume12, "add", "multi-edge flange", False)
            Case "S03d"
6093: stepName = "helpers.BasePlane"
6094: plane1 = BasePlane(doc, "XY")
6095: stepName = "doc.ProfileSets.Add"
6096: ps2 = doc.ProfileSets.Add()
6097: stepName = "ps2.Profiles.Add"
6098: profile3 = ps2.Profiles.Add(plane1)
6099: stepName = "profile3.Lines2d.AddBy2Points"
6100: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
6101: stepName = "profile3.Lines2d.AddBy2Points"
6102: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
6103: stepName = "profile3.Lines2d.AddBy2Points"
6104: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
6105: stepName = "profile3.Lines2d.AddBy2Points"
6106: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
6107: stepName = "profile3.Relations2d.AddKeypoint"
6108: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
6109: stepName = "profile3.Relations2d.AddKeypoint"
6110: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
6111: stepName = "profile3.Relations2d.AddKeypoint"
6112: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
6113: stepName = "profile3.Relations2d.AddKeypoint"
6114: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
6115: stepName = "profile3.Relations2d.AddFix"
6116: profile3.Relations2d.AddFix(line4)
6117: stepName = "profile3.Relations2d.AddFix"
6118: profile3.Relations2d.AddFix(line6)
6119: stepName = "profile3.Dimensions.Constraint"
6120: profile3.Dimensions.Constraint = False
6121: stepName = "profile3.Dimensions.AddLength"
6122: dimension8 = profile3.Dimensions.AddLength(line4)
6123: stepName = "profile3.Dimensions.AddLength"
6124: dimension9 = profile3.Dimensions.AddLength(line5)
6125: stepName = "profile3.End"
6126: validation10 = profile3.[End](12)
6127: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
6128: stepName = "profile3.Visible"
6129: profile3.Visible = False
6130: stepName = "doc.SetGlobalParameter"
6131: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
6132: stepName = "doc.SetGlobalParameter"
6133: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
6134: stepName = "doc.SetGlobalParameter"
6135: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
6136: stepName = "helpers.BodyVolume"
6137: volume11 = BodyVolume(doc)
6138: stepName = "doc.Models.AddBaseTab"
6139: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
6140: stepName = "helpers.CheckFeature"
6141: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
6142: stepName = "helpers.BodyVolume"
6143: volume12 = BodyVolume(doc)
6144: stepName = "helpers.MultiFlange"
6145: corner13 = MultiFlange(doc, model, "{""edges"":[{""edge"":{""through"":[50,60,2],""dir"":""X""}},{""edge"":{""through"":[100,30,2],""dir"":""Y""}}],""height"":20,""angle"":90,""direction"":""+Z"",""height_datum"":""default"",""bend_position"":""default"",""bend_radius"":1,""corner_relief"":""round"",""corner_relief_size"":5,""corner_gap"":0.5}", 0.002, 0.001, 0.44)
6146: stepName = "helpers.CheckFeature"
6147: CheckFeature(doc, corner13, volume12, "add", "multi-edge flange", False)
            Case "S03e"
6149: stepName = "helpers.BasePlane"
6150: plane1 = BasePlane(doc, "XY")
6151: stepName = "doc.ProfileSets.Add"
6152: ps2 = doc.ProfileSets.Add()
6153: stepName = "ps2.Profiles.Add"
6154: profile3 = ps2.Profiles.Add(plane1)
6155: stepName = "profile3.Lines2d.AddBy2Points"
6156: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
6157: stepName = "profile3.Lines2d.AddBy2Points"
6158: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
6159: stepName = "profile3.Lines2d.AddBy2Points"
6160: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
6161: stepName = "profile3.Lines2d.AddBy2Points"
6162: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
6163: stepName = "profile3.Relations2d.AddKeypoint"
6164: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
6165: stepName = "profile3.Relations2d.AddKeypoint"
6166: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
6167: stepName = "profile3.Relations2d.AddKeypoint"
6168: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
6169: stepName = "profile3.Relations2d.AddKeypoint"
6170: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
6171: stepName = "profile3.Relations2d.AddFix"
6172: profile3.Relations2d.AddFix(line4)
6173: stepName = "profile3.Relations2d.AddFix"
6174: profile3.Relations2d.AddFix(line6)
6175: stepName = "profile3.Dimensions.Constraint"
6176: profile3.Dimensions.Constraint = False
6177: stepName = "profile3.Dimensions.AddLength"
6178: dimension8 = profile3.Dimensions.AddLength(line4)
6179: stepName = "profile3.Dimensions.AddLength"
6180: dimension9 = profile3.Dimensions.AddLength(line5)
6181: stepName = "profile3.End"
6182: validation10 = profile3.[End](12)
6183: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
6184: stepName = "profile3.Visible"
6185: profile3.Visible = False
6186: stepName = "doc.SetGlobalParameter"
6187: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
6188: stepName = "doc.SetGlobalParameter"
6189: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
6190: stepName = "doc.SetGlobalParameter"
6191: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
6192: stepName = "helpers.BodyVolume"
6193: volume11 = BodyVolume(doc)
6194: stepName = "doc.Models.AddBaseTab"
6195: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
6196: stepName = "helpers.CheckFeature"
6197: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
6198: stepName = "helpers.BodyVolume"
6199: volume12 = BodyVolume(doc)
6200: stepName = "helpers.MultiFlange"
6201: corner13 = MultiFlange(doc, model, "{""edges"":[{""edge"":{""through"":[50,60,2],""dir"":""X""}},{""edge"":{""through"":[100,30,2],""dir"":""Y""}}],""height"":20,""angle"":90,""direction"":""+Z"",""height_datum"":""default"",""bend_position"":""default"",""bend_radius"":1,""corner_relief"":""round"",""corner_relief_size"":4,""corner_gap"":0.8}", 0.002, 0.001, 0.44)
6202: stepName = "helpers.CheckFeature"
6203: CheckFeature(doc, corner13, volume12, "add", "multi-edge flange", False)
            Case "S04a"
6205: stepName = "helpers.BasePlane"
6206: plane1 = BasePlane(doc, "XY")
6207: stepName = "doc.ProfileSets.Add"
6208: ps2 = doc.ProfileSets.Add()
6209: stepName = "ps2.Profiles.Add"
6210: profile3 = ps2.Profiles.Add(plane1)
6211: stepName = "profile3.Lines2d.AddBy2Points"
6212: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
6213: stepName = "profile3.Lines2d.AddBy2Points"
6214: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
6215: stepName = "profile3.Lines2d.AddBy2Points"
6216: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
6217: stepName = "profile3.Lines2d.AddBy2Points"
6218: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
6219: stepName = "profile3.Relations2d.AddKeypoint"
6220: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
6221: stepName = "profile3.Relations2d.AddKeypoint"
6222: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
6223: stepName = "profile3.Relations2d.AddKeypoint"
6224: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
6225: stepName = "profile3.Relations2d.AddKeypoint"
6226: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
6227: stepName = "profile3.Relations2d.AddFix"
6228: profile3.Relations2d.AddFix(line4)
6229: stepName = "profile3.Relations2d.AddFix"
6230: profile3.Relations2d.AddFix(line6)
6231: stepName = "profile3.Dimensions.Constraint"
6232: profile3.Dimensions.Constraint = False
6233: stepName = "profile3.Dimensions.AddLength"
6234: dimension8 = profile3.Dimensions.AddLength(line4)
6235: stepName = "profile3.Dimensions.AddLength"
6236: dimension9 = profile3.Dimensions.AddLength(line5)
6237: stepName = "profile3.End"
6238: validation10 = profile3.[End](12)
6239: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
6240: stepName = "profile3.Visible"
6241: profile3.Visible = False
6242: stepName = "doc.SetGlobalParameter"
6243: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
6244: stepName = "doc.SetGlobalParameter"
6245: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
6246: stepName = "doc.SetGlobalParameter"
6247: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
6248: stepName = "helpers.BodyVolume"
6249: volume11 = BodyVolume(doc)
6250: stepName = "doc.Models.AddBaseTab"
6251: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
6252: stepName = "helpers.CheckFeature"
6253: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
6254: stepName = "helpers.EdgeAt"
6255: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
6256: stepName = "helpers.FlangeDiagnostic"
6257: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
6258: stepName = "helpers.BodyVolume"
6259: volume15 = BodyVolume(doc)
6260: stepName = "model.MultiEdgeFlanges.Add"
6261: array89 = TypedArray("Object", New Object() {edge12})
6262: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array89, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
6263: stepName = "helpers.CheckFeature"
6264: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
6265: stepName = "helpers.BodyVolume"
6266: volume16 = BodyVolume(doc)
6267: stepName = "helpers.MakeHem"
6268: hem17 = MakeHem(doc, model, "single", "-Y", 0.001, 0.008, 0.002, 0.44)
6269: stepName = "helpers.CheckFeature"
6270: CheckFeature(doc, hem17, volume16, "add", "hem", False)
            Case "S04b"
6272: stepName = "helpers.BasePlane"
6273: plane1 = BasePlane(doc, "XY")
6274: stepName = "doc.ProfileSets.Add"
6275: ps2 = doc.ProfileSets.Add()
6276: stepName = "ps2.Profiles.Add"
6277: profile3 = ps2.Profiles.Add(plane1)
6278: stepName = "profile3.Lines2d.AddBy2Points"
6279: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
6280: stepName = "profile3.Lines2d.AddBy2Points"
6281: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
6282: stepName = "profile3.Lines2d.AddBy2Points"
6283: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
6284: stepName = "profile3.Lines2d.AddBy2Points"
6285: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
6286: stepName = "profile3.Relations2d.AddKeypoint"
6287: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
6288: stepName = "profile3.Relations2d.AddKeypoint"
6289: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
6290: stepName = "profile3.Relations2d.AddKeypoint"
6291: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
6292: stepName = "profile3.Relations2d.AddKeypoint"
6293: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
6294: stepName = "profile3.Relations2d.AddFix"
6295: profile3.Relations2d.AddFix(line4)
6296: stepName = "profile3.Relations2d.AddFix"
6297: profile3.Relations2d.AddFix(line6)
6298: stepName = "profile3.Dimensions.Constraint"
6299: profile3.Dimensions.Constraint = False
6300: stepName = "profile3.Dimensions.AddLength"
6301: dimension8 = profile3.Dimensions.AddLength(line4)
6302: stepName = "profile3.Dimensions.AddLength"
6303: dimension9 = profile3.Dimensions.AddLength(line5)
6304: stepName = "profile3.End"
6305: validation10 = profile3.[End](12)
6306: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
6307: stepName = "profile3.Visible"
6308: profile3.Visible = False
6309: stepName = "doc.SetGlobalParameter"
6310: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
6311: stepName = "doc.SetGlobalParameter"
6312: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
6313: stepName = "doc.SetGlobalParameter"
6314: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
6315: stepName = "helpers.BodyVolume"
6316: volume11 = BodyVolume(doc)
6317: stepName = "doc.Models.AddBaseTab"
6318: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
6319: stepName = "helpers.CheckFeature"
6320: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
6321: stepName = "helpers.EdgeAt"
6322: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
6323: stepName = "helpers.FlangeDiagnostic"
6324: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
6325: stepName = "helpers.BodyVolume"
6326: volume15 = BodyVolume(doc)
6327: stepName = "model.MultiEdgeFlanges.Add"
6328: array90 = TypedArray("Object", New Object() {edge12})
6329: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array90, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
6330: stepName = "helpers.CheckFeature"
6331: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
6332: stepName = "helpers.BodyVolume"
6333: volume16 = BodyVolume(doc)
6334: stepName = "helpers.MakeHem"
6335: hem17 = MakeHem(doc, model, "single", "-Y", 0.0015, 0.008, 0.002, 0.44)
6336: stepName = "helpers.CheckFeature"
6337: CheckFeature(doc, hem17, volume16, "add", "hem", False)
            Case "S04c"
6339: stepName = "helpers.BasePlane"
6340: plane1 = BasePlane(doc, "XY")
6341: stepName = "doc.ProfileSets.Add"
6342: ps2 = doc.ProfileSets.Add()
6343: stepName = "ps2.Profiles.Add"
6344: profile3 = ps2.Profiles.Add(plane1)
6345: stepName = "profile3.Lines2d.AddBy2Points"
6346: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
6347: stepName = "profile3.Lines2d.AddBy2Points"
6348: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
6349: stepName = "profile3.Lines2d.AddBy2Points"
6350: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
6351: stepName = "profile3.Lines2d.AddBy2Points"
6352: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
6353: stepName = "profile3.Relations2d.AddKeypoint"
6354: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
6355: stepName = "profile3.Relations2d.AddKeypoint"
6356: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
6357: stepName = "profile3.Relations2d.AddKeypoint"
6358: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
6359: stepName = "profile3.Relations2d.AddKeypoint"
6360: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
6361: stepName = "profile3.Relations2d.AddFix"
6362: profile3.Relations2d.AddFix(line4)
6363: stepName = "profile3.Relations2d.AddFix"
6364: profile3.Relations2d.AddFix(line6)
6365: stepName = "profile3.Dimensions.Constraint"
6366: profile3.Dimensions.Constraint = False
6367: stepName = "profile3.Dimensions.AddLength"
6368: dimension8 = profile3.Dimensions.AddLength(line4)
6369: stepName = "profile3.Dimensions.AddLength"
6370: dimension9 = profile3.Dimensions.AddLength(line5)
6371: stepName = "profile3.End"
6372: validation10 = profile3.[End](12)
6373: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
6374: stepName = "profile3.Visible"
6375: profile3.Visible = False
6376: stepName = "doc.SetGlobalParameter"
6377: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
6378: stepName = "doc.SetGlobalParameter"
6379: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
6380: stepName = "doc.SetGlobalParameter"
6381: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
6382: stepName = "helpers.BodyVolume"
6383: volume11 = BodyVolume(doc)
6384: stepName = "doc.Models.AddBaseTab"
6385: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
6386: stepName = "helpers.CheckFeature"
6387: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
6388: stepName = "helpers.EdgeAt"
6389: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
6390: stepName = "helpers.FlangeDiagnostic"
6391: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
6392: stepName = "helpers.BodyVolume"
6393: volume15 = BodyVolume(doc)
6394: stepName = "model.MultiEdgeFlanges.Add"
6395: array91 = TypedArray("Object", New Object() {edge12})
6396: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array91, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
6397: stepName = "helpers.CheckFeature"
6398: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
6399: stepName = "helpers.BodyVolume"
6400: volume16 = BodyVolume(doc)
6401: stepName = "helpers.MakeHem"
6402: hem17 = MakeHem(doc, model, "double", "-Y", -1.0, -1.0, 0.002, 0.44)
6403: stepName = "helpers.CheckFeature"
6404: CheckFeature(doc, hem17, volume16, "add", "hem", False)
            Case "S04d"
6406: stepName = "helpers.BasePlane"
6407: plane1 = BasePlane(doc, "XY")
6408: stepName = "doc.ProfileSets.Add"
6409: ps2 = doc.ProfileSets.Add()
6410: stepName = "ps2.Profiles.Add"
6411: profile3 = ps2.Profiles.Add(plane1)
6412: stepName = "profile3.Lines2d.AddBy2Points"
6413: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
6414: stepName = "profile3.Lines2d.AddBy2Points"
6415: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
6416: stepName = "profile3.Lines2d.AddBy2Points"
6417: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
6418: stepName = "profile3.Lines2d.AddBy2Points"
6419: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
6420: stepName = "profile3.Relations2d.AddKeypoint"
6421: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
6422: stepName = "profile3.Relations2d.AddKeypoint"
6423: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
6424: stepName = "profile3.Relations2d.AddKeypoint"
6425: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
6426: stepName = "profile3.Relations2d.AddKeypoint"
6427: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
6428: stepName = "profile3.Relations2d.AddFix"
6429: profile3.Relations2d.AddFix(line4)
6430: stepName = "profile3.Relations2d.AddFix"
6431: profile3.Relations2d.AddFix(line6)
6432: stepName = "profile3.Dimensions.Constraint"
6433: profile3.Dimensions.Constraint = False
6434: stepName = "profile3.Dimensions.AddLength"
6435: dimension8 = profile3.Dimensions.AddLength(line4)
6436: stepName = "profile3.Dimensions.AddLength"
6437: dimension9 = profile3.Dimensions.AddLength(line5)
6438: stepName = "profile3.End"
6439: validation10 = profile3.[End](12)
6440: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
6441: stepName = "profile3.Visible"
6442: profile3.Visible = False
6443: stepName = "doc.SetGlobalParameter"
6444: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
6445: stepName = "doc.SetGlobalParameter"
6446: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
6447: stepName = "doc.SetGlobalParameter"
6448: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
6449: stepName = "helpers.BodyVolume"
6450: volume11 = BodyVolume(doc)
6451: stepName = "doc.Models.AddBaseTab"
6452: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
6453: stepName = "helpers.CheckFeature"
6454: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
6455: stepName = "helpers.EdgeAt"
6456: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
6457: stepName = "helpers.FlangeDiagnostic"
6458: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
6459: stepName = "helpers.BodyVolume"
6460: volume15 = BodyVolume(doc)
6461: stepName = "model.MultiEdgeFlanges.Add"
6462: array92 = TypedArray("Object", New Object() {edge12})
6463: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array92, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
6464: stepName = "helpers.CheckFeature"
6465: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
6466: stepName = "helpers.BodyVolume"
6467: volume16 = BodyVolume(doc)
6468: stepName = "helpers.MakeHem"
6469: hem17 = MakeHem(doc, model, "teardrop", "-Y", -1.0, -1.0, 0.002, 0.44)
6470: stepName = "helpers.CheckFeature"
6471: CheckFeature(doc, hem17, volume16, "add", "hem", False)
            Case "S04e"
6473: stepName = "helpers.BasePlane"
6474: plane1 = BasePlane(doc, "XY")
6475: stepName = "doc.ProfileSets.Add"
6476: ps2 = doc.ProfileSets.Add()
6477: stepName = "ps2.Profiles.Add"
6478: profile3 = ps2.Profiles.Add(plane1)
6479: stepName = "profile3.Lines2d.AddBy2Points"
6480: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
6481: stepName = "profile3.Lines2d.AddBy2Points"
6482: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
6483: stepName = "profile3.Lines2d.AddBy2Points"
6484: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
6485: stepName = "profile3.Lines2d.AddBy2Points"
6486: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
6487: stepName = "profile3.Relations2d.AddKeypoint"
6488: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
6489: stepName = "profile3.Relations2d.AddKeypoint"
6490: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
6491: stepName = "profile3.Relations2d.AddKeypoint"
6492: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
6493: stepName = "profile3.Relations2d.AddKeypoint"
6494: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
6495: stepName = "profile3.Relations2d.AddFix"
6496: profile3.Relations2d.AddFix(line4)
6497: stepName = "profile3.Relations2d.AddFix"
6498: profile3.Relations2d.AddFix(line6)
6499: stepName = "profile3.Dimensions.Constraint"
6500: profile3.Dimensions.Constraint = False
6501: stepName = "profile3.Dimensions.AddLength"
6502: dimension8 = profile3.Dimensions.AddLength(line4)
6503: stepName = "profile3.Dimensions.AddLength"
6504: dimension9 = profile3.Dimensions.AddLength(line5)
6505: stepName = "profile3.End"
6506: validation10 = profile3.[End](12)
6507: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
6508: stepName = "profile3.Visible"
6509: profile3.Visible = False
6510: stepName = "doc.SetGlobalParameter"
6511: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
6512: stepName = "doc.SetGlobalParameter"
6513: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
6514: stepName = "doc.SetGlobalParameter"
6515: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
6516: stepName = "helpers.BodyVolume"
6517: volume11 = BodyVolume(doc)
6518: stepName = "doc.Models.AddBaseTab"
6519: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
6520: stepName = "helpers.CheckFeature"
6521: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
6522: stepName = "helpers.EdgeAt"
6523: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
6524: stepName = "helpers.FlangeDiagnostic"
6525: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
6526: stepName = "helpers.BodyVolume"
6527: volume15 = BodyVolume(doc)
6528: stepName = "model.MultiEdgeFlanges.Add"
6529: array93 = TypedArray("Object", New Object() {edge12})
6530: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array93, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
6531: stepName = "helpers.CheckFeature"
6532: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
6533: stepName = "helpers.BodyVolume"
6534: volume16 = BodyVolume(doc)
6535: stepName = "helpers.MakeHem"
6536: hem17 = MakeHem(doc, model, "rolled", "-Y", -1.0, -1.0, 0.002, 0.44)
6537: stepName = "helpers.CheckFeature"
6538: CheckFeature(doc, hem17, volume16, "add", "hem", False)
            Case "S04f"
6540: stepName = "helpers.BasePlane"
6541: plane1 = BasePlane(doc, "XY")
6542: stepName = "doc.ProfileSets.Add"
6543: ps2 = doc.ProfileSets.Add()
6544: stepName = "ps2.Profiles.Add"
6545: profile3 = ps2.Profiles.Add(plane1)
6546: stepName = "profile3.Lines2d.AddBy2Points"
6547: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
6548: stepName = "profile3.Lines2d.AddBy2Points"
6549: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
6550: stepName = "profile3.Lines2d.AddBy2Points"
6551: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
6552: stepName = "profile3.Lines2d.AddBy2Points"
6553: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
6554: stepName = "profile3.Relations2d.AddKeypoint"
6555: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
6556: stepName = "profile3.Relations2d.AddKeypoint"
6557: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
6558: stepName = "profile3.Relations2d.AddKeypoint"
6559: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
6560: stepName = "profile3.Relations2d.AddKeypoint"
6561: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
6562: stepName = "profile3.Relations2d.AddFix"
6563: profile3.Relations2d.AddFix(line4)
6564: stepName = "profile3.Relations2d.AddFix"
6565: profile3.Relations2d.AddFix(line6)
6566: stepName = "profile3.Dimensions.Constraint"
6567: profile3.Dimensions.Constraint = False
6568: stepName = "profile3.Dimensions.AddLength"
6569: dimension8 = profile3.Dimensions.AddLength(line4)
6570: stepName = "profile3.Dimensions.AddLength"
6571: dimension9 = profile3.Dimensions.AddLength(line5)
6572: stepName = "profile3.End"
6573: validation10 = profile3.[End](12)
6574: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
6575: stepName = "profile3.Visible"
6576: profile3.Visible = False
6577: stepName = "doc.SetGlobalParameter"
6578: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
6579: stepName = "doc.SetGlobalParameter"
6580: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
6581: stepName = "doc.SetGlobalParameter"
6582: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
6583: stepName = "helpers.BodyVolume"
6584: volume11 = BodyVolume(doc)
6585: stepName = "doc.Models.AddBaseTab"
6586: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
6587: stepName = "helpers.CheckFeature"
6588: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
6589: stepName = "helpers.EdgeAt"
6590: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
6591: stepName = "helpers.FlangeDiagnostic"
6592: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
6593: stepName = "helpers.BodyVolume"
6594: volume15 = BodyVolume(doc)
6595: stepName = "model.MultiEdgeFlanges.Add"
6596: array94 = TypedArray("Object", New Object() {edge12})
6597: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array94, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
6598: stepName = "helpers.CheckFeature"
6599: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
6600: stepName = "helpers.BodyVolume"
6601: volume16 = BodyVolume(doc)
6602: stepName = "helpers.MakeHem"
6603: hem17 = MakeHem(doc, model, "single", "+Y", 0.001, 0.008, 0.002, 0.44)
6604: stepName = "helpers.CheckFeature"
6605: CheckFeature(doc, hem17, volume16, "add", "hem", False)
            Case "S04g"
6607: stepName = "helpers.BasePlane"
6608: plane1 = BasePlane(doc, "XY")
6609: stepName = "doc.ProfileSets.Add"
6610: ps2 = doc.ProfileSets.Add()
6611: stepName = "ps2.Profiles.Add"
6612: profile3 = ps2.Profiles.Add(plane1)
6613: stepName = "profile3.Lines2d.AddBy2Points"
6614: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
6615: stepName = "profile3.Lines2d.AddBy2Points"
6616: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
6617: stepName = "profile3.Lines2d.AddBy2Points"
6618: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
6619: stepName = "profile3.Lines2d.AddBy2Points"
6620: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
6621: stepName = "profile3.Relations2d.AddKeypoint"
6622: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
6623: stepName = "profile3.Relations2d.AddKeypoint"
6624: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
6625: stepName = "profile3.Relations2d.AddKeypoint"
6626: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
6627: stepName = "profile3.Relations2d.AddKeypoint"
6628: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
6629: stepName = "profile3.Relations2d.AddFix"
6630: profile3.Relations2d.AddFix(line4)
6631: stepName = "profile3.Relations2d.AddFix"
6632: profile3.Relations2d.AddFix(line6)
6633: stepName = "profile3.Dimensions.Constraint"
6634: profile3.Dimensions.Constraint = False
6635: stepName = "profile3.Dimensions.AddLength"
6636: dimension8 = profile3.Dimensions.AddLength(line4)
6637: stepName = "profile3.Dimensions.AddLength"
6638: dimension9 = profile3.Dimensions.AddLength(line5)
6639: stepName = "profile3.End"
6640: validation10 = profile3.[End](12)
6641: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
6642: stepName = "profile3.Visible"
6643: profile3.Visible = False
6644: stepName = "doc.SetGlobalParameter"
6645: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
6646: stepName = "doc.SetGlobalParameter"
6647: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
6648: stepName = "doc.SetGlobalParameter"
6649: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
6650: stepName = "helpers.BodyVolume"
6651: volume11 = BodyVolume(doc)
6652: stepName = "doc.Models.AddBaseTab"
6653: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
6654: stepName = "helpers.CheckFeature"
6655: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
6656: stepName = "helpers.EdgeAt"
6657: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
6658: stepName = "helpers.FlangeDiagnostic"
6659: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
6660: stepName = "helpers.BodyVolume"
6661: volume15 = BodyVolume(doc)
6662: stepName = "model.MultiEdgeFlanges.Add"
6663: array95 = TypedArray("Object", New Object() {edge12})
6664: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array95, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
6665: stepName = "helpers.CheckFeature"
6666: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
6667: stepName = "helpers.BodyVolume"
6668: volume16 = BodyVolume(doc)
6669: stepName = "helpers.MakeHem"
6670: hem17 = MakeHem(doc, model, "single", "-Y", 0.001, 0.012, 0.002, 0.44)
6671: stepName = "helpers.CheckFeature"
6672: CheckFeature(doc, hem17, volume16, "add", "hem", False)
            Case "S05a"
6674: stepName = "helpers.BasePlane"
6675: plane1 = BasePlane(doc, "XY")
6676: stepName = "doc.ProfileSets.Add"
6677: ps2 = doc.ProfileSets.Add()
6678: stepName = "ps2.Profiles.Add"
6679: profile3 = ps2.Profiles.Add(plane1)
6680: stepName = "profile3.Lines2d.AddBy2Points"
6681: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
6682: stepName = "profile3.Lines2d.AddBy2Points"
6683: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
6684: stepName = "profile3.Lines2d.AddBy2Points"
6685: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
6686: stepName = "profile3.Lines2d.AddBy2Points"
6687: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
6688: stepName = "profile3.Relations2d.AddKeypoint"
6689: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
6690: stepName = "profile3.Relations2d.AddKeypoint"
6691: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
6692: stepName = "profile3.Relations2d.AddKeypoint"
6693: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
6694: stepName = "profile3.Relations2d.AddKeypoint"
6695: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
6696: stepName = "profile3.Relations2d.AddFix"
6697: profile3.Relations2d.AddFix(line4)
6698: stepName = "profile3.Relations2d.AddFix"
6699: profile3.Relations2d.AddFix(line6)
6700: stepName = "profile3.Dimensions.Constraint"
6701: profile3.Dimensions.Constraint = False
6702: stepName = "profile3.Dimensions.AddLength"
6703: dimension8 = profile3.Dimensions.AddLength(line4)
6704: stepName = "profile3.Dimensions.AddLength"
6705: dimension9 = profile3.Dimensions.AddLength(line5)
6706: stepName = "profile3.End"
6707: validation10 = profile3.[End](12)
6708: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
6709: stepName = "profile3.Visible"
6710: profile3.Visible = False
6711: stepName = "doc.SetGlobalParameter"
6712: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
6713: stepName = "doc.SetGlobalParameter"
6714: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
6715: stepName = "doc.SetGlobalParameter"
6716: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
6717: stepName = "helpers.BodyVolume"
6718: volume11 = BodyVolume(doc)
6719: stepName = "doc.Models.AddBaseTab"
6720: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
6721: stepName = "helpers.CheckFeature"
6722: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
6723: stepName = "helpers.BodyVolume"
6724: volume12 = BodyVolume(doc)
6725: stepName = "helpers.MultiFlange"
6726: corner13 = MultiFlange(doc, model, "{""edges"":[{""edge"":{""through"":[50,60,2],""dir"":""X""}},{""edge"":{""through"":[100,30,2],""dir"":""Y""}}],""height"":20,""angle"":90,""direction"":""+Z"",""height_datum"":""default"",""bend_position"":""default"",""bend_radius"":1,""corner_relief"":""round"",""corner_relief_size"":4,""corner_gap"":0.5}", 0.002, 0.001, 0.44)
6727: stepName = "helpers.CheckFeature"
6728: CheckFeature(doc, corner13, volume12, "add", "multi-edge flange", False)
6729: stepName = "helpers.MakeFlatPattern"
6730: MakeFlatPattern(doc, model)
            Case "S06a"
6732: stepName = "helpers.BasePlane"
6733: plane1 = BasePlane(doc, "XY")
6734: stepName = "doc.ProfileSets.Add"
6735: ps2 = doc.ProfileSets.Add()
6736: stepName = "ps2.Profiles.Add"
6737: profile3 = ps2.Profiles.Add(plane1)
6738: stepName = "profile3.Lines2d.AddBy2Points"
6739: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
6740: stepName = "profile3.Lines2d.AddBy2Points"
6741: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
6742: stepName = "profile3.Lines2d.AddBy2Points"
6743: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
6744: stepName = "profile3.Lines2d.AddBy2Points"
6745: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
6746: stepName = "profile3.Relations2d.AddKeypoint"
6747: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
6748: stepName = "profile3.Relations2d.AddKeypoint"
6749: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
6750: stepName = "profile3.Relations2d.AddKeypoint"
6751: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
6752: stepName = "profile3.Relations2d.AddKeypoint"
6753: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
6754: stepName = "profile3.Relations2d.AddFix"
6755: profile3.Relations2d.AddFix(line4)
6756: stepName = "profile3.Relations2d.AddFix"
6757: profile3.Relations2d.AddFix(line6)
6758: stepName = "profile3.Dimensions.Constraint"
6759: profile3.Dimensions.Constraint = False
6760: stepName = "profile3.Dimensions.AddLength"
6761: dimension8 = profile3.Dimensions.AddLength(line4)
6762: stepName = "profile3.Dimensions.AddLength"
6763: dimension9 = profile3.Dimensions.AddLength(line5)
6764: stepName = "profile3.End"
6765: validation10 = profile3.[End](12)
6766: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
6767: stepName = "profile3.Visible"
6768: profile3.Visible = False
6769: stepName = "doc.SetGlobalParameter"
6770: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
6771: stepName = "doc.SetGlobalParameter"
6772: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
6773: stepName = "doc.SetGlobalParameter"
6774: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
6775: stepName = "helpers.BodyVolume"
6776: volume11 = BodyVolume(doc)
6777: stepName = "doc.Models.AddBaseTab"
6778: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
6779: stepName = "helpers.CheckFeature"
6780: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
6781: stepName = "helpers.EdgeAt"
6782: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
6783: stepName = "helpers.FlangeDiagnostic"
6784: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
6785: stepName = "helpers.BodyVolume"
6786: volume15 = BodyVolume(doc)
6787: stepName = "model.MultiEdgeFlanges.Add"
6788: array96 = TypedArray("Object", New Object() {edge12})
6789: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array96, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), ApiConstant("FlangeFeatureConstants", "seFlangeBendReliefRound"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
6790: stepName = "helpers.CheckFeature"
6791: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
6792: stepName = "helpers.FlangeRelief"
6793: FlangeRelief(flange14, "round", 0.003, -1.0)
            Case "S06b"
6795: stepName = "helpers.BasePlane"
6796: plane1 = BasePlane(doc, "XY")
6797: stepName = "doc.ProfileSets.Add"
6798: ps2 = doc.ProfileSets.Add()
6799: stepName = "ps2.Profiles.Add"
6800: profile3 = ps2.Profiles.Add(plane1)
6801: stepName = "profile3.Lines2d.AddBy2Points"
6802: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
6803: stepName = "profile3.Lines2d.AddBy2Points"
6804: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
6805: stepName = "profile3.Lines2d.AddBy2Points"
6806: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
6807: stepName = "profile3.Lines2d.AddBy2Points"
6808: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
6809: stepName = "profile3.Relations2d.AddKeypoint"
6810: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
6811: stepName = "profile3.Relations2d.AddKeypoint"
6812: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
6813: stepName = "profile3.Relations2d.AddKeypoint"
6814: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
6815: stepName = "profile3.Relations2d.AddKeypoint"
6816: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
6817: stepName = "profile3.Relations2d.AddFix"
6818: profile3.Relations2d.AddFix(line4)
6819: stepName = "profile3.Relations2d.AddFix"
6820: profile3.Relations2d.AddFix(line6)
6821: stepName = "profile3.Dimensions.Constraint"
6822: profile3.Dimensions.Constraint = False
6823: stepName = "profile3.Dimensions.AddLength"
6824: dimension8 = profile3.Dimensions.AddLength(line4)
6825: stepName = "profile3.Dimensions.AddLength"
6826: dimension9 = profile3.Dimensions.AddLength(line5)
6827: stepName = "profile3.End"
6828: validation10 = profile3.[End](12)
6829: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
6830: stepName = "profile3.Visible"
6831: profile3.Visible = False
6832: stepName = "doc.SetGlobalParameter"
6833: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
6834: stepName = "doc.SetGlobalParameter"
6835: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
6836: stepName = "doc.SetGlobalParameter"
6837: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
6838: stepName = "helpers.BodyVolume"
6839: volume11 = BodyVolume(doc)
6840: stepName = "doc.Models.AddBaseTab"
6841: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
6842: stepName = "helpers.CheckFeature"
6843: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
6844: stepName = "helpers.EdgeAt"
6845: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
6846: stepName = "helpers.FlangeDiagnostic"
6847: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
6848: stepName = "helpers.BodyVolume"
6849: volume15 = BodyVolume(doc)
6850: stepName = "model.MultiEdgeFlanges.Add"
6851: array97 = TypedArray("Object", New Object() {edge12})
6852: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array97, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
6853: stepName = "helpers.CheckFeature"
6854: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
6855: stepName = "helpers.FlangeRelief"
6856: FlangeRelief(flange14, "straight", 0.003, -1.0)
            Case "S06c"
6858: stepName = "helpers.BasePlane"
6859: plane1 = BasePlane(doc, "XY")
6860: stepName = "doc.ProfileSets.Add"
6861: ps2 = doc.ProfileSets.Add()
6862: stepName = "ps2.Profiles.Add"
6863: profile3 = ps2.Profiles.Add(plane1)
6864: stepName = "profile3.Lines2d.AddBy2Points"
6865: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
6866: stepName = "profile3.Lines2d.AddBy2Points"
6867: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
6868: stepName = "profile3.Lines2d.AddBy2Points"
6869: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
6870: stepName = "profile3.Lines2d.AddBy2Points"
6871: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
6872: stepName = "profile3.Relations2d.AddKeypoint"
6873: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
6874: stepName = "profile3.Relations2d.AddKeypoint"
6875: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
6876: stepName = "profile3.Relations2d.AddKeypoint"
6877: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
6878: stepName = "profile3.Relations2d.AddKeypoint"
6879: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
6880: stepName = "profile3.Relations2d.AddFix"
6881: profile3.Relations2d.AddFix(line4)
6882: stepName = "profile3.Relations2d.AddFix"
6883: profile3.Relations2d.AddFix(line6)
6884: stepName = "profile3.Dimensions.Constraint"
6885: profile3.Dimensions.Constraint = False
6886: stepName = "profile3.Dimensions.AddLength"
6887: dimension8 = profile3.Dimensions.AddLength(line4)
6888: stepName = "profile3.Dimensions.AddLength"
6889: dimension9 = profile3.Dimensions.AddLength(line5)
6890: stepName = "profile3.End"
6891: validation10 = profile3.[End](12)
6892: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
6893: stepName = "profile3.Visible"
6894: profile3.Visible = False
6895: stepName = "doc.SetGlobalParameter"
6896: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
6897: stepName = "doc.SetGlobalParameter"
6898: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
6899: stepName = "doc.SetGlobalParameter"
6900: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
6901: stepName = "helpers.BodyVolume"
6902: volume11 = BodyVolume(doc)
6903: stepName = "doc.Models.AddBaseTab"
6904: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
6905: stepName = "helpers.CheckFeature"
6906: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
6907: stepName = "helpers.EdgeAt"
6908: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
6909: stepName = "helpers.FlangeDiagnostic"
6910: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
6911: stepName = "helpers.BodyVolume"
6912: volume15 = BodyVolume(doc)
6913: stepName = "model.MultiEdgeFlanges.Add"
6914: array98 = TypedArray("Object", New Object() {edge12})
6915: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array98, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
6916: stepName = "helpers.CheckFeature"
6917: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
6918: stepName = "helpers.FlangeRelief"
6919: FlangeRelief(flange14, "default", 0.003, -1.0)
            Case "S06d"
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
6971: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
6972: stepName = "helpers.FlangeDiagnostic"
6973: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
6974: stepName = "helpers.BodyVolume"
6975: volume15 = BodyVolume(doc)
6976: stepName = "model.MultiEdgeFlanges.Add"
6977: array99 = TypedArray("Object", New Object() {edge12})
6978: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array99, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), ApiConstant("FlangeFeatureConstants", "seFlangeBendReliefRound"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
6979: stepName = "helpers.CheckFeature"
6980: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
6981: stepName = "helpers.FlangeRelief"
6982: FlangeRelief(flange14, "round", -1.0, -1.0)
            Case "S07a"
6984: stepName = "helpers.BasePlane"
6985: plane1 = BasePlane(doc, "XY")
6986: stepName = "doc.ProfileSets.Add"
6987: ps2 = doc.ProfileSets.Add()
6988: stepName = "ps2.Profiles.Add"
6989: profile3 = ps2.Profiles.Add(plane1)
6990: stepName = "profile3.Lines2d.AddBy2Points"
6991: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
6992: stepName = "profile3.Lines2d.AddBy2Points"
6993: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
6994: stepName = "profile3.Lines2d.AddBy2Points"
6995: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
6996: stepName = "profile3.Lines2d.AddBy2Points"
6997: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
6998: stepName = "profile3.Relations2d.AddKeypoint"
6999: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
7000: stepName = "profile3.Relations2d.AddKeypoint"
7001: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
7002: stepName = "profile3.Relations2d.AddKeypoint"
7003: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
7004: stepName = "profile3.Relations2d.AddKeypoint"
7005: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
7006: stepName = "profile3.Relations2d.AddFix"
7007: profile3.Relations2d.AddFix(line4)
7008: stepName = "profile3.Relations2d.AddFix"
7009: profile3.Relations2d.AddFix(line6)
7010: stepName = "profile3.Dimensions.Constraint"
7011: profile3.Dimensions.Constraint = False
7012: stepName = "profile3.Dimensions.AddLength"
7013: dimension8 = profile3.Dimensions.AddLength(line4)
7014: stepName = "profile3.Dimensions.AddLength"
7015: dimension9 = profile3.Dimensions.AddLength(line5)
7016: stepName = "profile3.End"
7017: validation10 = profile3.[End](12)
7018: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
7019: stepName = "profile3.Visible"
7020: profile3.Visible = False
7021: stepName = "doc.SetGlobalParameter"
7022: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
7023: stepName = "doc.SetGlobalParameter"
7024: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
7025: stepName = "doc.SetGlobalParameter"
7026: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
7027: stepName = "helpers.BodyVolume"
7028: volume11 = BodyVolume(doc)
7029: stepName = "doc.Models.AddBaseTab"
7030: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
7031: stepName = "helpers.CheckFeature"
7032: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
7033: stepName = "helpers.EdgeAt"
7034: edge12 = EdgeAt(model, 0.1, 0.06, 0.001, 2)
7035: stepName = "helpers.BodyVolume"
7036: volume14 = BodyVolume(doc)
7037: stepName = "model.Rounds.Add"
7038: array100 = TypedArray("Edge", New Object() {edge12})
7039: array101 = TypedArray("Double", New Object() {0.003})
7040: round13 = model.Rounds.Add(1, array100, array101)
7041: stepName = "helpers.CheckFeature"
7042: CheckFeature(doc, round13, volume14, "change", "model.Rounds.Add", False)
            Case "S07b"
7044: stepName = "helpers.BasePlane"
7045: plane1 = BasePlane(doc, "XY")
7046: stepName = "doc.ProfileSets.Add"
7047: ps2 = doc.ProfileSets.Add()
7048: stepName = "ps2.Profiles.Add"
7049: profile3 = ps2.Profiles.Add(plane1)
7050: stepName = "profile3.Lines2d.AddBy2Points"
7051: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
7052: stepName = "profile3.Lines2d.AddBy2Points"
7053: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
7054: stepName = "profile3.Lines2d.AddBy2Points"
7055: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
7056: stepName = "profile3.Lines2d.AddBy2Points"
7057: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
7058: stepName = "profile3.Relations2d.AddKeypoint"
7059: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
7060: stepName = "profile3.Relations2d.AddKeypoint"
7061: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
7062: stepName = "profile3.Relations2d.AddKeypoint"
7063: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
7064: stepName = "profile3.Relations2d.AddKeypoint"
7065: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
7066: stepName = "profile3.Relations2d.AddFix"
7067: profile3.Relations2d.AddFix(line4)
7068: stepName = "profile3.Relations2d.AddFix"
7069: profile3.Relations2d.AddFix(line6)
7070: stepName = "profile3.Dimensions.Constraint"
7071: profile3.Dimensions.Constraint = False
7072: stepName = "profile3.Dimensions.AddLength"
7073: dimension8 = profile3.Dimensions.AddLength(line4)
7074: stepName = "profile3.Dimensions.AddLength"
7075: dimension9 = profile3.Dimensions.AddLength(line5)
7076: stepName = "profile3.End"
7077: validation10 = profile3.[End](12)
7078: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
7079: stepName = "profile3.Visible"
7080: profile3.Visible = False
7081: stepName = "doc.SetGlobalParameter"
7082: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
7083: stepName = "doc.SetGlobalParameter"
7084: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
7085: stepName = "doc.SetGlobalParameter"
7086: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
7087: stepName = "helpers.BodyVolume"
7088: volume11 = BodyVolume(doc)
7089: stepName = "doc.Models.AddBaseTab"
7090: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
7091: stepName = "helpers.CheckFeature"
7092: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
7093: stepName = "helpers.EdgeAt"
7094: edge12 = EdgeAt(model, 0.1, 0.06, 0.001, 2)
7095: stepName = "helpers.BodyVolume"
7096: volume14 = BodyVolume(doc)
7097: stepName = "model.Rounds.Add"
7098: array102 = TypedArray("Edge", New Object() {edge12})
7099: array103 = TypedArray("Double", New Object() {0.005})
7100: round13 = model.Rounds.Add(1, array102, array103)
7101: stepName = "helpers.CheckFeature"
7102: CheckFeature(doc, round13, volume14, "change", "model.Rounds.Add", False)
            Case "S07c"
7104: stepName = "helpers.BasePlane"
7105: plane1 = BasePlane(doc, "XY")
7106: stepName = "doc.ProfileSets.Add"
7107: ps2 = doc.ProfileSets.Add()
7108: stepName = "ps2.Profiles.Add"
7109: profile3 = ps2.Profiles.Add(plane1)
7110: stepName = "profile3.Lines2d.AddBy2Points"
7111: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
7112: stepName = "profile3.Lines2d.AddBy2Points"
7113: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
7114: stepName = "profile3.Lines2d.AddBy2Points"
7115: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
7116: stepName = "profile3.Lines2d.AddBy2Points"
7117: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
7118: stepName = "profile3.Relations2d.AddKeypoint"
7119: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
7120: stepName = "profile3.Relations2d.AddKeypoint"
7121: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
7122: stepName = "profile3.Relations2d.AddKeypoint"
7123: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
7124: stepName = "profile3.Relations2d.AddKeypoint"
7125: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
7126: stepName = "profile3.Relations2d.AddFix"
7127: profile3.Relations2d.AddFix(line4)
7128: stepName = "profile3.Relations2d.AddFix"
7129: profile3.Relations2d.AddFix(line6)
7130: stepName = "profile3.Dimensions.Constraint"
7131: profile3.Dimensions.Constraint = False
7132: stepName = "profile3.Dimensions.AddLength"
7133: dimension8 = profile3.Dimensions.AddLength(line4)
7134: stepName = "profile3.Dimensions.AddLength"
7135: dimension9 = profile3.Dimensions.AddLength(line5)
7136: stepName = "profile3.End"
7137: validation10 = profile3.[End](12)
7138: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
7139: stepName = "profile3.Visible"
7140: profile3.Visible = False
7141: stepName = "doc.SetGlobalParameter"
7142: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
7143: stepName = "doc.SetGlobalParameter"
7144: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
7145: stepName = "doc.SetGlobalParameter"
7146: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
7147: stepName = "helpers.BodyVolume"
7148: volume11 = BodyVolume(doc)
7149: stepName = "doc.Models.AddBaseTab"
7150: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
7151: stepName = "helpers.CheckFeature"
7152: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
7153: stepName = "helpers.EdgeAt"
7154: edge12 = EdgeAt(model, 0.0, 0.0, 0.001, 2)
7155: stepName = "helpers.EdgeAt"
7156: edge13 = EdgeAt(model, 0.1, 0.0, 0.001, 2)
7157: stepName = "helpers.EdgeAt"
7158: edge14 = EdgeAt(model, 0.1, 0.06, 0.001, 2)
7159: stepName = "helpers.EdgeAt"
7160: edge15 = EdgeAt(model, 0.0, 0.06, 0.001, 2)
7161: stepName = "helpers.BodyVolume"
7162: volume17 = BodyVolume(doc)
7163: stepName = "model.Rounds.Add"
7164: array104 = TypedArray("Edge", New Object() {edge12, edge13, edge14, edge15})
7165: array105 = TypedArray("Double", New Object() {0.003, 0.003, 0.003, 0.003})
7166: round16 = model.Rounds.Add(4, array104, array105)
7167: stepName = "helpers.CheckFeature"
7168: CheckFeature(doc, round16, volume17, "change", "model.Rounds.Add", False)
            Case "S13a"
7170: stepName = "helpers.BasePlane"
7171: plane1 = BasePlane(doc, "XY")
7172: stepName = "doc.ProfileSets.Add"
7173: ps2 = doc.ProfileSets.Add()
7174: stepName = "ps2.Profiles.Add"
7175: profile3 = ps2.Profiles.Add(plane1)
7176: stepName = "profile3.Lines2d.AddBy2Points"
7177: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
7178: stepName = "profile3.Lines2d.AddBy2Points"
7179: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
7180: stepName = "profile3.Lines2d.AddBy2Points"
7181: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
7182: stepName = "profile3.Lines2d.AddBy2Points"
7183: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
7184: stepName = "profile3.Relations2d.AddKeypoint"
7185: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
7186: stepName = "profile3.Relations2d.AddKeypoint"
7187: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
7188: stepName = "profile3.Relations2d.AddKeypoint"
7189: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
7190: stepName = "profile3.Relations2d.AddKeypoint"
7191: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
7192: stepName = "profile3.Relations2d.AddFix"
7193: profile3.Relations2d.AddFix(line4)
7194: stepName = "profile3.Relations2d.AddFix"
7195: profile3.Relations2d.AddFix(line6)
7196: stepName = "profile3.Dimensions.Constraint"
7197: profile3.Dimensions.Constraint = False
7198: stepName = "profile3.Dimensions.AddLength"
7199: dimension8 = profile3.Dimensions.AddLength(line4)
7200: stepName = "profile3.Dimensions.AddLength"
7201: dimension9 = profile3.Dimensions.AddLength(line5)
7202: stepName = "profile3.End"
7203: validation10 = profile3.[End](12)
7204: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
7205: stepName = "profile3.Visible"
7206: profile3.Visible = False
7207: stepName = "doc.SetGlobalParameter"
7208: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
7209: stepName = "doc.SetGlobalParameter"
7210: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
7211: stepName = "doc.SetGlobalParameter"
7212: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
7213: stepName = "helpers.BodyVolume"
7214: volume11 = BodyVolume(doc)
7215: stepName = "doc.Models.AddBaseTab"
7216: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
7217: stepName = "helpers.CheckFeature"
7218: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
7219: stepName = "helpers.FaceAt"
7220: face12 = FaceAt(model, 0.01, 0.01, 0.002, 0, 0, 1)
7221: stepName = "doc.RefPlanes.AddParallelByDistance"
7222: plane13 = doc.RefPlanes.AddParallelByDistance(face12, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
7223: stepName = "doc.ProfileSets.Add"
7224: ps14 = doc.ProfileSets.Add()
7225: stepName = "ps14.Profiles.Add"
7226: profile15 = ps14.Profiles.Add(plane13)
7227: stepName = "profile15.Holes2d.Add"
7228: point16 = profile15.Holes2d.Add(Coordinate(profile15, 0.01, 0.01, 0.002, 0), Coordinate(profile15, 0.01, 0.01, 0.002, 1))
7229: stepName = "profile15.End"
7230: validation17 = profile15.[End](1)
7231: If CInt(validation17) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation17))
7232: stepName = "profile15.Visible"
7233: profile15.Visible = False
7234: stepName = "doc.HoleDataCollection.Add"
7235: holedata18 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.006, 0.0, 0.0, 0.0, 0.0, 0)
7236: stepName = "helpers.BodyVolume"
7237: volume20 = BodyVolume(doc)
7238: stepName = "model.Holes.AddThroughAll"
7239: hole19 = model.Holes.AddThroughAll(profile15, 1, holedata18)
7240: stepName = "helpers.CheckFeature"
7241: CheckFeature(doc, hole19, volume20, "change", "model.Holes.AddThroughAll", False)
            Case "S13b"
7243: stepName = "helpers.BasePlane"
7244: plane1 = BasePlane(doc, "XY")
7245: stepName = "doc.ProfileSets.Add"
7246: ps2 = doc.ProfileSets.Add()
7247: stepName = "ps2.Profiles.Add"
7248: profile3 = ps2.Profiles.Add(plane1)
7249: stepName = "profile3.Lines2d.AddBy2Points"
7250: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
7251: stepName = "profile3.Lines2d.AddBy2Points"
7252: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
7253: stepName = "profile3.Lines2d.AddBy2Points"
7254: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
7255: stepName = "profile3.Lines2d.AddBy2Points"
7256: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
7257: stepName = "profile3.Relations2d.AddKeypoint"
7258: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
7259: stepName = "profile3.Relations2d.AddKeypoint"
7260: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
7261: stepName = "profile3.Relations2d.AddKeypoint"
7262: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
7263: stepName = "profile3.Relations2d.AddKeypoint"
7264: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
7265: stepName = "profile3.Relations2d.AddFix"
7266: profile3.Relations2d.AddFix(line4)
7267: stepName = "profile3.Relations2d.AddFix"
7268: profile3.Relations2d.AddFix(line6)
7269: stepName = "profile3.Dimensions.Constraint"
7270: profile3.Dimensions.Constraint = False
7271: stepName = "profile3.Dimensions.AddLength"
7272: dimension8 = profile3.Dimensions.AddLength(line4)
7273: stepName = "profile3.Dimensions.AddLength"
7274: dimension9 = profile3.Dimensions.AddLength(line5)
7275: stepName = "profile3.End"
7276: validation10 = profile3.[End](12)
7277: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
7278: stepName = "profile3.Visible"
7279: profile3.Visible = False
7280: stepName = "doc.SetGlobalParameter"
7281: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
7282: stepName = "doc.SetGlobalParameter"
7283: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
7284: stepName = "doc.SetGlobalParameter"
7285: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
7286: stepName = "helpers.BodyVolume"
7287: volume11 = BodyVolume(doc)
7288: stepName = "doc.Models.AddBaseTab"
7289: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
7290: stepName = "helpers.CheckFeature"
7291: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
7292: stepName = "helpers.FaceAt"
7293: face12 = FaceAt(model, 0.01, 0.01, 0.002, 0, 0, 1)
7294: stepName = "doc.RefPlanes.AddParallelByDistance"
7295: plane13 = doc.RefPlanes.AddParallelByDistance(face12, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
7296: stepName = "doc.ProfileSets.Add"
7297: ps14 = doc.ProfileSets.Add()
7298: stepName = "ps14.Profiles.Add"
7299: profile15 = ps14.Profiles.Add(plane13)
7300: stepName = "profile15.Holes2d.Add"
7301: point16 = profile15.Holes2d.Add(Coordinate(profile15, 0.01, 0.01, 0.002, 0), Coordinate(profile15, 0.01, 0.01, 0.002, 1))
7302: stepName = "profile15.End"
7303: validation17 = profile15.[End](1)
7304: If CInt(validation17) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation17))
7305: stepName = "profile15.Visible"
7306: profile15.Visible = False
7307: stepName = "doc.HoleDataCollection.Add"
7308: holedata18 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.006, 0.0, 0.0, 0.0, 0.0, 0)
7309: stepName = "helpers.BodyVolume"
7310: volume20 = BodyVolume(doc)
7311: stepName = "model.Holes.AddThroughAll"
7312: hole19 = model.Holes.AddThroughAll(profile15, 1, holedata18)
7313: stepName = "helpers.CheckFeature"
7314: CheckFeature(doc, hole19, volume20, "change", "model.Holes.AddThroughAll", False)
7315: stepName = "helpers.BasePlane"
7316: plane21 = BasePlane(doc, "XY")
7317: stepName = "helpers.BodyVolume"
7318: volume23 = BodyVolume(doc)
7319: stepName = "model.Patterns.AddByRectangular"
7320: array106 = TypedArray("Hole", New Object() {hole19})
7321: pattern22 = model.Patterns.AddByRectangular(1, array106, plane21, 3, 1, 0.015, 0.015, 0, ApiConstant("PatternOffsetTypeConstants", "sePatternFixedOffset"), 0)
7322: stepName = "helpers.CheckFeature"
7323: CheckFeature(doc, pattern22, volume23, "change", "model.Patterns.AddByRectangular", False)
            Case "S13c"
7325: stepName = "helpers.BasePlane"
7326: plane1 = BasePlane(doc, "XY")
7327: stepName = "doc.ProfileSets.Add"
7328: ps2 = doc.ProfileSets.Add()
7329: stepName = "ps2.Profiles.Add"
7330: profile3 = ps2.Profiles.Add(plane1)
7331: stepName = "profile3.Lines2d.AddBy2Points"
7332: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
7333: stepName = "profile3.Lines2d.AddBy2Points"
7334: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
7335: stepName = "profile3.Lines2d.AddBy2Points"
7336: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
7337: stepName = "profile3.Lines2d.AddBy2Points"
7338: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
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
7362: stepName = "doc.SetGlobalParameter"
7363: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
7364: stepName = "doc.SetGlobalParameter"
7365: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
7366: stepName = "doc.SetGlobalParameter"
7367: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
7368: stepName = "helpers.BodyVolume"
7369: volume11 = BodyVolume(doc)
7370: stepName = "doc.Models.AddBaseTab"
7371: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
7372: stepName = "helpers.CheckFeature"
7373: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
7374: stepName = "helpers.FaceAt"
7375: face12 = FaceAt(model, 0.01, 0.01, 0.002, 0, 0, 1)
7376: stepName = "doc.RefPlanes.AddParallelByDistance"
7377: plane13 = doc.RefPlanes.AddParallelByDistance(face12, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
7378: stepName = "doc.ProfileSets.Add"
7379: ps14 = doc.ProfileSets.Add()
7380: stepName = "ps14.Profiles.Add"
7381: profile15 = ps14.Profiles.Add(plane13)
7382: stepName = "profile15.Holes2d.Add"
7383: point16 = profile15.Holes2d.Add(Coordinate(profile15, 0.01, 0.01, 0.002, 0), Coordinate(profile15, 0.01, 0.01, 0.002, 1))
7384: stepName = "profile15.End"
7385: validation17 = profile15.[End](1)
7386: If CInt(validation17) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation17))
7387: stepName = "profile15.Visible"
7388: profile15.Visible = False
7389: stepName = "doc.HoleDataCollection.Add"
7390: holedata18 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.006, 0.0, 0.0, 0.0, 0.0, 0)
7391: stepName = "helpers.BodyVolume"
7392: volume20 = BodyVolume(doc)
7393: stepName = "model.Holes.AddThroughAll"
7394: hole19 = model.Holes.AddThroughAll(profile15, 1, holedata18)
7395: stepName = "helpers.CheckFeature"
7396: CheckFeature(doc, hole19, volume20, "change", "model.Holes.AddThroughAll", False)
7397: stepName = "helpers.BasePlane"
7398: plane21 = BasePlane(doc, "XY")
7399: stepName = "helpers.BodyVolume"
7400: volume23 = BodyVolume(doc)
7401: stepName = "model.Patterns.AddByRectangular"
7402: array107 = TypedArray("Hole", New Object() {hole19})
7403: pattern22 = model.Patterns.AddByRectangular(1, array107, plane21, 3, 1, 0.015, 0.015, 0, ApiConstant("PatternOffsetTypeConstants", "sePatternFixedOffset"), 0)
7404: stepName = "helpers.CheckFeature"
7405: CheckFeature(doc, pattern22, volume23, "change", "model.Patterns.AddByRectangular", False)
7406: stepName = "helpers.BasePlane"
7407: plane24 = BasePlane(doc, "YZ")
7408: stepName = "doc.RefPlanes.AddParallelByDistance"
7409: plane25 = doc.RefPlanes.AddParallelByDistance(plane24, 0.05, PlaneSide(plane24, 0, 2))
7410: stepName = "helpers.BasePlane"
7411: plane26 = BasePlane(doc, "YZ")
7412: stepName = "doc.RefPlanes.AddParallelByDistance"
7413: plane27 = doc.RefPlanes.AddParallelByDistance(plane26, 0.05, PlaneSide(plane26, 0, 2))
7414: stepName = "helpers.BodyVolume"
7415: volume29 = BodyVolume(doc)
7416: stepName = "model.MirrorCopies.Add"
7417: array108 = TypedArray("Object", New Object() {hole19, pattern22})
7418: mirror28 = model.MirrorCopies.Add(plane27, 2, array108)
7419: stepName = "helpers.CheckFeature"
7420: CheckFeature(doc, mirror28, volume29, "change", "model.MirrorCopies.Add", False)
            Case "S13d"
7422: stepName = "helpers.BasePlane"
7423: plane1 = BasePlane(doc, "XY")
7424: stepName = "doc.ProfileSets.Add"
7425: ps2 = doc.ProfileSets.Add()
7426: stepName = "ps2.Profiles.Add"
7427: profile3 = ps2.Profiles.Add(plane1)
7428: stepName = "profile3.Lines2d.AddBy2Points"
7429: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
7430: stepName = "profile3.Lines2d.AddBy2Points"
7431: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
7432: stepName = "profile3.Lines2d.AddBy2Points"
7433: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
7434: stepName = "profile3.Lines2d.AddBy2Points"
7435: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
7436: stepName = "profile3.Relations2d.AddKeypoint"
7437: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
7438: stepName = "profile3.Relations2d.AddKeypoint"
7439: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
7440: stepName = "profile3.Relations2d.AddKeypoint"
7441: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
7442: stepName = "profile3.Relations2d.AddKeypoint"
7443: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
7444: stepName = "profile3.Relations2d.AddFix"
7445: profile3.Relations2d.AddFix(line4)
7446: stepName = "profile3.Relations2d.AddFix"
7447: profile3.Relations2d.AddFix(line6)
7448: stepName = "profile3.Dimensions.Constraint"
7449: profile3.Dimensions.Constraint = False
7450: stepName = "profile3.Dimensions.AddLength"
7451: dimension8 = profile3.Dimensions.AddLength(line4)
7452: stepName = "profile3.Dimensions.AddLength"
7453: dimension9 = profile3.Dimensions.AddLength(line5)
7454: stepName = "profile3.End"
7455: validation10 = profile3.[End](12)
7456: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
7457: stepName = "profile3.Visible"
7458: profile3.Visible = False
7459: stepName = "doc.SetGlobalParameter"
7460: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
7461: stepName = "doc.SetGlobalParameter"
7462: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
7463: stepName = "doc.SetGlobalParameter"
7464: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
7465: stepName = "helpers.BodyVolume"
7466: volume11 = BodyVolume(doc)
7467: stepName = "doc.Models.AddBaseTab"
7468: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
7469: stepName = "helpers.CheckFeature"
7470: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
7471: stepName = "helpers.FaceAt"
7472: face12 = FaceAt(model, 0.01, 0.01, 0.002, 0, 0, 1)
7473: stepName = "doc.RefPlanes.AddParallelByDistance"
7474: plane13 = doc.RefPlanes.AddParallelByDistance(face12, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
7475: stepName = "doc.ProfileSets.Add"
7476: ps14 = doc.ProfileSets.Add()
7477: stepName = "ps14.Profiles.Add"
7478: profile15 = ps14.Profiles.Add(plane13)
7479: stepName = "profile15.Holes2d.Add"
7480: point16 = profile15.Holes2d.Add(Coordinate(profile15, 0.01, 0.01, 0.002, 0), Coordinate(profile15, 0.01, 0.01, 0.002, 1))
7481: stepName = "profile15.End"
7482: validation17 = profile15.[End](1)
7483: If CInt(validation17) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation17))
7484: stepName = "profile15.Visible"
7485: profile15.Visible = False
7486: stepName = "doc.HoleDataCollection.Add"
7487: holedata18 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.006, 0.0, 0.0, 0.0, 0.0, 0)
7488: stepName = "helpers.BodyVolume"
7489: volume20 = BodyVolume(doc)
7490: stepName = "model.Holes.AddThroughAll"
7491: hole19 = model.Holes.AddThroughAll(profile15, 1, holedata18)
7492: stepName = "helpers.CheckFeature"
7493: CheckFeature(doc, hole19, volume20, "change", "model.Holes.AddThroughAll", False)
7494: stepName = "helpers.BasePlane"
7495: plane21 = BasePlane(doc, "XY")
7496: stepName = "helpers.BodyVolume"
7497: volume23 = BodyVolume(doc)
7498: stepName = "model.Patterns.AddByRectangular"
7499: array109 = TypedArray("Hole", New Object() {hole19})
7500: pattern22 = model.Patterns.AddByRectangular(1, array109, plane21, 3, 1, 0.015, 0.015, 0, ApiConstant("PatternOffsetTypeConstants", "sePatternFixedOffset"), 0)
7501: stepName = "helpers.CheckFeature"
7502: CheckFeature(doc, pattern22, volume23, "change", "model.Patterns.AddByRectangular", False)
7503: stepName = "helpers.BasePlane"
7504: plane24 = BasePlane(doc, "YZ")
7505: stepName = "doc.RefPlanes.AddParallelByDistance"
7506: plane25 = doc.RefPlanes.AddParallelByDistance(plane24, 0.05, PlaneSide(plane24, 0, 2))
7507: stepName = "helpers.BasePlane"
7508: plane26 = BasePlane(doc, "YZ")
7509: stepName = "doc.RefPlanes.AddParallelByDistance"
7510: plane27 = doc.RefPlanes.AddParallelByDistance(plane26, 0.05, PlaneSide(plane26, 0, 2))
7511: stepName = "helpers.BodyVolume"
7512: volume29 = BodyVolume(doc)
7513: stepName = "model.MirrorCopies.Add"
7514: array110 = TypedArray("Object", New Object() {hole19, pattern22})
7515: mirror28 = model.MirrorCopies.Add(plane27, 2, array110)
7516: stepName = "helpers.CheckFeature"
7517: CheckFeature(doc, mirror28, volume29, "change", "model.MirrorCopies.Add", False)
7518: stepName = "helpers.MakeFlatPattern"
7519: MakeFlatPattern(doc, model)
            Case "A01a"
7521: stepName = "helpers.Dependency"
7522: filename1 = Dependency("P01a")
7523: stepName = "doc.Occurrences.AddByFilename"
7524: occurrence2 = doc.Occurrences.AddByFilename(filename1)
7525: stepName = "helpers.ClearInitialRelations"
7526: ClearInitialRelations(occurrence2)
7527: stepName = "occurrence2.PutTransform"
7528: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
7529: stepName = "doc.Relations3d.AddGround"
7530: ground3 = doc.Relations3d.AddGround(occurrence2)
7531: stepName = "helpers.Dependency"
7532: filename4 = Dependency("P02a")
7533: stepName = "doc.Occurrences.AddByFilename"
7534: occurrence5 = doc.Occurrences.AddByFilename(filename4)
7535: stepName = "helpers.ClearInitialRelations"
7536: ClearInitialRelations(occurrence5)
7537: stepName = "occurrence5.PutTransform"
7538: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
7539: stepName = "helpers.CheckAssembly"
7540: CheckAssembly(doc, 2, 1, 0)
            Case "A01b"
7542: stepName = "helpers.Dependency"
7543: filename1 = Dependency("P01a")
7544: stepName = "doc.Occurrences.AddByFilename"
7545: occurrence2 = doc.Occurrences.AddByFilename(filename1)
7546: stepName = "helpers.ClearInitialRelations"
7547: ClearInitialRelations(occurrence2)
7548: stepName = "occurrence2.PutTransform"
7549: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
7550: stepName = "doc.Relations3d.AddGround"
7551: ground3 = doc.Relations3d.AddGround(occurrence2)
7552: stepName = "helpers.Dependency"
7553: filename4 = Dependency("P02a")
7554: stepName = "doc.Occurrences.AddByFilename"
7555: occurrence5 = doc.Occurrences.AddByFilename(filename4)
7556: stepName = "helpers.ClearInitialRelations"
7557: ClearInitialRelations(occurrence5)
7558: stepName = "occurrence5.PutTransform"
7559: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
7560: stepName = "ground3.Delete"
7561: ground3.Delete()
7562: stepName = "helpers.CheckAssembly"
7563: CheckAssembly(doc, 2, 0, 0)
            Case "A01c"
7565: stepName = "helpers.Dependency"
7566: filename1 = Dependency("P01a")
7567: stepName = "doc.Occurrences.AddByFilename"
7568: occurrence2 = doc.Occurrences.AddByFilename(filename1)
7569: stepName = "helpers.ClearInitialRelations"
7570: ClearInitialRelations(occurrence2)
7571: stepName = "occurrence2.PutTransform"
7572: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
7573: stepName = "doc.Relations3d.AddGround"
7574: ground3 = doc.Relations3d.AddGround(occurrence2)
7575: stepName = "helpers.Dependency"
7576: filename4 = Dependency("P02a")
7577: stepName = "doc.Occurrences.AddByFilename"
7578: occurrence5 = doc.Occurrences.AddByFilename(filename4)
7579: stepName = "helpers.ClearInitialRelations"
7580: ClearInitialRelations(occurrence5)
7581: stepName = "occurrence5.PutTransform"
7582: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
7583: stepName = "doc.Relations3d.AddGround"
7584: ground6 = doc.Relations3d.AddGround(occurrence5)
7585: stepName = "helpers.CheckAssembly"
7586: CheckAssembly(doc, 2, 2, 0)
            Case "A01d"
7588: stepName = "helpers.Dependency"
7589: filename1 = Dependency("P01a")
7590: stepName = "doc.Occurrences.AddByFilename"
7591: occurrence2 = doc.Occurrences.AddByFilename(filename1)
7592: stepName = "helpers.ClearInitialRelations"
7593: ClearInitialRelations(occurrence2)
7594: stepName = "occurrence2.PutTransform"
7595: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
7596: stepName = "doc.Relations3d.AddGround"
7597: ground3 = doc.Relations3d.AddGround(occurrence2)
7598: stepName = "helpers.Dependency"
7599: filename4 = Dependency("P02a")
7600: stepName = "doc.Occurrences.AddByFilename"
7601: occurrence5 = doc.Occurrences.AddByFilename(filename4)
7602: stepName = "helpers.ClearInitialRelations"
7603: ClearInitialRelations(occurrence5)
7604: stepName = "occurrence5.PutTransform"
7605: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
7606: stepName = "occurrence5.Visible"
7607: occurrence5.Visible = False
7608: stepName = "helpers.CheckAssembly"
7609: CheckAssembly(doc, 2, 1, 0)
            Case "A01e"
7611: stepName = "helpers.Dependency"
7612: filename1 = Dependency("P01a")
7613: stepName = "doc.Occurrences.AddByFilename"
7614: occurrence2 = doc.Occurrences.AddByFilename(filename1)
7615: stepName = "helpers.ClearInitialRelations"
7616: ClearInitialRelations(occurrence2)
7617: stepName = "occurrence2.PutTransform"
7618: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
7619: stepName = "doc.Relations3d.AddGround"
7620: ground3 = doc.Relations3d.AddGround(occurrence2)
7621: stepName = "helpers.Dependency"
7622: filename4 = Dependency("P02a")
7623: stepName = "doc.Occurrences.AddByFilename"
7624: occurrence5 = doc.Occurrences.AddByFilename(filename4)
7625: stepName = "helpers.ClearInitialRelations"
7626: ClearInitialRelations(occurrence5)
7627: stepName = "occurrence5.PutTransform"
7628: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
7629: stepName = "helpers.SuppressOccurrence"
7630: SuppressOccurrence(occurrence5, True)
7631: stepName = "helpers.CheckAssembly"
7632: CheckAssembly(doc, 1, 1, 0)
            Case "A02a"
7634: stepName = "helpers.Dependency"
7635: filename1 = Dependency("P01a")
7636: stepName = "doc.Occurrences.AddByFilename"
7637: occurrence2 = doc.Occurrences.AddByFilename(filename1)
7638: stepName = "helpers.ClearInitialRelations"
7639: ClearInitialRelations(occurrence2)
7640: stepName = "occurrence2.PutTransform"
7641: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
7642: stepName = "doc.Relations3d.AddGround"
7643: ground3 = doc.Relations3d.AddGround(occurrence2)
7644: stepName = "helpers.Dependency"
7645: filename4 = Dependency("P02a")
7646: stepName = "doc.Occurrences.AddByFilename"
7647: occurrence5 = doc.Occurrences.AddByFilename(filename4)
7648: stepName = "helpers.ClearInitialRelations"
7649: ClearInitialRelations(occurrence5)
7650: stepName = "occurrence5.PutTransform"
7651: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
7652: stepName = "occurrence5.OccurrenceDocument.Models.Item"
7653: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
7654: stepName = "helpers.FaceAt"
7655: face7 = FaceAt(componentmodel6, 0.025, 0.0, 0.0, 0, 0, -1)
7656: stepName = "doc.CreateReference"
7657: reference8 = doc.CreateReference(occurrence5, face7)
7658: stepName = "occurrence2.OccurrenceDocument.Models.Item"
7659: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
7660: stepName = "helpers.FaceAt"
7661: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.01, 0, 0, 1)
7662: stepName = "doc.CreateReference"
7663: reference11 = doc.CreateReference(occurrence2, face10)
7664: stepName = "doc.Relations3d.AddPlanar"
7665: array111 = TypedArray("Double", New Object() {0.025, 0.0, 0.0})
7666: array112 = TypedArray("Double", New Object() {0.0, 0.0, 0.01})
7667: relation12 = doc.Relations3d.AddPlanar(reference8, reference11, False, array111, array112)
7668: stepName = "relation12.FixedOffset"
7669: relation12.FixedOffset = True
7670: stepName = "relation12.Offset"
7671: relation12.Offset = 0.0
7672: stepName = "relation12.NormalsAligned"
7673: relation12.NormalsAligned = False
7674: stepName = "helpers.CheckJoint"
7675: CheckJoint(relation12, "planar", 0.0, 0.0, False)
7676: stepName = "helpers.CheckAssembly"
7677: CheckAssembly(doc, 2, 2, 1)
            Case "A02b"
7679: stepName = "helpers.Dependency"
7680: filename1 = Dependency("P01a")
7681: stepName = "doc.Occurrences.AddByFilename"
7682: occurrence2 = doc.Occurrences.AddByFilename(filename1)
7683: stepName = "helpers.ClearInitialRelations"
7684: ClearInitialRelations(occurrence2)
7685: stepName = "occurrence2.PutTransform"
7686: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
7687: stepName = "doc.Relations3d.AddGround"
7688: ground3 = doc.Relations3d.AddGround(occurrence2)
7689: stepName = "helpers.Dependency"
7690: filename4 = Dependency("P02a")
7691: stepName = "doc.Occurrences.AddByFilename"
7692: occurrence5 = doc.Occurrences.AddByFilename(filename4)
7693: stepName = "helpers.ClearInitialRelations"
7694: ClearInitialRelations(occurrence5)
7695: stepName = "occurrence5.PutTransform"
7696: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
7697: stepName = "occurrence5.OccurrenceDocument.Models.Item"
7698: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
7699: stepName = "helpers.FaceAt"
7700: face7 = FaceAt(componentmodel6, 0.025, 0.0, 0.0, 0, 0, -1)
7701: stepName = "doc.CreateReference"
7702: reference8 = doc.CreateReference(occurrence5, face7)
7703: stepName = "occurrence2.OccurrenceDocument.Models.Item"
7704: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
7705: stepName = "helpers.FaceAt"
7706: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.01, 0, 0, 1)
7707: stepName = "doc.CreateReference"
7708: reference11 = doc.CreateReference(occurrence2, face10)
7709: stepName = "doc.Relations3d.AddPlanar"
7710: array113 = TypedArray("Double", New Object() {0.025, 0.0, 0.0})
7711: array114 = TypedArray("Double", New Object() {0.0, 0.0, 0.01})
7712: relation12 = doc.Relations3d.AddPlanar(reference8, reference11, False, array113, array114)
7713: stepName = "relation12.FixedOffset"
7714: relation12.FixedOffset = True
7715: stepName = "relation12.Offset"
7716: relation12.Offset = 0.005
7717: stepName = "relation12.NormalsAligned"
7718: relation12.NormalsAligned = False
7719: stepName = "helpers.CheckJoint"
7720: CheckJoint(relation12, "planar", 0.005, 0.0, False)
7721: stepName = "helpers.CheckAssembly"
7722: CheckAssembly(doc, 2, 2, 1)
            Case "A03a"
7724: stepName = "helpers.Dependency"
7725: filename1 = Dependency("P01a")
7726: stepName = "doc.Occurrences.AddByFilename"
7727: occurrence2 = doc.Occurrences.AddByFilename(filename1)
7728: stepName = "helpers.ClearInitialRelations"
7729: ClearInitialRelations(occurrence2)
7730: stepName = "occurrence2.PutTransform"
7731: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
7732: stepName = "doc.Relations3d.AddGround"
7733: ground3 = doc.Relations3d.AddGround(occurrence2)
7734: stepName = "helpers.Dependency"
7735: filename4 = Dependency("P02a")
7736: stepName = "doc.Occurrences.AddByFilename"
7737: occurrence5 = doc.Occurrences.AddByFilename(filename4)
7738: stepName = "helpers.ClearInitialRelations"
7739: ClearInitialRelations(occurrence5)
7740: stepName = "occurrence5.PutTransform"
7741: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
7742: stepName = "occurrence5.OccurrenceDocument.Models.Item"
7743: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
7744: stepName = "helpers.FaceAt"
7745: face7 = FaceAt(componentmodel6, 0.025, 0.0, 0.0, 0, 0, -1)
7746: stepName = "doc.CreateReference"
7747: reference8 = doc.CreateReference(occurrence5, face7)
7748: stepName = "occurrence2.OccurrenceDocument.Models.Item"
7749: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
7750: stepName = "helpers.FaceAt"
7751: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.0, 0, 0, -1)
7752: stepName = "doc.CreateReference"
7753: reference11 = doc.CreateReference(occurrence2, face10)
7754: stepName = "doc.Relations3d.AddPlanar"
7755: array115 = TypedArray("Double", New Object() {0.025, 0.0, 0.0})
7756: array116 = TypedArray("Double", New Object() {0.0, 0.0, 0.0})
7757: relation12 = doc.Relations3d.AddPlanar(reference8, reference11, True, array115, array116)
7758: stepName = "relation12.FixedOffset"
7759: relation12.FixedOffset = True
7760: stepName = "relation12.Offset"
7761: relation12.Offset = 0.0
7762: stepName = "relation12.NormalsAligned"
7763: relation12.NormalsAligned = True
7764: stepName = "helpers.CheckJoint"
7765: CheckJoint(relation12, "planar", 0.0, 0.0, True)
7766: stepName = "helpers.CheckAssembly"
7767: CheckAssembly(doc, 2, 2, 1)
            Case "A03b"
7769: stepName = "helpers.Dependency"
7770: filename1 = Dependency("P01a")
7771: stepName = "doc.Occurrences.AddByFilename"
7772: occurrence2 = doc.Occurrences.AddByFilename(filename1)
7773: stepName = "helpers.ClearInitialRelations"
7774: ClearInitialRelations(occurrence2)
7775: stepName = "occurrence2.PutTransform"
7776: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
7777: stepName = "doc.Relations3d.AddGround"
7778: ground3 = doc.Relations3d.AddGround(occurrence2)
7779: stepName = "helpers.Dependency"
7780: filename4 = Dependency("P02a")
7781: stepName = "doc.Occurrences.AddByFilename"
7782: occurrence5 = doc.Occurrences.AddByFilename(filename4)
7783: stepName = "helpers.ClearInitialRelations"
7784: ClearInitialRelations(occurrence5)
7785: stepName = "occurrence5.PutTransform"
7786: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
7787: stepName = "occurrence5.OccurrenceDocument.Models.Item"
7788: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
7789: stepName = "helpers.FaceAt"
7790: face7 = FaceAt(componentmodel6, 0.025, 0.0, 0.0, 0, 0, -1)
7791: stepName = "doc.CreateReference"
7792: reference8 = doc.CreateReference(occurrence5, face7)
7793: stepName = "occurrence2.OccurrenceDocument.Models.Item"
7794: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
7795: stepName = "helpers.FaceAt"
7796: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.0, 0, 0, -1)
7797: stepName = "doc.CreateReference"
7798: reference11 = doc.CreateReference(occurrence2, face10)
7799: stepName = "doc.Relations3d.AddPlanar"
7800: array117 = TypedArray("Double", New Object() {0.025, 0.0, 0.0})
7801: array118 = TypedArray("Double", New Object() {0.0, 0.0, 0.0})
7802: relation12 = doc.Relations3d.AddPlanar(reference8, reference11, True, array117, array118)
7803: stepName = "relation12.FixedOffset"
7804: relation12.FixedOffset = True
7805: stepName = "relation12.Offset"
7806: relation12.Offset = 0.005
7807: stepName = "relation12.NormalsAligned"
7808: relation12.NormalsAligned = True
7809: stepName = "helpers.CheckJoint"
7810: CheckJoint(relation12, "planar", 0.005, 0.0, True)
7811: stepName = "helpers.CheckAssembly"
7812: CheckAssembly(doc, 2, 2, 1)
            Case "A04a"
7814: stepName = "helpers.Dependency"
7815: filename1 = Dependency("P01a")
7816: stepName = "doc.Occurrences.AddByFilename"
7817: occurrence2 = doc.Occurrences.AddByFilename(filename1)
7818: stepName = "helpers.ClearInitialRelations"
7819: ClearInitialRelations(occurrence2)
7820: stepName = "occurrence2.PutTransform"
7821: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
7822: stepName = "doc.Relations3d.AddGround"
7823: ground3 = doc.Relations3d.AddGround(occurrence2)
7824: stepName = "helpers.Dependency"
7825: filename4 = Dependency("P02a")
7826: stepName = "doc.Occurrences.AddByFilename"
7827: occurrence5 = doc.Occurrences.AddByFilename(filename4)
7828: stepName = "helpers.ClearInitialRelations"
7829: ClearInitialRelations(occurrence5)
7830: stepName = "occurrence5.PutTransform"
7831: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
7832: stepName = "occurrence2.OccurrenceDocument.Models.Item"
7833: componentmodel6 = occurrence2.OccurrenceDocument.Models.Item(1)
7834: stepName = "helpers.FaceAt"
7835: face7 = FaceAt(componentmodel6, 0.0, 0.0, 0.01, 0, 0, 1)
7836: stepName = "doc.CreateReference"
7837: reference8 = doc.CreateReference(occurrence2, face7)
7838: stepName = "occurrence5.OccurrenceDocument.Models.Item"
7839: componentmodel9 = occurrence5.OccurrenceDocument.Models.Item(1)
7840: stepName = "helpers.FaceAt"
7841: face10 = FaceAt(componentmodel9, 0.025, 0.0, 0.04, 0, 0, 1)
7842: stepName = "doc.CreateReference"
7843: reference11 = doc.CreateReference(occurrence5, face10)
7844: stepName = "doc.Relations3d.AddAngular"
7845: relation12 = doc.Relations3d.AddAngular(reference8, reference11, False, False, occurrence2, occurrence5, 0.5235987755982988, True, True, True)
7846: stepName = "helpers.CheckJoint"
7847: CheckJoint(relation12, "angular", 0.0, 0.5235987755982988, False)
7848: stepName = "helpers.CheckAssembly"
7849: CheckAssembly(doc, 2, 2, 1)
            Case "A04b"
7851: stepName = "helpers.Dependency"
7852: filename1 = Dependency("P01a")
7853: stepName = "doc.Occurrences.AddByFilename"
7854: occurrence2 = doc.Occurrences.AddByFilename(filename1)
7855: stepName = "helpers.ClearInitialRelations"
7856: ClearInitialRelations(occurrence2)
7857: stepName = "occurrence2.PutTransform"
7858: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
7859: stepName = "doc.Relations3d.AddGround"
7860: ground3 = doc.Relations3d.AddGround(occurrence2)
7861: stepName = "helpers.Dependency"
7862: filename4 = Dependency("P02a")
7863: stepName = "doc.Occurrences.AddByFilename"
7864: occurrence5 = doc.Occurrences.AddByFilename(filename4)
7865: stepName = "helpers.ClearInitialRelations"
7866: ClearInitialRelations(occurrence5)
7867: stepName = "occurrence5.PutTransform"
7868: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
7869: stepName = "occurrence2.OccurrenceDocument.Models.Item"
7870: componentmodel6 = occurrence2.OccurrenceDocument.Models.Item(1)
7871: stepName = "helpers.FaceAt"
7872: face7 = FaceAt(componentmodel6, 0.0, 0.0, 0.01, 0, 0, 1)
7873: stepName = "doc.CreateReference"
7874: reference8 = doc.CreateReference(occurrence2, face7)
7875: stepName = "occurrence5.OccurrenceDocument.Models.Item"
7876: componentmodel9 = occurrence5.OccurrenceDocument.Models.Item(1)
7877: stepName = "helpers.FaceAt"
7878: face10 = FaceAt(componentmodel9, 0.025, 0.0, 0.04, 0, 0, 1)
7879: stepName = "doc.CreateReference"
7880: reference11 = doc.CreateReference(occurrence5, face10)
7881: stepName = "doc.Relations3d.AddAngular"
7882: relation12 = doc.Relations3d.AddAngular(reference8, reference11, False, False, occurrence2, occurrence5, 0.7853981633974483, True, True, True)
7883: stepName = "helpers.CheckJoint"
7884: CheckJoint(relation12, "angular", 0.0, 0.7853981633974483, False)
7885: stepName = "helpers.CheckAssembly"
7886: CheckAssembly(doc, 2, 2, 1)
            Case "A05a"
7888: stepName = "helpers.Dependency"
7889: filename1 = Dependency("P03a")
7890: stepName = "doc.Occurrences.AddByFilename"
7891: occurrence2 = doc.Occurrences.AddByFilename(filename1)
7892: stepName = "helpers.ClearInitialRelations"
7893: ClearInitialRelations(occurrence2)
7894: stepName = "occurrence2.PutTransform"
7895: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
7896: stepName = "doc.Relations3d.AddGround"
7897: ground3 = doc.Relations3d.AddGround(occurrence2)
7898: stepName = "helpers.Dependency"
7899: filename4 = Dependency("P16a")
7900: stepName = "doc.Occurrences.AddByFilename"
7901: occurrence5 = doc.Occurrences.AddByFilename(filename4)
7902: stepName = "helpers.ClearInitialRelations"
7903: ClearInitialRelations(occurrence5)
7904: stepName = "occurrence5.PutTransform"
7905: occurrence5.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
7906: stepName = "occurrence5.OccurrenceDocument.Models.Item"
7907: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
7908: stepName = "helpers.CurvedEdgeAt"
7909: edge7 = CurvedEdgeAt(componentmodel6, 0.0025, 0.0, 0.0, 0, 1, 0)
7910: stepName = "doc.CreateReference"
7911: reference8 = doc.CreateReference(occurrence5, edge7)
7912: stepName = "occurrence2.OccurrenceDocument.Models.Item"
7913: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
7914: stepName = "helpers.CurvedEdgeAt"
7915: edge10 = CurvedEdgeAt(componentmodel9, 0.0025, 0.0, 0.01, 0, 1, 0)
7916: stepName = "doc.CreateReference"
7917: reference11 = doc.CreateReference(occurrence2, edge10)
7918: stepName = "occurrence5.OccurrenceDocument.Models.Item"
7919: componentmodel12 = occurrence5.OccurrenceDocument.Models.Item(1)
7920: stepName = "helpers.FaceAt"
7921: face13 = FaceAt(componentmodel12, 0.0025, 0.0, 0.0, 1, 0, 0)
7922: stepName = "doc.CreateReference"
7923: reference14 = doc.CreateReference(occurrence5, face13)
7924: stepName = "occurrence2.OccurrenceDocument.Models.Item"
7925: componentmodel15 = occurrence2.OccurrenceDocument.Models.Item(1)
7926: stepName = "helpers.FaceAt"
7927: face16 = FaceAt(componentmodel15, 0.0025, 0.0, 0.01, -1, 0, 0)
7928: stepName = "doc.CreateReference"
7929: reference17 = doc.CreateReference(occurrence2, face16)
7930: stepName = "doc.Relations3d.AddAxial"
7931: axial18 = doc.Relations3d.AddAxial(reference14, reference17, False)
7932: stepName = "occurrence5.OccurrenceDocument.Models.Item"
7933: componentmodel19 = occurrence5.OccurrenceDocument.Models.Item(1)
7934: stepName = "helpers.FaceAt"
7935: face20 = FaceAt(componentmodel19, 0.0025, 0.0, 0.0, 0, 0, -1)
7936: stepName = "doc.CreateReference"
7937: reference21 = doc.CreateReference(occurrence5, face20)
7938: stepName = "occurrence2.OccurrenceDocument.Models.Item"
7939: componentmodel22 = occurrence2.OccurrenceDocument.Models.Item(1)
7940: stepName = "helpers.FaceAt"
7941: face23 = FaceAt(componentmodel22, 0.0025, 0.0, 0.01, 0, 0, 1)
7942: stepName = "doc.CreateReference"
7943: reference24 = doc.CreateReference(occurrence2, face23)
7944: stepName = "doc.Relations3d.AddPlanar"
7945: array119 = TypedArray("Double", New Object() {0.0025, 0.0, 0.0})
7946: array120 = TypedArray("Double", New Object() {0.0025, 0.0, 0.01})
7947: relation25 = doc.Relations3d.AddPlanar(reference21, reference24, False, array119, array120)
7948: stepName = "relation25.FixedOffset"
7949: relation25.FixedOffset = True
7950: stepName = "relation25.Offset"
7951: relation25.Offset = 0.0
7952: stepName = "relation25.NormalsAligned"
7953: relation25.NormalsAligned = False
7954: stepName = "helpers.CheckJoint"
7955: CheckJoint(axial18, "axial", 0.0, 0.0, False)
7956: stepName = "helpers.CheckJoint"
7957: CheckJoint(relation25, "planar", 0.0, 0.0, False)
7958: stepName = "helpers.CheckAssembly"
7959: CheckAssembly(doc, 2, 3, 2)
            Case "A05b"
7961: stepName = "helpers.Dependency"
7962: filename1 = Dependency("P03a")
7963: stepName = "doc.Occurrences.AddByFilename"
7964: occurrence2 = doc.Occurrences.AddByFilename(filename1)
7965: stepName = "helpers.ClearInitialRelations"
7966: ClearInitialRelations(occurrence2)
7967: stepName = "occurrence2.PutTransform"
7968: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
7969: stepName = "doc.Relations3d.AddGround"
7970: ground3 = doc.Relations3d.AddGround(occurrence2)
7971: stepName = "helpers.Dependency"
7972: filename4 = Dependency("P16a")
7973: stepName = "doc.Occurrences.AddByFilename"
7974: occurrence5 = doc.Occurrences.AddByFilename(filename4)
7975: stepName = "helpers.ClearInitialRelations"
7976: ClearInitialRelations(occurrence5)
7977: stepName = "occurrence5.PutTransform"
7978: occurrence5.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
7979: stepName = "occurrence5.OccurrenceDocument.Models.Item"
7980: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
7981: stepName = "helpers.CurvedEdgeAt"
7982: edge7 = CurvedEdgeAt(componentmodel6, 0.0025, 0.0, 0.0, 0, 1, 0)
7983: stepName = "doc.CreateReference"
7984: reference8 = doc.CreateReference(occurrence5, edge7)
7985: stepName = "occurrence2.OccurrenceDocument.Models.Item"
7986: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
7987: stepName = "helpers.CurvedEdgeAt"
7988: edge10 = CurvedEdgeAt(componentmodel9, 0.0025, 0.0, 0.01, 0, 1, 0)
7989: stepName = "doc.CreateReference"
7990: reference11 = doc.CreateReference(occurrence2, edge10)
7991: stepName = "occurrence5.OccurrenceDocument.Models.Item"
7992: componentmodel12 = occurrence5.OccurrenceDocument.Models.Item(1)
7993: stepName = "helpers.FaceAt"
7994: face13 = FaceAt(componentmodel12, 0.0025, 0.0, 0.0, 1, 0, 0)
7995: stepName = "doc.CreateReference"
7996: reference14 = doc.CreateReference(occurrence5, face13)
7997: stepName = "occurrence2.OccurrenceDocument.Models.Item"
7998: componentmodel15 = occurrence2.OccurrenceDocument.Models.Item(1)
7999: stepName = "helpers.FaceAt"
8000: face16 = FaceAt(componentmodel15, 0.0025, 0.0, 0.01, -1, 0, 0)
8001: stepName = "doc.CreateReference"
8002: reference17 = doc.CreateReference(occurrence2, face16)
8003: stepName = "doc.Relations3d.AddAxial"
8004: axial18 = doc.Relations3d.AddAxial(reference14, reference17, False)
8005: stepName = "occurrence5.OccurrenceDocument.Models.Item"
8006: componentmodel19 = occurrence5.OccurrenceDocument.Models.Item(1)
8007: stepName = "helpers.FaceAt"
8008: face20 = FaceAt(componentmodel19, 0.0025, 0.0, 0.0, 0, 0, -1)
8009: stepName = "doc.CreateReference"
8010: reference21 = doc.CreateReference(occurrence5, face20)
8011: stepName = "occurrence2.OccurrenceDocument.Models.Item"
8012: componentmodel22 = occurrence2.OccurrenceDocument.Models.Item(1)
8013: stepName = "helpers.FaceAt"
8014: face23 = FaceAt(componentmodel22, 0.0025, 0.0, 0.01, 0, 0, 1)
8015: stepName = "doc.CreateReference"
8016: reference24 = doc.CreateReference(occurrence2, face23)
8017: stepName = "doc.Relations3d.AddPlanar"
8018: array121 = TypedArray("Double", New Object() {0.0025, 0.0, 0.0})
8019: array122 = TypedArray("Double", New Object() {0.0025, 0.0, 0.01})
8020: relation25 = doc.Relations3d.AddPlanar(reference21, reference24, False, array121, array122)
8021: stepName = "relation25.FixedOffset"
8022: relation25.FixedOffset = True
8023: stepName = "relation25.Offset"
8024: relation25.Offset = 0.002
8025: stepName = "relation25.NormalsAligned"
8026: relation25.NormalsAligned = False
8027: stepName = "helpers.CheckJoint"
8028: CheckJoint(axial18, "axial", 0.0, 0.0, False)
8029: stepName = "helpers.CheckJoint"
8030: CheckJoint(relation25, "planar", 0.002, 0.0, False)
8031: stepName = "helpers.CheckAssembly"
8032: CheckAssembly(doc, 2, 3, 2)
            Case "A06a"
8034: stepName = "helpers.Dependency"
8035: filename1 = Dependency("P01a")
8036: stepName = "doc.Occurrences.AddByFilename"
8037: occurrence2 = doc.Occurrences.AddByFilename(filename1)
8038: stepName = "helpers.ClearInitialRelations"
8039: ClearInitialRelations(occurrence2)
8040: stepName = "occurrence2.PutTransform"
8041: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
8042: stepName = "doc.Relations3d.AddGround"
8043: ground3 = doc.Relations3d.AddGround(occurrence2)
8044: stepName = "helpers.Dependency"
8045: filename4 = Dependency("P16a")
8046: stepName = "doc.Occurrences.AddByFilename"
8047: occurrence5 = doc.Occurrences.AddByFilename(filename4)
8048: stepName = "helpers.ClearInitialRelations"
8049: ClearInitialRelations(occurrence5)
8050: stepName = "occurrence5.PutTransform"
8051: occurrence5.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
8052: stepName = "occurrence5.OccurrenceDocument.Models.Item"
8053: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
8054: stepName = "helpers.FaceAt"
8055: face7 = FaceAt(componentmodel6, 0.0025, 0.0, 0.01, 1, 0, 0)
8056: stepName = "doc.CreateReference"
8057: reference8 = doc.CreateReference(occurrence5, face7)
8058: stepName = "occurrence2.OccurrenceDocument.Models.Item"
8059: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
8060: stepName = "helpers.FaceAt"
8061: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.01, 0, 0, 1)
8062: stepName = "doc.CreateReference"
8063: reference11 = doc.CreateReference(occurrence2, face10)
8064: stepName = "doc.Relations3d.AddTangent"
8065: array123 = TypedArray("Double", New Object() {0.0025, 0.0, 0.01})
8066: array124 = TypedArray("Double", New Object() {0.0, 0.0, 0.01})
8067: relation12 = doc.Relations3d.AddTangent(reference8, reference11, array123, array124, 0.0, True)
8068: stepName = "helpers.CheckJoint"
8069: CheckJoint(relation12, "tangent", 0.0, 0.0, False)
8070: stepName = "helpers.CheckAssembly"
8071: CheckAssembly(doc, 2, 2, 1)
            Case "A06b"
8073: stepName = "helpers.Dependency"
8074: filename1 = Dependency("P01a")
8075: stepName = "doc.Occurrences.AddByFilename"
8076: occurrence2 = doc.Occurrences.AddByFilename(filename1)
8077: stepName = "helpers.ClearInitialRelations"
8078: ClearInitialRelations(occurrence2)
8079: stepName = "occurrence2.PutTransform"
8080: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
8081: stepName = "doc.Relations3d.AddGround"
8082: ground3 = doc.Relations3d.AddGround(occurrence2)
8083: stepName = "helpers.Dependency"
8084: filename4 = Dependency("P16a")
8085: stepName = "doc.Occurrences.AddByFilename"
8086: occurrence5 = doc.Occurrences.AddByFilename(filename4)
8087: stepName = "helpers.ClearInitialRelations"
8088: ClearInitialRelations(occurrence5)
8089: stepName = "occurrence5.PutTransform"
8090: occurrence5.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
8091: stepName = "occurrence5.OccurrenceDocument.Models.Item"
8092: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
8093: stepName = "helpers.FaceAt"
8094: face7 = FaceAt(componentmodel6, 0.0025, 0.0, 0.01, 1, 0, 0)
8095: stepName = "doc.CreateReference"
8096: reference8 = doc.CreateReference(occurrence5, face7)
8097: stepName = "occurrence2.OccurrenceDocument.Models.Item"
8098: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
8099: stepName = "helpers.FaceAt"
8100: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.01, 0, 0, 1)
8101: stepName = "doc.CreateReference"
8102: reference11 = doc.CreateReference(occurrence2, face10)
8103: stepName = "doc.Relations3d.AddTangent"
8104: array125 = TypedArray("Double", New Object() {0.0025, 0.0, 0.01})
8105: array126 = TypedArray("Double", New Object() {0.0, 0.0, 0.01})
8106: relation12 = doc.Relations3d.AddTangent(reference8, reference11, array125, array126, 0.0, False)
8107: stepName = "helpers.CheckJoint"
8108: CheckJoint(relation12, "tangent", 0.0, 0.0, False)
8109: stepName = "helpers.CheckAssembly"
8110: CheckAssembly(doc, 2, 2, 1)
            Case "A07a"
8112: stepName = "helpers.Dependency"
8113: filename1 = Dependency("P01a")
8114: stepName = "doc.Occurrences.AddByFilename"
8115: occurrence2 = doc.Occurrences.AddByFilename(filename1)
8116: stepName = "helpers.ClearInitialRelations"
8117: ClearInitialRelations(occurrence2)
8118: stepName = "occurrence2.PutTransform"
8119: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
8120: stepName = "doc.Relations3d.AddGround"
8121: ground3 = doc.Relations3d.AddGround(occurrence2)
8122: stepName = "helpers.Dependency"
8123: filename4 = Dependency("P02a")
8124: stepName = "doc.Occurrences.AddByFilename"
8125: occurrence5 = doc.Occurrences.AddByFilename(filename4)
8126: stepName = "helpers.ClearInitialRelations"
8127: ClearInitialRelations(occurrence5)
8128: stepName = "occurrence5.PutTransform"
8129: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
8130: stepName = "helpers.PatternOccurrence"
8131: PatternOccurrence(doc, occurrence5, "linear", 3, 0.07, "X")
8132: stepName = "helpers.CheckPlacements"
8133: array127 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 70.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 140.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 210.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0})
8134: CheckPlacements(doc, array127)
8135: stepName = "helpers.CheckAssembly"
8136: CheckAssembly(doc, -1, 1, 0)
            Case "A07b"
8138: stepName = "helpers.Dependency"
8139: filename1 = Dependency("P01a")
8140: stepName = "doc.Occurrences.AddByFilename"
8141: occurrence2 = doc.Occurrences.AddByFilename(filename1)
8142: stepName = "helpers.ClearInitialRelations"
8143: ClearInitialRelations(occurrence2)
8144: stepName = "occurrence2.PutTransform"
8145: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
8146: stepName = "doc.Relations3d.AddGround"
8147: ground3 = doc.Relations3d.AddGround(occurrence2)
8148: stepName = "helpers.Dependency"
8149: filename4 = Dependency("P02a")
8150: stepName = "doc.Occurrences.AddByFilename"
8151: occurrence5 = doc.Occurrences.AddByFilename(filename4)
8152: stepName = "helpers.ClearInitialRelations"
8153: ClearInitialRelations(occurrence5)
8154: stepName = "occurrence5.PutTransform"
8155: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
8156: stepName = "helpers.PatternOccurrence"
8157: PatternOccurrence(doc, occurrence5, "linear", 4, 0.07, "X")
8158: stepName = "helpers.CheckPlacements"
8159: array128 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 70.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 140.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 210.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 280.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0})
8160: CheckPlacements(doc, array128)
8161: stepName = "helpers.CheckAssembly"
8162: CheckAssembly(doc, -1, 1, 0)
            Case "A08a"
8164: stepName = "helpers.Dependency"
8165: filename1 = Dependency("P01a")
8166: stepName = "doc.Occurrences.AddByFilename"
8167: occurrence2 = doc.Occurrences.AddByFilename(filename1)
8168: stepName = "helpers.ClearInitialRelations"
8169: ClearInitialRelations(occurrence2)
8170: stepName = "occurrence2.PutTransform"
8171: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
8172: stepName = "doc.Relations3d.AddGround"
8173: ground3 = doc.Relations3d.AddGround(occurrence2)
8174: stepName = "helpers.Dependency"
8175: filename4 = Dependency("P02a")
8176: stepName = "doc.Occurrences.AddByFilename"
8177: occurrence5 = doc.Occurrences.AddByFilename(filename4)
8178: stepName = "helpers.ClearInitialRelations"
8179: ClearInitialRelations(occurrence5)
8180: stepName = "occurrence5.PutTransform"
8181: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
8182: stepName = "helpers.AssemblyState"
8183: array129 = TypedArray("Occurrence", New Object() {occurrence5})
8184: AssemblyState(doc, array129, "second", "master", True)
8185: stepName = "helpers.CheckAssembly"
8186: CheckAssembly(doc, 2, 1, 0)
            Case "A08b"
8188: stepName = "helpers.Dependency"
8189: filename1 = Dependency("P01a")
8190: stepName = "doc.Occurrences.AddByFilename"
8191: occurrence2 = doc.Occurrences.AddByFilename(filename1)
8192: stepName = "helpers.ClearInitialRelations"
8193: ClearInitialRelations(occurrence2)
8194: stepName = "occurrence2.PutTransform"
8195: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
8196: stepName = "doc.Relations3d.AddGround"
8197: ground3 = doc.Relations3d.AddGround(occurrence2)
8198: stepName = "helpers.Dependency"
8199: filename4 = Dependency("P02a")
8200: stepName = "doc.Occurrences.AddByFilename"
8201: occurrence5 = doc.Occurrences.AddByFilename(filename4)
8202: stepName = "helpers.ClearInitialRelations"
8203: ClearInitialRelations(occurrence5)
8204: stepName = "occurrence5.PutTransform"
8205: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
8206: stepName = "helpers.AssemblyState"
8207: array130 = TypedArray("Occurrence", New Object() {occurrence5})
8208: AssemblyState(doc, array130, "second", "second", True)
8209: stepName = "helpers.CheckAssembly"
8210: CheckAssembly(doc, 1, 1, 0)
            Case "A09a"
8212: stepName = "helpers.Dependency"
8213: filename1 = Dependency("P01a")
8214: stepName = "doc.Occurrences.AddByFilename"
8215: occurrence2 = doc.Occurrences.AddByFilename(filename1)
8216: stepName = "helpers.ClearInitialRelations"
8217: ClearInitialRelations(occurrence2)
8218: stepName = "occurrence2.PutTransform"
8219: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
8220: stepName = "doc.Relations3d.AddGround"
8221: ground3 = doc.Relations3d.AddGround(occurrence2)
8222: stepName = "helpers.Dependency"
8223: filename4 = Dependency("P02a")
8224: stepName = "doc.Occurrences.AddByFilename"
8225: occurrence5 = doc.Occurrences.AddByFilename(filename4)
8226: stepName = "helpers.ClearInitialRelations"
8227: ClearInitialRelations(occurrence5)
8228: stepName = "occurrence5.PutTransform"
8229: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
8230: stepName = "helpers.AssemblyState"
8231: array131 = TypedArray("Occurrence", New Object() {occurrence5})
8232: AssemblyState(doc, array131, "View1", "Default", False)
8233: stepName = "helpers.CheckAssembly"
8234: CheckAssembly(doc, 2, 1, 0)
            Case "A09b"
8236: stepName = "helpers.Dependency"
8237: filename1 = Dependency("P01a")
8238: stepName = "doc.Occurrences.AddByFilename"
8239: occurrence2 = doc.Occurrences.AddByFilename(filename1)
8240: stepName = "helpers.ClearInitialRelations"
8241: ClearInitialRelations(occurrence2)
8242: stepName = "occurrence2.PutTransform"
8243: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
8244: stepName = "doc.Relations3d.AddGround"
8245: ground3 = doc.Relations3d.AddGround(occurrence2)
8246: stepName = "helpers.Dependency"
8247: filename4 = Dependency("P02a")
8248: stepName = "doc.Occurrences.AddByFilename"
8249: occurrence5 = doc.Occurrences.AddByFilename(filename4)
8250: stepName = "helpers.ClearInitialRelations"
8251: ClearInitialRelations(occurrence5)
8252: stepName = "occurrence5.PutTransform"
8253: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
8254: stepName = "helpers.AssemblyState"
8255: array132 = TypedArray("Occurrence", New Object() {occurrence5})
8256: AssemblyState(doc, array132, "View1", "View1", False)
8257: stepName = "helpers.CheckAssembly"
8258: CheckAssembly(doc, 2, 1, 0)
            Case "A10a"
8260: stepName = "helpers.Dependency"
8261: filename1 = Dependency("P01a")
8262: stepName = "doc.Occurrences.AddByFilename"
8263: occurrence2 = doc.Occurrences.AddByFilename(filename1)
8264: stepName = "helpers.ClearInitialRelations"
8265: ClearInitialRelations(occurrence2)
8266: stepName = "occurrence2.PutTransform"
8267: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
8268: stepName = "doc.Relations3d.AddGround"
8269: ground3 = doc.Relations3d.AddGround(occurrence2)
8270: stepName = "helpers.Dependency"
8271: filename4 = Dependency("P02a")
8272: stepName = "doc.Occurrences.AddByFilename"
8273: occurrence5 = doc.Occurrences.AddByFilename(filename4)
8274: stepName = "helpers.ClearInitialRelations"
8275: ClearInitialRelations(occurrence5)
8276: stepName = "occurrence5.PutTransform"
8277: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
8278: stepName = "helpers.ApplyAppearance"
8279: ApplyAppearance(doc, occurrence2, "blue", "occurrence")
8280: stepName = "helpers.CheckAssembly"
8281: CheckAssembly(doc, 2, 1, 0)
            Case "A10b"
8283: stepName = "helpers.Dependency"
8284: filename1 = Dependency("P01a")
8285: stepName = "doc.Occurrences.AddByFilename"
8286: occurrence2 = doc.Occurrences.AddByFilename(filename1)
8287: stepName = "helpers.ClearInitialRelations"
8288: ClearInitialRelations(occurrence2)
8289: stepName = "occurrence2.PutTransform"
8290: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
8291: stepName = "doc.Relations3d.AddGround"
8292: ground3 = doc.Relations3d.AddGround(occurrence2)
8293: stepName = "helpers.Dependency"
8294: filename4 = Dependency("P02a")
8295: stepName = "doc.Occurrences.AddByFilename"
8296: occurrence5 = doc.Occurrences.AddByFilename(filename4)
8297: stepName = "helpers.ClearInitialRelations"
8298: ClearInitialRelations(occurrence5)
8299: stepName = "occurrence5.PutTransform"
8300: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
8301: stepName = "helpers.ApplyAppearance"
8302: ApplyAppearance(doc, occurrence2, "green", "occurrence")
8303: stepName = "helpers.CheckAssembly"
8304: CheckAssembly(doc, 2, 1, 0)
            Case "A11a"
8306: stepName = "helpers.Dependency"
8307: filename1 = Dependency("P01a")
8308: stepName = "doc.Occurrences.AddByFilename"
8309: occurrence2 = doc.Occurrences.AddByFilename(filename1)
8310: stepName = "helpers.ClearInitialRelations"
8311: ClearInitialRelations(occurrence2)
8312: stepName = "occurrence2.PutTransform"
8313: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
8314: stepName = "doc.Relations3d.AddGround"
8315: ground3 = doc.Relations3d.AddGround(occurrence2)
8316: stepName = "helpers.Dependency"
8317: filename4 = Dependency("P01a")
8318: stepName = "doc.Occurrences.AddByFilename"
8319: occurrence5 = doc.Occurrences.AddByFilename(filename4)
8320: stepName = "helpers.ClearInitialRelations"
8321: ClearInitialRelations(occurrence5)
8322: stepName = "occurrence5.PutTransform"
8323: occurrence5.PutTransform(0.04, 0.0, 0.0, 0, 0, 1.5707963267948966)
8324: stepName = "helpers.CheckFree"
8325: CheckFree(occurrence5, "block2", "XYZ", "XYZ")
8326: stepName = "helpers.CheckPlacements"
8327: array133 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 40.0, 0.0, 0.0, 0.0, -1.0, 0.0, 1.0, 0.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0})
8328: CheckPlacements(doc, array133)
8329: stepName = "helpers.CheckAssembly"
8330: CheckAssembly(doc, 2, 1, 0)
            Case "A11b"
8332: stepName = "helpers.Dependency"
8333: filename1 = Dependency("P01a")
8334: stepName = "doc.Occurrences.AddByFilename"
8335: occurrence2 = doc.Occurrences.AddByFilename(filename1)
8336: stepName = "helpers.ClearInitialRelations"
8337: ClearInitialRelations(occurrence2)
8338: stepName = "occurrence2.PutTransform"
8339: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
8340: stepName = "doc.Relations3d.AddGround"
8341: ground3 = doc.Relations3d.AddGround(occurrence2)
8342: stepName = "helpers.Dependency"
8343: filename4 = Dependency("P01a")
8344: stepName = "doc.Occurrences.AddByFilename"
8345: occurrence5 = doc.Occurrences.AddByFilename(filename4)
8346: stepName = "helpers.ClearInitialRelations"
8347: ClearInitialRelations(occurrence5)
8348: stepName = "occurrence5.PutTransform"
8349: occurrence5.PutTransform(0.04, 0.0, 0.02, 3.141592653589793, 0, 0)
8350: stepName = "helpers.CheckFree"
8351: CheckFree(occurrence5, "block2", "XYZ", "XYZ")
8352: stepName = "helpers.CheckPlacements"
8353: array134 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 40.0, 0.0, 20.0, 1.0, 0.0, 0.0, 0.0, -1.0, 0.0, 0.0, 0.0, -1.0, 1.0, 1.0})
8354: CheckPlacements(doc, array134)
8355: stepName = "helpers.CheckAssembly"
8356: CheckAssembly(doc, 2, 1, 0)
            Case "A11c"
8358: stepName = "helpers.Dependency"
8359: filename1 = Dependency("P01a")
8360: stepName = "doc.Occurrences.AddByFilename"
8361: occurrence2 = doc.Occurrences.AddByFilename(filename1)
8362: stepName = "helpers.ClearInitialRelations"
8363: ClearInitialRelations(occurrence2)
8364: stepName = "occurrence2.PutTransform"
8365: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
8366: stepName = "doc.Relations3d.AddGround"
8367: ground3 = doc.Relations3d.AddGround(occurrence2)
8368: stepName = "helpers.Dependency"
8369: filename4 = Dependency("P01a")
8370: stepName = "doc.Occurrences.AddByFilename"
8371: occurrence5 = doc.Occurrences.AddByFilename(filename4)
8372: stepName = "helpers.ClearInitialRelations"
8373: ClearInitialRelations(occurrence5)
8374: stepName = "occurrence5.PutTransform"
8375: occurrence5.PutTransform(0.04, 0.0, 0.0, 0, 1.5707963267948966, 0)
8376: stepName = "helpers.CheckFree"
8377: CheckFree(occurrence5, "block2", "XYZ", "XYZ")
8378: stepName = "helpers.CheckPlacements"
8379: array135 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 40.0, 0.0, 0.0, 0.0, 0.0, 1.0, 0.0, 1.0, 0.0, -1.0, 0.0, 0.0, 1.0, 1.0})
8380: CheckPlacements(doc, array135)
8381: stepName = "helpers.CheckAssembly"
8382: CheckAssembly(doc, 2, 1, 0)
            Case "A12a"
8384: stepName = "helpers.SubAssemblyFile"
8385: filename1 = SubAssemblyFile(doc, "A12a/A12-sub", "A12-sub")
8386: stepName = "helpers.Dependency"
8387: filename2 = Dependency("P02a")
8388: stepName = "doc.Occurrences.AddByFilename"
8389: occurrence3 = doc.Occurrences.AddByFilename(filename2)
8390: stepName = "helpers.ClearInitialRelations"
8391: ClearInitialRelations(occurrence3)
8392: stepName = "occurrence3.PutTransform"
8393: occurrence3.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
8394: stepName = "doc.Relations3d.AddGround"
8395: ground4 = doc.Relations3d.AddGround(occurrence3)
8396: stepName = "doc.Occurrences.AddByFilename"
8397: occurrence5 = doc.Occurrences.AddByFilename(filename1)
8398: stepName = "helpers.ClearInitialRelations"
8399: ClearInitialRelations(occurrence5)
8400: stepName = "occurrence5.PutTransform"
8401: occurrence5.PutTransform(0.06, 0.0, 0.0, 0, 0, 0)
8402: stepName = "helpers.CheckFree"
8403: CheckFree(occurrence5, "sub", "XYZ", "XYZ")
8404: stepName = "helpers.CheckPlacements"
8405: array136 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0, 60.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 60.0, 0.0, 10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0})
8406: CheckPlacements(doc, array136)
8407: stepName = "helpers.CheckAssembly"
8408: CheckAssembly(doc, 2, 1, 0)
            Case "A12b"
8410: stepName = "helpers.SubAssemblyFile"
8411: filename1 = SubAssemblyFile(doc, "A12b/A12-sub", "A12-sub")
8412: stepName = "helpers.Dependency"
8413: filename2 = Dependency("P02a")
8414: stepName = "doc.Occurrences.AddByFilename"
8415: occurrence3 = doc.Occurrences.AddByFilename(filename2)
8416: stepName = "helpers.ClearInitialRelations"
8417: ClearInitialRelations(occurrence3)
8418: stepName = "occurrence3.PutTransform"
8419: occurrence3.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
8420: stepName = "doc.Relations3d.AddGround"
8421: ground4 = doc.Relations3d.AddGround(occurrence3)
8422: stepName = "doc.Occurrences.AddByFilename"
8423: occurrence5 = doc.Occurrences.AddByFilename(filename1)
8424: stepName = "helpers.ClearInitialRelations"
8425: ClearInitialRelations(occurrence5)
8426: stepName = "occurrence5.PutTransform"
8427: occurrence5.PutTransform(0.06, 0.0, 0.0, 0, 0, 0)
8428: stepName = "doc.Relations3d.AddGround"
8429: ground6 = doc.Relations3d.AddGround(occurrence5)
8430: stepName = "helpers.CheckPlacements"
8431: array137 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0, 60.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 60.0, 0.0, 10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0})
8432: CheckPlacements(doc, array137)
8433: stepName = "helpers.CheckAssembly"
8434: CheckAssembly(doc, 2, 2, 0)
            Case "A12c"
8436: stepName = "helpers.SubAssemblyFile"
8437: filename1 = SubAssemblyFile(doc, "A12c/A12-sub", "A12-sub")
8438: stepName = "helpers.Dependency"
8439: filename2 = Dependency("P02a")
8440: stepName = "doc.Occurrences.AddByFilename"
8441: occurrence3 = doc.Occurrences.AddByFilename(filename2)
8442: stepName = "helpers.ClearInitialRelations"
8443: ClearInitialRelations(occurrence3)
8444: stepName = "occurrence3.PutTransform"
8445: occurrence3.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
8446: stepName = "doc.Relations3d.AddGround"
8447: ground4 = doc.Relations3d.AddGround(occurrence3)
8448: stepName = "doc.Occurrences.AddByFilename"
8449: occurrence5 = doc.Occurrences.AddByFilename(filename1)
8450: stepName = "helpers.ClearInitialRelations"
8451: ClearInitialRelations(occurrence5)
8452: stepName = "occurrence5.PutTransform"
8453: occurrence5.PutTransform(0.06, 0.0, 0.0, 0, 0, 1.5707963267948966)
8454: stepName = "helpers.CheckFree"
8455: CheckFree(occurrence5, "sub", "XYZ", "XYZ")
8456: stepName = "helpers.CheckPlacements"
8457: array138 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0, 60.0, 0.0, 0.0, 0.0, -1.0, 0.0, 1.0, 0.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 60.0, 0.0, 10.0, 0.0, -1.0, 0.0, 1.0, 0.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0})
8458: CheckPlacements(doc, array138)
8459: stepName = "helpers.CheckAssembly"
8460: CheckAssembly(doc, 2, 1, 0)
            Case "A13a"
8462: stepName = "helpers.SubAssemblyFile"
8463: filename1 = SubAssemblyFile(doc, "A13a/A13-pair", "A13-pair")
8464: stepName = "helpers.SubAssemblyFile"
8465: filename2 = SubAssemblyFile(doc, "A13a/A13-mid", "A13-mid")
8466: stepName = "doc.Occurrences.AddByFilename"
8467: occurrence3 = doc.Occurrences.AddByFilename(filename2)
8468: stepName = "helpers.ClearInitialRelations"
8469: ClearInitialRelations(occurrence3)
8470: stepName = "occurrence3.PutTransform"
8471: occurrence3.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
8472: stepName = "doc.Relations3d.AddGround"
8473: ground4 = doc.Relations3d.AddGround(occurrence3)
8474: stepName = "helpers.CheckPlacements"
8475: array139 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 0.0, 0.0, 10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0})
8476: CheckPlacements(doc, array139)
8477: stepName = "helpers.CheckAssembly"
8478: CheckAssembly(doc, 1, 1, 0)
            Case "A13b"
8480: stepName = "helpers.SubAssemblyFile"
8481: filename1 = SubAssemblyFile(doc, "A13b/A13-pair", "A13-pair")
8482: stepName = "helpers.SubAssemblyFile"
8483: filename2 = SubAssemblyFile(doc, "A13b/A13-mid", "A13-mid")
8484: stepName = "doc.Occurrences.AddByFilename"
8485: occurrence3 = doc.Occurrences.AddByFilename(filename2)
8486: stepName = "helpers.ClearInitialRelations"
8487: ClearInitialRelations(occurrence3)
8488: stepName = "occurrence3.PutTransform"
8489: occurrence3.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
8490: stepName = "doc.Relations3d.AddGround"
8491: ground4 = doc.Relations3d.AddGround(occurrence3)
8492: stepName = "doc.Occurrences.AddByFilename"
8493: occurrence5 = doc.Occurrences.AddByFilename(filename2)
8494: stepName = "helpers.ClearInitialRelations"
8495: ClearInitialRelations(occurrence5)
8496: stepName = "occurrence5.PutTransform"
8497: occurrence5.PutTransform(0.08, 0.0, 0.0, 0, 0, 1.5707963267948966)
8498: stepName = "helpers.CheckFree"
8499: CheckFree(occurrence5, "mid2", "XYZ", "XYZ")
8500: stepName = "helpers.CheckPlacements"
8501: array140 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 0.0, 0.0, 10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0, 80.0, 0.0, 0.0, 0.0, -1.0, 0.0, 1.0, 0.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0, 80.0, 0.0, 0.0, 0.0, -1.0, 0.0, 1.0, 0.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 80.0, 0.0, 10.0, 0.0, -1.0, 0.0, 1.0, 0.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0})
8502: CheckPlacements(doc, array140)
8503: stepName = "helpers.CheckAssembly"
8504: CheckAssembly(doc, 2, 1, 0)
            Case "A14a"
8506: stepName = "helpers.Dependency"
8507: filename1 = Dependency("P01a")
8508: stepName = "doc.Occurrences.AddByFilename"
8509: occurrence2 = doc.Occurrences.AddByFilename(filename1)
8510: stepName = "helpers.ClearInitialRelations"
8511: ClearInitialRelations(occurrence2)
8512: stepName = "occurrence2.PutTransform"
8513: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
8514: stepName = "doc.Relations3d.AddGround"
8515: ground3 = doc.Relations3d.AddGround(occurrence2)
8516: stepName = "helpers.Dependency"
8517: filename4 = Dependency("P01a")
8518: stepName = "doc.Occurrences.AddByFilename"
8519: occurrence5 = doc.Occurrences.AddByFilename(filename4)
8520: stepName = "helpers.ClearInitialRelations"
8521: ClearInitialRelations(occurrence5)
8522: stepName = "occurrence5.PutTransform"
8523: occurrence5.PutTransform(0.0, 0.0, 0.01, 0, 0, 0)
8524: stepName = "occurrence5.OccurrenceDocument.Models.Item"
8525: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
8526: stepName = "helpers.FaceAt"
8527: face7 = FaceAt(componentmodel6, 0.0, 0.0, 0.0, 0, 0, -1)
8528: stepName = "doc.CreateReference"
8529: reference8 = doc.CreateReference(occurrence5, face7)
8530: stepName = "occurrence2.OccurrenceDocument.Models.Item"
8531: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
8532: stepName = "helpers.FaceAt"
8533: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.01, 0, 0, 1)
8534: stepName = "doc.CreateReference"
8535: reference11 = doc.CreateReference(occurrence2, face10)
8536: stepName = "doc.Relations3d.AddPlanar"
8537: array141 = TypedArray("Double", New Object() {0.0, 0.0, 0.0})
8538: array142 = TypedArray("Double", New Object() {0.0, 0.0, 0.01})
8539: relation12 = doc.Relations3d.AddPlanar(reference8, reference11, False, array141, array142)
8540: stepName = "relation12.FixedOffset"
8541: relation12.FixedOffset = True
8542: stepName = "relation12.Offset"
8543: relation12.Offset = 0.0
8544: stepName = "relation12.NormalsAligned"
8545: relation12.NormalsAligned = False
8546: stepName = "occurrence5.OccurrenceDocument.Models.Item"
8547: componentmodel13 = occurrence5.OccurrenceDocument.Models.Item(1)
8548: stepName = "helpers.FaceAt"
8549: face14 = FaceAt(componentmodel13, 0.01, 0.0, 0.005, 1, 0, 0)
8550: stepName = "doc.CreateReference"
8551: reference15 = doc.CreateReference(occurrence5, face14)
8552: stepName = "occurrence2.OccurrenceDocument.Models.Item"
8553: componentmodel16 = occurrence2.OccurrenceDocument.Models.Item(1)
8554: stepName = "helpers.FaceAt"
8555: face17 = FaceAt(componentmodel16, 0.01, 0.0, 0.005, 1, 0, 0)
8556: stepName = "doc.CreateReference"
8557: reference18 = doc.CreateReference(occurrence2, face17)
8558: stepName = "doc.Relations3d.AddPlanar"
8559: array143 = TypedArray("Double", New Object() {0.01, 0.0, 0.005})
8560: array144 = TypedArray("Double", New Object() {0.01, 0.0, 0.005})
8561: relation19 = doc.Relations3d.AddPlanar(reference15, reference18, True, array143, array144)
8562: stepName = "relation19.FixedOffset"
8563: relation19.FixedOffset = True
8564: stepName = "relation19.Offset"
8565: relation19.Offset = 0.0
8566: stepName = "relation19.NormalsAligned"
8567: relation19.NormalsAligned = True
8568: stepName = "occurrence5.OccurrenceDocument.Models.Item"
8569: componentmodel20 = occurrence5.OccurrenceDocument.Models.Item(1)
8570: stepName = "helpers.FaceAt"
8571: face21 = FaceAt(componentmodel20, 0.0, 0.015, 0.005, 0, 1, 0)
8572: stepName = "doc.CreateReference"
8573: reference22 = doc.CreateReference(occurrence5, face21)
8574: stepName = "occurrence2.OccurrenceDocument.Models.Item"
8575: componentmodel23 = occurrence2.OccurrenceDocument.Models.Item(1)
8576: stepName = "helpers.FaceAt"
8577: face24 = FaceAt(componentmodel23, 0.0, 0.015, 0.005, 0, 1, 0)
8578: stepName = "doc.CreateReference"
8579: reference25 = doc.CreateReference(occurrence2, face24)
8580: stepName = "doc.Relations3d.AddPlanar"
8581: array145 = TypedArray("Double", New Object() {0.0, 0.015, 0.005})
8582: array146 = TypedArray("Double", New Object() {0.0, 0.015, 0.005})
8583: relation26 = doc.Relations3d.AddPlanar(reference22, reference25, True, array145, array146)
8584: stepName = "relation26.FixedOffset"
8585: relation26.FixedOffset = True
8586: stepName = "relation26.Offset"
8587: relation26.Offset = 0.0
8588: stepName = "relation26.NormalsAligned"
8589: relation26.NormalsAligned = True
8590: stepName = "helpers.CheckJoint"
8591: CheckJoint(relation12, "planar", 0.0, 0.0, False)
8592: stepName = "helpers.CheckJoint"
8593: CheckJoint(relation19, "planar", 0.0, 0.0, True)
8594: stepName = "helpers.CheckJoint"
8595: CheckJoint(relation26, "planar", 0.0, 0.0, True)
8596: stepName = "helpers.CheckFree"
8597: CheckFree(occurrence5, "block2", "", "")
8598: stepName = "helpers.CheckPlacements"
8599: array147 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 0.0, 0.0, 10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0})
8600: CheckPlacements(doc, array147)
8601: stepName = "helpers.CheckAssembly"
8602: CheckAssembly(doc, 2, 4, 3)
            Case "A14b"
8604: stepName = "helpers.Dependency"
8605: filename1 = Dependency("P01a")
8606: stepName = "doc.Occurrences.AddByFilename"
8607: occurrence2 = doc.Occurrences.AddByFilename(filename1)
8608: stepName = "helpers.ClearInitialRelations"
8609: ClearInitialRelations(occurrence2)
8610: stepName = "occurrence2.PutTransform"
8611: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
8612: stepName = "doc.Relations3d.AddGround"
8613: ground3 = doc.Relations3d.AddGround(occurrence2)
8614: stepName = "helpers.Dependency"
8615: filename4 = Dependency("P01a")
8616: stepName = "doc.Occurrences.AddByFilename"
8617: occurrence5 = doc.Occurrences.AddByFilename(filename4)
8618: stepName = "helpers.ClearInitialRelations"
8619: ClearInitialRelations(occurrence5)
8620: stepName = "occurrence5.PutTransform"
8621: occurrence5.PutTransform(0.005, 0.0, 0.01, 0, 0, 0)
8622: stepName = "occurrence5.OccurrenceDocument.Models.Item"
8623: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
8624: stepName = "helpers.FaceAt"
8625: face7 = FaceAt(componentmodel6, 0.0, 0.0, 0.0, 0, 0, -1)
8626: stepName = "doc.CreateReference"
8627: reference8 = doc.CreateReference(occurrence5, face7)
8628: stepName = "occurrence2.OccurrenceDocument.Models.Item"
8629: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
8630: stepName = "helpers.FaceAt"
8631: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.01, 0, 0, 1)
8632: stepName = "doc.CreateReference"
8633: reference11 = doc.CreateReference(occurrence2, face10)
8634: stepName = "doc.Relations3d.AddPlanar"
8635: array148 = TypedArray("Double", New Object() {0.0, 0.0, 0.0})
8636: array149 = TypedArray("Double", New Object() {0.0, 0.0, 0.01})
8637: relation12 = doc.Relations3d.AddPlanar(reference8, reference11, False, array148, array149)
8638: stepName = "relation12.FixedOffset"
8639: relation12.FixedOffset = True
8640: stepName = "relation12.Offset"
8641: relation12.Offset = 0.0
8642: stepName = "relation12.NormalsAligned"
8643: relation12.NormalsAligned = False
8644: stepName = "occurrence5.OccurrenceDocument.Models.Item"
8645: componentmodel13 = occurrence5.OccurrenceDocument.Models.Item(1)
8646: stepName = "helpers.FaceAt"
8647: face14 = FaceAt(componentmodel13, 0.01, 0.0, 0.005, 1, 0, 0)
8648: stepName = "doc.CreateReference"
8649: reference15 = doc.CreateReference(occurrence5, face14)
8650: stepName = "occurrence2.OccurrenceDocument.Models.Item"
8651: componentmodel16 = occurrence2.OccurrenceDocument.Models.Item(1)
8652: stepName = "helpers.FaceAt"
8653: face17 = FaceAt(componentmodel16, 0.01, 0.0, 0.005, 1, 0, 0)
8654: stepName = "doc.CreateReference"
8655: reference18 = doc.CreateReference(occurrence2, face17)
8656: stepName = "doc.Relations3d.AddPlanar"
8657: array150 = TypedArray("Double", New Object() {0.01, 0.0, 0.005})
8658: array151 = TypedArray("Double", New Object() {0.01, 0.0, 0.005})
8659: relation19 = doc.Relations3d.AddPlanar(reference15, reference18, True, array150, array151)
8660: stepName = "relation19.FixedOffset"
8661: relation19.FixedOffset = True
8662: stepName = "relation19.Offset"
8663: relation19.Offset = -0.005
8664: stepName = "relation19.NormalsAligned"
8665: relation19.NormalsAligned = True
8666: stepName = "occurrence5.OccurrenceDocument.Models.Item"
8667: componentmodel20 = occurrence5.OccurrenceDocument.Models.Item(1)
8668: stepName = "helpers.FaceAt"
8669: face21 = FaceAt(componentmodel20, 0.0, 0.015, 0.005, 0, 1, 0)
8670: stepName = "doc.CreateReference"
8671: reference22 = doc.CreateReference(occurrence5, face21)
8672: stepName = "occurrence2.OccurrenceDocument.Models.Item"
8673: componentmodel23 = occurrence2.OccurrenceDocument.Models.Item(1)
8674: stepName = "helpers.FaceAt"
8675: face24 = FaceAt(componentmodel23, 0.0, 0.015, 0.005, 0, 1, 0)
8676: stepName = "doc.CreateReference"
8677: reference25 = doc.CreateReference(occurrence2, face24)
8678: stepName = "doc.Relations3d.AddPlanar"
8679: array152 = TypedArray("Double", New Object() {0.0, 0.015, 0.005})
8680: array153 = TypedArray("Double", New Object() {0.0, 0.015, 0.005})
8681: relation26 = doc.Relations3d.AddPlanar(reference22, reference25, True, array152, array153)
8682: stepName = "relation26.FixedOffset"
8683: relation26.FixedOffset = True
8684: stepName = "relation26.Offset"
8685: relation26.Offset = 0.0
8686: stepName = "relation26.NormalsAligned"
8687: relation26.NormalsAligned = True
8688: stepName = "helpers.CheckJoint"
8689: CheckJoint(relation12, "planar", 0.0, 0.0, False)
8690: stepName = "helpers.CheckJoint"
8691: CheckJoint(relation19, "planar", -0.005, 0.0, True)
8692: stepName = "helpers.CheckJoint"
8693: CheckJoint(relation26, "planar", 0.0, 0.0, True)
8694: stepName = "helpers.CheckFree"
8695: CheckFree(occurrence5, "block2", "", "")
8696: stepName = "helpers.CheckPlacements"
8697: array154 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 5.0, 0.0, 10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0})
8698: CheckPlacements(doc, array154)
8699: stepName = "helpers.CheckAssembly"
8700: CheckAssembly(doc, 2, 4, 3)
            Case "A14c"
8702: stepName = "helpers.Dependency"
8703: filename1 = Dependency("P01a")
8704: stepName = "doc.Occurrences.AddByFilename"
8705: occurrence2 = doc.Occurrences.AddByFilename(filename1)
8706: stepName = "helpers.ClearInitialRelations"
8707: ClearInitialRelations(occurrence2)
8708: stepName = "occurrence2.PutTransform"
8709: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
8710: stepName = "doc.Relations3d.AddGround"
8711: ground3 = doc.Relations3d.AddGround(occurrence2)
8712: stepName = "helpers.Dependency"
8713: filename4 = Dependency("P01a")
8714: stepName = "doc.Occurrences.AddByFilename"
8715: occurrence5 = doc.Occurrences.AddByFilename(filename4)
8716: stepName = "helpers.ClearInitialRelations"
8717: ClearInitialRelations(occurrence5)
8718: stepName = "occurrence5.PutTransform"
8719: occurrence5.PutTransform(0.0, 0.0, 0.01, 0, 0, 3.141592653589793)
8720: stepName = "occurrence5.OccurrenceDocument.Models.Item"
8721: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
8722: stepName = "helpers.FaceAt"
8723: face7 = FaceAt(componentmodel6, 0.0, 0.0, 0.0, 0, 0, -1)
8724: stepName = "doc.CreateReference"
8725: reference8 = doc.CreateReference(occurrence5, face7)
8726: stepName = "occurrence2.OccurrenceDocument.Models.Item"
8727: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
8728: stepName = "helpers.FaceAt"
8729: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.01, 0, 0, 1)
8730: stepName = "doc.CreateReference"
8731: reference11 = doc.CreateReference(occurrence2, face10)
8732: stepName = "doc.Relations3d.AddPlanar"
8733: array155 = TypedArray("Double", New Object() {0.0, 0.0, 0.0})
8734: array156 = TypedArray("Double", New Object() {0.0, 0.0, 0.01})
8735: relation12 = doc.Relations3d.AddPlanar(reference8, reference11, False, array155, array156)
8736: stepName = "relation12.FixedOffset"
8737: relation12.FixedOffset = True
8738: stepName = "relation12.Offset"
8739: relation12.Offset = 0.0
8740: stepName = "relation12.NormalsAligned"
8741: relation12.NormalsAligned = False
8742: stepName = "occurrence5.OccurrenceDocument.Models.Item"
8743: componentmodel13 = occurrence5.OccurrenceDocument.Models.Item(1)
8744: stepName = "helpers.FaceAt"
8745: face14 = FaceAt(componentmodel13, -0.01, 0.0, 0.005, -1, 0, 0)
8746: stepName = "doc.CreateReference"
8747: reference15 = doc.CreateReference(occurrence5, face14)
8748: stepName = "occurrence2.OccurrenceDocument.Models.Item"
8749: componentmodel16 = occurrence2.OccurrenceDocument.Models.Item(1)
8750: stepName = "helpers.FaceAt"
8751: face17 = FaceAt(componentmodel16, 0.01, 0.0, 0.005, 1, 0, 0)
8752: stepName = "doc.CreateReference"
8753: reference18 = doc.CreateReference(occurrence2, face17)
8754: stepName = "doc.Relations3d.AddPlanar"
8755: array157 = TypedArray("Double", New Object() {-0.01, 0.0, 0.005})
8756: array158 = TypedArray("Double", New Object() {0.01, 0.0, 0.005})
8757: relation19 = doc.Relations3d.AddPlanar(reference15, reference18, True, array157, array158)
8758: stepName = "relation19.FixedOffset"
8759: relation19.FixedOffset = True
8760: stepName = "relation19.Offset"
8761: relation19.Offset = 0.0
8762: stepName = "relation19.NormalsAligned"
8763: relation19.NormalsAligned = True
8764: stepName = "occurrence5.OccurrenceDocument.Models.Item"
8765: componentmodel20 = occurrence5.OccurrenceDocument.Models.Item(1)
8766: stepName = "helpers.FaceAt"
8767: face21 = FaceAt(componentmodel20, 0.0, -0.015, 0.005, 0, -1, 0)
8768: stepName = "doc.CreateReference"
8769: reference22 = doc.CreateReference(occurrence5, face21)
8770: stepName = "occurrence2.OccurrenceDocument.Models.Item"
8771: componentmodel23 = occurrence2.OccurrenceDocument.Models.Item(1)
8772: stepName = "helpers.FaceAt"
8773: face24 = FaceAt(componentmodel23, 0.0, 0.015, 0.005, 0, 1, 0)
8774: stepName = "doc.CreateReference"
8775: reference25 = doc.CreateReference(occurrence2, face24)
8776: stepName = "doc.Relations3d.AddPlanar"
8777: array159 = TypedArray("Double", New Object() {0.0, -0.015, 0.005})
8778: array160 = TypedArray("Double", New Object() {0.0, 0.015, 0.005})
8779: relation26 = doc.Relations3d.AddPlanar(reference22, reference25, True, array159, array160)
8780: stepName = "relation26.FixedOffset"
8781: relation26.FixedOffset = True
8782: stepName = "relation26.Offset"
8783: relation26.Offset = 0.0
8784: stepName = "relation26.NormalsAligned"
8785: relation26.NormalsAligned = True
8786: stepName = "helpers.CheckJoint"
8787: CheckJoint(relation12, "planar", 0.0, 0.0, False)
8788: stepName = "helpers.CheckJoint"
8789: CheckJoint(relation19, "planar", 0.0, 0.0, True)
8790: stepName = "helpers.CheckJoint"
8791: CheckJoint(relation26, "planar", 0.0, 0.0, True)
8792: stepName = "helpers.CheckFree"
8793: CheckFree(occurrence5, "block2", "", "")
8794: stepName = "helpers.CheckPlacements"
8795: array161 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 0.0, 0.0, 10.0, -1.0, 0.0, 0.0, 0.0, -1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0})
8796: CheckPlacements(doc, array161)
8797: stepName = "helpers.CheckAssembly"
8798: CheckAssembly(doc, 2, 4, 3)
            Case "A15a"
8800: stepName = "helpers.Dependency"
8801: filename1 = Dependency("P02a")
8802: stepName = "doc.Occurrences.AddByFilename"
8803: occurrence2 = doc.Occurrences.AddByFilename(filename1)
8804: stepName = "helpers.ClearInitialRelations"
8805: ClearInitialRelations(occurrence2)
8806: stepName = "occurrence2.PutTransform"
8807: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
8808: stepName = "doc.Relations3d.AddGround"
8809: ground3 = doc.Relations3d.AddGround(occurrence2)
8810: stepName = "helpers.Dependency"
8811: filename4 = Dependency("P01a")
8812: stepName = "doc.Occurrences.AddByFilename"
8813: occurrence5 = doc.Occurrences.AddByFilename(filename4)
8814: stepName = "helpers.ClearInitialRelations"
8815: ClearInitialRelations(occurrence5)
8816: stepName = "occurrence5.PutTransform"
8817: occurrence5.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
8818: stepName = "helpers.AxialZ"
8819: axial6 = AxialZ(doc, occurrence5, occurrence2, True)
8820: stepName = "occurrence5.OccurrenceDocument.Models.Item"
8821: componentmodel7 = occurrence5.OccurrenceDocument.Models.Item(1)
8822: stepName = "helpers.FaceAt"
8823: face8 = FaceAt(componentmodel7, 0.0, 0.0, 0.0, 0, 0, -1)
8824: stepName = "doc.CreateReference"
8825: reference9 = doc.CreateReference(occurrence5, face8)
8826: stepName = "occurrence2.OccurrenceDocument.Models.Item"
8827: componentmodel10 = occurrence2.OccurrenceDocument.Models.Item(1)
8828: stepName = "helpers.FaceAt"
8829: face11 = FaceAt(componentmodel10, 0.025, 0.0, 0.0, 0, 0, -1)
8830: stepName = "doc.CreateReference"
8831: reference12 = doc.CreateReference(occurrence2, face11)
8832: stepName = "doc.Relations3d.AddPlanar"
8833: array162 = TypedArray("Double", New Object() {0.0, 0.0, 0.0})
8834: array163 = TypedArray("Double", New Object() {0.025, 0.0, 0.0})
8835: relation13 = doc.Relations3d.AddPlanar(reference9, reference12, True, array162, array163)
8836: stepName = "relation13.FixedOffset"
8837: relation13.FixedOffset = True
8838: stepName = "relation13.Offset"
8839: relation13.Offset = 0.0
8840: stepName = "relation13.NormalsAligned"
8841: relation13.NormalsAligned = True
8842: stepName = "helpers.CardNote"
8843: CardNote("no limit stored: Solid Edge stores no rotation, cone or in-plane limit through its API")
8844: stepName = "occurrence5.PutTransform"
8845: occurrence5.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
8846: stepName = "helpers.CheckJoint"
8847: CheckJoint(axial6, "axial", 0.0, 0.0, False)
8848: stepName = "helpers.CheckJoint"
8849: CheckJoint(relation13, "planar", 0.0, 0.0, True)
8850: stepName = "helpers.CheckFree"
8851: CheckFree(occurrence5, "block", "Z", "")
8852: stepName = "helpers.CheckPlacements"
8853: array164 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0})
8854: CheckPlacements(doc, array164)
8855: stepName = "helpers.CheckAssembly"
8856: CheckAssembly(doc, 2, 3, 2)
            Case "A15b"
8858: stepName = "helpers.Dependency"
8859: filename1 = Dependency("P02a")
8860: stepName = "doc.Occurrences.AddByFilename"
8861: occurrence2 = doc.Occurrences.AddByFilename(filename1)
8862: stepName = "helpers.ClearInitialRelations"
8863: ClearInitialRelations(occurrence2)
8864: stepName = "occurrence2.PutTransform"
8865: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
8866: stepName = "doc.Relations3d.AddGround"
8867: ground3 = doc.Relations3d.AddGround(occurrence2)
8868: stepName = "helpers.Dependency"
8869: filename4 = Dependency("P01a")
8870: stepName = "doc.Occurrences.AddByFilename"
8871: occurrence5 = doc.Occurrences.AddByFilename(filename4)
8872: stepName = "helpers.ClearInitialRelations"
8873: ClearInitialRelations(occurrence5)
8874: stepName = "occurrence5.PutTransform"
8875: occurrence5.PutTransform(0.0, 0.0, 0.0, 0, 0, 0.5235987755982988)
8876: stepName = "helpers.AxialZ"
8877: axial6 = AxialZ(doc, occurrence5, occurrence2, True)
8878: stepName = "occurrence5.OccurrenceDocument.Models.Item"
8879: componentmodel7 = occurrence5.OccurrenceDocument.Models.Item(1)
8880: stepName = "helpers.FaceAt"
8881: face8 = FaceAt(componentmodel7, 0.0, 0.0, 0.0, 0, 0, -1)
8882: stepName = "doc.CreateReference"
8883: reference9 = doc.CreateReference(occurrence5, face8)
8884: stepName = "occurrence2.OccurrenceDocument.Models.Item"
8885: componentmodel10 = occurrence2.OccurrenceDocument.Models.Item(1)
8886: stepName = "helpers.FaceAt"
8887: face11 = FaceAt(componentmodel10, 0.025, 0.0, 0.0, 0, 0, -1)
8888: stepName = "doc.CreateReference"
8889: reference12 = doc.CreateReference(occurrence2, face11)
8890: stepName = "doc.Relations3d.AddPlanar"
8891: array165 = TypedArray("Double", New Object() {0.0, 0.0, 0.0})
8892: array166 = TypedArray("Double", New Object() {0.025, 0.0, 0.0})
8893: relation13 = doc.Relations3d.AddPlanar(reference9, reference12, True, array165, array166)
8894: stepName = "relation13.FixedOffset"
8895: relation13.FixedOffset = True
8896: stepName = "relation13.Offset"
8897: relation13.Offset = 0.0
8898: stepName = "relation13.NormalsAligned"
8899: relation13.NormalsAligned = True
8900: stepName = "helpers.CardNote"
8901: CardNote("no limit stored: Solid Edge stores no rotation, cone or in-plane limit through its API")
8902: stepName = "occurrence5.PutTransform"
8903: occurrence5.PutTransform(0.0, 0.0, 0.0, 0, 0, 0.5235987755982988)
8904: stepName = "helpers.CheckJoint"
8905: CheckJoint(axial6, "axial", 0.0, 0.0, False)
8906: stepName = "helpers.CheckJoint"
8907: CheckJoint(relation13, "planar", 0.0, 0.0, True)
8908: stepName = "helpers.CheckFree"
8909: CheckFree(occurrence5, "block", "Z", "")
8910: stepName = "helpers.CheckPlacements"
8911: array167 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0, 0.0, 0.0, 0.0, 0.866025, -0.5, 0.0, 0.5, 0.866025, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0})
8912: CheckPlacements(doc, array167)
8913: stepName = "helpers.CheckAssembly"
8914: CheckAssembly(doc, 2, 3, 2)
            Case "A15c"
8916: stepName = "helpers.Dependency"
8917: filename1 = Dependency("P02a")
8918: stepName = "doc.Occurrences.AddByFilename"
8919: occurrence2 = doc.Occurrences.AddByFilename(filename1)
8920: stepName = "helpers.ClearInitialRelations"
8921: ClearInitialRelations(occurrence2)
8922: stepName = "occurrence2.PutTransform"
8923: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
8924: stepName = "doc.Relations3d.AddGround"
8925: ground3 = doc.Relations3d.AddGround(occurrence2)
8926: stepName = "helpers.Dependency"
8927: filename4 = Dependency("P01a")
8928: stepName = "doc.Occurrences.AddByFilename"
8929: occurrence5 = doc.Occurrences.AddByFilename(filename4)
8930: stepName = "helpers.ClearInitialRelations"
8931: ClearInitialRelations(occurrence5)
8932: stepName = "occurrence5.PutTransform"
8933: occurrence5.PutTransform(0.0, 0.0, 0.0, 0, 0, 1.5707963267948966)
8934: stepName = "helpers.AxialZ"
8935: axial6 = AxialZ(doc, occurrence5, occurrence2, True)
8936: stepName = "occurrence5.OccurrenceDocument.Models.Item"
8937: componentmodel7 = occurrence5.OccurrenceDocument.Models.Item(1)
8938: stepName = "helpers.FaceAt"
8939: face8 = FaceAt(componentmodel7, 0.0, 0.0, 0.0, 0, 0, -1)
8940: stepName = "doc.CreateReference"
8941: reference9 = doc.CreateReference(occurrence5, face8)
8942: stepName = "occurrence2.OccurrenceDocument.Models.Item"
8943: componentmodel10 = occurrence2.OccurrenceDocument.Models.Item(1)
8944: stepName = "helpers.FaceAt"
8945: face11 = FaceAt(componentmodel10, 0.025, 0.0, 0.0, 0, 0, -1)
8946: stepName = "doc.CreateReference"
8947: reference12 = doc.CreateReference(occurrence2, face11)
8948: stepName = "doc.Relations3d.AddPlanar"
8949: array168 = TypedArray("Double", New Object() {0.0, 0.0, 0.0})
8950: array169 = TypedArray("Double", New Object() {0.025, 0.0, 0.0})
8951: relation13 = doc.Relations3d.AddPlanar(reference9, reference12, True, array168, array169)
8952: stepName = "relation13.FixedOffset"
8953: relation13.FixedOffset = True
8954: stepName = "relation13.Offset"
8955: relation13.Offset = 0.0
8956: stepName = "relation13.NormalsAligned"
8957: relation13.NormalsAligned = True
8958: stepName = "helpers.CardNote"
8959: CardNote("no limit stored: Solid Edge stores no rotation, cone or in-plane limit through its API")
8960: stepName = "occurrence5.PutTransform"
8961: occurrence5.PutTransform(0.0, 0.0, 0.0, 0, 0, 1.5707963267948966)
8962: stepName = "helpers.CheckJoint"
8963: CheckJoint(axial6, "axial", 0.0, 0.0, False)
8964: stepName = "helpers.CheckJoint"
8965: CheckJoint(relation13, "planar", 0.0, 0.0, True)
8966: stepName = "helpers.CheckFree"
8967: CheckFree(occurrence5, "block", "Z", "")
8968: stepName = "helpers.CheckPlacements"
8969: array170 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0, 0.0, 0.0, 0.0, 0.0, -1.0, 0.0, 1.0, 0.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0})
8970: CheckPlacements(doc, array170)
8971: stepName = "helpers.CheckAssembly"
8972: CheckAssembly(doc, 2, 3, 2)
            Case "A16a"
8974: stepName = "helpers.Dependency"
8975: filename1 = Dependency("P01a")
8976: stepName = "doc.Occurrences.AddByFilename"
8977: occurrence2 = doc.Occurrences.AddByFilename(filename1)
8978: stepName = "helpers.ClearInitialRelations"
8979: ClearInitialRelations(occurrence2)
8980: stepName = "occurrence2.PutTransform"
8981: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
8982: stepName = "doc.Relations3d.AddGround"
8983: ground3 = doc.Relations3d.AddGround(occurrence2)
8984: stepName = "helpers.Dependency"
8985: filename4 = Dependency("P01a")
8986: stepName = "doc.Occurrences.AddByFilename"
8987: occurrence5 = doc.Occurrences.AddByFilename(filename4)
8988: stepName = "helpers.ClearInitialRelations"
8989: ClearInitialRelations(occurrence5)
8990: stepName = "occurrence5.PutTransform"
8991: occurrence5.PutTransform(0.0, 0.0, 0.01, 0, 0, 0)
8992: stepName = "occurrence5.OccurrenceDocument.Models.Item"
8993: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
8994: stepName = "helpers.FaceAt"
8995: face7 = FaceAt(componentmodel6, 0.0, 0.0, 0.0, 0, 0, -1)
8996: stepName = "doc.CreateReference"
8997: reference8 = doc.CreateReference(occurrence5, face7)
8998: stepName = "occurrence2.OccurrenceDocument.Models.Item"
8999: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
9000: stepName = "helpers.FaceAt"
9001: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.01, 0, 0, 1)
9002: stepName = "doc.CreateReference"
9003: reference11 = doc.CreateReference(occurrence2, face10)
9004: stepName = "doc.Relations3d.AddPlanar"
9005: array171 = TypedArray("Double", New Object() {0.0, 0.0, 0.0})
9006: array172 = TypedArray("Double", New Object() {0.0, 0.0, 0.01})
9007: relation12 = doc.Relations3d.AddPlanar(reference8, reference11, False, array171, array172)
9008: stepName = "relation12.FixedOffset"
9009: relation12.FixedOffset = True
9010: stepName = "relation12.Offset"
9011: relation12.Offset = 0.0
9012: stepName = "relation12.NormalsAligned"
9013: relation12.NormalsAligned = False
9014: stepName = "helpers.PlaneAlign"
9015: relation13 = PlaneAlign(doc, occurrence5, "XZ", occurrence2, "XZ", True, 0.0, 0.0, 0.0, False)
9016: stepName = "helpers.PlaneAlign"
9017: relation14 = PlaneAlign(doc, occurrence5, "YZ", occurrence2, "YZ", True, 0.0, -0.02, 0.02, True)
9018: stepName = "occurrence5.PutTransform"
9019: occurrence5.PutTransform(0.0, 0.0, 0.01, 0, 0, 0)
9020: stepName = "helpers.CheckJoint"
9021: CheckJoint(relation12, "planar", 0.0, 0.0, False)
9022: stepName = "helpers.CheckJoint"
9023: CheckJoint(relation13, "planar", 0.0, 0.0, True)
9024: stepName = "helpers.CheckJoint"
9025: CheckJoint(relation14, "ranged", 0.0, 0.0, True)
9026: stepName = "helpers.CheckFree"
9027: CheckFree(occurrence5, "block2", "", "X")
9028: stepName = "helpers.CheckPlacements"
9029: array173 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 0.0, 0.0, 10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0})
9030: CheckPlacements(doc, array173)
9031: stepName = "helpers.CheckAssembly"
9032: CheckAssembly(doc, 2, 4, 3)
            Case "A16b"
9034: stepName = "helpers.Dependency"
9035: filename1 = Dependency("P01a")
9036: stepName = "doc.Occurrences.AddByFilename"
9037: occurrence2 = doc.Occurrences.AddByFilename(filename1)
9038: stepName = "helpers.ClearInitialRelations"
9039: ClearInitialRelations(occurrence2)
9040: stepName = "occurrence2.PutTransform"
9041: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
9042: stepName = "doc.Relations3d.AddGround"
9043: ground3 = doc.Relations3d.AddGround(occurrence2)
9044: stepName = "helpers.Dependency"
9045: filename4 = Dependency("P01a")
9046: stepName = "doc.Occurrences.AddByFilename"
9047: occurrence5 = doc.Occurrences.AddByFilename(filename4)
9048: stepName = "helpers.ClearInitialRelations"
9049: ClearInitialRelations(occurrence5)
9050: stepName = "occurrence5.PutTransform"
9051: occurrence5.PutTransform(0.02, 0.0, 0.01, 0, 0, 0)
9052: stepName = "occurrence5.OccurrenceDocument.Models.Item"
9053: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
9054: stepName = "helpers.FaceAt"
9055: face7 = FaceAt(componentmodel6, 0.0, 0.0, 0.0, 0, 0, -1)
9056: stepName = "doc.CreateReference"
9057: reference8 = doc.CreateReference(occurrence5, face7)
9058: stepName = "occurrence2.OccurrenceDocument.Models.Item"
9059: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
9060: stepName = "helpers.FaceAt"
9061: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.01, 0, 0, 1)
9062: stepName = "doc.CreateReference"
9063: reference11 = doc.CreateReference(occurrence2, face10)
9064: stepName = "doc.Relations3d.AddPlanar"
9065: array174 = TypedArray("Double", New Object() {0.0, 0.0, 0.0})
9066: array175 = TypedArray("Double", New Object() {0.0, 0.0, 0.01})
9067: relation12 = doc.Relations3d.AddPlanar(reference8, reference11, False, array174, array175)
9068: stepName = "relation12.FixedOffset"
9069: relation12.FixedOffset = True
9070: stepName = "relation12.Offset"
9071: relation12.Offset = 0.0
9072: stepName = "relation12.NormalsAligned"
9073: relation12.NormalsAligned = False
9074: stepName = "helpers.PlaneAlign"
9075: relation13 = PlaneAlign(doc, occurrence5, "XZ", occurrence2, "XZ", True, 0.0, 0.0, 0.0, False)
9076: stepName = "helpers.PlaneAlign"
9077: relation14 = PlaneAlign(doc, occurrence5, "YZ", occurrence2, "YZ", True, 0.02, -0.02, 0.02, True)
9078: stepName = "occurrence5.PutTransform"
9079: occurrence5.PutTransform(0.02, 0.0, 0.01, 0, 0, 0)
9080: stepName = "helpers.CheckJoint"
9081: CheckJoint(relation12, "planar", 0.0, 0.0, False)
9082: stepName = "helpers.CheckJoint"
9083: CheckJoint(relation13, "planar", 0.0, 0.0, True)
9084: stepName = "helpers.CheckJoint"
9085: CheckJoint(relation14, "ranged", 0.02, 0.0, True)
9086: stepName = "helpers.CheckFree"
9087: CheckFree(occurrence5, "block2", "", "X")
9088: stepName = "helpers.CheckPlacements"
9089: array176 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 20.0, 0.0, 10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0})
9090: CheckPlacements(doc, array176)
9091: stepName = "helpers.CheckAssembly"
9092: CheckAssembly(doc, 2, 4, 3)
            Case "A16c"
9094: stepName = "helpers.Dependency"
9095: filename1 = Dependency("P01a")
9096: stepName = "doc.Occurrences.AddByFilename"
9097: occurrence2 = doc.Occurrences.AddByFilename(filename1)
9098: stepName = "helpers.ClearInitialRelations"
9099: ClearInitialRelations(occurrence2)
9100: stepName = "occurrence2.PutTransform"
9101: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
9102: stepName = "doc.Relations3d.AddGround"
9103: ground3 = doc.Relations3d.AddGround(occurrence2)
9104: stepName = "helpers.Dependency"
9105: filename4 = Dependency("P01a")
9106: stepName = "doc.Occurrences.AddByFilename"
9107: occurrence5 = doc.Occurrences.AddByFilename(filename4)
9108: stepName = "helpers.ClearInitialRelations"
9109: ClearInitialRelations(occurrence5)
9110: stepName = "occurrence5.PutTransform"
9111: occurrence5.PutTransform(0.04, 0.0, 0.01, 0, 0, 0)
9112: stepName = "occurrence5.OccurrenceDocument.Models.Item"
9113: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
9114: stepName = "helpers.FaceAt"
9115: face7 = FaceAt(componentmodel6, 0.0, 0.0, 0.0, 0, 0, -1)
9116: stepName = "doc.CreateReference"
9117: reference8 = doc.CreateReference(occurrence5, face7)
9118: stepName = "occurrence2.OccurrenceDocument.Models.Item"
9119: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
9120: stepName = "helpers.FaceAt"
9121: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.01, 0, 0, 1)
9122: stepName = "doc.CreateReference"
9123: reference11 = doc.CreateReference(occurrence2, face10)
9124: stepName = "doc.Relations3d.AddPlanar"
9125: array177 = TypedArray("Double", New Object() {0.0, 0.0, 0.0})
9126: array178 = TypedArray("Double", New Object() {0.0, 0.0, 0.01})
9127: relation12 = doc.Relations3d.AddPlanar(reference8, reference11, False, array177, array178)
9128: stepName = "relation12.FixedOffset"
9129: relation12.FixedOffset = True
9130: stepName = "relation12.Offset"
9131: relation12.Offset = 0.0
9132: stepName = "relation12.NormalsAligned"
9133: relation12.NormalsAligned = False
9134: stepName = "helpers.PlaneAlign"
9135: relation13 = PlaneAlign(doc, occurrence5, "XZ", occurrence2, "XZ", True, 0.0, 0.0, 0.0, False)
9136: stepName = "helpers.PlaneAlign"
9137: relation14 = PlaneAlign(doc, occurrence5, "YZ", occurrence2, "YZ", True, 0.04, -0.04, 0.0, True)
9138: stepName = "occurrence5.PutTransform"
9139: occurrence5.PutTransform(0.04, 0.0, 0.01, 0, 0, 0)
9140: stepName = "helpers.CheckJoint"
9141: CheckJoint(relation12, "planar", 0.0, 0.0, False)
9142: stepName = "helpers.CheckJoint"
9143: CheckJoint(relation13, "planar", 0.0, 0.0, True)
9144: stepName = "helpers.CheckJoint"
9145: CheckJoint(relation14, "ranged", 0.04, 0.0, True)
9146: stepName = "helpers.CheckFree"
9147: CheckFree(occurrence5, "block2", "", "X")
9148: stepName = "helpers.CheckPlacements"
9149: array179 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 40.0, 0.0, 10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0})
9150: CheckPlacements(doc, array179)
9151: stepName = "helpers.CheckAssembly"
9152: CheckAssembly(doc, 2, 4, 3)
            Case "A17a"
9154: stepName = "helpers.Dependency"
9155: filename1 = Dependency("P02a")
9156: stepName = "doc.Occurrences.AddByFilename"
9157: occurrence2 = doc.Occurrences.AddByFilename(filename1)
9158: stepName = "helpers.ClearInitialRelations"
9159: ClearInitialRelations(occurrence2)
9160: stepName = "occurrence2.PutTransform"
9161: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
9162: stepName = "doc.Relations3d.AddGround"
9163: ground3 = doc.Relations3d.AddGround(occurrence2)
9164: stepName = "helpers.Dependency"
9165: filename4 = Dependency("P01a")
9166: stepName = "doc.Occurrences.AddByFilename"
9167: occurrence5 = doc.Occurrences.AddByFilename(filename4)
9168: stepName = "helpers.ClearInitialRelations"
9169: ClearInitialRelations(occurrence5)
9170: stepName = "occurrence5.PutTransform"
9171: occurrence5.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
9172: stepName = "helpers.AxialZ"
9173: axial6 = AxialZ(doc, occurrence5, occurrence2, True)
9174: stepName = "helpers.PlaneAlign"
9175: relation7 = PlaneAlign(doc, occurrence5, "XY", occurrence2, "XY", True, 0.0, -0.04, 0.0, True)
9176: stepName = "occurrence5.PutTransform"
9177: occurrence5.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
9178: stepName = "helpers.CheckJoint"
9179: CheckJoint(axial6, "axial", 0.0, 0.0, False)
9180: stepName = "helpers.CheckJoint"
9181: CheckJoint(relation7, "ranged", 0.0, 0.0, True)
9182: stepName = "helpers.CheckFree"
9183: CheckFree(occurrence5, "block", "Z", "Z")
9184: stepName = "helpers.CheckPlacements"
9185: array180 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0})
9186: CheckPlacements(doc, array180)
9187: stepName = "helpers.CheckAssembly"
9188: CheckAssembly(doc, 2, 3, 2)
            Case "A17b"
9190: stepName = "helpers.Dependency"
9191: filename1 = Dependency("P02a")
9192: stepName = "doc.Occurrences.AddByFilename"
9193: occurrence2 = doc.Occurrences.AddByFilename(filename1)
9194: stepName = "helpers.ClearInitialRelations"
9195: ClearInitialRelations(occurrence2)
9196: stepName = "occurrence2.PutTransform"
9197: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
9198: stepName = "doc.Relations3d.AddGround"
9199: ground3 = doc.Relations3d.AddGround(occurrence2)
9200: stepName = "helpers.Dependency"
9201: filename4 = Dependency("P01a")
9202: stepName = "doc.Occurrences.AddByFilename"
9203: occurrence5 = doc.Occurrences.AddByFilename(filename4)
9204: stepName = "helpers.ClearInitialRelations"
9205: ClearInitialRelations(occurrence5)
9206: stepName = "occurrence5.PutTransform"
9207: occurrence5.PutTransform(0.0, 0.0, 0.035, 0, 0, 0.7853981633974483)
9208: stepName = "helpers.AxialZ"
9209: axial6 = AxialZ(doc, occurrence5, occurrence2, True)
9210: stepName = "helpers.PlaneAlign"
9211: relation7 = PlaneAlign(doc, occurrence5, "XY", occurrence2, "XY", True, 0.035, -0.04, 0.0, True)
9212: stepName = "occurrence5.PutTransform"
9213: occurrence5.PutTransform(0.0, 0.0, 0.035, 0, 0, 0.7853981633974483)
9214: stepName = "helpers.CheckJoint"
9215: CheckJoint(axial6, "axial", 0.0, 0.0, False)
9216: stepName = "helpers.CheckJoint"
9217: CheckJoint(relation7, "ranged", 0.035, 0.0, True)
9218: stepName = "helpers.CheckFree"
9219: CheckFree(occurrence5, "block", "Z", "Z")
9220: stepName = "helpers.CheckPlacements"
9221: array181 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0, 0.0, 0.0, 35.0, 0.707107, -0.707107, 0.0, 0.707107, 0.707107, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0})
9222: CheckPlacements(doc, array181)
9223: stepName = "helpers.CheckAssembly"
9224: CheckAssembly(doc, 2, 3, 2)
            Case "A18a"
9226: stepName = "helpers.Dependency"
9227: filename1 = Dependency("P01a")
9228: stepName = "doc.Occurrences.AddByFilename"
9229: occurrence2 = doc.Occurrences.AddByFilename(filename1)
9230: stepName = "helpers.ClearInitialRelations"
9231: ClearInitialRelations(occurrence2)
9232: stepName = "occurrence2.PutTransform"
9233: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
9234: stepName = "doc.Relations3d.AddGround"
9235: ground3 = doc.Relations3d.AddGround(occurrence2)
9236: stepName = "helpers.Dependency"
9237: filename4 = Dependency("P01a")
9238: stepName = "doc.Occurrences.AddByFilename"
9239: occurrence5 = doc.Occurrences.AddByFilename(filename4)
9240: stepName = "helpers.ClearInitialRelations"
9241: ClearInitialRelations(occurrence5)
9242: stepName = "occurrence5.PutTransform"
9243: occurrence5.PutTransform(0.0, 0.0, 0.01, 0, 0, 0)
9244: stepName = "occurrence5.OccurrenceDocument.Models.Item"
9245: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
9246: stepName = "helpers.FaceAt"
9247: face7 = FaceAt(componentmodel6, 0.0, 0.0, 0.0, 0, 0, -1)
9248: stepName = "doc.CreateReference"
9249: reference8 = doc.CreateReference(occurrence5, face7)
9250: stepName = "occurrence2.OccurrenceDocument.Models.Item"
9251: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
9252: stepName = "helpers.FaceAt"
9253: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.01, 0, 0, 1)
9254: stepName = "doc.CreateReference"
9255: reference11 = doc.CreateReference(occurrence2, face10)
9256: stepName = "doc.Relations3d.AddPlanar"
9257: array182 = TypedArray("Double", New Object() {0.0, 0.0, 0.0})
9258: array183 = TypedArray("Double", New Object() {0.0, 0.0, 0.01})
9259: relation12 = doc.Relations3d.AddPlanar(reference8, reference11, False, array182, array183)
9260: stepName = "relation12.FixedOffset"
9261: relation12.FixedOffset = True
9262: stepName = "relation12.Offset"
9263: relation12.Offset = 0.0
9264: stepName = "relation12.NormalsAligned"
9265: relation12.NormalsAligned = False
9266: stepName = "helpers.CardNote"
9267: CardNote("no limit stored: Solid Edge stores no rotation, cone or in-plane limit through its API")
9268: stepName = "occurrence5.PutTransform"
9269: occurrence5.PutTransform(0.0, 0.0, 0.01, 0, 0, 0)
9270: stepName = "helpers.CheckJoint"
9271: CheckJoint(relation12, "planar", 0.0, 0.0, False)
9272: stepName = "helpers.CheckFree"
9273: CheckFree(occurrence5, "block2", "Z", "XY")
9274: stepName = "helpers.CheckPlacements"
9275: array184 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 0.0, 0.0, 10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0})
9276: CheckPlacements(doc, array184)
9277: stepName = "helpers.CheckAssembly"
9278: CheckAssembly(doc, 2, 2, 1)
            Case "A18b"
9280: stepName = "helpers.Dependency"
9281: filename1 = Dependency("P01a")
9282: stepName = "doc.Occurrences.AddByFilename"
9283: occurrence2 = doc.Occurrences.AddByFilename(filename1)
9284: stepName = "helpers.ClearInitialRelations"
9285: ClearInitialRelations(occurrence2)
9286: stepName = "occurrence2.PutTransform"
9287: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
9288: stepName = "doc.Relations3d.AddGround"
9289: ground3 = doc.Relations3d.AddGround(occurrence2)
9290: stepName = "helpers.Dependency"
9291: filename4 = Dependency("P01a")
9292: stepName = "doc.Occurrences.AddByFilename"
9293: occurrence5 = doc.Occurrences.AddByFilename(filename4)
9294: stepName = "helpers.ClearInitialRelations"
9295: ClearInitialRelations(occurrence5)
9296: stepName = "occurrence5.PutTransform"
9297: occurrence5.PutTransform(0.015, 0.005, 0.01, 0, 0, 0.5235987755982988)
9298: stepName = "occurrence5.OccurrenceDocument.Models.Item"
9299: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
9300: stepName = "helpers.FaceAt"
9301: face7 = FaceAt(componentmodel6, 0.0, 0.0, 0.0, 0, 0, -1)
9302: stepName = "doc.CreateReference"
9303: reference8 = doc.CreateReference(occurrence5, face7)
9304: stepName = "occurrence2.OccurrenceDocument.Models.Item"
9305: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
9306: stepName = "helpers.FaceAt"
9307: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.01, 0, 0, 1)
9308: stepName = "doc.CreateReference"
9309: reference11 = doc.CreateReference(occurrence2, face10)
9310: stepName = "doc.Relations3d.AddPlanar"
9311: array185 = TypedArray("Double", New Object() {0.0, 0.0, 0.0})
9312: array186 = TypedArray("Double", New Object() {0.0, 0.0, 0.01})
9313: relation12 = doc.Relations3d.AddPlanar(reference8, reference11, False, array185, array186)
9314: stepName = "relation12.FixedOffset"
9315: relation12.FixedOffset = True
9316: stepName = "relation12.Offset"
9317: relation12.Offset = 0.0
9318: stepName = "relation12.NormalsAligned"
9319: relation12.NormalsAligned = False
9320: stepName = "helpers.CardNote"
9321: CardNote("no limit stored: Solid Edge stores no rotation, cone or in-plane limit through its API")
9322: stepName = "occurrence5.PutTransform"
9323: occurrence5.PutTransform(0.015, 0.005, 0.01, 0, 0, 0.5235987755982988)
9324: stepName = "helpers.CheckJoint"
9325: CheckJoint(relation12, "planar", 0.0, 0.0, False)
9326: stepName = "helpers.CheckFree"
9327: CheckFree(occurrence5, "block2", "Z", "XY")
9328: stepName = "helpers.CheckPlacements"
9329: array187 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 15.0, 5.0, 10.0, 0.866025, -0.5, 0.0, 0.5, 0.866025, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0})
9330: CheckPlacements(doc, array187)
9331: stepName = "helpers.CheckAssembly"
9332: CheckAssembly(doc, 2, 2, 1)
            Case "A18c"
9334: stepName = "helpers.Dependency"
9335: filename1 = Dependency("P01a")
9336: stepName = "doc.Occurrences.AddByFilename"
9337: occurrence2 = doc.Occurrences.AddByFilename(filename1)
9338: stepName = "helpers.ClearInitialRelations"
9339: ClearInitialRelations(occurrence2)
9340: stepName = "occurrence2.PutTransform"
9341: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
9342: stepName = "doc.Relations3d.AddGround"
9343: ground3 = doc.Relations3d.AddGround(occurrence2)
9344: stepName = "helpers.Dependency"
9345: filename4 = Dependency("P01a")
9346: stepName = "doc.Occurrences.AddByFilename"
9347: occurrence5 = doc.Occurrences.AddByFilename(filename4)
9348: stepName = "helpers.ClearInitialRelations"
9349: ClearInitialRelations(occurrence5)
9350: stepName = "occurrence5.PutTransform"
9351: occurrence5.PutTransform(0.02, -0.02, 0.01, 0, 0, 1.5707963267948966)
9352: stepName = "occurrence5.OccurrenceDocument.Models.Item"
9353: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
9354: stepName = "helpers.FaceAt"
9355: face7 = FaceAt(componentmodel6, 0.0, 0.0, 0.0, 0, 0, -1)
9356: stepName = "doc.CreateReference"
9357: reference8 = doc.CreateReference(occurrence5, face7)
9358: stepName = "occurrence2.OccurrenceDocument.Models.Item"
9359: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
9360: stepName = "helpers.FaceAt"
9361: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.01, 0, 0, 1)
9362: stepName = "doc.CreateReference"
9363: reference11 = doc.CreateReference(occurrence2, face10)
9364: stepName = "doc.Relations3d.AddPlanar"
9365: array188 = TypedArray("Double", New Object() {0.0, 0.0, 0.0})
9366: array189 = TypedArray("Double", New Object() {0.0, 0.0, 0.01})
9367: relation12 = doc.Relations3d.AddPlanar(reference8, reference11, False, array188, array189)
9368: stepName = "relation12.FixedOffset"
9369: relation12.FixedOffset = True
9370: stepName = "relation12.Offset"
9371: relation12.Offset = 0.0
9372: stepName = "relation12.NormalsAligned"
9373: relation12.NormalsAligned = False
9374: stepName = "helpers.CardNote"
9375: CardNote("no limit stored: Solid Edge stores no rotation, cone or in-plane limit through its API")
9376: stepName = "occurrence5.PutTransform"
9377: occurrence5.PutTransform(0.02, -0.02, 0.01, 0, 0, 1.5707963267948966)
9378: stepName = "helpers.CheckJoint"
9379: CheckJoint(relation12, "planar", 0.0, 0.0, False)
9380: stepName = "helpers.CheckFree"
9381: CheckFree(occurrence5, "block2", "Z", "XY")
9382: stepName = "helpers.CheckPlacements"
9383: array190 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 20.0, -20.0, 10.0, 0.0, -1.0, 0.0, 1.0, 0.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0})
9384: CheckPlacements(doc, array190)
9385: stepName = "helpers.CheckAssembly"
9386: CheckAssembly(doc, 2, 2, 1)
            Case "A19a"
9388: stepName = "helpers.Dependency"
9389: filename1 = Dependency("P01a")
9390: stepName = "doc.Occurrences.AddByFilename"
9391: occurrence2 = doc.Occurrences.AddByFilename(filename1)
9392: stepName = "helpers.ClearInitialRelations"
9393: ClearInitialRelations(occurrence2)
9394: stepName = "occurrence2.PutTransform"
9395: occurrence2.PutTransform(0.0, 0.0, -0.01, 0, 0, 0)
9396: stepName = "doc.Relations3d.AddGround"
9397: ground3 = doc.Relations3d.AddGround(occurrence2)
9398: stepName = "helpers.Dependency"
9399: filename4 = Dependency("P16a")
9400: stepName = "doc.Occurrences.AddByFilename"
9401: occurrence5 = doc.Occurrences.AddByFilename(filename4)
9402: stepName = "helpers.ClearInitialRelations"
9403: ClearInitialRelations(occurrence5)
9404: stepName = "occurrence5.PutTransform"
9405: occurrence5.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
9406: stepName = "helpers.BallJoint"
9407: BallJoint(doc, occurrence5, occurrence2, 0.0025, 0.0, 0.0, 0.0, 0.0, 0.01)
9408: stepName = "occurrence5.PutTransform"
9409: occurrence5.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
9410: stepName = "helpers.CheckFree"
9411: CheckFree(occurrence5, "pin", "XYZ", "")
9412: stepName = "helpers.CheckPlacements"
9413: array191 = TypedArray("Double", New Object() {0.0, 0.0, -10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0})
9414: CheckPlacements(doc, array191)
9415: stepName = "helpers.CheckAssembly"
9416: CheckAssembly(doc, 2, 4, 3)
            Case "A19b"
9418: stepName = "helpers.Dependency"
9419: filename1 = Dependency("P01a")
9420: stepName = "doc.Occurrences.AddByFilename"
9421: occurrence2 = doc.Occurrences.AddByFilename(filename1)
9422: stepName = "helpers.ClearInitialRelations"
9423: ClearInitialRelations(occurrence2)
9424: stepName = "occurrence2.PutTransform"
9425: occurrence2.PutTransform(0.0, 0.0, -0.01, 0, 0, 0)
9426: stepName = "doc.Relations3d.AddGround"
9427: ground3 = doc.Relations3d.AddGround(occurrence2)
9428: stepName = "helpers.Dependency"
9429: filename4 = Dependency("P16a")
9430: stepName = "doc.Occurrences.AddByFilename"
9431: occurrence5 = doc.Occurrences.AddByFilename(filename4)
9432: stepName = "helpers.ClearInitialRelations"
9433: ClearInitialRelations(occurrence5)
9434: stepName = "occurrence5.PutTransform"
9435: occurrence5.PutTransform(0.0, 0.0, 0.0, 0.5235987755982988, 0, 0)
9436: stepName = "helpers.BallJoint"
9437: BallJoint(doc, occurrence5, occurrence2, 0.0025, 0.0, 0.0, 0.0, 0.0, 0.01)
9438: stepName = "occurrence5.PutTransform"
9439: occurrence5.PutTransform(0.0, 0.0, 0.0, 0.5235987755982988, 0, 0)
9440: stepName = "helpers.CheckFree"
9441: CheckFree(occurrence5, "pin", "XYZ", "")
9442: stepName = "helpers.CheckPlacements"
9443: array192 = TypedArray("Double", New Object() {0.0, 0.0, -10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 0.866025, -0.5, 0.0, 0.5, 0.866025, 1.0, 0.0})
9444: CheckPlacements(doc, array192)
9445: stepName = "helpers.CheckAssembly"
9446: CheckAssembly(doc, 2, 4, 3)
            Case "A19c"
9448: stepName = "helpers.Dependency"
9449: filename1 = Dependency("P01a")
9450: stepName = "doc.Occurrences.AddByFilename"
9451: occurrence2 = doc.Occurrences.AddByFilename(filename1)
9452: stepName = "helpers.ClearInitialRelations"
9453: ClearInitialRelations(occurrence2)
9454: stepName = "occurrence2.PutTransform"
9455: occurrence2.PutTransform(0.0, 0.0, -0.01, 0, 0, 0)
9456: stepName = "doc.Relations3d.AddGround"
9457: ground3 = doc.Relations3d.AddGround(occurrence2)
9458: stepName = "helpers.Dependency"
9459: filename4 = Dependency("P16a")
9460: stepName = "doc.Occurrences.AddByFilename"
9461: occurrence5 = doc.Occurrences.AddByFilename(filename4)
9462: stepName = "helpers.ClearInitialRelations"
9463: ClearInitialRelations(occurrence5)
9464: stepName = "occurrence5.PutTransform"
9465: occurrence5.PutTransform(0.0, 0.0, 0.0, 0, 0.7853981633974483, 0)
9466: stepName = "helpers.BallJoint"
9467: BallJoint(doc, occurrence5, occurrence2, 0.0025, 0.0, 0.0, 0.0, 0.0, 0.01)
9468: stepName = "helpers.CardNote"
9469: CardNote("no limit stored: Solid Edge stores no rotation, cone or in-plane limit through its API")
9470: stepName = "occurrence5.PutTransform"
9471: occurrence5.PutTransform(0.0, 0.0, 0.0, 0, 0.7853981633974483, 0)
9472: stepName = "helpers.CheckFree"
9473: CheckFree(occurrence5, "pin", "XYZ", "")
9474: stepName = "helpers.CheckPlacements"
9475: array193 = TypedArray("Double", New Object() {0.0, 0.0, -10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 0.0, 0.0, 0.0, 0.707107, 0.0, 0.707107, 0.0, 1.0, 0.0, -0.707107, 0.0, 0.707107, 1.0, 0.0})
9476: CheckPlacements(doc, array193)
9477: stepName = "helpers.CheckAssembly"
9478: CheckAssembly(doc, 2, 4, 3)
            Case "A20a"
9480: stepName = "helpers.Dependency"
9481: filename1 = Dependency("P04a")
9482: stepName = "doc.Occurrences.AddByFilename"
9483: occurrence2 = doc.Occurrences.AddByFilename(filename1)
9484: stepName = "helpers.ClearInitialRelations"
9485: ClearInitialRelations(occurrence2)
9486: stepName = "occurrence2.PutTransform"
9487: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
9488: stepName = "doc.Relations3d.AddGround"
9489: ground3 = doc.Relations3d.AddGround(occurrence2)
9490: stepName = "helpers.MirrorOccurrence"
9491: occurrence4 = MirrorOccurrence(doc, occurrence2, "X", 0.02)
9492: stepName = "helpers.CheckPlacements"
9493: array194 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 40.0, 0.0, 0.0, -1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0})
9494: CheckPlacements(doc, array194)
9495: stepName = "helpers.CheckAssembly"
9496: CheckAssembly(doc, 2, 1, 0)
            Case "A20b"
9498: stepName = "helpers.Dependency"
9499: filename1 = Dependency("P04a")
9500: stepName = "doc.Occurrences.AddByFilename"
9501: occurrence2 = doc.Occurrences.AddByFilename(filename1)
9502: stepName = "helpers.ClearInitialRelations"
9503: ClearInitialRelations(occurrence2)
9504: stepName = "occurrence2.PutTransform"
9505: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
9506: stepName = "doc.Relations3d.AddGround"
9507: ground3 = doc.Relations3d.AddGround(occurrence2)
9508: stepName = "helpers.MirrorOccurrence"
9509: occurrence4 = MirrorOccurrence(doc, occurrence2, "Y", 0.04)
9510: stepName = "helpers.CheckPlacements"
9511: array195 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 80.0, 0.0, 1.0, 0.0, 0.0, 0.0, -1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0})
9512: CheckPlacements(doc, array195)
9513: stepName = "helpers.CheckAssembly"
9514: CheckAssembly(doc, 2, 1, 0)
            Case "A20c"
9516: stepName = "helpers.Dependency"
9517: filename1 = Dependency("P04a")
9518: stepName = "doc.Occurrences.AddByFilename"
9519: occurrence2 = doc.Occurrences.AddByFilename(filename1)
9520: stepName = "helpers.ClearInitialRelations"
9521: ClearInitialRelations(occurrence2)
9522: stepName = "occurrence2.PutTransform"
9523: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
9524: stepName = "doc.Relations3d.AddGround"
9525: ground3 = doc.Relations3d.AddGround(occurrence2)
9526: stepName = "helpers.MirroredPartFile"
9527: filename4 = MirroredPartFile(doc, "P04a", "P04a-mirrored", "YZ")
9528: stepName = "doc.Occurrences.AddByFilename"
9529: occurrence5 = doc.Occurrences.AddByFilename(filename4)
9530: stepName = "helpers.ClearInitialRelations"
9531: ClearInitialRelations(occurrence5)
9532: stepName = "occurrence5.PutTransform"
9533: occurrence5.PutTransform(0.04, 0.0, 0.0, 0, 0, 0)
9534: stepName = "helpers.CheckPlacements"
9535: array196 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 40.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0})
9536: CheckPlacements(doc, array196)
9537: stepName = "helpers.CheckAssembly"
9538: CheckAssembly(doc, 2, 1, 0)
            Case "A21a"
9540: stepName = "helpers.SubAssemblyFile"
9541: filename1 = SubAssemblyFile(doc, "A21a/A21-pair", "A21-pair")
9542: stepName = "doc.Occurrences.AddByFilename"
9543: occurrence2 = doc.Occurrences.AddByFilename(filename1)
9544: stepName = "helpers.ClearInitialRelations"
9545: ClearInitialRelations(occurrence2)
9546: stepName = "occurrence2.PutTransform"
9547: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
9548: stepName = "doc.Relations3d.AddGround"
9549: ground3 = doc.Relations3d.AddGround(occurrence2)
9550: stepName = "helpers.PatternOccurrence"
9551: PatternOccurrence(doc, occurrence2, "linear", 3, 0.04, "X")
9552: stepName = "helpers.CheckPlacements"
9553: array197 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 0.0, 0.0, 10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0, 40.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 40.0, 0.0, 10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0, 80.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 80.0, 0.0, 10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0})
9554: CheckPlacements(doc, array197)
9555: stepName = "helpers.CheckAssembly"
9556: CheckAssembly(doc, -1, 1, 0)
            Case "A21b"
9558: stepName = "helpers.SubAssemblyFile"
9559: filename1 = SubAssemblyFile(doc, "A21b/A21-pair", "A21-pair")
9560: stepName = "doc.Occurrences.AddByFilename"
9561: occurrence2 = doc.Occurrences.AddByFilename(filename1)
9562: stepName = "helpers.ClearInitialRelations"
9563: ClearInitialRelations(occurrence2)
9564: stepName = "occurrence2.PutTransform"
9565: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
9566: stepName = "doc.Relations3d.AddGround"
9567: ground3 = doc.Relations3d.AddGround(occurrence2)
9568: stepName = "helpers.PatternOccurrence"
9569: PatternOccurrence(doc, occurrence2, "linear", 2, 0.025, "X")
9570: stepName = "helpers.CheckPlacements"
9571: array198 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 0.0, 0.0, 10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0, 25.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 25.0, 0.0, 10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0})
9572: CheckPlacements(doc, array198)
9573: stepName = "helpers.CheckAssembly"
9574: CheckAssembly(doc, -1, 1, 0)
            Case "A21c"
9576: stepName = "helpers.SubAssemblyFile"
9577: filename1 = SubAssemblyFile(doc, "A21c/A21-pair", "A21-pair")
9578: stepName = "doc.Occurrences.AddByFilename"
9579: occurrence2 = doc.Occurrences.AddByFilename(filename1)
9580: stepName = "helpers.ClearInitialRelations"
9581: ClearInitialRelations(occurrence2)
9582: stepName = "occurrence2.PutTransform"
9583: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
9584: stepName = "doc.Relations3d.AddGround"
9585: ground3 = doc.Relations3d.AddGround(occurrence2)
9586: stepName = "helpers.PatternOccurrence"
9587: PatternOccurrence(doc, occurrence2, "linear", 3, 0.04, "Y")
9588: stepName = "helpers.CheckPlacements"
9589: array199 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 0.0, 0.0, 10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0, 0.0, 40.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 0.0, 40.0, 10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0, 0.0, 80.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 0.0, 80.0, 10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0})
9590: CheckPlacements(doc, array199)
9591: stepName = "helpers.CheckAssembly"
9592: CheckAssembly(doc, -1, 1, 0)
            Case "A22a"
9594: stepName = "helpers.SubAssemblyFile"
9595: filename1 = SubAssemblyFile(doc, "A22a/A21-pair", "A21-pair")
9596: stepName = "doc.Occurrences.AddByFilename"
9597: occurrence2 = doc.Occurrences.AddByFilename(filename1)
9598: stepName = "helpers.ClearInitialRelations"
9599: ClearInitialRelations(occurrence2)
9600: stepName = "occurrence2.PutTransform"
9601: occurrence2.PutTransform(0.04, 0.0, 0.0, 0, 0, 0)
9602: stepName = "doc.Relations3d.AddGround"
9603: ground3 = doc.Relations3d.AddGround(occurrence2)
9604: stepName = "helpers.PatternOccurrence"
9605: PatternOccurrence(doc, occurrence2, "circular", 3, 2.0943951023931953, "Z")
9606: stepName = "helpers.CheckPlacements"
9607: array200 = TypedArray("Double", New Object() {40.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 40.0, 0.0, 10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0, -20.0, 34.641016, 0.0, -0.5, -0.866025, 0.0, 0.866025, -0.5, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, -20.0, 34.641016, 10.0, -0.5, -0.866025, 0.0, 0.866025, -0.5, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0, -20.0, -34.641016, 0.0, -0.5, 0.866025, 0.0, -0.866025, -0.5, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, -20.0, -34.641016, 10.0, -0.5, 0.866025, 0.0, -0.866025, -0.5, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0})
9608: CheckPlacements(doc, array200)
9609: stepName = "helpers.CheckAssembly"
9610: CheckAssembly(doc, -1, 1, 0)
            Case "A22b"
9612: stepName = "helpers.SubAssemblyFile"
9613: filename1 = SubAssemblyFile(doc, "A22b/A21-pair", "A21-pair")
9614: stepName = "doc.Occurrences.AddByFilename"
9615: occurrence2 = doc.Occurrences.AddByFilename(filename1)
9616: stepName = "helpers.ClearInitialRelations"
9617: ClearInitialRelations(occurrence2)
9618: stepName = "occurrence2.PutTransform"
9619: occurrence2.PutTransform(0.04, 0.0, 0.0, 0, 0, 0)
9620: stepName = "doc.Relations3d.AddGround"
9621: ground3 = doc.Relations3d.AddGround(occurrence2)
9622: stepName = "helpers.PatternOccurrence"
9623: PatternOccurrence(doc, occurrence2, "circular", 2, 3.141592653589793, "Z")
9624: stepName = "helpers.CheckPlacements"
9625: array201 = TypedArray("Double", New Object() {40.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 40.0, 0.0, 10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0, -40.0, 0.0, 0.0, -1.0, 0.0, 0.0, 0.0, -1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, -40.0, 0.0, 10.0, -1.0, 0.0, 0.0, 0.0, -1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0})
9626: CheckPlacements(doc, array201)
9627: stepName = "helpers.CheckAssembly"
9628: CheckAssembly(doc, -1, 1, 0)
            Case "A23a"
9630: stepName = "helpers.Dependency"
9631: filename1 = Dependency("P01a")
9632: stepName = "doc.Occurrences.AddByFilename"
9633: occurrence2 = doc.Occurrences.AddByFilename(filename1)
9634: stepName = "helpers.ClearInitialRelations"
9635: ClearInitialRelations(occurrence2)
9636: stepName = "occurrence2.PutTransform"
9637: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
9638: stepName = "doc.Relations3d.AddGround"
9639: ground3 = doc.Relations3d.AddGround(occurrence2)
9640: stepName = "helpers.Dependency"
9641: filename4 = Dependency("P16a")
9642: stepName = "doc.Occurrences.AddByFilename"
9643: occurrence5 = doc.Occurrences.AddByFilename(filename4)
9644: stepName = "helpers.ClearInitialRelations"
9645: ClearInitialRelations(occurrence5)
9646: stepName = "occurrence5.PutTransform"
9647: occurrence5.PutTransform(0.04, 0.0, 0.0, 0, 0, 0)
9648: stepName = "helpers.CardNote"
9649: CardNote("every part is already its own file link: placed from P01a.par and P16a.par")
9650: stepName = "helpers.CheckFree"
9651: CheckFree(occurrence5, "pin", "XYZ", "XYZ")
9652: stepName = "helpers.CheckPlacements"
9653: array202 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 40.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0})
9654: CheckPlacements(doc, array202)
9655: stepName = "helpers.CheckAssembly"
9656: CheckAssembly(doc, 2, 1, 0)
            Case "A23c"
9658: stepName = "helpers.Dependency"
9659: filename2 = Dependency("P01a")
9660: stepName = "helpers.CopyPartFile"
9661: filename1 = CopyPartFile(filename2, "A23c-P01a")
9662: stepName = "doc.Occurrences.AddByFilename"
9663: occurrence3 = doc.Occurrences.AddByFilename(filename1)
9664: stepName = "helpers.ClearInitialRelations"
9665: ClearInitialRelations(occurrence3)
9666: stepName = "occurrence3.PutTransform"
9667: occurrence3.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
9668: stepName = "doc.Relations3d.AddGround"
9669: ground4 = doc.Relations3d.AddGround(occurrence3)
9670: stepName = "helpers.Dependency"
9671: filename5 = Dependency("P16a")
9672: stepName = "doc.Occurrences.AddByFilename"
9673: occurrence6 = doc.Occurrences.AddByFilename(filename5)
9674: stepName = "helpers.ClearInitialRelations"
9675: ClearInitialRelations(occurrence6)
9676: stepName = "occurrence6.PutTransform"
9677: occurrence6.PutTransform(0.04, 0.0, 0.0, 0, 0, 0)
9678: stepName = "helpers.EditPartHeight"
9679: EditPartHeight(doc, occurrence3, 0.012)
9680: stepName = "helpers.CardNote"
9681: CardNote("every part is already its own file link: placed from P01a.par and P16a.par")
9682: stepName = "helpers.CheckFree"
9683: CheckFree(occurrence6, "pin", "XYZ", "XYZ")
9684: stepName = "helpers.CheckPlacements"
9685: array203 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 40.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0})
9686: CheckPlacements(doc, array203)
9687: stepName = "helpers.CheckAssembly"
9688: CheckAssembly(doc, 2, 1, 0)
            Case "A24a"
9690: stepName = "helpers.SubAssemblyFile"
9691: filename1 = SubAssemblyFile(doc, "A24a/A24-pair", "A24-pair")
9692: stepName = "doc.Occurrences.AddByFilename"
9693: occurrence2 = doc.Occurrences.AddByFilename(filename1)
9694: stepName = "helpers.ClearInitialRelations"
9695: ClearInitialRelations(occurrence2)
9696: stepName = "occurrence2.PutTransform"
9697: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
9698: stepName = "doc.Relations3d.AddGround"
9699: ground3 = doc.Relations3d.AddGround(occurrence2)
9700: stepName = "doc.Occurrences.AddByFilename"
9701: occurrence4 = doc.Occurrences.AddByFilename(filename1)
9702: stepName = "helpers.ClearInitialRelations"
9703: ClearInitialRelations(occurrence4)
9704: stepName = "occurrence4.PutTransform"
9705: occurrence4.PutTransform(0.05, 0.0, 0.0, 0, 0, 0)
9706: stepName = "doc.Relations3d.AddGround"
9707: ground5 = doc.Relations3d.AddGround(occurrence4)
9708: stepName = "helpers.SetFlexible"
9709: SetFlexible(doc, occurrence4)
9710: stepName = "helpers.MoveSubOccurrence"
9711: MoveSubOccurrence(occurrence4, 2, 0.006, 0.0, 0.0)
9712: stepName = "helpers.CheckPlacements"
9713: array204 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 0.0, 0.0, 10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0, 50.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 56.0, 0.0, 10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0})
9714: CheckPlacements(doc, array204)
9715: stepName = "helpers.CheckAssembly"
9716: CheckAssembly(doc, 2, 2, 0)
            Case "A24b"
9718: stepName = "helpers.SubAssemblyFile"
9719: filename1 = SubAssemblyFile(doc, "A24b/A24-pair", "A24-pair")
9720: stepName = "doc.Occurrences.AddByFilename"
9721: occurrence2 = doc.Occurrences.AddByFilename(filename1)
9722: stepName = "helpers.ClearInitialRelations"
9723: ClearInitialRelations(occurrence2)
9724: stepName = "occurrence2.PutTransform"
9725: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
9726: stepName = "doc.Relations3d.AddGround"
9727: ground3 = doc.Relations3d.AddGround(occurrence2)
9728: stepName = "doc.Occurrences.AddByFilename"
9729: occurrence4 = doc.Occurrences.AddByFilename(filename1)
9730: stepName = "helpers.ClearInitialRelations"
9731: ClearInitialRelations(occurrence4)
9732: stepName = "occurrence4.PutTransform"
9733: occurrence4.PutTransform(0.05, 0.0, 0.0, 0, 0, 0)
9734: stepName = "doc.Relations3d.AddGround"
9735: ground5 = doc.Relations3d.AddGround(occurrence4)
9736: stepName = "helpers.SetFlexible"
9737: SetFlexible(doc, occurrence2)
9738: stepName = "helpers.MoveSubOccurrence"
9739: MoveSubOccurrence(occurrence2, 2, -0.006, 0.0, 0.0)
9740: stepName = "helpers.SetFlexible"
9741: SetFlexible(doc, occurrence4)
9742: stepName = "helpers.MoveSubOccurrence"
9743: MoveSubOccurrence(occurrence4, 2, 0.006, 0.0, 0.0)
9744: stepName = "helpers.CheckPlacements"
9745: array205 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, -6.0, 0.0, 10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0, 50.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 56.0, 0.0, 10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0})
9746: CheckPlacements(doc, array205)
9747: stepName = "helpers.CheckAssembly"
9748: CheckAssembly(doc, 2, 2, 0)
            Case "A25a"
9750: stepName = "helpers.Dependency"
9751: filename1 = Dependency("P01a")
9752: stepName = "doc.Occurrences.AddByFilename"
9753: occurrence2 = doc.Occurrences.AddByFilename(filename1)
9754: stepName = "helpers.ClearInitialRelations"
9755: ClearInitialRelations(occurrence2)
9756: stepName = "occurrence2.PutTransform"
9757: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
9758: stepName = "doc.Relations3d.AddGround"
9759: ground3 = doc.Relations3d.AddGround(occurrence2)
9760: stepName = "helpers.Dependency"
9761: filename4 = Dependency("P16a")
9762: stepName = "doc.Occurrences.AddByFilename"
9763: occurrence5 = doc.Occurrences.AddByFilename(filename4)
9764: stepName = "helpers.ClearInitialRelations"
9765: ClearInitialRelations(occurrence5)
9766: stepName = "occurrence5.PutTransform"
9767: occurrence5.PutTransform(0.0, 0.0, 0.01, 0, 0, 0)
9768: stepName = "occurrence5.OccurrenceDocument.Models.Item"
9769: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
9770: stepName = "helpers.FaceAt"
9771: face7 = FaceAt(componentmodel6, 0.0, 0.0, 0.0, 0, 0, -1)
9772: stepName = "doc.CreateReference"
9773: reference8 = doc.CreateReference(occurrence5, face7)
9774: stepName = "occurrence2.OccurrenceDocument.Models.Item"
9775: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
9776: stepName = "helpers.FaceAt"
9777: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.01, 0, 0, 1)
9778: stepName = "doc.CreateReference"
9779: reference11 = doc.CreateReference(occurrence2, face10)
9780: stepName = "doc.Relations3d.AddPlanar"
9781: array206 = TypedArray("Double", New Object() {0.0, 0.0, 0.0})
9782: array207 = TypedArray("Double", New Object() {0.0, 0.0, 0.01})
9783: relation12 = doc.Relations3d.AddPlanar(reference8, reference11, False, array206, array207)
9784: stepName = "relation12.FixedOffset"
9785: relation12.FixedOffset = True
9786: stepName = "relation12.Offset"
9787: relation12.Offset = 0.0
9788: stepName = "relation12.NormalsAligned"
9789: relation12.NormalsAligned = False
9790: stepName = "helpers.Dependency"
9791: filename13 = Dependency("P02a")
9792: stepName = "doc.Occurrences.AddByFilename"
9793: occurrence14 = doc.Occurrences.AddByFilename(filename13)
9794: stepName = "helpers.ClearInitialRelations"
9795: ClearInitialRelations(occurrence14)
9796: stepName = "occurrence14.PutTransform"
9797: occurrence14.PutTransform(0.06, 0.0, 0.0, 0, 0, 0)
9798: stepName = "doc.Relations3d.AddGround"
9799: ground15 = doc.Relations3d.AddGround(occurrence14)
9800: stepName = "helpers.CheckJoint"
9801: CheckJoint(relation12, "planar", 0.0, 0.0, False)
9802: stepName = "helpers.CheckFree"
9803: CheckFree(occurrence5, "pin", "Z", "XY")
9804: stepName = "helpers.CheckPlacements"
9805: array208 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 0.0, 0.0, 10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0, 60.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0})
9806: CheckPlacements(doc, array208)
9807: stepName = "helpers.CheckAssembly"
9808: CheckAssembly(doc, 3, 3, 1)
            Case "A25b"
9810: stepName = "helpers.Dependency"
9811: filename1 = Dependency("P01a")
9812: stepName = "doc.Occurrences.AddByFilename"
9813: occurrence2 = doc.Occurrences.AddByFilename(filename1)
9814: stepName = "helpers.ClearInitialRelations"
9815: ClearInitialRelations(occurrence2)
9816: stepName = "occurrence2.PutTransform"
9817: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
9818: stepName = "doc.Relations3d.AddGround"
9819: ground3 = doc.Relations3d.AddGround(occurrence2)
9820: stepName = "helpers.Dependency"
9821: filename4 = Dependency("P16a")
9822: stepName = "doc.Occurrences.AddByFilename"
9823: occurrence5 = doc.Occurrences.AddByFilename(filename4)
9824: stepName = "helpers.ClearInitialRelations"
9825: ClearInitialRelations(occurrence5)
9826: stepName = "occurrence5.PutTransform"
9827: occurrence5.PutTransform(0.0, 0.0, 0.01, 0, 0, 0)
9828: stepName = "occurrence5.OccurrenceDocument.Models.Item"
9829: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
9830: stepName = "helpers.FaceAt"
9831: face7 = FaceAt(componentmodel6, 0.0, 0.0, 0.0, 0, 0, -1)
9832: stepName = "doc.CreateReference"
9833: reference8 = doc.CreateReference(occurrence5, face7)
9834: stepName = "occurrence2.OccurrenceDocument.Models.Item"
9835: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
9836: stepName = "helpers.FaceAt"
9837: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.01, 0, 0, 1)
9838: stepName = "doc.CreateReference"
9839: reference11 = doc.CreateReference(occurrence2, face10)
9840: stepName = "doc.Relations3d.AddPlanar"
9841: array209 = TypedArray("Double", New Object() {0.0, 0.0, 0.0})
9842: array210 = TypedArray("Double", New Object() {0.0, 0.0, 0.01})
9843: relation12 = doc.Relations3d.AddPlanar(reference8, reference11, False, array209, array210)
9844: stepName = "relation12.FixedOffset"
9845: relation12.FixedOffset = True
9846: stepName = "relation12.Offset"
9847: relation12.Offset = 0.0
9848: stepName = "relation12.NormalsAligned"
9849: relation12.NormalsAligned = False
9850: stepName = "helpers.Dependency"
9851: filename13 = Dependency("P02a")
9852: stepName = "doc.Occurrences.AddByFilename"
9853: occurrence14 = doc.Occurrences.AddByFilename(filename13)
9854: stepName = "helpers.ClearInitialRelations"
9855: ClearInitialRelations(occurrence14)
9856: stepName = "occurrence14.PutTransform"
9857: occurrence14.PutTransform(0.06, 0.0, 0.0, 0, 0, 0)
9858: stepName = "doc.Relations3d.AddGround"
9859: ground15 = doc.Relations3d.AddGround(occurrence14)
9860: stepName = "helpers.SuppressOccurrence"
9861: SuppressOccurrence(occurrence5, True)
9862: stepName = "helpers.CheckPlacements"
9863: array211 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 60.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0})
9864: CheckPlacements(doc, array211)
9865: stepName = "helpers.CheckAssembly"
9866: CheckAssembly(doc, 2, 3, 0)
            Case "A25c"
9868: stepName = "helpers.Dependency"
9869: filename1 = Dependency("P01a")
9870: stepName = "doc.Occurrences.AddByFilename"
9871: occurrence2 = doc.Occurrences.AddByFilename(filename1)
9872: stepName = "helpers.ClearInitialRelations"
9873: ClearInitialRelations(occurrence2)
9874: stepName = "occurrence2.PutTransform"
9875: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
9876: stepName = "doc.Relations3d.AddGround"
9877: ground3 = doc.Relations3d.AddGround(occurrence2)
9878: stepName = "helpers.Dependency"
9879: filename4 = Dependency("P16a")
9880: stepName = "doc.Occurrences.AddByFilename"
9881: occurrence5 = doc.Occurrences.AddByFilename(filename4)
9882: stepName = "helpers.ClearInitialRelations"
9883: ClearInitialRelations(occurrence5)
9884: stepName = "occurrence5.PutTransform"
9885: occurrence5.PutTransform(0.0, 0.0, 0.01, 0, 0, 0)
9886: stepName = "occurrence5.OccurrenceDocument.Models.Item"
9887: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
9888: stepName = "helpers.FaceAt"
9889: face7 = FaceAt(componentmodel6, 0.0, 0.0, 0.0, 0, 0, -1)
9890: stepName = "doc.CreateReference"
9891: reference8 = doc.CreateReference(occurrence5, face7)
9892: stepName = "occurrence2.OccurrenceDocument.Models.Item"
9893: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
9894: stepName = "helpers.FaceAt"
9895: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.01, 0, 0, 1)
9896: stepName = "doc.CreateReference"
9897: reference11 = doc.CreateReference(occurrence2, face10)
9898: stepName = "doc.Relations3d.AddPlanar"
9899: array212 = TypedArray("Double", New Object() {0.0, 0.0, 0.0})
9900: array213 = TypedArray("Double", New Object() {0.0, 0.0, 0.01})
9901: relation12 = doc.Relations3d.AddPlanar(reference8, reference11, False, array212, array213)
9902: stepName = "relation12.FixedOffset"
9903: relation12.FixedOffset = True
9904: stepName = "relation12.Offset"
9905: relation12.Offset = 0.0
9906: stepName = "relation12.NormalsAligned"
9907: relation12.NormalsAligned = False
9908: stepName = "helpers.Dependency"
9909: filename13 = Dependency("P02a")
9910: stepName = "doc.Occurrences.AddByFilename"
9911: occurrence14 = doc.Occurrences.AddByFilename(filename13)
9912: stepName = "helpers.ClearInitialRelations"
9913: ClearInitialRelations(occurrence14)
9914: stepName = "occurrence14.PutTransform"
9915: occurrence14.PutTransform(0.06, 0.0, 0.0, 0, 0, 0)
9916: stepName = "doc.Relations3d.AddGround"
9917: ground15 = doc.Relations3d.AddGround(occurrence14)
9918: stepName = "helpers.SuppressOccurrence"
9919: SuppressOccurrence(occurrence14, True)
9920: stepName = "helpers.CheckJoint"
9921: CheckJoint(relation12, "planar", 0.0, 0.0, False)
9922: stepName = "helpers.CheckFree"
9923: CheckFree(occurrence5, "pin", "Z", "XY")
9924: stepName = "helpers.CheckPlacements"
9925: array214 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 0.0, 0.0, 10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0})
9926: CheckPlacements(doc, array214)
9927: stepName = "helpers.CheckAssembly"
9928: CheckAssembly(doc, 2, 3, 1)
            Case "A25d"
9930: stepName = "helpers.Dependency"
9931: filename1 = Dependency("P01a")
9932: stepName = "doc.Occurrences.AddByFilename"
9933: occurrence2 = doc.Occurrences.AddByFilename(filename1)
9934: stepName = "helpers.ClearInitialRelations"
9935: ClearInitialRelations(occurrence2)
9936: stepName = "occurrence2.PutTransform"
9937: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
9938: stepName = "doc.Relations3d.AddGround"
9939: ground3 = doc.Relations3d.AddGround(occurrence2)
9940: stepName = "helpers.Dependency"
9941: filename4 = Dependency("P16a")
9942: stepName = "doc.Occurrences.AddByFilename"
9943: occurrence5 = doc.Occurrences.AddByFilename(filename4)
9944: stepName = "helpers.ClearInitialRelations"
9945: ClearInitialRelations(occurrence5)
9946: stepName = "occurrence5.PutTransform"
9947: occurrence5.PutTransform(0.0, 0.0, 0.01, 0, 0, 0)
9948: stepName = "occurrence5.OccurrenceDocument.Models.Item"
9949: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
9950: stepName = "helpers.FaceAt"
9951: face7 = FaceAt(componentmodel6, 0.0, 0.0, 0.0, 0, 0, -1)
9952: stepName = "doc.CreateReference"
9953: reference8 = doc.CreateReference(occurrence5, face7)
9954: stepName = "occurrence2.OccurrenceDocument.Models.Item"
9955: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
9956: stepName = "helpers.FaceAt"
9957: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.01, 0, 0, 1)
9958: stepName = "doc.CreateReference"
9959: reference11 = doc.CreateReference(occurrence2, face10)
9960: stepName = "doc.Relations3d.AddPlanar"
9961: array215 = TypedArray("Double", New Object() {0.0, 0.0, 0.0})
9962: array216 = TypedArray("Double", New Object() {0.0, 0.0, 0.01})
9963: relation12 = doc.Relations3d.AddPlanar(reference8, reference11, False, array215, array216)
9964: stepName = "relation12.FixedOffset"
9965: relation12.FixedOffset = True
9966: stepName = "relation12.Offset"
9967: relation12.Offset = 0.0
9968: stepName = "relation12.NormalsAligned"
9969: relation12.NormalsAligned = False
9970: stepName = "helpers.Dependency"
9971: filename13 = Dependency("P02a")
9972: stepName = "doc.Occurrences.AddByFilename"
9973: occurrence14 = doc.Occurrences.AddByFilename(filename13)
9974: stepName = "helpers.ClearInitialRelations"
9975: ClearInitialRelations(occurrence14)
9976: stepName = "occurrence14.PutTransform"
9977: occurrence14.PutTransform(0.06, 0.0, 0.0, 0, 0, 0)
9978: stepName = "doc.Relations3d.AddGround"
9979: ground15 = doc.Relations3d.AddGround(occurrence14)
9980: stepName = "helpers.SuppressRelation"
9981: SuppressRelation(relation12)
9982: stepName = "helpers.CheckFree"
9983: CheckFree(occurrence5, "pin", "XYZ", "XYZ")
9984: stepName = "helpers.CheckPlacements"
9985: array217 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 0.0, 0.0, 10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0, 60.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0})
9986: CheckPlacements(doc, array217)
9987: stepName = "helpers.CheckAssembly"
9988: CheckAssembly(doc, 3, 3, 0)
            Case "A26a"
9990: stepName = "helpers.FamilyPartFile"
9991: filename1 = FamilyPartFile(doc, "A26-block", 0.02, 0.03, 0.01, 0.002)
9992: stepName = "helpers.PlaceFamilyMember"
9993: occurrence2 = PlaceFamilyMember(doc, filename1, "Tall")
9994: stepName = "helpers.ClearInitialRelations"
9995: ClearInitialRelations(occurrence2)
9996: stepName = "occurrence2.PutTransform"
9997: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
9998: stepName = "doc.Relations3d.AddGround"
9999: ground3 = doc.Relations3d.AddGround(occurrence2)
10000: stepName = "helpers.Dependency"
10001: filename4 = Dependency("P16a")
10002: stepName = "doc.Occurrences.AddByFilename"
10003: occurrence5 = doc.Occurrences.AddByFilename(filename4)
10004: stepName = "helpers.ClearInitialRelations"
10005: ClearInitialRelations(occurrence5)
10006: stepName = "occurrence5.PutTransform"
10007: occurrence5.PutTransform(0.0, 0.0, 0.012, 0, 0, 0)
10008: stepName = "occurrence5.OccurrenceDocument.Models.Item"
10009: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
10010: stepName = "helpers.FaceAt"
10011: face7 = FaceAt(componentmodel6, 0.0, 0.0, 0.0, 0, 0, -1)
10012: stepName = "doc.CreateReference"
10013: reference8 = doc.CreateReference(occurrence5, face7)
10014: stepName = "occurrence2.OccurrenceDocument.Models.Item"
10015: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
10016: stepName = "helpers.FaceAt"
10017: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.012, 0, 0, 1)
10018: stepName = "doc.CreateReference"
10019: reference11 = doc.CreateReference(occurrence2, face10)
10020: stepName = "doc.Relations3d.AddPlanar"
10021: array218 = TypedArray("Double", New Object() {0.0, 0.0, 0.0})
10022: array219 = TypedArray("Double", New Object() {0.0, 0.0, 0.012})
10023: relation12 = doc.Relations3d.AddPlanar(reference8, reference11, False, array218, array219)
10024: stepName = "relation12.FixedOffset"
10025: relation12.FixedOffset = True
10026: stepName = "relation12.Offset"
10027: relation12.Offset = 0.0
10028: stepName = "relation12.NormalsAligned"
10029: relation12.NormalsAligned = False
10030: stepName = "helpers.CheckJoint"
10031: CheckJoint(relation12, "planar", 0.0, 0.0, False)
10032: stepName = "helpers.CheckFree"
10033: CheckFree(occurrence5, "pin", "Z", "XY")
10034: stepName = "helpers.CheckPlacements"
10035: array220 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 0.0, 0.0, 12.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0})
10036: CheckPlacements(doc, array220)
10037: stepName = "helpers.CheckAssembly"
10038: CheckAssembly(doc, 2, 2, 1)
            Case "A26b"
10040: stepName = "helpers.FamilyPartFile"
10041: filename1 = FamilyPartFile(doc, "A26-block", 0.02, 0.03, 0.01, 0.002)
10042: stepName = "helpers.PlaceFamilyMember"
10043: occurrence2 = PlaceFamilyMember(doc, filename1, "Default")
10044: stepName = "helpers.ClearInitialRelations"
10045: ClearInitialRelations(occurrence2)
10046: stepName = "occurrence2.PutTransform"
10047: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
10048: stepName = "doc.Relations3d.AddGround"
10049: ground3 = doc.Relations3d.AddGround(occurrence2)
10050: stepName = "helpers.Dependency"
10051: filename4 = Dependency("P16a")
10052: stepName = "doc.Occurrences.AddByFilename"
10053: occurrence5 = doc.Occurrences.AddByFilename(filename4)
10054: stepName = "helpers.ClearInitialRelations"
10055: ClearInitialRelations(occurrence5)
10056: stepName = "occurrence5.PutTransform"
10057: occurrence5.PutTransform(0.0, 0.0, 0.01, 0, 0, 0)
10058: stepName = "occurrence5.OccurrenceDocument.Models.Item"
10059: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
10060: stepName = "helpers.FaceAt"
10061: face7 = FaceAt(componentmodel6, 0.0, 0.0, 0.0, 0, 0, -1)
10062: stepName = "doc.CreateReference"
10063: reference8 = doc.CreateReference(occurrence5, face7)
10064: stepName = "occurrence2.OccurrenceDocument.Models.Item"
10065: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
10066: stepName = "helpers.FaceAt"
10067: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.01, 0, 0, 1)
10068: stepName = "doc.CreateReference"
10069: reference11 = doc.CreateReference(occurrence2, face10)
10070: stepName = "doc.Relations3d.AddPlanar"
10071: array221 = TypedArray("Double", New Object() {0.0, 0.0, 0.0})
10072: array222 = TypedArray("Double", New Object() {0.0, 0.0, 0.01})
10073: relation12 = doc.Relations3d.AddPlanar(reference8, reference11, False, array221, array222)
10074: stepName = "relation12.FixedOffset"
10075: relation12.FixedOffset = True
10076: stepName = "relation12.Offset"
10077: relation12.Offset = 0.0
10078: stepName = "relation12.NormalsAligned"
10079: relation12.NormalsAligned = False
10080: stepName = "helpers.CheckJoint"
10081: CheckJoint(relation12, "planar", 0.0, 0.0, False)
10082: stepName = "helpers.CheckFree"
10083: CheckFree(occurrence5, "pin", "Z", "XY")
10084: stepName = "helpers.CheckPlacements"
10085: array223 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 0.0, 0.0, 10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0})
10086: CheckPlacements(doc, array223)
10087: stepName = "helpers.CheckAssembly"
10088: CheckAssembly(doc, 2, 2, 1)
            Case "S08a"
10090: stepName = "helpers.BasePlane"
10091: plane1 = BasePlane(doc, "XZ")
10092: stepName = "doc.ProfileSets.Add"
10093: ps2 = doc.ProfileSets.Add()
10094: stepName = "ps2.Profiles.Add"
10095: profile3 = ps2.Profiles.Add(plane1)
10096: stepName = "profile3.Lines2d.AddBy2Points"
10097: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.05, 0.0, 0.0, 0), Coordinate(profile3, 0.05, 0.0, 0.0, 1))
10098: stepName = "profile3.Dimensions.Constraint"
10099: profile3.Dimensions.Constraint = False
10100: stepName = "profile3.Dimensions.AddLength"
10101: dimension5 = profile3.Dimensions.AddLength(line4)
10102: stepName = "profile3.Lines2d.AddBy2Points"
10103: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.05, 0.0, 0.0, 0), Coordinate(profile3, 0.05, 0.0, 0.0, 1), Coordinate(profile3, 0.05, 0.0, 0.03, 0), Coordinate(profile3, 0.05, 0.0, 0.03, 1))
10104: stepName = "profile3.Dimensions.Constraint"
10105: profile3.Dimensions.Constraint = False
10106: stepName = "profile3.Dimensions.AddLength"
10107: dimension7 = profile3.Dimensions.AddLength(line6)
10108: stepName = "profile3.Relations2d.AddKeypoint"
10109: profile3.Relations2d.AddKeypoint(line4, 1, line6, 0)
10110: stepName = "profile3.Relations2d.AddFix"
10111: profile3.Relations2d.AddFix(line4)
10112: stepName = "profile3.End"
10113: validation8 = profile3.[End](12)
10114: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
10115: stepName = "profile3.Visible"
10116: profile3.Visible = False
10117: stepName = "doc.SetGlobalParameter"
10118: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
10119: stepName = "doc.SetGlobalParameter"
10120: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
10121: stepName = "doc.SetGlobalParameter"
10122: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
10123: stepName = "helpers.BodyVolume"
10124: volume9 = BodyVolume(doc)
10125: stepName = "doc.Models.AddBaseContourFlange"
10126: model = InvokeTyped(doc.Models, "Models", "AddBaseContourFlange", New Object() {profile3, ApiConstant("FeaturePropertyConstants", "igLeft"), ApiConstant("FeaturePropertyConstants", "igFinite"), ApiConstant("FeaturePropertyConstants", "igLeft"), 0.04, 0.001, 0.44, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
10127: stepName = "helpers.CheckFeature"
10128: CheckFeature(doc, model, volume9, "add", "doc.Models.AddBaseContourFlange", True)
10129: stepName = "doc.Models.Item"
10130: model = doc.Models.Item(1)
10131: stepName = "helpers.CheckContourBase"
10132: CheckContourBase(doc, model, 0.05, 0.03, 0.04, 0.002, 0.001)
            Case "S08b"
10134: stepName = "helpers.BasePlane"
10135: plane1 = BasePlane(doc, "XZ")
10136: stepName = "doc.ProfileSets.Add"
10137: ps2 = doc.ProfileSets.Add()
10138: stepName = "ps2.Profiles.Add"
10139: profile3 = ps2.Profiles.Add(plane1)
10140: stepName = "profile3.Lines2d.AddBy2Points"
10141: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.05, 0.0, 0.0, 0), Coordinate(profile3, 0.05, 0.0, 0.0, 1))
10142: stepName = "profile3.Dimensions.Constraint"
10143: profile3.Dimensions.Constraint = False
10144: stepName = "profile3.Dimensions.AddLength"
10145: dimension5 = profile3.Dimensions.AddLength(line4)
10146: stepName = "profile3.Lines2d.AddBy2Points"
10147: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.05, 0.0, 0.0, 0), Coordinate(profile3, 0.05, 0.0, 0.0, 1), Coordinate(profile3, 0.05, 0.0, 0.03, 0), Coordinate(profile3, 0.05, 0.0, 0.03, 1))
10148: stepName = "profile3.Dimensions.Constraint"
10149: profile3.Dimensions.Constraint = False
10150: stepName = "profile3.Dimensions.AddLength"
10151: dimension7 = profile3.Dimensions.AddLength(line6)
10152: stepName = "profile3.Relations2d.AddKeypoint"
10153: profile3.Relations2d.AddKeypoint(line4, 1, line6, 0)
10154: stepName = "profile3.Relations2d.AddFix"
10155: profile3.Relations2d.AddFix(line4)
10156: stepName = "profile3.End"
10157: validation8 = profile3.[End](12)
10158: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
10159: stepName = "profile3.Visible"
10160: profile3.Visible = False
10161: stepName = "doc.SetGlobalParameter"
10162: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
10163: stepName = "doc.SetGlobalParameter"
10164: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
10165: stepName = "doc.SetGlobalParameter"
10166: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
10167: stepName = "helpers.BodyVolume"
10168: volume9 = BodyVolume(doc)
10169: stepName = "doc.Models.AddBaseContourFlange"
10170: model = InvokeTyped(doc.Models, "Models", "AddBaseContourFlange", New Object() {profile3, ApiConstant("FeaturePropertyConstants", "igLeft"), ApiConstant("FeaturePropertyConstants", "igFinite"), ApiConstant("FeaturePropertyConstants", "igLeft"), 0.05, 0.001, 0.44, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
10171: stepName = "helpers.CheckFeature"
10172: CheckFeature(doc, model, volume9, "add", "doc.Models.AddBaseContourFlange", True)
10173: stepName = "doc.Models.Item"
10174: model = doc.Models.Item(1)
10175: stepName = "helpers.CheckContourBase"
10176: CheckContourBase(doc, model, 0.05, 0.03, 0.05, 0.002, 0.001)
            Case "S11a"
10178: stepName = "helpers.BasePlane"
10179: plane1 = BasePlane(doc, "XY")
10180: stepName = "doc.ProfileSets.Add"
10181: ps2 = doc.ProfileSets.Add()
10182: stepName = "ps2.Profiles.Add"
10183: profile3 = ps2.Profiles.Add(plane1)
10184: stepName = "profile3.Lines2d.AddBy2Points"
10185: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
10186: stepName = "profile3.Lines2d.AddBy2Points"
10187: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
10188: stepName = "profile3.Lines2d.AddBy2Points"
10189: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
10190: stepName = "profile3.Lines2d.AddBy2Points"
10191: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
10192: stepName = "profile3.Relations2d.AddKeypoint"
10193: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
10194: stepName = "profile3.Relations2d.AddKeypoint"
10195: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
10196: stepName = "profile3.Relations2d.AddKeypoint"
10197: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
10198: stepName = "profile3.Relations2d.AddKeypoint"
10199: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
10200: stepName = "profile3.Relations2d.AddFix"
10201: profile3.Relations2d.AddFix(line4)
10202: stepName = "profile3.Relations2d.AddFix"
10203: profile3.Relations2d.AddFix(line6)
10204: stepName = "profile3.Dimensions.Constraint"
10205: profile3.Dimensions.Constraint = False
10206: stepName = "profile3.Dimensions.AddLength"
10207: dimension8 = profile3.Dimensions.AddLength(line4)
10208: stepName = "profile3.Dimensions.AddLength"
10209: dimension9 = profile3.Dimensions.AddLength(line5)
10210: stepName = "profile3.End"
10211: validation10 = profile3.[End](12)
10212: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
10213: stepName = "profile3.Visible"
10214: profile3.Visible = False
10215: stepName = "doc.SetGlobalParameter"
10216: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
10217: stepName = "doc.SetGlobalParameter"
10218: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
10219: stepName = "doc.SetGlobalParameter"
10220: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
10221: stepName = "helpers.BodyVolume"
10222: volume11 = BodyVolume(doc)
10223: stepName = "doc.Models.AddBaseTab"
10224: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
10225: stepName = "helpers.CheckFeature"
10226: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
10227: stepName = "helpers.EdgeAt"
10228: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
10229: stepName = "helpers.FlangeDiagnostic"
10230: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
10231: stepName = "helpers.BodyVolume"
10232: volume15 = BodyVolume(doc)
10233: stepName = "model.MultiEdgeFlanges.Add"
10234: array224 = TypedArray("Object", New Object() {edge12})
10235: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array224, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
10236: stepName = "helpers.CheckFeature"
10237: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
10238: stepName = "helpers.FaceAt"
10239: face17 = FaceAt(model, 0.05, 0.03, 0.002, 0, 0, 1)
10240: stepName = "helpers.BendFace"
10241: bend18 = BendFace(model)
10242: stepName = "helpers.BodyVolume"
10243: volume19 = BodyVolume(doc)
10244: stepName = "model.Unbends.Add"
10245: unbend16 = InvokeTyped(model.Unbends, "Unbends", "Add", New Object() {face17, bend18})
10246: stepName = "helpers.CheckFeature"
10247: CheckFeature(doc, unbend16, volume19, "change", "model.Unbends.Add", False)
            Case "S11b"
10249: stepName = "helpers.BasePlane"
10250: plane1 = BasePlane(doc, "XY")
10251: stepName = "doc.ProfileSets.Add"
10252: ps2 = doc.ProfileSets.Add()
10253: stepName = "ps2.Profiles.Add"
10254: profile3 = ps2.Profiles.Add(plane1)
10255: stepName = "profile3.Lines2d.AddBy2Points"
10256: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
10257: stepName = "profile3.Lines2d.AddBy2Points"
10258: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
10259: stepName = "profile3.Lines2d.AddBy2Points"
10260: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
10261: stepName = "profile3.Lines2d.AddBy2Points"
10262: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
10263: stepName = "profile3.Relations2d.AddKeypoint"
10264: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
10265: stepName = "profile3.Relations2d.AddKeypoint"
10266: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
10267: stepName = "profile3.Relations2d.AddKeypoint"
10268: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
10269: stepName = "profile3.Relations2d.AddKeypoint"
10270: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
10271: stepName = "profile3.Relations2d.AddFix"
10272: profile3.Relations2d.AddFix(line4)
10273: stepName = "profile3.Relations2d.AddFix"
10274: profile3.Relations2d.AddFix(line6)
10275: stepName = "profile3.Dimensions.Constraint"
10276: profile3.Dimensions.Constraint = False
10277: stepName = "profile3.Dimensions.AddLength"
10278: dimension8 = profile3.Dimensions.AddLength(line4)
10279: stepName = "profile3.Dimensions.AddLength"
10280: dimension9 = profile3.Dimensions.AddLength(line5)
10281: stepName = "profile3.End"
10282: validation10 = profile3.[End](12)
10283: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
10284: stepName = "profile3.Visible"
10285: profile3.Visible = False
10286: stepName = "doc.SetGlobalParameter"
10287: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
10288: stepName = "doc.SetGlobalParameter"
10289: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
10290: stepName = "doc.SetGlobalParameter"
10291: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
10292: stepName = "helpers.BodyVolume"
10293: volume11 = BodyVolume(doc)
10294: stepName = "doc.Models.AddBaseTab"
10295: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
10296: stepName = "helpers.CheckFeature"
10297: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
10298: stepName = "helpers.EdgeAt"
10299: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
10300: stepName = "helpers.FlangeDiagnostic"
10301: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
10302: stepName = "helpers.BodyVolume"
10303: volume15 = BodyVolume(doc)
10304: stepName = "model.MultiEdgeFlanges.Add"
10305: array225 = TypedArray("Object", New Object() {edge12})
10306: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array225, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
10307: stepName = "helpers.CheckFeature"
10308: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
10309: stepName = "helpers.FaceAt"
10310: face17 = FaceAt(model, 0.05, 0.03, 0.002, 0, 0, 1)
10311: stepName = "helpers.BendFace"
10312: bend18 = BendFace(model)
10313: stepName = "helpers.BodyVolume"
10314: volume19 = BodyVolume(doc)
10315: stepName = "model.Unbends.Add"
10316: unbend16 = InvokeTyped(model.Unbends, "Unbends", "Add", New Object() {face17, bend18})
10317: stepName = "helpers.CheckFeature"
10318: CheckFeature(doc, unbend16, volume19, "change", "model.Unbends.Add", False)
10319: stepName = "helpers.FlatBendFace"
10320: bend21 = FlatBendFace(model, 0.002)
10321: stepName = "helpers.BodyVolume"
10322: volume22 = BodyVolume(doc)
10323: stepName = "model.Rebends.Add"
10324: rebend20 = InvokeTyped(model.Rebends, "Rebends", "Add", New Object() {bend21})
10325: stepName = "helpers.CheckFeature"
10326: CheckFeature(doc, rebend20, volume22, "change", "model.Rebends.Add", False)
            Case "S12a"
10328: stepName = "helpers.BasePlane"
10329: plane1 = BasePlane(doc, "XY")
10330: stepName = "doc.ProfileSets.Add"
10331: ps2 = doc.ProfileSets.Add()
10332: stepName = "ps2.Profiles.Add"
10333: profile3 = ps2.Profiles.Add(plane1)
10334: stepName = "profile3.Lines2d.AddBy2Points"
10335: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
10336: stepName = "profile3.Lines2d.AddBy2Points"
10337: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
10338: stepName = "profile3.Lines2d.AddBy2Points"
10339: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
10340: stepName = "profile3.Lines2d.AddBy2Points"
10341: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
10342: stepName = "profile3.Relations2d.AddKeypoint"
10343: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
10344: stepName = "profile3.Relations2d.AddKeypoint"
10345: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
10346: stepName = "profile3.Relations2d.AddKeypoint"
10347: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
10348: stepName = "profile3.Relations2d.AddKeypoint"
10349: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
10350: stepName = "profile3.Relations2d.AddFix"
10351: profile3.Relations2d.AddFix(line4)
10352: stepName = "profile3.Relations2d.AddFix"
10353: profile3.Relations2d.AddFix(line6)
10354: stepName = "profile3.Dimensions.Constraint"
10355: profile3.Dimensions.Constraint = False
10356: stepName = "profile3.Dimensions.AddLength"
10357: dimension8 = profile3.Dimensions.AddLength(line4)
10358: stepName = "profile3.Dimensions.AddLength"
10359: dimension9 = profile3.Dimensions.AddLength(line5)
10360: stepName = "profile3.End"
10361: validation10 = profile3.[End](12)
10362: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
10363: stepName = "profile3.Visible"
10364: profile3.Visible = False
10365: stepName = "doc.SetGlobalParameter"
10366: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
10367: stepName = "doc.SetGlobalParameter"
10368: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
10369: stepName = "doc.SetGlobalParameter"
10370: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
10371: stepName = "helpers.BodyVolume"
10372: volume11 = BodyVolume(doc)
10373: stepName = "doc.Models.AddBaseTab"
10374: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
10375: stepName = "helpers.CheckFeature"
10376: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
10377: stepName = "helpers.EdgeAt"
10378: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
10379: stepName = "helpers.FlangeDiagnostic"
10380: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
10381: stepName = "helpers.BodyVolume"
10382: volume15 = BodyVolume(doc)
10383: stepName = "model.MultiEdgeFlanges.Add"
10384: array226 = TypedArray("Object", New Object() {edge12})
10385: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array226, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
10386: stepName = "helpers.CheckFeature"
10387: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
10388: stepName = "helpers.FaceAt"
10389: face17 = FaceAt(model, 0.05, 0.03, 0.002, 0, 0, 1)
10390: stepName = "helpers.BendFace"
10391: bend18 = BendFace(model)
10392: stepName = "helpers.BodyVolume"
10393: volume19 = BodyVolume(doc)
10394: stepName = "model.Unbends.Add"
10395: unbend16 = InvokeTyped(model.Unbends, "Unbends", "Add", New Object() {face17, bend18})
10396: stepName = "helpers.CheckFeature"
10397: CheckFeature(doc, unbend16, volume19, "change", "model.Unbends.Add", False)
10398: stepName = "helpers.FaceAt"
10399: face20 = FaceAt(model, 0.05, 0.055, 0.002, 0, 0, 1)
10400: stepName = "doc.RefPlanes.AddParallelByDistance"
10401: plane21 = doc.RefPlanes.AddParallelByDistance(face20, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
10402: stepName = "doc.ProfileSets.Add"
10403: ps22 = doc.ProfileSets.Add()
10404: stepName = "ps22.Profiles.Add"
10405: profile23 = ps22.Profiles.Add(plane21)
10406: stepName = "profile23.Lines2d.AddBy2Points"
10407: line24 = profile23.Lines2d.AddBy2Points(Coordinate(profile23, 0.04, 0.05, 0.002, 0), Coordinate(profile23, 0.04, 0.05, 0.002, 1), Coordinate(profile23, 0.06, 0.05, 0.002, 0), Coordinate(profile23, 0.06, 0.05, 0.002, 1))
10408: stepName = "profile23.Lines2d.AddBy2Points"
10409: line25 = profile23.Lines2d.AddBy2Points(Coordinate(profile23, 0.06, 0.05, 0.002, 0), Coordinate(profile23, 0.06, 0.05, 0.002, 1), Coordinate(profile23, 0.06, 0.066, 0.002, 0), Coordinate(profile23, 0.06, 0.066, 0.002, 1))
10410: stepName = "profile23.Lines2d.AddBy2Points"
10411: line26 = profile23.Lines2d.AddBy2Points(Coordinate(profile23, 0.06, 0.066, 0.002, 0), Coordinate(profile23, 0.06, 0.066, 0.002, 1), Coordinate(profile23, 0.04, 0.066, 0.002, 0), Coordinate(profile23, 0.04, 0.066, 0.002, 1))
10412: stepName = "profile23.Lines2d.AddBy2Points"
10413: line27 = profile23.Lines2d.AddBy2Points(Coordinate(profile23, 0.04, 0.066, 0.002, 0), Coordinate(profile23, 0.04, 0.066, 0.002, 1), Coordinate(profile23, 0.04, 0.05, 0.002, 0), Coordinate(profile23, 0.04, 0.05, 0.002, 1))
10414: stepName = "profile23.Relations2d.AddKeypoint"
10415: profile23.Relations2d.AddKeypoint(line24, 1, line25, 0)
10416: stepName = "profile23.Relations2d.AddKeypoint"
10417: profile23.Relations2d.AddKeypoint(line25, 1, line26, 0)
10418: stepName = "profile23.Relations2d.AddKeypoint"
10419: profile23.Relations2d.AddKeypoint(line26, 1, line27, 0)
10420: stepName = "profile23.Relations2d.AddKeypoint"
10421: profile23.Relations2d.AddKeypoint(line27, 1, line24, 0)
10422: stepName = "profile23.Relations2d.AddFix"
10423: profile23.Relations2d.AddFix(line24)
10424: stepName = "profile23.Relations2d.AddFix"
10425: profile23.Relations2d.AddFix(line26)
10426: stepName = "profile23.Dimensions.Constraint"
10427: profile23.Dimensions.Constraint = False
10428: stepName = "profile23.Dimensions.AddLength"
10429: dimension28 = profile23.Dimensions.AddLength(line24)
10430: stepName = "profile23.Dimensions.AddLength"
10431: dimension29 = profile23.Dimensions.AddLength(line25)
10432: stepName = "profile23.End"
10433: validation30 = profile23.[End](12)
10434: If CInt(validation30) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation30))
10435: stepName = "profile23.Visible"
10436: profile23.Visible = False
10437: stepName = "helpers.BodyVolume"
10438: volume32 = BodyVolume(doc)
10439: stepName = "model.ExtrudedCutouts.AddThroughAll"
10440: feature31 = model.ExtrudedCutouts.AddThroughAll(profile23, 1, PlaneSide(plane21, 2, 1))
10441: stepName = "helpers.CheckFeature"
10442: CheckFeature(doc, feature31, volume32, "change", "model.ExtrudedCutouts.AddThroughAll", False)
10443: stepName = "helpers.FlatBendFace"
10444: bend34 = FlatBendFace(model, 0.002)
10445: stepName = "helpers.BodyVolume"
10446: volume35 = BodyVolume(doc)
10447: stepName = "model.Rebends.Add"
10448: rebend33 = InvokeTyped(model.Rebends, "Rebends", "Add", New Object() {bend34})
10449: stepName = "helpers.CheckFeature"
10450: CheckFeature(doc, rebend33, volume35, "change", "model.Rebends.Add", False)
            Case "S14a"
10452: stepName = "helpers.BasePlane"
10453: plane1 = BasePlane(doc, "XY")
10454: stepName = "doc.ProfileSets.Add"
10455: ps2 = doc.ProfileSets.Add()
10456: stepName = "ps2.Profiles.Add"
10457: profile3 = ps2.Profiles.Add(plane1)
10458: stepName = "profile3.Lines2d.AddBy2Points"
10459: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
10460: stepName = "profile3.Lines2d.AddBy2Points"
10461: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
10462: stepName = "profile3.Lines2d.AddBy2Points"
10463: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
10464: stepName = "profile3.Lines2d.AddBy2Points"
10465: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
10466: stepName = "profile3.Relations2d.AddKeypoint"
10467: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
10468: stepName = "profile3.Relations2d.AddKeypoint"
10469: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
10470: stepName = "profile3.Relations2d.AddKeypoint"
10471: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
10472: stepName = "profile3.Relations2d.AddKeypoint"
10473: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
10474: stepName = "profile3.Relations2d.AddFix"
10475: profile3.Relations2d.AddFix(line4)
10476: stepName = "profile3.Relations2d.AddFix"
10477: profile3.Relations2d.AddFix(line6)
10478: stepName = "profile3.Dimensions.Constraint"
10479: profile3.Dimensions.Constraint = False
10480: stepName = "profile3.Dimensions.AddLength"
10481: dimension8 = profile3.Dimensions.AddLength(line4)
10482: stepName = "profile3.Dimensions.AddLength"
10483: dimension9 = profile3.Dimensions.AddLength(line5)
10484: stepName = "profile3.End"
10485: validation10 = profile3.[End](12)
10486: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
10487: stepName = "profile3.Visible"
10488: profile3.Visible = False
10489: stepName = "doc.SetGlobalParameter"
10490: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
10491: stepName = "doc.SetGlobalParameter"
10492: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
10493: stepName = "doc.SetGlobalParameter"
10494: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
10495: stepName = "helpers.BodyVolume"
10496: volume11 = BodyVolume(doc)
10497: stepName = "doc.Models.AddBaseTab"
10498: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
10499: stepName = "helpers.CheckFeature"
10500: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
10501: stepName = "helpers.EdgeAt"
10502: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
10503: stepName = "helpers.FlangeDiagnostic"
10504: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
10505: stepName = "helpers.BodyVolume"
10506: volume15 = BodyVolume(doc)
10507: stepName = "model.MultiEdgeFlanges.Add"
10508: array227 = TypedArray("Object", New Object() {edge12})
10509: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array227, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
10510: stepName = "helpers.CheckFeature"
10511: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
10512: stepName = "helpers.BasePlane"
10513: plane16 = BasePlane(doc, "XZ")
10514: stepName = "doc.RefPlanes.AddParallelByDistance"
10515: plane17 = doc.RefPlanes.AddParallelByDistance(plane16, 0.03, PlaneSide(plane16, 1, 2))
10516: stepName = "helpers.BasePlane"
10517: plane18 = BasePlane(doc, "XZ")
10518: stepName = "doc.RefPlanes.AddParallelByDistance"
10519: plane19 = doc.RefPlanes.AddParallelByDistance(plane18, 0.03, PlaneSide(plane18, 1, 2))
10520: stepName = "helpers.BodyVolume"
10521: volume21 = BodyVolume(doc)
10522: stepName = "model.MirrorCopies.Add"
10523: array228 = TypedArray("MultiEdgeFlange", New Object() {flange14})
10524: mirror20 = model.MirrorCopies.Add(plane19, 1, array228)
10525: stepName = "helpers.CheckFeature"
10526: CheckFeature(doc, mirror20, volume21, "change", "model.MirrorCopies.Add", False)
            Case "S15a"
10528: stepName = "helpers.BasePlane"
10529: plane1 = BasePlane(doc, "XY")
10530: stepName = "doc.ProfileSets.Add"
10531: ps2 = doc.ProfileSets.Add()
10532: stepName = "ps2.Profiles.Add"
10533: profile3 = ps2.Profiles.Add(plane1)
10534: stepName = "profile3.Lines2d.AddBy2Points"
10535: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
10536: stepName = "profile3.Lines2d.AddBy2Points"
10537: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
10538: stepName = "profile3.Lines2d.AddBy2Points"
10539: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
10540: stepName = "profile3.Lines2d.AddBy2Points"
10541: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
10542: stepName = "profile3.Relations2d.AddKeypoint"
10543: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
10544: stepName = "profile3.Relations2d.AddKeypoint"
10545: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
10546: stepName = "profile3.Relations2d.AddKeypoint"
10547: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
10548: stepName = "profile3.Relations2d.AddKeypoint"
10549: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
10550: stepName = "profile3.Relations2d.AddFix"
10551: profile3.Relations2d.AddFix(line4)
10552: stepName = "profile3.Relations2d.AddFix"
10553: profile3.Relations2d.AddFix(line6)
10554: stepName = "profile3.Dimensions.Constraint"
10555: profile3.Dimensions.Constraint = False
10556: stepName = "profile3.Dimensions.AddLength"
10557: dimension8 = profile3.Dimensions.AddLength(line4)
10558: stepName = "profile3.Dimensions.AddLength"
10559: dimension9 = profile3.Dimensions.AddLength(line5)
10560: stepName = "profile3.End"
10561: validation10 = profile3.[End](12)
10562: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
10563: stepName = "profile3.Visible"
10564: profile3.Visible = False
10565: stepName = "doc.SetGlobalParameter"
10566: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
10567: stepName = "doc.SetGlobalParameter"
10568: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
10569: stepName = "doc.SetGlobalParameter"
10570: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
10571: stepName = "helpers.BodyVolume"
10572: volume11 = BodyVolume(doc)
10573: stepName = "doc.Models.AddBaseTab"
10574: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
10575: stepName = "helpers.CheckFeature"
10576: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
10577: stepName = "helpers.EdgeAt"
10578: edge12 = EdgeAt(model, 0.1, 0.06, 0.001, 2)
10579: stepName = "helpers.EdgeAt"
10580: edge13 = EdgeAt(model, 0.0, 0.06, 0.001, 2)
10581: stepName = "helpers.BodyVolume"
10582: volume15 = BodyVolume(doc)
10583: stepName = "model.Rounds.Add"
10584: array229 = TypedArray("Edge", New Object() {edge12, edge13})
10585: array230 = TypedArray("Double", New Object() {0.003, 0.003})
10586: round14 = model.Rounds.Add(2, array229, array230)
10587: stepName = "helpers.CheckFeature"
10588: CheckFeature(doc, round14, volume15, "change", "model.Rounds.Add", False)
            Case "S15b"
10590: stepName = "helpers.BasePlane"
10591: plane1 = BasePlane(doc, "XY")
10592: stepName = "doc.ProfileSets.Add"
10593: ps2 = doc.ProfileSets.Add()
10594: stepName = "ps2.Profiles.Add"
10595: profile3 = ps2.Profiles.Add(plane1)
10596: stepName = "profile3.Lines2d.AddBy2Points"
10597: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
10598: stepName = "profile3.Lines2d.AddBy2Points"
10599: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
10600: stepName = "profile3.Lines2d.AddBy2Points"
10601: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
10602: stepName = "profile3.Lines2d.AddBy2Points"
10603: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
10604: stepName = "profile3.Relations2d.AddKeypoint"
10605: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
10606: stepName = "profile3.Relations2d.AddKeypoint"
10607: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
10608: stepName = "profile3.Relations2d.AddKeypoint"
10609: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
10610: stepName = "profile3.Relations2d.AddKeypoint"
10611: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
10612: stepName = "profile3.Relations2d.AddFix"
10613: profile3.Relations2d.AddFix(line4)
10614: stepName = "profile3.Relations2d.AddFix"
10615: profile3.Relations2d.AddFix(line6)
10616: stepName = "profile3.Dimensions.Constraint"
10617: profile3.Dimensions.Constraint = False
10618: stepName = "profile3.Dimensions.AddLength"
10619: dimension8 = profile3.Dimensions.AddLength(line4)
10620: stepName = "profile3.Dimensions.AddLength"
10621: dimension9 = profile3.Dimensions.AddLength(line5)
10622: stepName = "profile3.End"
10623: validation10 = profile3.[End](12)
10624: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
10625: stepName = "profile3.Visible"
10626: profile3.Visible = False
10627: stepName = "doc.SetGlobalParameter"
10628: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
10629: stepName = "doc.SetGlobalParameter"
10630: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
10631: stepName = "doc.SetGlobalParameter"
10632: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
10633: stepName = "helpers.BodyVolume"
10634: volume11 = BodyVolume(doc)
10635: stepName = "doc.Models.AddBaseTab"
10636: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
10637: stepName = "helpers.CheckFeature"
10638: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
10639: stepName = "helpers.EdgeAt"
10640: edge12 = EdgeAt(model, 0.1, 0.06, 0.001, 2)
10641: stepName = "helpers.EdgeAt"
10642: edge13 = EdgeAt(model, 0.0, 0.06, 0.001, 2)
10643: stepName = "helpers.BodyVolume"
10644: volume15 = BodyVolume(doc)
10645: stepName = "model.Rounds.Add"
10646: array231 = TypedArray("Edge", New Object() {edge12, edge13})
10647: array232 = TypedArray("Double", New Object() {0.003, 0.003})
10648: round14 = model.Rounds.Add(2, array231, array232)
10649: stepName = "helpers.CheckFeature"
10650: CheckFeature(doc, round14, volume15, "change", "model.Rounds.Add", False)
10651: stepName = "helpers.FaceAt"
10652: face16 = FaceAt(model, 0.05, 0.03, 0.002, 0, 0, 1)
10653: stepName = "doc.RefPlanes.AddParallelByDistance"
10654: plane17 = doc.RefPlanes.AddParallelByDistance(face16, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
10655: stepName = "doc.ProfileSets.Add"
10656: ps18 = doc.ProfileSets.Add()
10657: stepName = "ps18.Profiles.Add"
10658: profile19 = ps18.Profiles.Add(plane17)
10659: stepName = "profile19.Lines2d.AddBy2Points"
10660: line20 = profile19.Lines2d.AddBy2Points(Coordinate(profile19, -0.005, 0.05, 0.002, 0), Coordinate(profile19, -0.005, 0.05, 0.002, 1), Coordinate(profile19, 0.01, 0.05, 0.002, 0), Coordinate(profile19, 0.01, 0.05, 0.002, 1))
10661: stepName = "profile19.Lines2d.AddBy2Points"
10662: line21 = profile19.Lines2d.AddBy2Points(Coordinate(profile19, 0.01, 0.05, 0.002, 0), Coordinate(profile19, 0.01, 0.05, 0.002, 1), Coordinate(profile19, 0.01, 0.065, 0.002, 0), Coordinate(profile19, 0.01, 0.065, 0.002, 1))
10663: stepName = "profile19.Lines2d.AddBy2Points"
10664: line22 = profile19.Lines2d.AddBy2Points(Coordinate(profile19, 0.01, 0.065, 0.002, 0), Coordinate(profile19, 0.01, 0.065, 0.002, 1), Coordinate(profile19, -0.005, 0.065, 0.002, 0), Coordinate(profile19, -0.005, 0.065, 0.002, 1))
10665: stepName = "profile19.Lines2d.AddBy2Points"
10666: line23 = profile19.Lines2d.AddBy2Points(Coordinate(profile19, -0.005, 0.065, 0.002, 0), Coordinate(profile19, -0.005, 0.065, 0.002, 1), Coordinate(profile19, -0.005, 0.05, 0.002, 0), Coordinate(profile19, -0.005, 0.05, 0.002, 1))
10667: stepName = "profile19.Relations2d.AddKeypoint"
10668: profile19.Relations2d.AddKeypoint(line20, 1, line21, 0)
10669: stepName = "profile19.Relations2d.AddKeypoint"
10670: profile19.Relations2d.AddKeypoint(line21, 1, line22, 0)
10671: stepName = "profile19.Relations2d.AddKeypoint"
10672: profile19.Relations2d.AddKeypoint(line22, 1, line23, 0)
10673: stepName = "profile19.Relations2d.AddKeypoint"
10674: profile19.Relations2d.AddKeypoint(line23, 1, line20, 0)
10675: stepName = "profile19.Relations2d.AddFix"
10676: profile19.Relations2d.AddFix(line20)
10677: stepName = "profile19.Relations2d.AddFix"
10678: profile19.Relations2d.AddFix(line22)
10679: stepName = "profile19.Dimensions.Constraint"
10680: profile19.Dimensions.Constraint = False
10681: stepName = "profile19.Dimensions.AddLength"
10682: dimension24 = profile19.Dimensions.AddLength(line20)
10683: stepName = "profile19.Dimensions.AddLength"
10684: dimension25 = profile19.Dimensions.AddLength(line21)
10685: stepName = "profile19.End"
10686: validation26 = profile19.[End](12)
10687: If CInt(validation26) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation26))
10688: stepName = "profile19.Visible"
10689: profile19.Visible = False
10690: stepName = "helpers.BodyVolume"
10691: volume28 = BodyVolume(doc)
10692: stepName = "model.ExtrudedCutouts.AddThroughAll"
10693: feature27 = model.ExtrudedCutouts.AddThroughAll(profile19, 1, PlaneSide(plane17, 2, 1))
10694: stepName = "helpers.CheckFeature"
10695: CheckFeature(doc, feature27, volume28, "change", "model.ExtrudedCutouts.AddThroughAll", False)
            Case "X01a"
10697: stepName = "helpers.BasePlane"
10698: plane1 = BasePlane(doc, "XY")
10699: stepName = "doc.ProfileSets.Add"
10700: ps2 = doc.ProfileSets.Add()
10701: stepName = "ps2.Profiles.Add"
10702: profile3 = ps2.Profiles.Add(plane1)
10703: stepName = "profile3.Lines2d.AddBy2Points"
10704: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1))
10705: stepName = "profile3.Lines2d.AddBy2Points"
10706: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1), Coordinate(profile3, 0.02, 0.01, 0.0, 0), Coordinate(profile3, 0.02, 0.01, 0.0, 1))
10707: stepName = "profile3.Lines2d.AddBy2Points"
10708: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.01, 0.0, 0), Coordinate(profile3, 0.02, 0.01, 0.0, 1), Coordinate(profile3, 0.0, 0.01, 0.0, 0), Coordinate(profile3, 0.0, 0.01, 0.0, 1))
10709: stepName = "profile3.Lines2d.AddBy2Points"
10710: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.01, 0.0, 0), Coordinate(profile3, 0.0, 0.01, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
10711: stepName = "profile3.Relations2d.AddKeypoint"
10712: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
10713: stepName = "profile3.Relations2d.AddKeypoint"
10714: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
10715: stepName = "profile3.Relations2d.AddKeypoint"
10716: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
10717: stepName = "profile3.Relations2d.AddKeypoint"
10718: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
10719: stepName = "profile3.Relations2d.AddFix"
10720: profile3.Relations2d.AddFix(line4)
10721: stepName = "profile3.Relations2d.AddFix"
10722: profile3.Relations2d.AddFix(line6)
10723: stepName = "profile3.Dimensions.Constraint"
10724: profile3.Dimensions.Constraint = False
10725: stepName = "profile3.Dimensions.AddLength"
10726: dimension8 = profile3.Dimensions.AddLength(line4)
10727: stepName = "profile3.Dimensions.AddLength"
10728: dimension9 = profile3.Dimensions.AddLength(line5)
10729: stepName = "profile3.Lines2d.AddBy2Points"
10730: line10 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1), Coordinate(profile3, 0.05, 0.0, 0.0, 0), Coordinate(profile3, 0.05, 0.0, 0.0, 1))
10731: stepName = "profile3.Lines2d.AddBy2Points"
10732: line11 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.05, 0.0, 0.0, 0), Coordinate(profile3, 0.05, 0.0, 0.0, 1), Coordinate(profile3, 0.05, 0.01, 0.0, 0), Coordinate(profile3, 0.05, 0.01, 0.0, 1))
10733: stepName = "profile3.Lines2d.AddBy2Points"
10734: line12 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.05, 0.01, 0.0, 0), Coordinate(profile3, 0.05, 0.01, 0.0, 1), Coordinate(profile3, 0.03, 0.01, 0.0, 0), Coordinate(profile3, 0.03, 0.01, 0.0, 1))
10735: stepName = "profile3.Lines2d.AddBy2Points"
10736: line13 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.01, 0.0, 0), Coordinate(profile3, 0.03, 0.01, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1))
10737: stepName = "profile3.Relations2d.AddKeypoint"
10738: profile3.Relations2d.AddKeypoint(line10, 1, line11, 0)
10739: stepName = "profile3.Relations2d.AddKeypoint"
10740: profile3.Relations2d.AddKeypoint(line11, 1, line12, 0)
10741: stepName = "profile3.Relations2d.AddKeypoint"
10742: profile3.Relations2d.AddKeypoint(line12, 1, line13, 0)
10743: stepName = "profile3.Relations2d.AddKeypoint"
10744: profile3.Relations2d.AddKeypoint(line13, 1, line10, 0)
10745: stepName = "profile3.Relations2d.AddFix"
10746: profile3.Relations2d.AddFix(line10)
10747: stepName = "profile3.Relations2d.AddFix"
10748: profile3.Relations2d.AddFix(line12)
10749: stepName = "profile3.Dimensions.Constraint"
10750: profile3.Dimensions.Constraint = False
10751: stepName = "profile3.Dimensions.AddLength"
10752: dimension14 = profile3.Dimensions.AddLength(line10)
10753: stepName = "profile3.Dimensions.AddLength"
10754: dimension15 = profile3.Dimensions.AddLength(line11)
10755: stepName = "profile3.End"
10756: validation16 = profile3.[End](1)
10757: If CInt(validation16) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation16))
10758: stepName = "profile3.Visible"
10759: profile3.Visible = False
10760: stepName = "helpers.BodyVolume"
10761: volume17 = BodyVolume(doc)
10762: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
10763: array233 = TypedArray("Profile", New Object() {profile3})
10764: model = doc.Models.AddFiniteExtrudedProtrusion(1, array233, PlaneSide(plane1, 2, 2), 0.005)
10765: stepName = "helpers.CheckFeature"
10766: CheckFeature(doc, model, volume17, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
10767: stepName = "model.ExtrudedProtrusions.Item"
10768: feature18 = model.ExtrudedProtrusions.Item(1)
            Case "X01b"
10770: stepName = "helpers.BasePlane"
10771: plane1 = BasePlane(doc, "XY")
10772: stepName = "doc.ProfileSets.Add"
10773: ps2 = doc.ProfileSets.Add()
10774: stepName = "ps2.Profiles.Add"
10775: profile3 = ps2.Profiles.Add(plane1)
10776: stepName = "profile3.Lines2d.AddBy2Points"
10777: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1))
10778: stepName = "profile3.Lines2d.AddBy2Points"
10779: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1), Coordinate(profile3, 0.02, 0.01, 0.0, 0), Coordinate(profile3, 0.02, 0.01, 0.0, 1))
10780: stepName = "profile3.Lines2d.AddBy2Points"
10781: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.01, 0.0, 0), Coordinate(profile3, 0.02, 0.01, 0.0, 1), Coordinate(profile3, 0.0, 0.01, 0.0, 0), Coordinate(profile3, 0.0, 0.01, 0.0, 1))
10782: stepName = "profile3.Lines2d.AddBy2Points"
10783: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.01, 0.0, 0), Coordinate(profile3, 0.0, 0.01, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
10784: stepName = "profile3.Relations2d.AddKeypoint"
10785: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
10786: stepName = "profile3.Relations2d.AddKeypoint"
10787: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
10788: stepName = "profile3.Relations2d.AddKeypoint"
10789: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
10790: stepName = "profile3.Relations2d.AddKeypoint"
10791: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
10792: stepName = "profile3.Relations2d.AddFix"
10793: profile3.Relations2d.AddFix(line4)
10794: stepName = "profile3.Relations2d.AddFix"
10795: profile3.Relations2d.AddFix(line6)
10796: stepName = "profile3.Dimensions.Constraint"
10797: profile3.Dimensions.Constraint = False
10798: stepName = "profile3.Dimensions.AddLength"
10799: dimension8 = profile3.Dimensions.AddLength(line4)
10800: stepName = "profile3.Dimensions.AddLength"
10801: dimension9 = profile3.Dimensions.AddLength(line5)
10802: stepName = "profile3.Lines2d.AddBy2Points"
10803: line10 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1), Coordinate(profile3, 0.05, 0.0, 0.0, 0), Coordinate(profile3, 0.05, 0.0, 0.0, 1))
10804: stepName = "profile3.Lines2d.AddBy2Points"
10805: line11 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.05, 0.0, 0.0, 0), Coordinate(profile3, 0.05, 0.0, 0.0, 1), Coordinate(profile3, 0.05, 0.01, 0.0, 0), Coordinate(profile3, 0.05, 0.01, 0.0, 1))
10806: stepName = "profile3.Lines2d.AddBy2Points"
10807: line12 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.05, 0.01, 0.0, 0), Coordinate(profile3, 0.05, 0.01, 0.0, 1), Coordinate(profile3, 0.03, 0.01, 0.0, 0), Coordinate(profile3, 0.03, 0.01, 0.0, 1))
10808: stepName = "profile3.Lines2d.AddBy2Points"
10809: line13 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.01, 0.0, 0), Coordinate(profile3, 0.03, 0.01, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1))
10810: stepName = "profile3.Relations2d.AddKeypoint"
10811: profile3.Relations2d.AddKeypoint(line10, 1, line11, 0)
10812: stepName = "profile3.Relations2d.AddKeypoint"
10813: profile3.Relations2d.AddKeypoint(line11, 1, line12, 0)
10814: stepName = "profile3.Relations2d.AddKeypoint"
10815: profile3.Relations2d.AddKeypoint(line12, 1, line13, 0)
10816: stepName = "profile3.Relations2d.AddKeypoint"
10817: profile3.Relations2d.AddKeypoint(line13, 1, line10, 0)
10818: stepName = "profile3.Relations2d.AddFix"
10819: profile3.Relations2d.AddFix(line10)
10820: stepName = "profile3.Relations2d.AddFix"
10821: profile3.Relations2d.AddFix(line12)
10822: stepName = "profile3.Dimensions.Constraint"
10823: profile3.Dimensions.Constraint = False
10824: stepName = "profile3.Dimensions.AddLength"
10825: dimension14 = profile3.Dimensions.AddLength(line10)
10826: stepName = "profile3.Dimensions.AddLength"
10827: dimension15 = profile3.Dimensions.AddLength(line11)
10828: stepName = "profile3.End"
10829: validation16 = profile3.[End](1)
10830: If CInt(validation16) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation16))
10831: stepName = "profile3.Visible"
10832: profile3.Visible = False
10833: stepName = "helpers.BodyVolume"
10834: volume17 = BodyVolume(doc)
10835: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
10836: array234 = TypedArray("Profile", New Object() {profile3})
10837: model = doc.Models.AddFiniteExtrudedProtrusion(1, array234, PlaneSide(plane1, 2, 2), 0.005)
10838: stepName = "helpers.CheckFeature"
10839: CheckFeature(doc, model, volume17, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
10840: stepName = "model.ExtrudedProtrusions.Item"
10841: feature18 = model.ExtrudedProtrusions.Item(1)
            Case "X01c"
10843: stepName = "helpers.BasePlane"
10844: plane1 = BasePlane(doc, "XY")
10845: stepName = "doc.ProfileSets.Add"
10846: ps2 = doc.ProfileSets.Add()
10847: stepName = "ps2.Profiles.Add"
10848: profile3 = ps2.Profiles.Add(plane1)
10849: stepName = "profile3.Lines2d.AddBy2Points"
10850: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1), Coordinate(profile3, 0.05, 0.0, 0.0, 0), Coordinate(profile3, 0.05, 0.0, 0.0, 1))
10851: stepName = "profile3.Lines2d.AddBy2Points"
10852: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.05, 0.0, 0.0, 0), Coordinate(profile3, 0.05, 0.0, 0.0, 1), Coordinate(profile3, 0.05, 0.01, 0.0, 0), Coordinate(profile3, 0.05, 0.01, 0.0, 1))
10853: stepName = "profile3.Lines2d.AddBy2Points"
10854: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.05, 0.01, 0.0, 0), Coordinate(profile3, 0.05, 0.01, 0.0, 1), Coordinate(profile3, 0.03, 0.01, 0.0, 0), Coordinate(profile3, 0.03, 0.01, 0.0, 1))
10855: stepName = "profile3.Lines2d.AddBy2Points"
10856: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.01, 0.0, 0), Coordinate(profile3, 0.03, 0.01, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1))
10857: stepName = "profile3.Relations2d.AddKeypoint"
10858: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
10859: stepName = "profile3.Relations2d.AddKeypoint"
10860: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
10861: stepName = "profile3.Relations2d.AddKeypoint"
10862: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
10863: stepName = "profile3.Relations2d.AddKeypoint"
10864: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
10865: stepName = "profile3.Relations2d.AddFix"
10866: profile3.Relations2d.AddFix(line4)
10867: stepName = "profile3.Relations2d.AddFix"
10868: profile3.Relations2d.AddFix(line6)
10869: stepName = "profile3.End"
10870: validation8 = profile3.[End](1)
10871: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
10872: stepName = "profile3.Visible"
10873: profile3.Visible = False
10874: stepName = "helpers.BodyVolume"
10875: volume9 = BodyVolume(doc)
10876: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
10877: array235 = TypedArray("Profile", New Object() {profile3})
10878: model = doc.Models.AddFiniteExtrudedProtrusion(1, array235, PlaneSide(plane1, 2, 2), 0.005)
10879: stepName = "helpers.CheckFeature"
10880: CheckFeature(doc, model, volume9, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
10881: stepName = "model.ExtrudedProtrusions.Item"
10882: feature10 = model.ExtrudedProtrusions.Item(1)
            Case "X02a"
10884: stepName = "helpers.BasePlane"
10885: plane1 = BasePlane(doc, "XY")
10886: stepName = "doc.ProfileSets.Add"
10887: ps2 = doc.ProfileSets.Add()
10888: stepName = "ps2.Profiles.Add"
10889: profile3 = ps2.Profiles.Add(plane1)
10890: stepName = "profile3.Lines2d.AddBy2Points"
10891: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.02, -0.015, 0.0, 0), Coordinate(profile3, -0.02, -0.015, 0.0, 1), Coordinate(profile3, 0.02, -0.015, 0.0, 0), Coordinate(profile3, 0.02, -0.015, 0.0, 1))
10892: stepName = "profile3.Lines2d.AddBy2Points"
10893: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, -0.015, 0.0, 0), Coordinate(profile3, 0.02, -0.015, 0.0, 1), Coordinate(profile3, 0.02, 0.015, 0.0, 0), Coordinate(profile3, 0.02, 0.015, 0.0, 1))
10894: stepName = "profile3.Lines2d.AddBy2Points"
10895: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.015, 0.0, 0), Coordinate(profile3, 0.02, 0.015, 0.0, 1), Coordinate(profile3, -0.02, 0.015, 0.0, 0), Coordinate(profile3, -0.02, 0.015, 0.0, 1))
10896: stepName = "profile3.Lines2d.AddBy2Points"
10897: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.02, 0.015, 0.0, 0), Coordinate(profile3, -0.02, 0.015, 0.0, 1), Coordinate(profile3, -0.02, -0.015, 0.0, 0), Coordinate(profile3, -0.02, -0.015, 0.0, 1))
10898: stepName = "profile3.Relations2d.AddKeypoint"
10899: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
10900: stepName = "profile3.Relations2d.AddKeypoint"
10901: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
10902: stepName = "profile3.Relations2d.AddKeypoint"
10903: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
10904: stepName = "profile3.Relations2d.AddKeypoint"
10905: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
10906: stepName = "profile3.Relations2d.AddFix"
10907: profile3.Relations2d.AddFix(line4)
10908: stepName = "profile3.Relations2d.AddFix"
10909: profile3.Relations2d.AddFix(line6)
10910: stepName = "profile3.Dimensions.Constraint"
10911: profile3.Dimensions.Constraint = False
10912: stepName = "profile3.Dimensions.AddLength"
10913: dimension8 = profile3.Dimensions.AddLength(line4)
10914: stepName = "profile3.Dimensions.AddLength"
10915: dimension9 = profile3.Dimensions.AddLength(line5)
10916: stepName = "profile3.Circles2d.AddByCenterRadius"
10917: circle10 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), 0.005)
10918: stepName = "profile3.Relations2d.AddFix"
10919: profile3.Relations2d.AddFix(circle10)
10920: stepName = "profile3.Dimensions.Constraint"
10921: profile3.Dimensions.Constraint = False
10922: stepName = "profile3.Dimensions.AddCircularDiameter"
10923: dimension11 = profile3.Dimensions.AddCircularDiameter(circle10)
10924: stepName = "profile3.End"
10925: validation12 = profile3.[End](8193)
10926: If CInt(validation12) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation12))
10927: stepName = "profile3.Visible"
10928: profile3.Visible = False
10929: stepName = "helpers.BodyVolume"
10930: volume13 = BodyVolume(doc)
10931: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
10932: array236 = TypedArray("Profile", New Object() {profile3})
10933: model = doc.Models.AddFiniteExtrudedProtrusion(1, array236, PlaneSide(plane1, 2, 2), 0.005)
10934: stepName = "helpers.CheckFeature"
10935: CheckFeature(doc, model, volume13, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
10936: stepName = "model.ExtrudedProtrusions.Item"
10937: feature14 = model.ExtrudedProtrusions.Item(1)
            Case "X02b"
10939: stepName = "helpers.BasePlane"
10940: plane1 = BasePlane(doc, "XY")
10941: stepName = "doc.ProfileSets.Add"
10942: ps2 = doc.ProfileSets.Add()
10943: stepName = "ps2.Profiles.Add"
10944: profile3 = ps2.Profiles.Add(plane1)
10945: stepName = "profile3.Circles2d.AddByCenterRadius"
10946: circle4 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), 0.005)
10947: stepName = "profile3.Relations2d.AddFix"
10948: profile3.Relations2d.AddFix(circle4)
10949: stepName = "profile3.End"
10950: validation5 = profile3.[End](1)
10951: If CInt(validation5) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation5))
10952: stepName = "profile3.Visible"
10953: profile3.Visible = False
10954: stepName = "helpers.BodyVolume"
10955: volume6 = BodyVolume(doc)
10956: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
10957: array237 = TypedArray("Profile", New Object() {profile3})
10958: model = doc.Models.AddFiniteExtrudedProtrusion(1, array237, PlaneSide(plane1, 2, 2), 0.005)
10959: stepName = "helpers.CheckFeature"
10960: CheckFeature(doc, model, volume6, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
10961: stepName = "model.ExtrudedProtrusions.Item"
10962: feature7 = model.ExtrudedProtrusions.Item(1)
            Case "X02c"
10964: stepName = "helpers.BasePlane"
10965: plane1 = BasePlane(doc, "XY")
10966: stepName = "doc.ProfileSets.Add"
10967: ps2 = doc.ProfileSets.Add()
10968: stepName = "ps2.Profiles.Add"
10969: profile3 = ps2.Profiles.Add(plane1)
10970: stepName = "profile3.Lines2d.AddBy2Points"
10971: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.02, -0.015, 0.0, 0), Coordinate(profile3, -0.02, -0.015, 0.0, 1), Coordinate(profile3, 0.02, -0.015, 0.0, 0), Coordinate(profile3, 0.02, -0.015, 0.0, 1))
10972: stepName = "profile3.Lines2d.AddBy2Points"
10973: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, -0.015, 0.0, 0), Coordinate(profile3, 0.02, -0.015, 0.0, 1), Coordinate(profile3, 0.02, 0.015, 0.0, 0), Coordinate(profile3, 0.02, 0.015, 0.0, 1))
10974: stepName = "profile3.Lines2d.AddBy2Points"
10975: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.015, 0.0, 0), Coordinate(profile3, 0.02, 0.015, 0.0, 1), Coordinate(profile3, -0.02, 0.015, 0.0, 0), Coordinate(profile3, -0.02, 0.015, 0.0, 1))
10976: stepName = "profile3.Lines2d.AddBy2Points"
10977: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.02, 0.015, 0.0, 0), Coordinate(profile3, -0.02, 0.015, 0.0, 1), Coordinate(profile3, -0.02, -0.015, 0.0, 0), Coordinate(profile3, -0.02, -0.015, 0.0, 1))
10978: stepName = "profile3.Relations2d.AddKeypoint"
10979: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
10980: stepName = "profile3.Relations2d.AddKeypoint"
10981: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
10982: stepName = "profile3.Relations2d.AddKeypoint"
10983: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
10984: stepName = "profile3.Relations2d.AddKeypoint"
10985: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
10986: stepName = "profile3.Relations2d.AddFix"
10987: profile3.Relations2d.AddFix(line4)
10988: stepName = "profile3.Relations2d.AddFix"
10989: profile3.Relations2d.AddFix(line6)
10990: stepName = "profile3.End"
10991: validation8 = profile3.[End](1)
10992: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
10993: stepName = "profile3.Visible"
10994: profile3.Visible = False
10995: stepName = "helpers.BodyVolume"
10996: volume9 = BodyVolume(doc)
10997: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
10998: array238 = TypedArray("Profile", New Object() {profile3})
10999: model = doc.Models.AddFiniteExtrudedProtrusion(1, array238, PlaneSide(plane1, 2, 2), 0.005)
11000: stepName = "helpers.CheckFeature"
11001: CheckFeature(doc, model, volume9, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
11002: stepName = "model.ExtrudedProtrusions.Item"
11003: feature10 = model.ExtrudedProtrusions.Item(1)
            Case "X03a"
11005: stepName = "helpers.BasePlane"
11006: plane1 = BasePlane(doc, "XY")
11007: stepName = "doc.ProfileSets.Add"
11008: ps2 = doc.ProfileSets.Add()
11009: stepName = "ps2.Profiles.Add"
11010: profile3 = ps2.Profiles.Add(plane1)
11011: stepName = "profile3.Lines2d.AddBy2Points"
11012: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.01, 0.0, 0), Coordinate(profile3, 0.02, 0.01, 0.0, 1), Coordinate(profile3, 0.03, 0.01, 0.0, 0), Coordinate(profile3, 0.03, 0.01, 0.0, 1))
11013: stepName = "profile3.Lines2d.AddBy2Points"
11014: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.01, 0.0, 0), Coordinate(profile3, 0.03, 0.01, 0.0, 1), Coordinate(profile3, 0.03, 0.02, 0.0, 0), Coordinate(profile3, 0.03, 0.02, 0.0, 1))
11015: stepName = "profile3.Lines2d.AddBy2Points"
11016: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.02, 0.0, 0), Coordinate(profile3, 0.03, 0.02, 0.0, 1), Coordinate(profile3, 0.02, 0.02, 0.0, 0), Coordinate(profile3, 0.02, 0.02, 0.0, 1))
11017: stepName = "profile3.Lines2d.AddBy2Points"
11018: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.02, 0.0, 0), Coordinate(profile3, 0.02, 0.02, 0.0, 1), Coordinate(profile3, 0.02, 0.01, 0.0, 0), Coordinate(profile3, 0.02, 0.01, 0.0, 1))
11019: stepName = "profile3.Relations2d.AddKeypoint"
11020: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
11021: stepName = "profile3.Relations2d.AddKeypoint"
11022: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
11023: stepName = "profile3.Relations2d.AddKeypoint"
11024: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
11025: stepName = "profile3.Relations2d.AddKeypoint"
11026: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
11027: stepName = "profile3.Relations2d.AddFix"
11028: profile3.Relations2d.AddFix(line4)
11029: stepName = "profile3.Relations2d.AddFix"
11030: profile3.Relations2d.AddFix(line6)
11031: stepName = "profile3.End"
11032: validation8 = profile3.[End](1)
11033: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
11034: stepName = "profile3.Visible"
11035: profile3.Visible = False
11036: stepName = "helpers.BodyVolume"
11037: volume9 = BodyVolume(doc)
11038: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
11039: array239 = TypedArray("Profile", New Object() {profile3})
11040: model = doc.Models.AddFiniteExtrudedProtrusion(1, array239, PlaneSide(plane1, 2, 2), 0.005)
11041: stepName = "helpers.CheckFeature"
11042: CheckFeature(doc, model, volume9, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
11043: stepName = "model.ExtrudedProtrusions.Item"
11044: feature10 = model.ExtrudedProtrusions.Item(1)
            Case "X03b"
11046: stepName = "helpers.BasePlane"
11047: plane1 = BasePlane(doc, "XY")
11048: stepName = "doc.ProfileSets.Add"
11049: ps2 = doc.ProfileSets.Add()
11050: stepName = "ps2.Profiles.Add"
11051: profile3 = ps2.Profiles.Add(plane1)
11052: stepName = "profile3.Lines2d.AddBy2Points"
11053: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.02, 0.0, 0), Coordinate(profile3, 0.0, 0.02, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
11054: stepName = "profile3.Lines2d.AddBy2Points"
11055: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1))
11056: stepName = "profile3.Lines2d.AddBy2Points"
11057: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.02, 0.0, 0), Coordinate(profile3, 0.03, 0.02, 0.0, 1))
11058: stepName = "profile3.Lines2d.AddBy2Points"
11059: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.02, 0.0, 0), Coordinate(profile3, 0.03, 0.02, 0.0, 1), Coordinate(profile3, 0.0, 0.02, 0.0, 0), Coordinate(profile3, 0.0, 0.02, 0.0, 1))
11060: stepName = "profile3.Relations2d.AddKeypoint"
11061: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
11062: stepName = "profile3.Relations2d.AddKeypoint"
11063: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
11064: stepName = "profile3.Relations2d.AddKeypoint"
11065: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
11066: stepName = "profile3.Relations2d.AddKeypoint"
11067: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
11068: stepName = "profile3.Relations2d.AddFix"
11069: profile3.Relations2d.AddFix(line4)
11070: stepName = "profile3.Relations2d.AddFix"
11071: profile3.Relations2d.AddFix(line6)
11072: stepName = "profile3.End"
11073: validation8 = profile3.[End](1)
11074: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
11075: stepName = "profile3.Visible"
11076: profile3.Visible = False
11077: stepName = "helpers.BodyVolume"
11078: volume9 = BodyVolume(doc)
11079: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
11080: array240 = TypedArray("Profile", New Object() {profile3})
11081: model = doc.Models.AddFiniteExtrudedProtrusion(1, array240, PlaneSide(plane1, 2, 2), 0.005)
11082: stepName = "helpers.CheckFeature"
11083: CheckFeature(doc, model, volume9, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
11084: stepName = "model.ExtrudedProtrusions.Item"
11085: feature10 = model.ExtrudedProtrusions.Item(1)
            Case "X03c"
11087: stepName = "helpers.BasePlane"
11088: plane1 = BasePlane(doc, "XY")
11089: stepName = "doc.ProfileSets.Add"
11090: ps2 = doc.ProfileSets.Add()
11091: stepName = "ps2.Profiles.Add"
11092: profile3 = ps2.Profiles.Add(plane1)
11093: stepName = "profile3.Lines2d.AddBy2Points"
11094: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.02, 0.0, 0), Coordinate(profile3, 0.02, 0.02, 0.0, 1), Coordinate(profile3, 0.0, 0.02, 0.0, 0), Coordinate(profile3, 0.0, 0.02, 0.0, 1))
11095: stepName = "profile3.Lines2d.AddBy2Points"
11096: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.02, 0.0, 0), Coordinate(profile3, 0.0, 0.02, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
11097: stepName = "profile3.Lines2d.AddBy2Points"
11098: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1))
11099: stepName = "profile3.Lines2d.AddBy2Points"
11100: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.01, 0.0, 0), Coordinate(profile3, 0.03, 0.01, 0.0, 1))
11101: stepName = "profile3.Lines2d.AddBy2Points"
11102: line8 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.01, 0.0, 0), Coordinate(profile3, 0.03, 0.01, 0.0, 1), Coordinate(profile3, 0.05, 0.01, 0.0, 0), Coordinate(profile3, 0.05, 0.01, 0.0, 1))
11103: stepName = "profile3.Lines2d.AddBy2Points"
11104: line9 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.05, 0.01, 0.0, 0), Coordinate(profile3, 0.05, 0.01, 0.0, 1), Coordinate(profile3, 0.05, 0.03, 0.0, 0), Coordinate(profile3, 0.05, 0.03, 0.0, 1))
11105: stepName = "profile3.Lines2d.AddBy2Points"
11106: line10 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.05, 0.03, 0.0, 0), Coordinate(profile3, 0.05, 0.03, 0.0, 1), Coordinate(profile3, 0.02, 0.03, 0.0, 0), Coordinate(profile3, 0.02, 0.03, 0.0, 1))
11107: stepName = "profile3.Lines2d.AddBy2Points"
11108: line11 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.03, 0.0, 0), Coordinate(profile3, 0.02, 0.03, 0.0, 1), Coordinate(profile3, 0.02, 0.02, 0.0, 0), Coordinate(profile3, 0.02, 0.02, 0.0, 1))
11109: stepName = "profile3.Relations2d.AddKeypoint"
11110: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
11111: stepName = "profile3.Relations2d.AddKeypoint"
11112: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
11113: stepName = "profile3.Relations2d.AddKeypoint"
11114: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
11115: stepName = "profile3.Relations2d.AddKeypoint"
11116: profile3.Relations2d.AddKeypoint(line7, 1, line8, 0)
11117: stepName = "profile3.Relations2d.AddKeypoint"
11118: profile3.Relations2d.AddKeypoint(line8, 1, line9, 0)
11119: stepName = "profile3.Relations2d.AddKeypoint"
11120: profile3.Relations2d.AddKeypoint(line9, 1, line10, 0)
11121: stepName = "profile3.Relations2d.AddKeypoint"
11122: profile3.Relations2d.AddKeypoint(line10, 1, line11, 0)
11123: stepName = "profile3.Relations2d.AddKeypoint"
11124: profile3.Relations2d.AddKeypoint(line11, 1, line4, 0)
11125: stepName = "profile3.Relations2d.AddFix"
11126: profile3.Relations2d.AddFix(line4)
11127: stepName = "profile3.Relations2d.AddFix"
11128: profile3.Relations2d.AddFix(line6)
11129: stepName = "profile3.Relations2d.AddFix"
11130: profile3.Relations2d.AddFix(line8)
11131: stepName = "profile3.Relations2d.AddFix"
11132: profile3.Relations2d.AddFix(line10)
11133: stepName = "profile3.End"
11134: validation12 = profile3.[End](1)
11135: If CInt(validation12) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation12))
11136: stepName = "profile3.Visible"
11137: profile3.Visible = False
11138: stepName = "helpers.BodyVolume"
11139: volume13 = BodyVolume(doc)
11140: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
11141: array241 = TypedArray("Profile", New Object() {profile3})
11142: model = doc.Models.AddFiniteExtrudedProtrusion(1, array241, PlaneSide(plane1, 2, 2), 0.005)
11143: stepName = "helpers.CheckFeature"
11144: CheckFeature(doc, model, volume13, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
11145: stepName = "model.ExtrudedProtrusions.Item"
11146: feature14 = model.ExtrudedProtrusions.Item(1)
            Case "X04a"
11148: stepName = "helpers.BasePlane"
11149: plane1 = BasePlane(doc, "XY")
11150: stepName = "doc.ProfileSets.Add"
11151: ps2 = doc.ProfileSets.Add()
11152: stepName = "ps2.Profiles.Add"
11153: profile3 = ps2.Profiles.Add(plane1)
11154: stepName = "profile3.Lines2d.AddBy2Points"
11155: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
11156: stepName = "profile3.Lines2d.AddBy2Points"
11157: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
11158: stepName = "profile3.Lines2d.AddBy2Points"
11159: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
11160: stepName = "profile3.Lines2d.AddBy2Points"
11161: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
11162: stepName = "profile3.Relations2d.AddKeypoint"
11163: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
11164: stepName = "profile3.Relations2d.AddKeypoint"
11165: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
11166: stepName = "profile3.Relations2d.AddKeypoint"
11167: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
11168: stepName = "profile3.Relations2d.AddKeypoint"
11169: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
11170: stepName = "profile3.Relations2d.AddFix"
11171: profile3.Relations2d.AddFix(line4)
11172: stepName = "profile3.Relations2d.AddFix"
11173: profile3.Relations2d.AddFix(line6)
11174: stepName = "profile3.Dimensions.Constraint"
11175: profile3.Dimensions.Constraint = False
11176: stepName = "profile3.Dimensions.AddLength"
11177: dimension8 = profile3.Dimensions.AddLength(line4)
11178: stepName = "profile3.Dimensions.AddLength"
11179: dimension9 = profile3.Dimensions.AddLength(line5)
11180: stepName = "profile3.End"
11181: validation10 = profile3.[End](12)
11182: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
11183: stepName = "profile3.Visible"
11184: profile3.Visible = False
11185: stepName = "helpers.BodyVolume"
11186: volume11 = BodyVolume(doc)
11187: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
11188: array242 = TypedArray("Profile", New Object() {profile3})
11189: model = doc.Models.AddFiniteExtrudedProtrusion(1, array242, PlaneSide(plane1, 2, 2), 0.01)
11190: stepName = "helpers.CheckFeature"
11191: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
11192: stepName = "model.ExtrudedProtrusions.Item"
11193: feature12 = model.ExtrudedProtrusions.Item(1)
11194: stepName = "helpers.FaceAt"
11195: face13 = FaceAt(model, 0.0, 0.0, 0.01, 0, 0, 1)
11196: stepName = "doc.RefPlanes.AddParallelByDistance"
11197: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
11198: stepName = "doc.ProfileSets.Add"
11199: ps15 = doc.ProfileSets.Add()
11200: stepName = "ps15.Profiles.Add"
11201: profile16 = ps15.Profiles.Add(plane14)
11202: stepName = "profile16.Lines2d.AddBy2Points"
11203: line17 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, -0.005, 0.015, 0.01, 0), Coordinate(profile16, -0.005, 0.015, 0.01, 1), Coordinate(profile16, -0.005, 0.005, 0.01, 0), Coordinate(profile16, -0.005, 0.005, 0.01, 1))
11204: stepName = "profile16.Dimensions.Constraint"
11205: profile16.Dimensions.Constraint = False
11206: stepName = "profile16.Dimensions.AddLength"
11207: dimension18 = profile16.Dimensions.AddLength(line17)
11208: stepName = "profile16.Lines2d.AddBy2Points"
11209: line19 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, -0.005, 0.005, 0.01, 0), Coordinate(profile16, -0.005, 0.005, 0.01, 1), Coordinate(profile16, 0.005, 0.005, 0.01, 0), Coordinate(profile16, 0.005, 0.005, 0.01, 1))
11210: stepName = "profile16.Dimensions.Constraint"
11211: profile16.Dimensions.Constraint = False
11212: stepName = "profile16.Dimensions.AddLength"
11213: dimension20 = profile16.Dimensions.AddLength(line19)
11214: stepName = "profile16.Lines2d.AddBy2Points"
11215: line21 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, 0.005, 0.005, 0.01, 0), Coordinate(profile16, 0.005, 0.005, 0.01, 1), Coordinate(profile16, 0.005, 0.015, 0.01, 0), Coordinate(profile16, 0.005, 0.015, 0.01, 1))
11216: stepName = "profile16.Dimensions.Constraint"
11217: profile16.Dimensions.Constraint = False
11218: stepName = "profile16.Dimensions.AddLength"
11219: dimension22 = profile16.Dimensions.AddLength(line21)
11220: stepName = "profile16.Relations2d.AddKeypoint"
11221: profile16.Relations2d.AddKeypoint(line17, 1, line19, 0)
11222: stepName = "profile16.Relations2d.AddKeypoint"
11223: profile16.Relations2d.AddKeypoint(line19, 1, line21, 0)
11224: stepName = "profile16.Relations2d.AddFix"
11225: profile16.Relations2d.AddFix(line17)
11226: stepName = "helpers.EdgeAt"
11227: edge23 = EdgeAt(model, 0.0, 0.015, 0.01, 0)
11228: stepName = "profile16.ProjectEdge"
11229: profile16.ProjectEdge(edge23)
11230: stepName = "profile16.End"
11231: validation24 = profile16.[End](1)
11232: stepName = "profile16.Visible"
11233: profile16.Visible = False
11234: stepName = "helpers.BodyVolume"
11235: volume26 = BodyVolume(doc)
11236: stepName = "model.ExtrudedProtrusions.AddFinite"
11237: feature25 = model.ExtrudedProtrusions.AddFinite(profile16, 1, PlaneSide(plane14, 2, 2), 0.005)
11238: stepName = "helpers.CheckFeature"
11239: CheckFeature(doc, feature25, volume26, "add", "model.ExtrudedProtrusions.AddFinite", False)
            Case "X04b"
11241: stepName = "helpers.BasePlane"
11242: plane1 = BasePlane(doc, "XY")
11243: stepName = "doc.ProfileSets.Add"
11244: ps2 = doc.ProfileSets.Add()
11245: stepName = "ps2.Profiles.Add"
11246: profile3 = ps2.Profiles.Add(plane1)
11247: stepName = "profile3.Lines2d.AddBy2Points"
11248: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
11249: stepName = "profile3.Lines2d.AddBy2Points"
11250: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
11251: stepName = "profile3.Lines2d.AddBy2Points"
11252: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
11253: stepName = "profile3.Lines2d.AddBy2Points"
11254: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
11255: stepName = "profile3.Relations2d.AddKeypoint"
11256: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
11257: stepName = "profile3.Relations2d.AddKeypoint"
11258: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
11259: stepName = "profile3.Relations2d.AddKeypoint"
11260: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
11261: stepName = "profile3.Relations2d.AddKeypoint"
11262: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
11263: stepName = "profile3.Relations2d.AddFix"
11264: profile3.Relations2d.AddFix(line4)
11265: stepName = "profile3.Relations2d.AddFix"
11266: profile3.Relations2d.AddFix(line6)
11267: stepName = "profile3.Dimensions.Constraint"
11268: profile3.Dimensions.Constraint = False
11269: stepName = "profile3.Dimensions.AddLength"
11270: dimension8 = profile3.Dimensions.AddLength(line4)
11271: stepName = "profile3.Dimensions.AddLength"
11272: dimension9 = profile3.Dimensions.AddLength(line5)
11273: stepName = "profile3.End"
11274: validation10 = profile3.[End](12)
11275: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
11276: stepName = "profile3.Visible"
11277: profile3.Visible = False
11278: stepName = "helpers.BodyVolume"
11279: volume11 = BodyVolume(doc)
11280: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
11281: array243 = TypedArray("Profile", New Object() {profile3})
11282: model = doc.Models.AddFiniteExtrudedProtrusion(1, array243, PlaneSide(plane1, 2, 2), 0.01)
11283: stepName = "helpers.CheckFeature"
11284: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
11285: stepName = "model.ExtrudedProtrusions.Item"
11286: feature12 = model.ExtrudedProtrusions.Item(1)
11287: stepName = "helpers.FaceAt"
11288: face13 = FaceAt(model, 0.0, 0.0, 0.01, 0, 0, 1)
11289: stepName = "doc.RefPlanes.AddParallelByDistance"
11290: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
11291: stepName = "doc.ProfileSets.Add"
11292: ps15 = doc.ProfileSets.Add()
11293: stepName = "ps15.Profiles.Add"
11294: profile16 = ps15.Profiles.Add(plane14)
11295: stepName = "profile16.Lines2d.AddBy2Points"
11296: line17 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, -0.005, 0.015, 0.01, 0), Coordinate(profile16, -0.005, 0.015, 0.01, 1), Coordinate(profile16, -0.005, 0.005, 0.01, 0), Coordinate(profile16, -0.005, 0.005, 0.01, 1))
11297: stepName = "profile16.Dimensions.Constraint"
11298: profile16.Dimensions.Constraint = False
11299: stepName = "profile16.Dimensions.AddLength"
11300: dimension18 = profile16.Dimensions.AddLength(line17)
11301: stepName = "profile16.Lines2d.AddBy2Points"
11302: line19 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, -0.005, 0.005, 0.01, 0), Coordinate(profile16, -0.005, 0.005, 0.01, 1), Coordinate(profile16, 0.005, 0.005, 0.01, 0), Coordinate(profile16, 0.005, 0.005, 0.01, 1))
11303: stepName = "profile16.Dimensions.Constraint"
11304: profile16.Dimensions.Constraint = False
11305: stepName = "profile16.Dimensions.AddLength"
11306: dimension20 = profile16.Dimensions.AddLength(line19)
11307: stepName = "profile16.Lines2d.AddBy2Points"
11308: line21 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, 0.005, 0.005, 0.01, 0), Coordinate(profile16, 0.005, 0.005, 0.01, 1), Coordinate(profile16, 0.005, 0.015, 0.01, 0), Coordinate(profile16, 0.005, 0.015, 0.01, 1))
11309: stepName = "profile16.Dimensions.Constraint"
11310: profile16.Dimensions.Constraint = False
11311: stepName = "profile16.Dimensions.AddLength"
11312: dimension22 = profile16.Dimensions.AddLength(line21)
11313: stepName = "profile16.Relations2d.AddKeypoint"
11314: profile16.Relations2d.AddKeypoint(line17, 1, line19, 0)
11315: stepName = "profile16.Relations2d.AddKeypoint"
11316: profile16.Relations2d.AddKeypoint(line19, 1, line21, 0)
11317: stepName = "profile16.Relations2d.AddFix"
11318: profile16.Relations2d.AddFix(line17)
11319: stepName = "helpers.EdgeAt"
11320: edge23 = EdgeAt(model, 0.0, 0.015, 0.01, 0)
11321: stepName = "profile16.ProjectEdge"
11322: profile16.ProjectEdge(edge23)
11323: stepName = "profile16.End"
11324: validation24 = profile16.[End](1)
11325: stepName = "profile16.Visible"
11326: profile16.Visible = False
11327: stepName = "helpers.BodyVolume"
11328: volume26 = BodyVolume(doc)
11329: stepName = "model.ExtrudedCutouts.AddFinite"
11330: feature25 = model.ExtrudedCutouts.AddFinite(profile16, 1, PlaneSide(plane14, 2, 1), 0.003)
11331: stepName = "helpers.CheckFeature"
11332: CheckFeature(doc, feature25, volume26, "change", "model.ExtrudedCutouts.AddFinite", False)
            Case "X05a"
11334: stepName = "helpers.BasePlane"
11335: plane1 = BasePlane(doc, "XY")
11336: stepName = "doc.ProfileSets.Add"
11337: ps2 = doc.ProfileSets.Add()
11338: stepName = "ps2.Profiles.Add"
11339: profile3 = ps2.Profiles.Add(plane1)
11340: stepName = "profile3.Lines2d.AddBy2Points"
11341: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1))
11342: stepName = "profile3.Lines2d.AddBy2Points"
11343: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1), Coordinate(profile3, 0.02, 0.02, 0.0, 0), Coordinate(profile3, 0.02, 0.02, 0.0, 1))
11344: stepName = "profile3.Lines2d.AddBy2Points"
11345: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.02, 0.0, 0), Coordinate(profile3, 0.02, 0.02, 0.0, 1), Coordinate(profile3, 0.0, 0.02, 0.0, 0), Coordinate(profile3, 0.0, 0.02, 0.0, 1))
11346: stepName = "profile3.Lines2d.AddBy2Points"
11347: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.02, 0.0, 0), Coordinate(profile3, 0.0, 0.02, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
11348: stepName = "profile3.Relations2d.AddKeypoint"
11349: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
11350: stepName = "profile3.Relations2d.AddKeypoint"
11351: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
11352: stepName = "profile3.Relations2d.AddKeypoint"
11353: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
11354: stepName = "profile3.Relations2d.AddKeypoint"
11355: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
11356: stepName = "profile3.Relations2d.AddFix"
11357: profile3.Relations2d.AddFix(line4)
11358: stepName = "profile3.Relations2d.AddFix"
11359: profile3.Relations2d.AddFix(line6)
11360: stepName = "profile3.End"
11361: validation8 = profile3.[End](1)
11362: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
11363: stepName = "profile3.Visible"
11364: profile3.Visible = False
11365: stepName = "helpers.BodyVolume"
11366: volume9 = BodyVolume(doc)
11367: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
11368: array244 = TypedArray("Profile", New Object() {profile3})
11369: model = doc.Models.AddFiniteExtrudedProtrusion(1, array244, PlaneSide(plane1, 2, 2), 0.005)
11370: stepName = "helpers.CheckFeature"
11371: CheckFeature(doc, model, volume9, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
11372: stepName = "model.ExtrudedProtrusions.Item"
11373: feature10 = model.ExtrudedProtrusions.Item(1)
11374: stepName = "helpers.BasePlane"
11375: plane11 = BasePlane(doc, "XY")
11376: stepName = "doc.ProfileSets.Add"
11377: ps12 = doc.ProfileSets.Add()
11378: stepName = "ps12.Profiles.Add"
11379: profile13 = ps12.Profiles.Add(plane11)
11380: stepName = "profile13.Lines2d.AddBy2Points"
11381: line14 = profile13.Lines2d.AddBy2Points(Coordinate(profile13, 0.03, 0.0, 0.0, 0), Coordinate(profile13, 0.03, 0.0, 0.0, 1), Coordinate(profile13, 0.05, 0.0, 0.0, 0), Coordinate(profile13, 0.05, 0.0, 0.0, 1))
11382: stepName = "profile13.Lines2d.AddBy2Points"
11383: line15 = profile13.Lines2d.AddBy2Points(Coordinate(profile13, 0.05, 0.0, 0.0, 0), Coordinate(profile13, 0.05, 0.0, 0.0, 1), Coordinate(profile13, 0.05, 0.02, 0.0, 0), Coordinate(profile13, 0.05, 0.02, 0.0, 1))
11384: stepName = "profile13.Lines2d.AddBy2Points"
11385: line16 = profile13.Lines2d.AddBy2Points(Coordinate(profile13, 0.05, 0.02, 0.0, 0), Coordinate(profile13, 0.05, 0.02, 0.0, 1), Coordinate(profile13, 0.03, 0.02, 0.0, 0), Coordinate(profile13, 0.03, 0.02, 0.0, 1))
11386: stepName = "profile13.Lines2d.AddBy2Points"
11387: line17 = profile13.Lines2d.AddBy2Points(Coordinate(profile13, 0.03, 0.02, 0.0, 0), Coordinate(profile13, 0.03, 0.02, 0.0, 1), Coordinate(profile13, 0.03, 0.0, 0.0, 0), Coordinate(profile13, 0.03, 0.0, 0.0, 1))
11388: stepName = "profile13.Relations2d.AddKeypoint"
11389: profile13.Relations2d.AddKeypoint(line14, 1, line15, 0)
11390: stepName = "profile13.Relations2d.AddKeypoint"
11391: profile13.Relations2d.AddKeypoint(line15, 1, line16, 0)
11392: stepName = "profile13.Relations2d.AddKeypoint"
11393: profile13.Relations2d.AddKeypoint(line16, 1, line17, 0)
11394: stepName = "profile13.Relations2d.AddKeypoint"
11395: profile13.Relations2d.AddKeypoint(line17, 1, line14, 0)
11396: stepName = "profile13.Relations2d.AddFix"
11397: profile13.Relations2d.AddFix(line14)
11398: stepName = "profile13.Relations2d.AddFix"
11399: profile13.Relations2d.AddFix(line16)
11400: stepName = "profile13.End"
11401: validation18 = profile13.[End](1)
11402: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
11403: stepName = "profile13.Visible"
11404: profile13.Visible = False
11405: stepName = "helpers.BodyVolume"
11406: volume20 = BodyVolume(doc)
11407: stepName = "model.ExtrudedProtrusions.AddFinite"
11408: feature19 = model.ExtrudedProtrusions.AddFinite(profile13, 1, PlaneSide(plane11, 2, 2), 0.01)
11409: stepName = "helpers.CheckFeature"
11410: CheckFeature(doc, feature19, volume20, "add", "model.ExtrudedProtrusions.AddFinite", False)
            Case "X05b"
11412: stepName = "helpers.BasePlane"
11413: plane1 = BasePlane(doc, "XY")
11414: stepName = "doc.ProfileSets.Add"
11415: ps2 = doc.ProfileSets.Add()
11416: stepName = "ps2.Profiles.Add"
11417: profile3 = ps2.Profiles.Add(plane1)
11418: stepName = "profile3.Lines2d.AddBy2Points"
11419: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1))
11420: stepName = "profile3.Lines2d.AddBy2Points"
11421: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1), Coordinate(profile3, 0.02, 0.02, 0.0, 0), Coordinate(profile3, 0.02, 0.02, 0.0, 1))
11422: stepName = "profile3.Lines2d.AddBy2Points"
11423: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.02, 0.0, 0), Coordinate(profile3, 0.02, 0.02, 0.0, 1), Coordinate(profile3, 0.0, 0.02, 0.0, 0), Coordinate(profile3, 0.0, 0.02, 0.0, 1))
11424: stepName = "profile3.Lines2d.AddBy2Points"
11425: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.02, 0.0, 0), Coordinate(profile3, 0.0, 0.02, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
11426: stepName = "profile3.Relations2d.AddKeypoint"
11427: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
11428: stepName = "profile3.Relations2d.AddKeypoint"
11429: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
11430: stepName = "profile3.Relations2d.AddKeypoint"
11431: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
11432: stepName = "profile3.Relations2d.AddKeypoint"
11433: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
11434: stepName = "profile3.Relations2d.AddFix"
11435: profile3.Relations2d.AddFix(line4)
11436: stepName = "profile3.Relations2d.AddFix"
11437: profile3.Relations2d.AddFix(line6)
11438: stepName = "profile3.End"
11439: validation8 = profile3.[End](1)
11440: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
11441: stepName = "profile3.Visible"
11442: profile3.Visible = False
11443: stepName = "helpers.BodyVolume"
11444: volume9 = BodyVolume(doc)
11445: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
11446: array245 = TypedArray("Profile", New Object() {profile3})
11447: model = doc.Models.AddFiniteExtrudedProtrusion(1, array245, PlaneSide(plane1, 2, 2), 0.005)
11448: stepName = "helpers.CheckFeature"
11449: CheckFeature(doc, model, volume9, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
11450: stepName = "model.ExtrudedProtrusions.Item"
11451: feature10 = model.ExtrudedProtrusions.Item(1)
11452: stepName = "helpers.BasePlane"
11453: plane11 = BasePlane(doc, "XY")
11454: stepName = "doc.ProfileSets.Add"
11455: ps12 = doc.ProfileSets.Add()
11456: stepName = "ps12.Profiles.Add"
11457: profile13 = ps12.Profiles.Add(plane11)
11458: stepName = "profile13.Lines2d.AddBy2Points"
11459: line14 = profile13.Lines2d.AddBy2Points(Coordinate(profile13, 0.03, 0.0, 0.0, 0), Coordinate(profile13, 0.03, 0.0, 0.0, 1), Coordinate(profile13, 0.05, 0.0, 0.0, 0), Coordinate(profile13, 0.05, 0.0, 0.0, 1))
11460: stepName = "profile13.Lines2d.AddBy2Points"
11461: line15 = profile13.Lines2d.AddBy2Points(Coordinate(profile13, 0.05, 0.0, 0.0, 0), Coordinate(profile13, 0.05, 0.0, 0.0, 1), Coordinate(profile13, 0.05, 0.02, 0.0, 0), Coordinate(profile13, 0.05, 0.02, 0.0, 1))
11462: stepName = "profile13.Lines2d.AddBy2Points"
11463: line16 = profile13.Lines2d.AddBy2Points(Coordinate(profile13, 0.05, 0.02, 0.0, 0), Coordinate(profile13, 0.05, 0.02, 0.0, 1), Coordinate(profile13, 0.03, 0.02, 0.0, 0), Coordinate(profile13, 0.03, 0.02, 0.0, 1))
11464: stepName = "profile13.Lines2d.AddBy2Points"
11465: line17 = profile13.Lines2d.AddBy2Points(Coordinate(profile13, 0.03, 0.02, 0.0, 0), Coordinate(profile13, 0.03, 0.02, 0.0, 1), Coordinate(profile13, 0.03, 0.0, 0.0, 0), Coordinate(profile13, 0.03, 0.0, 0.0, 1))
11466: stepName = "profile13.Relations2d.AddKeypoint"
11467: profile13.Relations2d.AddKeypoint(line14, 1, line15, 0)
11468: stepName = "profile13.Relations2d.AddKeypoint"
11469: profile13.Relations2d.AddKeypoint(line15, 1, line16, 0)
11470: stepName = "profile13.Relations2d.AddKeypoint"
11471: profile13.Relations2d.AddKeypoint(line16, 1, line17, 0)
11472: stepName = "profile13.Relations2d.AddKeypoint"
11473: profile13.Relations2d.AddKeypoint(line17, 1, line14, 0)
11474: stepName = "profile13.Relations2d.AddFix"
11475: profile13.Relations2d.AddFix(line14)
11476: stepName = "profile13.Relations2d.AddFix"
11477: profile13.Relations2d.AddFix(line16)
11478: stepName = "profile13.End"
11479: validation18 = profile13.[End](1)
11480: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
11481: stepName = "profile13.Visible"
11482: profile13.Visible = False
11483: stepName = "helpers.BodyVolume"
11484: volume20 = BodyVolume(doc)
11485: stepName = "model.ExtrudedProtrusions.AddFinite"
11486: feature19 = model.ExtrudedProtrusions.AddFinite(profile13, 1, PlaneSide(plane11, 2, 2), 0.015)
11487: stepName = "helpers.CheckFeature"
11488: CheckFeature(doc, feature19, volume20, "add", "model.ExtrudedProtrusions.AddFinite", False)
            Case "X06a"
11490: stepName = "helpers.BasePlane"
11491: plane1 = BasePlane(doc, "XY")
11492: stepName = "doc.ProfileSets.Add"
11493: ps2 = doc.ProfileSets.Add()
11494: stepName = "ps2.Profiles.Add"
11495: profile3 = ps2.Profiles.Add(plane1)
11496: stepName = "profile3.Lines2d.AddBy2Points"
11497: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.0, 0.0, 0), Coordinate(profile3, -0.01, 0.0, 0.0, 1), Coordinate(profile3, 0.01, 0.0, 0.0, 0), Coordinate(profile3, 0.01, 0.0, 0.0, 1))
11498: stepName = "profile3.Dimensions.Constraint"
11499: profile3.Dimensions.Constraint = False
11500: stepName = "profile3.Dimensions.AddLength"
11501: dimension5 = profile3.Dimensions.AddLength(line4)
11502: stepName = "profile3.Arcs2d.AddByCenterStartEnd"
11503: arc6 = profile3.Arcs2d.AddByCenterStartEnd(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.01, 0.0, 0.0, 0), Coordinate(profile3, 0.01, 0.0, 0.0, 1), Coordinate(profile3, -0.01, 0.0, 0.0, 0), Coordinate(profile3, -0.01, 0.0, 0.0, 1))
11504: stepName = "profile3.Dimensions.Constraint"
11505: profile3.Dimensions.Constraint = False
11506: stepName = "profile3.Dimensions.AddCircularDiameter"
11507: dimension7 = profile3.Dimensions.AddCircularDiameter(arc6)
11508: stepName = "profile3.Relations2d.AddKeypoint"
11509: profile3.Relations2d.AddKeypoint(line4, 1, arc6, 1)
11510: stepName = "profile3.Relations2d.AddFix"
11511: profile3.Relations2d.AddFix(line4)
11512: stepName = "profile3.End"
11513: validation8 = profile3.[End](12)
11514: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
11515: stepName = "profile3.Visible"
11516: profile3.Visible = False
11517: stepName = "helpers.BodyVolume"
11518: volume9 = BodyVolume(doc)
11519: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
11520: array246 = TypedArray("Profile", New Object() {profile3})
11521: model = doc.Models.AddFiniteExtrudedProtrusion(1, array246, PlaneSide(plane1, 2, 2), 0.005)
11522: stepName = "helpers.CheckFeature"
11523: CheckFeature(doc, model, volume9, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
11524: stepName = "model.ExtrudedProtrusions.Item"
11525: feature10 = model.ExtrudedProtrusions.Item(1)
            Case "X06b"
11527: stepName = "helpers.BasePlane"
11528: plane1 = BasePlane(doc, "XY")
11529: stepName = "doc.ProfileSets.Add"
11530: ps2 = doc.ProfileSets.Add()
11531: stepName = "ps2.Profiles.Add"
11532: profile3 = ps2.Profiles.Add(plane1)
11533: stepName = "profile3.Lines2d.AddBy2Points"
11534: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.0, 0.0, 0), Coordinate(profile3, -0.01, 0.0, 0.0, 1), Coordinate(profile3, 0.01, 0.0, 0.0, 0), Coordinate(profile3, 0.01, 0.0, 0.0, 1))
11535: stepName = "profile3.Dimensions.Constraint"
11536: profile3.Dimensions.Constraint = False
11537: stepName = "profile3.Dimensions.AddLength"
11538: dimension5 = profile3.Dimensions.AddLength(line4)
11539: stepName = "profile3.Arcs2d.AddByCenterStartEnd"
11540: arc6 = profile3.Arcs2d.AddByCenterStartEnd(Coordinate(profile3, -0.0, -0.0, 0.0, 0), Coordinate(profile3, -0.0, -0.0, 0.0, 1), Coordinate(profile3, 0.01, 0.0, 0.0, 0), Coordinate(profile3, 0.01, 0.0, 0.0, 1), Coordinate(profile3, -0.01, 0.0, 0.0, 0), Coordinate(profile3, -0.01, 0.0, 0.0, 1))
11541: stepName = "profile3.Dimensions.Constraint"
11542: profile3.Dimensions.Constraint = False
11543: stepName = "profile3.Dimensions.AddCircularDiameter"
11544: dimension7 = profile3.Dimensions.AddCircularDiameter(arc6)
11545: stepName = "profile3.Relations2d.AddKeypoint"
11546: profile3.Relations2d.AddKeypoint(line4, 1, arc6, 1)
11547: stepName = "profile3.Relations2d.AddFix"
11548: profile3.Relations2d.AddFix(line4)
11549: stepName = "profile3.End"
11550: validation8 = profile3.[End](12)
11551: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
11552: stepName = "profile3.Visible"
11553: profile3.Visible = False
11554: stepName = "helpers.BodyVolume"
11555: volume9 = BodyVolume(doc)
11556: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
11557: array247 = TypedArray("Profile", New Object() {profile3})
11558: model = doc.Models.AddFiniteExtrudedProtrusion(1, array247, PlaneSide(plane1, 2, 2), 0.005)
11559: stepName = "helpers.CheckFeature"
11560: CheckFeature(doc, model, volume9, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
11561: stepName = "model.ExtrudedProtrusions.Item"
11562: feature10 = model.ExtrudedProtrusions.Item(1)
            Case "X06c"
11564: stepName = "helpers.BasePlane"
11565: plane1 = BasePlane(doc, "XY")
11566: stepName = "doc.ProfileSets.Add"
11567: ps2 = doc.ProfileSets.Add()
11568: stepName = "ps2.Profiles.Add"
11569: profile3 = ps2.Profiles.Add(plane1)
11570: stepName = "profile3.Lines2d.AddBy2Points"
11571: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.005, 0.0, 0), Coordinate(profile3, -0.01, -0.005, 0.0, 1), Coordinate(profile3, 0.01, -0.005, 0.0, 0), Coordinate(profile3, 0.01, -0.005, 0.0, 1))
11572: stepName = "profile3.Dimensions.Constraint"
11573: profile3.Dimensions.Constraint = False
11574: stepName = "profile3.Dimensions.AddLength"
11575: dimension5 = profile3.Dimensions.AddLength(line4)
11576: stepName = "profile3.Arcs2d.AddByCenterStartEnd"
11577: arc6 = profile3.Arcs2d.AddByCenterStartEnd(Coordinate(profile3, 0.01, 0.0, 0.0, 0), Coordinate(profile3, 0.01, 0.0, 0.0, 1), Coordinate(profile3, 0.01, -0.005, 0.0, 0), Coordinate(profile3, 0.01, -0.005, 0.0, 1), Coordinate(profile3, 0.01, 0.005, 0.0, 0), Coordinate(profile3, 0.01, 0.005, 0.0, 1))
11578: stepName = "profile3.Dimensions.Constraint"
11579: profile3.Dimensions.Constraint = False
11580: stepName = "profile3.Dimensions.AddCircularDiameter"
11581: dimension7 = profile3.Dimensions.AddCircularDiameter(arc6)
11582: stepName = "profile3.Lines2d.AddBy2Points"
11583: line8 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.005, 0.0, 0), Coordinate(profile3, 0.01, 0.005, 0.0, 1), Coordinate(profile3, -0.01, 0.005, 0.0, 0), Coordinate(profile3, -0.01, 0.005, 0.0, 1))
11584: stepName = "profile3.Dimensions.Constraint"
11585: profile3.Dimensions.Constraint = False
11586: stepName = "profile3.Dimensions.AddLength"
11587: dimension9 = profile3.Dimensions.AddLength(line8)
11588: stepName = "profile3.Arcs2d.AddByCenterStartEnd"
11589: arc10 = profile3.Arcs2d.AddByCenterStartEnd(Coordinate(profile3, -0.01, 0.0, 0.0, 0), Coordinate(profile3, -0.01, 0.0, 0.0, 1), Coordinate(profile3, -0.01, 0.005, 0.0, 0), Coordinate(profile3, -0.01, 0.005, 0.0, 1), Coordinate(profile3, -0.01, -0.005, 0.0, 0), Coordinate(profile3, -0.01, -0.005, 0.0, 1))
11590: stepName = "profile3.Dimensions.Constraint"
11591: profile3.Dimensions.Constraint = False
11592: stepName = "profile3.Dimensions.AddCircularDiameter"
11593: dimension11 = profile3.Dimensions.AddCircularDiameter(arc10)
11594: stepName = "profile3.Relations2d.AddKeypoint"
11595: profile3.Relations2d.AddKeypoint(line4, 1, arc6, 1)
11596: stepName = "profile3.Relations2d.AddKeypoint"
11597: profile3.Relations2d.AddKeypoint(arc6, 2, line8, 0)
11598: stepName = "profile3.Relations2d.AddKeypoint"
11599: profile3.Relations2d.AddKeypoint(line8, 1, arc10, 1)
11600: stepName = "profile3.Relations2d.AddFix"
11601: profile3.Relations2d.AddFix(line4)
11602: stepName = "profile3.End"
11603: validation12 = profile3.[End](12)
11604: If CInt(validation12) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation12))
11605: stepName = "profile3.Visible"
11606: profile3.Visible = False
11607: stepName = "helpers.BodyVolume"
11608: volume13 = BodyVolume(doc)
11609: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
11610: array248 = TypedArray("Profile", New Object() {profile3})
11611: model = doc.Models.AddFiniteExtrudedProtrusion(1, array248, PlaneSide(plane1, 2, 2), 0.005)
11612: stepName = "helpers.CheckFeature"
11613: CheckFeature(doc, model, volume13, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
11614: stepName = "model.ExtrudedProtrusions.Item"
11615: feature14 = model.ExtrudedProtrusions.Item(1)
            Case "X07a"
11617: stepName = "helpers.BasePlane"
11618: plane1 = BasePlane(doc, "XY")
11619: stepName = "doc.ProfileSets.Add"
11620: ps2 = doc.ProfileSets.Add()
11621: stepName = "ps2.Profiles.Add"
11622: profile3 = ps2.Profiles.Add(plane1)
11623: stepName = "profile3.Lines2d.AddBy2Points"
11624: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
11625: stepName = "profile3.Lines2d.AddBy2Points"
11626: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
11627: stepName = "profile3.Lines2d.AddBy2Points"
11628: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
11629: stepName = "profile3.Lines2d.AddBy2Points"
11630: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
11631: stepName = "profile3.Relations2d.AddKeypoint"
11632: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
11633: stepName = "profile3.Relations2d.AddKeypoint"
11634: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
11635: stepName = "profile3.Relations2d.AddKeypoint"
11636: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
11637: stepName = "profile3.Relations2d.AddKeypoint"
11638: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
11639: stepName = "profile3.Relations2d.AddFix"
11640: profile3.Relations2d.AddFix(line4)
11641: stepName = "profile3.Relations2d.AddFix"
11642: profile3.Relations2d.AddFix(line6)
11643: stepName = "profile3.Dimensions.Constraint"
11644: profile3.Dimensions.Constraint = False
11645: stepName = "profile3.Dimensions.AddLength"
11646: dimension8 = profile3.Dimensions.AddLength(line4)
11647: stepName = "profile3.Dimensions.AddLength"
11648: dimension9 = profile3.Dimensions.AddLength(line5)
11649: stepName = "profile3.Lines2d.AddBy2Points"
11650: line10 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
11651: stepName = "profile3.ToggleConstruction"
11652: profile3.ToggleConstruction(line10)
11653: stepName = "profile3.Relations2d.AddFix"
11654: profile3.Relations2d.AddFix(line10)
11655: stepName = "profile3.Lines2d.AddBy2Points"
11656: line11 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
11657: stepName = "profile3.ToggleConstruction"
11658: profile3.ToggleConstruction(line11)
11659: stepName = "profile3.Relations2d.AddFix"
11660: profile3.Relations2d.AddFix(line11)
11661: stepName = "profile3.End"
11662: validation12 = profile3.[End](1)
11663: If CInt(validation12) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation12))
11664: stepName = "profile3.Visible"
11665: profile3.Visible = False
11666: stepName = "helpers.BodyVolume"
11667: volume13 = BodyVolume(doc)
11668: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
11669: array249 = TypedArray("Profile", New Object() {profile3})
11670: model = doc.Models.AddFiniteExtrudedProtrusion(1, array249, PlaneSide(plane1, 2, 2), 0.01)
11671: stepName = "helpers.CheckFeature"
11672: CheckFeature(doc, model, volume13, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
11673: stepName = "model.ExtrudedProtrusions.Item"
11674: feature14 = model.ExtrudedProtrusions.Item(1)
            Case "X07b"
11676: stepName = "helpers.BasePlane"
11677: plane1 = BasePlane(doc, "XY")
11678: stepName = "doc.ProfileSets.Add"
11679: ps2 = doc.ProfileSets.Add()
11680: stepName = "ps2.Profiles.Add"
11681: profile3 = ps2.Profiles.Add(plane1)
11682: stepName = "profile3.Lines2d.AddBy2Points"
11683: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
11684: stepName = "profile3.Lines2d.AddBy2Points"
11685: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
11686: stepName = "profile3.Lines2d.AddBy2Points"
11687: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
11688: stepName = "profile3.Lines2d.AddBy2Points"
11689: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
11690: stepName = "profile3.Relations2d.AddKeypoint"
11691: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
11692: stepName = "profile3.Relations2d.AddKeypoint"
11693: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
11694: stepName = "profile3.Relations2d.AddKeypoint"
11695: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
11696: stepName = "profile3.Relations2d.AddKeypoint"
11697: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
11698: stepName = "profile3.Relations2d.AddFix"
11699: profile3.Relations2d.AddFix(line4)
11700: stepName = "profile3.Relations2d.AddFix"
11701: profile3.Relations2d.AddFix(line6)
11702: stepName = "profile3.End"
11703: validation8 = profile3.[End](1)
11704: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
11705: stepName = "profile3.Visible"
11706: profile3.Visible = False
11707: stepName = "helpers.BodyVolume"
11708: volume9 = BodyVolume(doc)
11709: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
11710: array250 = TypedArray("Profile", New Object() {profile3})
11711: model = doc.Models.AddFiniteExtrudedProtrusion(1, array250, PlaneSide(plane1, 2, 2), 0.01)
11712: stepName = "helpers.CheckFeature"
11713: CheckFeature(doc, model, volume9, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
11714: stepName = "model.ExtrudedProtrusions.Item"
11715: feature10 = model.ExtrudedProtrusions.Item(1)
            Case "X08a"
11717: stepName = "helpers.BasePlane"
11718: plane1 = BasePlane(doc, "XY")
11719: stepName = "doc.ProfileSets.Add"
11720: ps2 = doc.ProfileSets.Add()
11721: stepName = "ps2.Profiles.Add"
11722: profile3 = ps2.Profiles.Add(plane1)
11723: stepName = "profile3.Lines2d.AddBy2Points"
11724: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
11725: stepName = "profile3.Dimensions.Constraint"
11726: profile3.Dimensions.Constraint = False
11727: stepName = "profile3.Dimensions.AddLength"
11728: dimension5 = profile3.Dimensions.AddLength(line4)
11729: stepName = "profile3.Lines2d.AddBy2Points"
11730: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.012, 0.0, 0), Coordinate(profile3, 0.01, 0.012, 0.0, 1))
11731: stepName = "profile3.Dimensions.Constraint"
11732: profile3.Dimensions.Constraint = False
11733: stepName = "profile3.Dimensions.AddLength"
11734: dimension7 = profile3.Dimensions.AddLength(line6)
11735: stepName = "profile3.Arcs2d.AddByCenterStartEnd"
11736: arc8 = profile3.Arcs2d.AddByCenterStartEnd(Coordinate(profile3, 0.007, 0.012, 0.0, 0), Coordinate(profile3, 0.007, 0.012, 0.0, 1), Coordinate(profile3, 0.01, 0.012, 0.0, 0), Coordinate(profile3, 0.01, 0.012, 0.0, 1), Coordinate(profile3, 0.007, 0.015, 0.0, 0), Coordinate(profile3, 0.007, 0.015, 0.0, 1))
11737: stepName = "profile3.Dimensions.Constraint"
11738: profile3.Dimensions.Constraint = False
11739: stepName = "profile3.Dimensions.AddCircularDiameter"
11740: dimension9 = profile3.Dimensions.AddCircularDiameter(arc8)
11741: stepName = "profile3.Lines2d.AddBy2Points"
11742: line10 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.007, 0.015, 0.0, 0), Coordinate(profile3, 0.007, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
11743: stepName = "profile3.Dimensions.Constraint"
11744: profile3.Dimensions.Constraint = False
11745: stepName = "profile3.Dimensions.AddLength"
11746: dimension11 = profile3.Dimensions.AddLength(line10)
11747: stepName = "profile3.Lines2d.AddBy2Points"
11748: line12 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
11749: stepName = "profile3.Dimensions.Constraint"
11750: profile3.Dimensions.Constraint = False
11751: stepName = "profile3.Dimensions.AddLength"
11752: dimension13 = profile3.Dimensions.AddLength(line12)
11753: stepName = "profile3.Relations2d.AddKeypoint"
11754: profile3.Relations2d.AddKeypoint(line4, 1, line6, 0)
11755: stepName = "profile3.Relations2d.AddKeypoint"
11756: profile3.Relations2d.AddKeypoint(line6, 1, arc8, 1)
11757: stepName = "profile3.Relations2d.AddKeypoint"
11758: profile3.Relations2d.AddKeypoint(arc8, 2, line10, 0)
11759: stepName = "profile3.Relations2d.AddKeypoint"
11760: profile3.Relations2d.AddKeypoint(line10, 1, line12, 0)
11761: stepName = "profile3.Relations2d.AddFix"
11762: profile3.Relations2d.AddFix(line4)
11763: stepName = "profile3.End"
11764: validation14 = profile3.[End](12)
11765: If CInt(validation14) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation14))
11766: stepName = "profile3.Visible"
11767: profile3.Visible = False
11768: stepName = "helpers.BodyVolume"
11769: volume15 = BodyVolume(doc)
11770: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
11771: array251 = TypedArray("Profile", New Object() {profile3})
11772: model = doc.Models.AddFiniteExtrudedProtrusion(1, array251, PlaneSide(plane1, 2, 2), 0.01)
11773: stepName = "helpers.CheckFeature"
11774: CheckFeature(doc, model, volume15, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
11775: stepName = "model.ExtrudedProtrusions.Item"
11776: feature16 = model.ExtrudedProtrusions.Item(1)
            Case "X08b"
11778: stepName = "helpers.BasePlane"
11779: plane1 = BasePlane(doc, "XY")
11780: stepName = "doc.ProfileSets.Add"
11781: ps2 = doc.ProfileSets.Add()
11782: stepName = "ps2.Profiles.Add"
11783: profile3 = ps2.Profiles.Add(plane1)
11784: stepName = "profile3.Lines2d.AddBy2Points"
11785: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
11786: stepName = "profile3.Dimensions.Constraint"
11787: profile3.Dimensions.Constraint = False
11788: stepName = "profile3.Dimensions.AddLength"
11789: dimension5 = profile3.Dimensions.AddLength(line4)
11790: stepName = "profile3.Lines2d.AddBy2Points"
11791: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.01, 0.0, 0), Coordinate(profile3, 0.01, 0.01, 0.0, 1))
11792: stepName = "profile3.Dimensions.Constraint"
11793: profile3.Dimensions.Constraint = False
11794: stepName = "profile3.Dimensions.AddLength"
11795: dimension7 = profile3.Dimensions.AddLength(line6)
11796: stepName = "profile3.Arcs2d.AddByCenterStartEnd"
11797: arc8 = profile3.Arcs2d.AddByCenterStartEnd(Coordinate(profile3, 0.005, 0.01, 0.0, 0), Coordinate(profile3, 0.005, 0.01, 0.0, 1), Coordinate(profile3, 0.01, 0.01, 0.0, 0), Coordinate(profile3, 0.01, 0.01, 0.0, 1), Coordinate(profile3, 0.005, 0.015, 0.0, 0), Coordinate(profile3, 0.005, 0.015, 0.0, 1))
11798: stepName = "profile3.Dimensions.Constraint"
11799: profile3.Dimensions.Constraint = False
11800: stepName = "profile3.Dimensions.AddCircularDiameter"
11801: dimension9 = profile3.Dimensions.AddCircularDiameter(arc8)
11802: stepName = "profile3.Lines2d.AddBy2Points"
11803: line10 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.005, 0.015, 0.0, 0), Coordinate(profile3, 0.005, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
11804: stepName = "profile3.Dimensions.Constraint"
11805: profile3.Dimensions.Constraint = False
11806: stepName = "profile3.Dimensions.AddLength"
11807: dimension11 = profile3.Dimensions.AddLength(line10)
11808: stepName = "profile3.Lines2d.AddBy2Points"
11809: line12 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
11810: stepName = "profile3.Dimensions.Constraint"
11811: profile3.Dimensions.Constraint = False
11812: stepName = "profile3.Dimensions.AddLength"
11813: dimension13 = profile3.Dimensions.AddLength(line12)
11814: stepName = "profile3.Relations2d.AddKeypoint"
11815: profile3.Relations2d.AddKeypoint(line4, 1, line6, 0)
11816: stepName = "profile3.Relations2d.AddKeypoint"
11817: profile3.Relations2d.AddKeypoint(line6, 1, arc8, 1)
11818: stepName = "profile3.Relations2d.AddKeypoint"
11819: profile3.Relations2d.AddKeypoint(arc8, 2, line10, 0)
11820: stepName = "profile3.Relations2d.AddKeypoint"
11821: profile3.Relations2d.AddKeypoint(line10, 1, line12, 0)
11822: stepName = "profile3.Relations2d.AddFix"
11823: profile3.Relations2d.AddFix(line4)
11824: stepName = "profile3.End"
11825: validation14 = profile3.[End](12)
11826: If CInt(validation14) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation14))
11827: stepName = "profile3.Visible"
11828: profile3.Visible = False
11829: stepName = "helpers.BodyVolume"
11830: volume15 = BodyVolume(doc)
11831: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
11832: array252 = TypedArray("Profile", New Object() {profile3})
11833: model = doc.Models.AddFiniteExtrudedProtrusion(1, array252, PlaneSide(plane1, 2, 2), 0.01)
11834: stepName = "helpers.CheckFeature"
11835: CheckFeature(doc, model, volume15, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
11836: stepName = "model.ExtrudedProtrusions.Item"
11837: feature16 = model.ExtrudedProtrusions.Item(1)
            Case "X09a"
11839: stepName = "helpers.BasePlane"
11840: plane1 = BasePlane(doc, "XY")
11841: stepName = "doc.ProfileSets.Add"
11842: ps2 = doc.ProfileSets.Add()
11843: stepName = "ps2.Profiles.Add"
11844: profile3 = ps2.Profiles.Add(plane1)
11845: stepName = "profile3.BSplineCurves2d.AddByPointsWithCloseOption"
11846: array253 = TypedArray("Double", New Object() {Coordinate(profile3, -0.02, 0.0, 0.0, 0), Coordinate(profile3, -0.02, 0.0, 0.0, 1), Coordinate(profile3, 0.0, -0.01, 0.0, 0), Coordinate(profile3, 0.0, -0.01, 0.0, 1), Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1), Coordinate(profile3, 0.0, 0.01, 0.0, 0), Coordinate(profile3, 0.0, 0.01, 0.0, 1)})
11847: spline4 = profile3.BSplineCurves2d.AddByPointsWithCloseOption(4, 4, array253, True)
11848: stepName = "profile3.End"
11849: validation5 = profile3.[End](12)
11850: If CInt(validation5) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation5))
11851: stepName = "profile3.Visible"
11852: profile3.Visible = False
11853: stepName = "helpers.BodyVolume"
11854: volume6 = BodyVolume(doc)
11855: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
11856: array254 = TypedArray("Profile", New Object() {profile3})
11857: model = doc.Models.AddFiniteExtrudedProtrusion(1, array254, PlaneSide(plane1, 2, 2), 0.005)
11858: stepName = "helpers.CheckFeature"
11859: CheckFeature(doc, model, volume6, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
11860: stepName = "model.ExtrudedProtrusions.Item"
11861: feature7 = model.ExtrudedProtrusions.Item(1)
            Case "X10a"
11863: stepName = "helpers.BasePlane"
11864: plane1 = BasePlane(doc, "XY")
11865: stepName = "doc.ProfileSets.Add"
11866: ps2 = doc.ProfileSets.Add()
11867: stepName = "ps2.Profiles.Add"
11868: profile3 = ps2.Profiles.Add(plane1)
11869: stepName = "profile3.Circles2d.AddByCenterRadius"
11870: circle4 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.01, 0.0, 0.0, 0), Coordinate(profile3, 0.01, 0.0, 0.0, 1), 0.001)
11871: stepName = "profile3.Relations2d.AddFix"
11872: profile3.Relations2d.AddFix(circle4)
11873: stepName = "profile3.Dimensions.Constraint"
11874: profile3.Dimensions.Constraint = False
11875: stepName = "profile3.Dimensions.AddCircularDiameter"
11876: dimension5 = profile3.Dimensions.AddCircularDiameter(circle4)
11877: stepName = "profile3.Lines2d.AddBy2Points"
11878: axisline6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.0, 0.1, 0.0, 0), Coordinate(profile3, 0.0, 0.1, 0.0, 1))
11879: stepName = "profile3.SetAxisOfRevolution"
11880: axis7 = profile3.SetAxisOfRevolution(axisline6)
11881: stepName = "profile3.End"
11882: validation8 = profile3.[End](12)
11883: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
11884: stepName = "profile3.Visible"
11885: profile3.Visible = False
11886: stepName = "helpers.BodyVolume"
11887: volume9 = BodyVolume(doc)
11888: stepName = "doc.Models.AddFiniteBaseHelix"
11889: array255 = TypedArray("Profile", New Object() {profile3})
11890: model = doc.Models.AddFiniteBaseHelix(axis7, ApiConstant("FeaturePropertyConstants", "igStart"), 1, array255, ApiConstant("FeaturePropertyConstants", "igLeft"), 0.02, 0.005, 4, ApiConstant("FeaturePropertyConstants", "igRight"))
11891: stepName = "helpers.CheckFeature"
11892: CheckFeature(doc, model, volume9, "add", "doc.Models.AddFiniteBaseHelix", True)
            Case "X10b"
11894: stepName = "helpers.BasePlane"
11895: plane1 = BasePlane(doc, "XY")
11896: stepName = "doc.ProfileSets.Add"
11897: ps2 = doc.ProfileSets.Add()
11898: stepName = "ps2.Profiles.Add"
11899: profile3 = ps2.Profiles.Add(plane1)
11900: stepName = "profile3.Circles2d.AddByCenterRadius"
11901: circle4 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.01, 0.0, 0.0, 0), Coordinate(profile3, 0.01, 0.0, 0.0, 1), 0.001)
11902: stepName = "profile3.Relations2d.AddFix"
11903: profile3.Relations2d.AddFix(circle4)
11904: stepName = "profile3.Dimensions.Constraint"
11905: profile3.Dimensions.Constraint = False
11906: stepName = "profile3.Dimensions.AddCircularDiameter"
11907: dimension5 = profile3.Dimensions.AddCircularDiameter(circle4)
11908: stepName = "profile3.Lines2d.AddBy2Points"
11909: axisline6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.0, 0.1, 0.0, 0), Coordinate(profile3, 0.0, 0.1, 0.0, 1))
11910: stepName = "profile3.SetAxisOfRevolution"
11911: axis7 = profile3.SetAxisOfRevolution(axisline6)
11912: stepName = "profile3.End"
11913: validation8 = profile3.[End](12)
11914: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
11915: stepName = "profile3.Visible"
11916: profile3.Visible = False
11917: stepName = "helpers.BodyVolume"
11918: volume9 = BodyVolume(doc)
11919: stepName = "doc.Models.AddFiniteBaseHelix"
11920: array256 = TypedArray("Profile", New Object() {profile3})
11921: model = doc.Models.AddFiniteBaseHelix(axis7, ApiConstant("FeaturePropertyConstants", "igEnd"), 1, array256, ApiConstant("FeaturePropertyConstants", "igLeft"), 0.02, 0.005, 4, ApiConstant("FeaturePropertyConstants", "igRight"))
11922: stepName = "helpers.CheckFeature"
11923: CheckFeature(doc, model, volume9, "add", "doc.Models.AddFiniteBaseHelix", True)
            Case "X10c"
11925: stepName = "helpers.BasePlane"
11926: plane1 = BasePlane(doc, "XY")
11927: stepName = "doc.ProfileSets.Add"
11928: ps2 = doc.ProfileSets.Add()
11929: stepName = "ps2.Profiles.Add"
11930: profile3 = ps2.Profiles.Add(plane1)
11931: stepName = "profile3.Circles2d.AddByCenterRadius"
11932: circle4 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.01, 0.0, 0.0, 0), Coordinate(profile3, 0.01, 0.0, 0.0, 1), 0.001)
11933: stepName = "profile3.Relations2d.AddFix"
11934: profile3.Relations2d.AddFix(circle4)
11935: stepName = "profile3.Dimensions.Constraint"
11936: profile3.Dimensions.Constraint = False
11937: stepName = "profile3.Dimensions.AddCircularDiameter"
11938: dimension5 = profile3.Dimensions.AddCircularDiameter(circle4)
11939: stepName = "profile3.Lines2d.AddBy2Points"
11940: axisline6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.0, 0.1, 0.0, 0), Coordinate(profile3, 0.0, 0.1, 0.0, 1))
11941: stepName = "profile3.SetAxisOfRevolution"
11942: axis7 = profile3.SetAxisOfRevolution(axisline6)
11943: stepName = "profile3.End"
11944: validation8 = profile3.[End](12)
11945: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
11946: stepName = "profile3.Visible"
11947: profile3.Visible = False
11948: stepName = "helpers.BodyVolume"
11949: volume9 = BodyVolume(doc)
11950: stepName = "doc.Models.AddFiniteBaseHelix"
11951: array257 = TypedArray("Profile", New Object() {profile3})
11952: model = doc.Models.AddFiniteBaseHelix(axis7, ApiConstant("FeaturePropertyConstants", "igStart"), 1, array257, ApiConstant("FeaturePropertyConstants", "igLeft"), 0.02, 0.005, 4, ApiConstant("FeaturePropertyConstants", "igLeft"))
11953: stepName = "helpers.CheckFeature"
11954: CheckFeature(doc, model, volume9, "add", "doc.Models.AddFiniteBaseHelix", True)
            Case "X10d"
11956: stepName = "helpers.BasePlane"
11957: plane1 = BasePlane(doc, "XY")
11958: stepName = "doc.ProfileSets.Add"
11959: ps2 = doc.ProfileSets.Add()
11960: stepName = "ps2.Profiles.Add"
11961: profile3 = ps2.Profiles.Add(plane1)
11962: stepName = "profile3.Circles2d.AddByCenterRadius"
11963: circle4 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.01, 0.0, 0.0, 0), Coordinate(profile3, 0.01, 0.0, 0.0, 1), 0.001)
11964: stepName = "profile3.Relations2d.AddFix"
11965: profile3.Relations2d.AddFix(circle4)
11966: stepName = "profile3.Dimensions.Constraint"
11967: profile3.Dimensions.Constraint = False
11968: stepName = "profile3.Dimensions.AddCircularDiameter"
11969: dimension5 = profile3.Dimensions.AddCircularDiameter(circle4)
11970: stepName = "profile3.Lines2d.AddBy2Points"
11971: axisline6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.0, 0.1, 0.0, 0), Coordinate(profile3, 0.0, 0.1, 0.0, 1))
11972: stepName = "profile3.SetAxisOfRevolution"
11973: axis7 = profile3.SetAxisOfRevolution(axisline6)
11974: stepName = "profile3.End"
11975: validation8 = profile3.[End](12)
11976: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
11977: stepName = "profile3.Visible"
11978: profile3.Visible = False
11979: stepName = "helpers.BodyVolume"
11980: volume9 = BodyVolume(doc)
11981: stepName = "doc.Models.AddFiniteBaseHelix"
11982: array258 = TypedArray("Profile", New Object() {profile3})
11983: model = doc.Models.AddFiniteBaseHelix(axis7, ApiConstant("FeaturePropertyConstants", "igStart"), 1, array258, ApiConstant("FeaturePropertyConstants", "igLeft"), 0.02, 0.005, 4, ApiConstant("FeaturePropertyConstants", "igRight"))
11984: stepName = "helpers.CheckFeature"
11985: CheckFeature(doc, model, volume9, "add", "doc.Models.AddFiniteBaseHelix", True)
            Case "X10e"
11987: stepName = "helpers.BasePlane"
11988: plane1 = BasePlane(doc, "XY")
11989: stepName = "doc.ProfileSets.Add"
11990: ps2 = doc.ProfileSets.Add()
11991: stepName = "ps2.Profiles.Add"
11992: profile3 = ps2.Profiles.Add(plane1)
11993: stepName = "profile3.Circles2d.AddByCenterRadius"
11994: circle4 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.01, 0.0, 0.0, 0), Coordinate(profile3, 0.01, 0.0, 0.0, 1), 0.001)
11995: stepName = "profile3.Relations2d.AddFix"
11996: profile3.Relations2d.AddFix(circle4)
11997: stepName = "profile3.Dimensions.Constraint"
11998: profile3.Dimensions.Constraint = False
11999: stepName = "profile3.Dimensions.AddCircularDiameter"
12000: dimension5 = profile3.Dimensions.AddCircularDiameter(circle4)
12001: stepName = "profile3.Lines2d.AddBy2Points"
12002: axisline6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.0, 0.1, 0.0, 0), Coordinate(profile3, 0.0, 0.1, 0.0, 1))
12003: stepName = "profile3.SetAxisOfRevolution"
12004: axis7 = profile3.SetAxisOfRevolution(axisline6)
12005: stepName = "profile3.End"
12006: validation8 = profile3.[End](12)
12007: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
12008: stepName = "profile3.Visible"
12009: profile3.Visible = False
12010: stepName = "helpers.BodyVolume"
12011: volume9 = BodyVolume(doc)
12012: stepName = "doc.Models.AddFiniteBaseHelix"
12013: array259 = TypedArray("Profile", New Object() {profile3})
12014: model = doc.Models.AddFiniteBaseHelix(axis7, ApiConstant("FeaturePropertyConstants", "igStart"), 1, array259, ApiConstant("FeaturePropertyConstants", "igLeft"), 0.02, 0.005, 4.0, ApiConstant("FeaturePropertyConstants", "igRight"))
12015: stepName = "helpers.CheckFeature"
12016: CheckFeature(doc, model, volume9, "add", "doc.Models.AddFiniteBaseHelix", True)
            Case "X10g"
12018: stepName = "helpers.BasePlane"
12019: plane1 = BasePlane(doc, "XY")
12020: stepName = "doc.ProfileSets.Add"
12021: ps2 = doc.ProfileSets.Add()
12022: stepName = "ps2.Profiles.Add"
12023: profile3 = ps2.Profiles.Add(plane1)
12024: stepName = "profile3.Circles2d.AddByCenterRadius"
12025: circle4 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.008, -0.006, 0.0, 0), Coordinate(profile3, 0.008, -0.006, 0.0, 1), 0.001)
12026: stepName = "profile3.Relations2d.AddFix"
12027: profile3.Relations2d.AddFix(circle4)
12028: stepName = "profile3.Dimensions.Constraint"
12029: profile3.Dimensions.Constraint = False
12030: stepName = "profile3.Dimensions.AddCircularDiameter"
12031: dimension5 = profile3.Dimensions.AddCircularDiameter(circle4)
12032: stepName = "profile3.Lines2d.AddBy2Points"
12033: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.04, 0.0, 0), Coordinate(profile3, 0.03, 0.04, 0.0, 1))
12034: stepName = "profile3.ToggleConstruction"
12035: profile3.ToggleConstruction(line6)
12036: stepName = "profile3.Relations2d.AddFix"
12037: profile3.Relations2d.AddFix(line6)
12038: stepName = "profile3.SetAxisOfRevolution"
12039: axis7 = profile3.SetAxisOfRevolution(line6)
12040: stepName = "profile3.End"
12041: validation8 = profile3.[End](1)
12042: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
12043: stepName = "profile3.Visible"
12044: profile3.Visible = False
12045: stepName = "helpers.BodyVolume"
12046: volume9 = BodyVolume(doc)
12047: stepName = "doc.Models.AddFiniteBaseHelix"
12048: array260 = TypedArray("Profile", New Object() {profile3})
12049: model = doc.Models.AddFiniteBaseHelix(axis7, ApiConstant("FeaturePropertyConstants", "igStart"), 1, array260, ApiConstant("FeaturePropertyConstants", "igLeft"), 0.02, 0.005, 4, ApiConstant("FeaturePropertyConstants", "igRight"))
12050: stepName = "helpers.CheckFeature"
12051: CheckFeature(doc, model, volume9, "add", "doc.Models.AddFiniteBaseHelix", True)
            Case "X11a"
12053: stepName = "helpers.BasePlane"
12054: plane1 = BasePlane(doc, "XY")
12055: stepName = "doc.ProfileSets.Add"
12056: ps2 = doc.ProfileSets.Add()
12057: stepName = "ps2.Profiles.Add"
12058: profile3 = ps2.Profiles.Add(plane1)
12059: stepName = "profile3.Lines2d.AddBy2Points"
12060: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.0, 0.0, 0), Coordinate(profile3, -0.01, 0.0, 0.0, 1), Coordinate(profile3, 0.01, 0.0, 0.0, 0), Coordinate(profile3, 0.01, 0.0, 0.0, 1))
12061: stepName = "profile3.Dimensions.Constraint"
12062: profile3.Dimensions.Constraint = False
12063: stepName = "profile3.Dimensions.AddLength"
12064: dimension5 = profile3.Dimensions.AddLength(line4)
12065: stepName = "profile3.Arcs2d.AddByCenterStartEnd"
12066: arc6 = profile3.Arcs2d.AddByCenterStartEnd(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.01, 0.0, 0.0, 0), Coordinate(profile3, 0.01, 0.0, 0.0, 1), Coordinate(profile3, -0.01, 0.0, 0.0, 0), Coordinate(profile3, -0.01, 0.0, 0.0, 1))
12067: stepName = "profile3.Dimensions.Constraint"
12068: profile3.Dimensions.Constraint = False
12069: stepName = "profile3.Dimensions.AddCircularDiameter"
12070: dimension7 = profile3.Dimensions.AddCircularDiameter(arc6)
12071: stepName = "profile3.Relations2d.AddKeypoint"
12072: profile3.Relations2d.AddKeypoint(line4, 1, arc6, 1)
12073: stepName = "profile3.Relations2d.AddFix"
12074: profile3.Relations2d.AddFix(line4)
12075: stepName = "profile3.End"
12076: validation8 = profile3.[End](12)
12077: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
12078: stepName = "profile3.Visible"
12079: profile3.Visible = False
12080: stepName = "helpers.BodyVolume"
12081: volume9 = BodyVolume(doc)
12082: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
12083: array261 = TypedArray("Profile", New Object() {profile3})
12084: model = doc.Models.AddFiniteExtrudedProtrusion(1, array261, PlaneSide(plane1, 2, 2), 0.03)
12085: stepName = "helpers.CheckFeature"
12086: CheckFeature(doc, model, volume9, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
12087: stepName = "model.ExtrudedProtrusions.Item"
12088: feature10 = model.ExtrudedProtrusions.Item(1)
12089: stepName = "helpers.BasePlane"
12090: plane11 = BasePlane(doc, "XZ")
12091: stepName = "doc.RefPlanes.AddParallelByDistance"
12092: plane12 = doc.RefPlanes.AddParallelByDistance(plane11, 0.03, PlaneSide(plane11, 1, 2))
12093: stepName = "doc.ProfileSets.Add"
12094: ps13 = doc.ProfileSets.Add()
12095: stepName = "ps13.Profiles.Add"
12096: profile14 = ps13.Profiles.Add(plane12)
12097: stepName = "profile14.Lines2d.AddBy2Points"
12098: line15 = profile14.Lines2d.AddBy2Points(Coordinate(profile14, -0.003, 0.03, 0.012, 0), Coordinate(profile14, -0.003, 0.03, 0.012, 1), Coordinate(profile14, 0.003, 0.03, 0.012, 0), Coordinate(profile14, 0.003, 0.03, 0.012, 1))
12099: stepName = "profile14.Lines2d.AddBy2Points"
12100: line16 = profile14.Lines2d.AddBy2Points(Coordinate(profile14, 0.003, 0.03, 0.012, 0), Coordinate(profile14, 0.003, 0.03, 0.012, 1), Coordinate(profile14, 0.003, 0.03, 0.018, 0), Coordinate(profile14, 0.003, 0.03, 0.018, 1))
12101: stepName = "profile14.Lines2d.AddBy2Points"
12102: line17 = profile14.Lines2d.AddBy2Points(Coordinate(profile14, 0.003, 0.03, 0.018, 0), Coordinate(profile14, 0.003, 0.03, 0.018, 1), Coordinate(profile14, -0.003, 0.03, 0.018, 0), Coordinate(profile14, -0.003, 0.03, 0.018, 1))
12103: stepName = "profile14.Lines2d.AddBy2Points"
12104: line18 = profile14.Lines2d.AddBy2Points(Coordinate(profile14, -0.003, 0.03, 0.018, 0), Coordinate(profile14, -0.003, 0.03, 0.018, 1), Coordinate(profile14, -0.003, 0.03, 0.012, 0), Coordinate(profile14, -0.003, 0.03, 0.012, 1))
12105: stepName = "profile14.Relations2d.AddKeypoint"
12106: profile14.Relations2d.AddKeypoint(line15, 1, line16, 0)
12107: stepName = "profile14.Relations2d.AddKeypoint"
12108: profile14.Relations2d.AddKeypoint(line16, 1, line17, 0)
12109: stepName = "profile14.Relations2d.AddKeypoint"
12110: profile14.Relations2d.AddKeypoint(line17, 1, line18, 0)
12111: stepName = "profile14.Relations2d.AddKeypoint"
12112: profile14.Relations2d.AddKeypoint(line18, 1, line15, 0)
12113: stepName = "profile14.Relations2d.AddFix"
12114: profile14.Relations2d.AddFix(line15)
12115: stepName = "profile14.Relations2d.AddFix"
12116: profile14.Relations2d.AddFix(line17)
12117: stepName = "profile14.Dimensions.Constraint"
12118: profile14.Dimensions.Constraint = False
12119: stepName = "profile14.Dimensions.AddLength"
12120: dimension19 = profile14.Dimensions.AddLength(line15)
12121: stepName = "profile14.Dimensions.AddLength"
12122: dimension20 = profile14.Dimensions.AddLength(line16)
12123: stepName = "profile14.End"
12124: validation21 = profile14.[End](12)
12125: If CInt(validation21) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation21))
12126: stepName = "profile14.Visible"
12127: profile14.Visible = False
12128: stepName = "helpers.FaceAt"
12129: face23 = FaceAt(model, 0.0, 0.01, 0.015, 0, 1, 0)
12130: stepName = "helpers.FromToFace"
12131: feature22 = FromToFace(model, "ExtrudedProtrusions", profile14, plane12, face23, PlaneSide(plane12, 1, 1))
            Case "X11b"
12133: stepName = "helpers.BasePlane"
12134: plane1 = BasePlane(doc, "XY")
12135: stepName = "doc.ProfileSets.Add"
12136: ps2 = doc.ProfileSets.Add()
12137: stepName = "ps2.Profiles.Add"
12138: profile3 = ps2.Profiles.Add(plane1)
12139: stepName = "profile3.Lines2d.AddBy2Points"
12140: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.0, 0.0, 0), Coordinate(profile3, -0.01, 0.0, 0.0, 1), Coordinate(profile3, 0.01, 0.0, 0.0, 0), Coordinate(profile3, 0.01, 0.0, 0.0, 1))
12141: stepName = "profile3.Dimensions.Constraint"
12142: profile3.Dimensions.Constraint = False
12143: stepName = "profile3.Dimensions.AddLength"
12144: dimension5 = profile3.Dimensions.AddLength(line4)
12145: stepName = "profile3.Arcs2d.AddByCenterStartEnd"
12146: arc6 = profile3.Arcs2d.AddByCenterStartEnd(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.01, 0.0, 0.0, 0), Coordinate(profile3, 0.01, 0.0, 0.0, 1), Coordinate(profile3, -0.01, 0.0, 0.0, 0), Coordinate(profile3, -0.01, 0.0, 0.0, 1))
12147: stepName = "profile3.Dimensions.Constraint"
12148: profile3.Dimensions.Constraint = False
12149: stepName = "profile3.Dimensions.AddCircularDiameter"
12150: dimension7 = profile3.Dimensions.AddCircularDiameter(arc6)
12151: stepName = "profile3.Relations2d.AddKeypoint"
12152: profile3.Relations2d.AddKeypoint(line4, 1, arc6, 1)
12153: stepName = "profile3.Relations2d.AddFix"
12154: profile3.Relations2d.AddFix(line4)
12155: stepName = "profile3.End"
12156: validation8 = profile3.[End](12)
12157: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
12158: stepName = "profile3.Visible"
12159: profile3.Visible = False
12160: stepName = "helpers.BodyVolume"
12161: volume9 = BodyVolume(doc)
12162: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
12163: array262 = TypedArray("Profile", New Object() {profile3})
12164: model = doc.Models.AddFiniteExtrudedProtrusion(1, array262, PlaneSide(plane1, 2, 2), 0.03)
12165: stepName = "helpers.CheckFeature"
12166: CheckFeature(doc, model, volume9, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
12167: stepName = "model.ExtrudedProtrusions.Item"
12168: feature10 = model.ExtrudedProtrusions.Item(1)
12169: stepName = "helpers.BasePlane"
12170: plane11 = BasePlane(doc, "XZ")
12171: stepName = "doc.RefPlanes.AddParallelByDistance"
12172: plane12 = doc.RefPlanes.AddParallelByDistance(plane11, 0.03, PlaneSide(plane11, 1, 2))
12173: stepName = "doc.ProfileSets.Add"
12174: ps13 = doc.ProfileSets.Add()
12175: stepName = "ps13.Profiles.Add"
12176: profile14 = ps13.Profiles.Add(plane12)
12177: stepName = "profile14.Lines2d.AddBy2Points"
12178: line15 = profile14.Lines2d.AddBy2Points(Coordinate(profile14, -0.003, 0.03, 0.012, 0), Coordinate(profile14, -0.003, 0.03, 0.012, 1), Coordinate(profile14, 0.003, 0.03, 0.012, 0), Coordinate(profile14, 0.003, 0.03, 0.012, 1))
12179: stepName = "profile14.Lines2d.AddBy2Points"
12180: line16 = profile14.Lines2d.AddBy2Points(Coordinate(profile14, 0.003, 0.03, 0.012, 0), Coordinate(profile14, 0.003, 0.03, 0.012, 1), Coordinate(profile14, 0.003, 0.03, 0.018, 0), Coordinate(profile14, 0.003, 0.03, 0.018, 1))
12181: stepName = "profile14.Lines2d.AddBy2Points"
12182: line17 = profile14.Lines2d.AddBy2Points(Coordinate(profile14, 0.003, 0.03, 0.018, 0), Coordinate(profile14, 0.003, 0.03, 0.018, 1), Coordinate(profile14, -0.003, 0.03, 0.018, 0), Coordinate(profile14, -0.003, 0.03, 0.018, 1))
12183: stepName = "profile14.Lines2d.AddBy2Points"
12184: line18 = profile14.Lines2d.AddBy2Points(Coordinate(profile14, -0.003, 0.03, 0.018, 0), Coordinate(profile14, -0.003, 0.03, 0.018, 1), Coordinate(profile14, -0.003, 0.03, 0.012, 0), Coordinate(profile14, -0.003, 0.03, 0.012, 1))
12185: stepName = "profile14.Relations2d.AddKeypoint"
12186: profile14.Relations2d.AddKeypoint(line15, 1, line16, 0)
12187: stepName = "profile14.Relations2d.AddKeypoint"
12188: profile14.Relations2d.AddKeypoint(line16, 1, line17, 0)
12189: stepName = "profile14.Relations2d.AddKeypoint"
12190: profile14.Relations2d.AddKeypoint(line17, 1, line18, 0)
12191: stepName = "profile14.Relations2d.AddKeypoint"
12192: profile14.Relations2d.AddKeypoint(line18, 1, line15, 0)
12193: stepName = "profile14.Relations2d.AddFix"
12194: profile14.Relations2d.AddFix(line15)
12195: stepName = "profile14.Relations2d.AddFix"
12196: profile14.Relations2d.AddFix(line17)
12197: stepName = "profile14.Dimensions.Constraint"
12198: profile14.Dimensions.Constraint = False
12199: stepName = "profile14.Dimensions.AddLength"
12200: dimension19 = profile14.Dimensions.AddLength(line15)
12201: stepName = "profile14.Dimensions.AddLength"
12202: dimension20 = profile14.Dimensions.AddLength(line16)
12203: stepName = "profile14.End"
12204: validation21 = profile14.[End](12)
12205: If CInt(validation21) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation21))
12206: stepName = "profile14.Visible"
12207: profile14.Visible = False
12208: stepName = "helpers.FaceAt"
12209: face23 = FaceAt(model, 0.0, 0.0, 0.015, 0, -1, 0)
12210: stepName = "helpers.FromToFace"
12211: feature22 = FromToFace(model, "ExtrudedProtrusions", profile14, plane12, face23, PlaneSide(plane12, 1, 1))
            Case "X12a"
12213: stepName = "helpers.BasePlane"
12214: plane1 = BasePlane(doc, "XY")
12215: stepName = "doc.ProfileSets.Add"
12216: ps2 = doc.ProfileSets.Add()
12217: stepName = "ps2.Profiles.Add"
12218: profile3 = ps2.Profiles.Add(plane1)
12219: stepName = "profile3.Lines2d.AddBy2Points"
12220: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.03, -0.02, 0.0, 0), Coordinate(profile3, -0.03, -0.02, 0.0, 1), Coordinate(profile3, 0.03, -0.02, 0.0, 0), Coordinate(profile3, 0.03, -0.02, 0.0, 1))
12221: stepName = "profile3.Lines2d.AddBy2Points"
12222: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, -0.02, 0.0, 0), Coordinate(profile3, 0.03, -0.02, 0.0, 1), Coordinate(profile3, 0.03, 0.02, 0.0, 0), Coordinate(profile3, 0.03, 0.02, 0.0, 1))
12223: stepName = "profile3.Lines2d.AddBy2Points"
12224: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.02, 0.0, 0), Coordinate(profile3, 0.03, 0.02, 0.0, 1), Coordinate(profile3, -0.03, 0.02, 0.0, 0), Coordinate(profile3, -0.03, 0.02, 0.0, 1))
12225: stepName = "profile3.Lines2d.AddBy2Points"
12226: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.03, 0.02, 0.0, 0), Coordinate(profile3, -0.03, 0.02, 0.0, 1), Coordinate(profile3, -0.03, -0.02, 0.0, 0), Coordinate(profile3, -0.03, -0.02, 0.0, 1))
12227: stepName = "profile3.Relations2d.AddKeypoint"
12228: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
12229: stepName = "profile3.Relations2d.AddKeypoint"
12230: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
12231: stepName = "profile3.Relations2d.AddKeypoint"
12232: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
12233: stepName = "profile3.Relations2d.AddKeypoint"
12234: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
12235: stepName = "profile3.Relations2d.AddFix"
12236: profile3.Relations2d.AddFix(line4)
12237: stepName = "profile3.Relations2d.AddFix"
12238: profile3.Relations2d.AddFix(line6)
12239: stepName = "profile3.Dimensions.Constraint"
12240: profile3.Dimensions.Constraint = False
12241: stepName = "profile3.Dimensions.AddLength"
12242: dimension8 = profile3.Dimensions.AddLength(line4)
12243: stepName = "profile3.Dimensions.AddLength"
12244: dimension9 = profile3.Dimensions.AddLength(line5)
12245: stepName = "profile3.End"
12246: validation10 = profile3.[End](12)
12247: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
12248: stepName = "profile3.Visible"
12249: profile3.Visible = False
12250: stepName = "helpers.BodyVolume"
12251: volume11 = BodyVolume(doc)
12252: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
12253: array263 = TypedArray("Profile", New Object() {profile3})
12254: model = doc.Models.AddFiniteExtrudedProtrusion(1, array263, PlaneSide(plane1, 2, 2), 0.005)
12255: stepName = "helpers.CheckFeature"
12256: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
12257: stepName = "model.ExtrudedProtrusions.Item"
12258: feature12 = model.ExtrudedProtrusions.Item(1)
12259: stepName = "helpers.FaceAt"
12260: face13 = FaceAt(model, 0.0, 0.0, 0.005, 0, 0, 1)
12261: stepName = "doc.RefPlanes.AddParallelByDistance"
12262: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
12263: stepName = "doc.ProfileSets.Add"
12264: ps15 = doc.ProfileSets.Add()
12265: stepName = "ps15.Profiles.Add"
12266: profile16 = ps15.Profiles.Add(plane14)
12267: stepName = "profile16.Holes2d.Add"
12268: point17 = profile16.Holes2d.Add(Coordinate(profile16, 0.0, 0.0, 0.005, 0), Coordinate(profile16, 0.0, 0.0, 0.005, 1))
12269: stepName = "profile16.End"
12270: validation18 = profile16.[End](1)
12271: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
12272: stepName = "profile16.Visible"
12273: profile16.Visible = False
12274: stepName = "doc.HoleDataCollection.Add"
12275: holedata19 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.004, 0.0, 0.0, 0.0, 0.0, 0)
12276: stepName = "helpers.BodyVolume"
12277: volume21 = BodyVolume(doc)
12278: stepName = "model.Holes.AddThroughAll"
12279: hole20 = model.Holes.AddThroughAll(profile16, 1, holedata19)
12280: stepName = "helpers.CheckFeature"
12281: CheckFeature(doc, hole20, volume21, "change", "model.Holes.AddThroughAll", False)
12282: stepName = "helpers.BasePlane"
12283: plane22 = BasePlane(doc, "XY")
12284: stepName = "helpers.BodyVolume"
12285: volume24 = BodyVolume(doc)
12286: stepName = "model.Patterns.AddByRectangular"
12287: array264 = TypedArray("Hole", New Object() {hole20})
12288: pattern23 = model.Patterns.AddByRectangular(1, array264, plane22, 3, 2, 0.01, 0.01, 0, ApiConstant("PatternOffsetTypeConstants", "sePatternFixedOffset"), 0)
12289: stepName = "helpers.CheckFeature"
12290: CheckFeature(doc, pattern23, volume24, "change", "model.Patterns.AddByRectangular", False)
            Case "X12b"
12292: stepName = "helpers.BasePlane"
12293: plane1 = BasePlane(doc, "XY")
12294: stepName = "doc.ProfileSets.Add"
12295: ps2 = doc.ProfileSets.Add()
12296: stepName = "ps2.Profiles.Add"
12297: profile3 = ps2.Profiles.Add(plane1)
12298: stepName = "profile3.Lines2d.AddBy2Points"
12299: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.03, -0.02, 0.0, 0), Coordinate(profile3, -0.03, -0.02, 0.0, 1), Coordinate(profile3, 0.03, -0.02, 0.0, 0), Coordinate(profile3, 0.03, -0.02, 0.0, 1))
12300: stepName = "profile3.Lines2d.AddBy2Points"
12301: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, -0.02, 0.0, 0), Coordinate(profile3, 0.03, -0.02, 0.0, 1), Coordinate(profile3, 0.03, 0.02, 0.0, 0), Coordinate(profile3, 0.03, 0.02, 0.0, 1))
12302: stepName = "profile3.Lines2d.AddBy2Points"
12303: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.02, 0.0, 0), Coordinate(profile3, 0.03, 0.02, 0.0, 1), Coordinate(profile3, -0.03, 0.02, 0.0, 0), Coordinate(profile3, -0.03, 0.02, 0.0, 1))
12304: stepName = "profile3.Lines2d.AddBy2Points"
12305: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.03, 0.02, 0.0, 0), Coordinate(profile3, -0.03, 0.02, 0.0, 1), Coordinate(profile3, -0.03, -0.02, 0.0, 0), Coordinate(profile3, -0.03, -0.02, 0.0, 1))
12306: stepName = "profile3.Relations2d.AddKeypoint"
12307: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
12308: stepName = "profile3.Relations2d.AddKeypoint"
12309: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
12310: stepName = "profile3.Relations2d.AddKeypoint"
12311: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
12312: stepName = "profile3.Relations2d.AddKeypoint"
12313: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
12314: stepName = "profile3.Relations2d.AddFix"
12315: profile3.Relations2d.AddFix(line4)
12316: stepName = "profile3.Relations2d.AddFix"
12317: profile3.Relations2d.AddFix(line6)
12318: stepName = "profile3.Dimensions.Constraint"
12319: profile3.Dimensions.Constraint = False
12320: stepName = "profile3.Dimensions.AddLength"
12321: dimension8 = profile3.Dimensions.AddLength(line4)
12322: stepName = "profile3.Dimensions.AddLength"
12323: dimension9 = profile3.Dimensions.AddLength(line5)
12324: stepName = "profile3.End"
12325: validation10 = profile3.[End](12)
12326: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
12327: stepName = "profile3.Visible"
12328: profile3.Visible = False
12329: stepName = "helpers.BodyVolume"
12330: volume11 = BodyVolume(doc)
12331: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
12332: array265 = TypedArray("Profile", New Object() {profile3})
12333: model = doc.Models.AddFiniteExtrudedProtrusion(1, array265, PlaneSide(plane1, 2, 2), 0.005)
12334: stepName = "helpers.CheckFeature"
12335: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
12336: stepName = "model.ExtrudedProtrusions.Item"
12337: feature12 = model.ExtrudedProtrusions.Item(1)
12338: stepName = "helpers.FaceAt"
12339: face13 = FaceAt(model, 0.0, 0.0, 0.005, 0, 0, 1)
12340: stepName = "doc.RefPlanes.AddParallelByDistance"
12341: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
12342: stepName = "doc.ProfileSets.Add"
12343: ps15 = doc.ProfileSets.Add()
12344: stepName = "ps15.Profiles.Add"
12345: profile16 = ps15.Profiles.Add(plane14)
12346: stepName = "profile16.Holes2d.Add"
12347: point17 = profile16.Holes2d.Add(Coordinate(profile16, 0.0, 0.0, 0.005, 0), Coordinate(profile16, 0.0, 0.0, 0.005, 1))
12348: stepName = "profile16.End"
12349: validation18 = profile16.[End](1)
12350: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
12351: stepName = "profile16.Visible"
12352: profile16.Visible = False
12353: stepName = "doc.HoleDataCollection.Add"
12354: holedata19 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.004, 0.0, 0.0, 0.0, 0.0, 0)
12355: stepName = "helpers.BodyVolume"
12356: volume21 = BodyVolume(doc)
12357: stepName = "model.Holes.AddThroughAll"
12358: hole20 = model.Holes.AddThroughAll(profile16, 1, holedata19)
12359: stepName = "helpers.CheckFeature"
12360: CheckFeature(doc, hole20, volume21, "change", "model.Holes.AddThroughAll", False)
12361: stepName = "helpers.BasePlane"
12362: plane22 = BasePlane(doc, "XY")
12363: stepName = "helpers.BodyVolume"
12364: volume24 = BodyVolume(doc)
12365: stepName = "model.Patterns.AddByRectangular"
12366: array266 = TypedArray("Hole", New Object() {hole20})
12367: pattern23 = model.Patterns.AddByRectangular(1, array266, plane22, 3, 2, 0.01, 0.01, 0, ApiConstant("PatternOffsetTypeConstants", "sePatternFixedOffset"), 5)
12368: stepName = "helpers.CheckFeature"
12369: CheckFeature(doc, pattern23, volume24, "change", "model.Patterns.AddByRectangular", False)
12370: stepName = "helpers.CheckHolePattern"
12371: CheckHolePattern(model, 0.004, -0.02, 0.0, 0.0, 0.01)
            Case "X12c"
12373: stepName = "helpers.BasePlane"
12374: plane1 = BasePlane(doc, "XY")
12375: stepName = "doc.ProfileSets.Add"
12376: ps2 = doc.ProfileSets.Add()
12377: stepName = "ps2.Profiles.Add"
12378: profile3 = ps2.Profiles.Add(plane1)
12379: stepName = "profile3.Lines2d.AddBy2Points"
12380: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.03, -0.02, 0.0, 0), Coordinate(profile3, -0.03, -0.02, 0.0, 1), Coordinate(profile3, 0.03, -0.02, 0.0, 0), Coordinate(profile3, 0.03, -0.02, 0.0, 1))
12381: stepName = "profile3.Lines2d.AddBy2Points"
12382: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, -0.02, 0.0, 0), Coordinate(profile3, 0.03, -0.02, 0.0, 1), Coordinate(profile3, 0.03, 0.02, 0.0, 0), Coordinate(profile3, 0.03, 0.02, 0.0, 1))
12383: stepName = "profile3.Lines2d.AddBy2Points"
12384: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.02, 0.0, 0), Coordinate(profile3, 0.03, 0.02, 0.0, 1), Coordinate(profile3, -0.03, 0.02, 0.0, 0), Coordinate(profile3, -0.03, 0.02, 0.0, 1))
12385: stepName = "profile3.Lines2d.AddBy2Points"
12386: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.03, 0.02, 0.0, 0), Coordinate(profile3, -0.03, 0.02, 0.0, 1), Coordinate(profile3, -0.03, -0.02, 0.0, 0), Coordinate(profile3, -0.03, -0.02, 0.0, 1))
12387: stepName = "profile3.Relations2d.AddKeypoint"
12388: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
12389: stepName = "profile3.Relations2d.AddKeypoint"
12390: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
12391: stepName = "profile3.Relations2d.AddKeypoint"
12392: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
12393: stepName = "profile3.Relations2d.AddKeypoint"
12394: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
12395: stepName = "profile3.Relations2d.AddFix"
12396: profile3.Relations2d.AddFix(line4)
12397: stepName = "profile3.Relations2d.AddFix"
12398: profile3.Relations2d.AddFix(line6)
12399: stepName = "profile3.Dimensions.Constraint"
12400: profile3.Dimensions.Constraint = False
12401: stepName = "profile3.Dimensions.AddLength"
12402: dimension8 = profile3.Dimensions.AddLength(line4)
12403: stepName = "profile3.Dimensions.AddLength"
12404: dimension9 = profile3.Dimensions.AddLength(line5)
12405: stepName = "profile3.End"
12406: validation10 = profile3.[End](12)
12407: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
12408: stepName = "profile3.Visible"
12409: profile3.Visible = False
12410: stepName = "helpers.BodyVolume"
12411: volume11 = BodyVolume(doc)
12412: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
12413: array267 = TypedArray("Profile", New Object() {profile3})
12414: model = doc.Models.AddFiniteExtrudedProtrusion(1, array267, PlaneSide(plane1, 2, 2), 0.005)
12415: stepName = "helpers.CheckFeature"
12416: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
12417: stepName = "model.ExtrudedProtrusions.Item"
12418: feature12 = model.ExtrudedProtrusions.Item(1)
12419: stepName = "helpers.FaceAt"
12420: face13 = FaceAt(model, 0.0, 0.0, 0.005, 0, 0, 1)
12421: stepName = "doc.RefPlanes.AddParallelByDistance"
12422: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
12423: stepName = "doc.ProfileSets.Add"
12424: ps15 = doc.ProfileSets.Add()
12425: stepName = "ps15.Profiles.Add"
12426: profile16 = ps15.Profiles.Add(plane14)
12427: stepName = "profile16.Holes2d.Add"
12428: point17 = profile16.Holes2d.Add(Coordinate(profile16, 0.0, 0.0, 0.005, 0), Coordinate(profile16, 0.0, 0.0, 0.005, 1))
12429: stepName = "profile16.End"
12430: validation18 = profile16.[End](1)
12431: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
12432: stepName = "profile16.Visible"
12433: profile16.Visible = False
12434: stepName = "doc.HoleDataCollection.Add"
12435: holedata19 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.004, 0.0, 0.0, 0.0, 0.0, 0)
12436: stepName = "helpers.BodyVolume"
12437: volume21 = BodyVolume(doc)
12438: stepName = "model.Holes.AddThroughAll"
12439: hole20 = model.Holes.AddThroughAll(profile16, 1, holedata19)
12440: stepName = "helpers.CheckFeature"
12441: CheckFeature(doc, hole20, volume21, "change", "model.Holes.AddThroughAll", False)
12442: stepName = "helpers.BasePlane"
12443: plane22 = BasePlane(doc, "XY")
12444: stepName = "helpers.BodyVolume"
12445: volume24 = BodyVolume(doc)
12446: stepName = "model.Patterns.AddByRectangular"
12447: array268 = TypedArray("Hole", New Object() {hole20})
12448: pattern23 = model.Patterns.AddByRectangular(1, array268, plane22, 3, 2, 0.01, 0.01, 0, ApiConstant("PatternOffsetTypeConstants", "sePatternFixedOffset"), 2)
12449: stepName = "helpers.CheckFeature"
12450: CheckFeature(doc, pattern23, volume24, "change", "model.Patterns.AddByRectangular", False)
12451: stepName = "helpers.CheckHolePattern"
12452: CheckHolePattern(model, 0.004, 0.0, 0.02, -0.01, 0.0)
            Case "X13a"
12454: stepName = "helpers.BasePlane"
12455: plane1 = BasePlane(doc, "XZ")
12456: stepName = "doc.ProfileSets.Add"
12457: ps2 = doc.ProfileSets.Add()
12458: stepName = "ps2.Profiles.Add"
12459: profile3 = ps2.Profiles.Add(plane1)
12460: stepName = "profile3.Lines2d.AddBy2Points"
12461: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1))
12462: stepName = "profile3.Lines2d.AddBy2Points"
12463: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.04, 0), Coordinate(profile3, 0.03, 0.0, 0.04, 1))
12464: stepName = "profile3.Lines2d.AddBy2Points"
12465: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.0, 0.04, 0), Coordinate(profile3, 0.03, 0.0, 0.04, 1), Coordinate(profile3, 0.02, 0.0, 0.04, 0), Coordinate(profile3, 0.02, 0.0, 0.04, 1))
12466: stepName = "profile3.Lines2d.AddBy2Points"
12467: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.0, 0.04, 0), Coordinate(profile3, 0.02, 0.0, 0.04, 1), Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1))
12468: stepName = "profile3.Relations2d.AddKeypoint"
12469: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
12470: stepName = "profile3.Relations2d.AddKeypoint"
12471: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
12472: stepName = "profile3.Relations2d.AddKeypoint"
12473: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
12474: stepName = "profile3.Relations2d.AddKeypoint"
12475: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
12476: stepName = "profile3.Relations2d.AddFix"
12477: profile3.Relations2d.AddFix(line4)
12478: stepName = "profile3.Relations2d.AddFix"
12479: profile3.Relations2d.AddFix(line6)
12480: stepName = "profile3.Dimensions.Constraint"
12481: profile3.Dimensions.Constraint = False
12482: stepName = "profile3.Dimensions.AddLength"
12483: dimension8 = profile3.Dimensions.AddLength(line4)
12484: stepName = "profile3.Dimensions.AddLength"
12485: dimension9 = profile3.Dimensions.AddLength(line5)
12486: stepName = "profile3.End"
12487: validation10 = profile3.[End](12)
12488: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
12489: stepName = "profile3.Visible"
12490: profile3.Visible = False
12491: stepName = "profile3.Lines2d.AddBy2Points"
12492: axisline11 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.1, 0), Coordinate(profile3, 0.0, 0.0, 0.1, 1))
12493: stepName = "profile3.SetAxisOfRevolution"
12494: axis12 = profile3.SetAxisOfRevolution(axisline11)
12495: stepName = "helpers.BodyVolume"
12496: volume13 = BodyVolume(doc)
12497: stepName = "doc.Models.AddFiniteRevolvedProtrusion"
12498: array269 = TypedArray("Profile", New Object() {profile3})
12499: model = doc.Models.AddFiniteRevolvedProtrusion(1, array269, axis12, 2, 4.71238898038469)
12500: stepName = "helpers.CheckFeature"
12501: CheckFeature(doc, model, volume13, "add", "doc.Models.AddFiniteRevolvedProtrusion", True)
12502: stepName = "model.RevolvedProtrusions.Item"
12503: feature14 = model.RevolvedProtrusions.Item(1)
            Case "X13b"
12505: stepName = "helpers.BasePlane"
12506: plane1 = BasePlane(doc, "XZ")
12507: stepName = "doc.ProfileSets.Add"
12508: ps2 = doc.ProfileSets.Add()
12509: stepName = "ps2.Profiles.Add"
12510: profile3 = ps2.Profiles.Add(plane1)
12511: stepName = "profile3.Lines2d.AddBy2Points"
12512: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1))
12513: stepName = "profile3.Lines2d.AddBy2Points"
12514: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.04, 0), Coordinate(profile3, 0.03, 0.0, 0.04, 1))
12515: stepName = "profile3.Lines2d.AddBy2Points"
12516: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.0, 0.04, 0), Coordinate(profile3, 0.03, 0.0, 0.04, 1), Coordinate(profile3, 0.02, 0.0, 0.04, 0), Coordinate(profile3, 0.02, 0.0, 0.04, 1))
12517: stepName = "profile3.Lines2d.AddBy2Points"
12518: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.0, 0.04, 0), Coordinate(profile3, 0.02, 0.0, 0.04, 1), Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1))
12519: stepName = "profile3.Relations2d.AddKeypoint"
12520: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
12521: stepName = "profile3.Relations2d.AddKeypoint"
12522: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
12523: stepName = "profile3.Relations2d.AddKeypoint"
12524: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
12525: stepName = "profile3.Relations2d.AddKeypoint"
12526: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
12527: stepName = "profile3.Relations2d.AddFix"
12528: profile3.Relations2d.AddFix(line4)
12529: stepName = "profile3.Relations2d.AddFix"
12530: profile3.Relations2d.AddFix(line6)
12531: stepName = "profile3.Dimensions.Constraint"
12532: profile3.Dimensions.Constraint = False
12533: stepName = "profile3.Dimensions.AddLength"
12534: dimension8 = profile3.Dimensions.AddLength(line4)
12535: stepName = "profile3.Dimensions.AddLength"
12536: dimension9 = profile3.Dimensions.AddLength(line5)
12537: stepName = "profile3.End"
12538: validation10 = profile3.[End](12)
12539: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
12540: stepName = "profile3.Visible"
12541: profile3.Visible = False
12542: stepName = "profile3.Lines2d.AddBy2Points"
12543: axisline11 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.1, 0), Coordinate(profile3, 0.0, 0.0, 0.1, 1))
12544: stepName = "profile3.SetAxisOfRevolution"
12545: axis12 = profile3.SetAxisOfRevolution(axisline11)
12546: stepName = "helpers.BodyVolume"
12547: volume13 = BodyVolume(doc)
12548: stepName = "doc.Models.AddFiniteRevolvedProtrusion"
12549: array270 = TypedArray("Profile", New Object() {profile3})
12550: model = doc.Models.AddFiniteRevolvedProtrusion(1, array270, axis12, 1, 4.71238898038469)
12551: stepName = "helpers.CheckFeature"
12552: CheckFeature(doc, model, volume13, "add", "doc.Models.AddFiniteRevolvedProtrusion", True)
12553: stepName = "model.RevolvedProtrusions.Item"
12554: feature14 = model.RevolvedProtrusions.Item(1)
            Case "X14a"
12556: stepName = "helpers.BasePlane"
12557: plane1 = BasePlane(doc, "XY")
12558: stepName = "doc.ProfileSets.Add"
12559: ps2 = doc.ProfileSets.Add()
12560: stepName = "ps2.Profiles.Add"
12561: profile3 = ps2.Profiles.Add(plane1)
12562: stepName = "profile3.Lines2d.AddBy2Points"
12563: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
12564: stepName = "profile3.Lines2d.AddBy2Points"
12565: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
12566: stepName = "profile3.Lines2d.AddBy2Points"
12567: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
12568: stepName = "profile3.Lines2d.AddBy2Points"
12569: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
12570: stepName = "profile3.Relations2d.AddKeypoint"
12571: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
12572: stepName = "profile3.Relations2d.AddKeypoint"
12573: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
12574: stepName = "profile3.Relations2d.AddKeypoint"
12575: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
12576: stepName = "profile3.Relations2d.AddKeypoint"
12577: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
12578: stepName = "profile3.Relations2d.AddFix"
12579: profile3.Relations2d.AddFix(line4)
12580: stepName = "profile3.Relations2d.AddFix"
12581: profile3.Relations2d.AddFix(line6)
12582: stepName = "profile3.Dimensions.Constraint"
12583: profile3.Dimensions.Constraint = False
12584: stepName = "profile3.Dimensions.AddLength"
12585: dimension8 = profile3.Dimensions.AddLength(line4)
12586: stepName = "profile3.Dimensions.AddLength"
12587: dimension9 = profile3.Dimensions.AddLength(line5)
12588: stepName = "profile3.End"
12589: validation10 = profile3.[End](12)
12590: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
12591: stepName = "profile3.Visible"
12592: profile3.Visible = False
12593: stepName = "helpers.BodyVolume"
12594: volume11 = BodyVolume(doc)
12595: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
12596: array271 = TypedArray("Profile", New Object() {profile3})
12597: model = doc.Models.AddFiniteExtrudedProtrusion(1, array271, PlaneSide(plane1, 2, 2), 0.01)
12598: stepName = "helpers.CheckFeature"
12599: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
12600: stepName = "model.ExtrudedProtrusions.Item"
12601: feature12 = model.ExtrudedProtrusions.Item(1)
12602: stepName = "helpers.FaceAt"
12603: face13 = FaceAt(model, 0.0, 0.015, 0.005, 0, 1, 0)
12604: stepName = "doc.RefPlanes.AddParallelByDistance"
12605: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
12606: stepName = "doc.ProfileSets.Add"
12607: ps15 = doc.ProfileSets.Add()
12608: stepName = "ps15.Profiles.Add"
12609: profile16 = ps15.Profiles.Add(plane14)
12610: stepName = "profile16.Lines2d.AddBy2Points"
12611: line17 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, -0.0025, 0.015, 0.0025, 0), Coordinate(profile16, -0.0025, 0.015, 0.0025, 1), Coordinate(profile16, 0.0025, 0.015, 0.0025, 0), Coordinate(profile16, 0.0025, 0.015, 0.0025, 1))
12612: stepName = "profile16.Lines2d.AddBy2Points"
12613: line18 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, 0.0025, 0.015, 0.0025, 0), Coordinate(profile16, 0.0025, 0.015, 0.0025, 1), Coordinate(profile16, 0.0025, 0.015, 0.0075, 0), Coordinate(profile16, 0.0025, 0.015, 0.0075, 1))
12614: stepName = "profile16.Lines2d.AddBy2Points"
12615: line19 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, 0.0025, 0.015, 0.0075, 0), Coordinate(profile16, 0.0025, 0.015, 0.0075, 1), Coordinate(profile16, -0.0025, 0.015, 0.0075, 0), Coordinate(profile16, -0.0025, 0.015, 0.0075, 1))
12616: stepName = "profile16.Lines2d.AddBy2Points"
12617: line20 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, -0.0025, 0.015, 0.0075, 0), Coordinate(profile16, -0.0025, 0.015, 0.0075, 1), Coordinate(profile16, -0.0025, 0.015, 0.0025, 0), Coordinate(profile16, -0.0025, 0.015, 0.0025, 1))
12618: stepName = "profile16.Relations2d.AddKeypoint"
12619: profile16.Relations2d.AddKeypoint(line17, 1, line18, 0)
12620: stepName = "profile16.Relations2d.AddKeypoint"
12621: profile16.Relations2d.AddKeypoint(line18, 1, line19, 0)
12622: stepName = "profile16.Relations2d.AddKeypoint"
12623: profile16.Relations2d.AddKeypoint(line19, 1, line20, 0)
12624: stepName = "profile16.Relations2d.AddKeypoint"
12625: profile16.Relations2d.AddKeypoint(line20, 1, line17, 0)
12626: stepName = "profile16.Relations2d.AddFix"
12627: profile16.Relations2d.AddFix(line17)
12628: stepName = "profile16.Relations2d.AddFix"
12629: profile16.Relations2d.AddFix(line19)
12630: stepName = "profile16.Dimensions.Constraint"
12631: profile16.Dimensions.Constraint = False
12632: stepName = "profile16.Dimensions.AddLength"
12633: dimension21 = profile16.Dimensions.AddLength(line17)
12634: stepName = "profile16.Dimensions.AddLength"
12635: dimension22 = profile16.Dimensions.AddLength(line18)
12636: stepName = "profile16.End"
12637: validation23 = profile16.[End](1)
12638: If CInt(validation23) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation23))
12639: stepName = "profile16.Visible"
12640: profile16.Visible = False
12641: stepName = "helpers.BodyVolume"
12642: volume25 = BodyVolume(doc)
12643: stepName = "model.ExtrudedProtrusions.AddFinite"
12644: feature24 = model.ExtrudedProtrusions.AddFinite(profile16, 1, PlaneSide(plane14, 1, 2), 0.005)
12645: stepName = "helpers.CheckFeature"
12646: CheckFeature(doc, feature24, volume25, "add", "model.ExtrudedProtrusions.AddFinite", False)
12647: stepName = "helpers.EdgeAt"
12648: edge26 = EdgeAt(model, -0.0025, 0.0175, 0.0025, 1)
12649: stepName = "helpers.EdgeAt"
12650: edge27 = EdgeAt(model, -0.0025, 0.0175, 0.0075, 1)
12651: stepName = "helpers.EdgeAt"
12652: edge28 = EdgeAt(model, 0.0025, 0.0175, 0.0025, 1)
12653: stepName = "helpers.EdgeAt"
12654: edge29 = EdgeAt(model, 0.0025, 0.0175, 0.0075, 1)
12655: stepName = "helpers.BodyVolume"
12656: volume31 = BodyVolume(doc)
12657: stepName = "model.Rounds.Add"
12658: array272 = TypedArray("Edge", New Object() {edge26, edge27, edge28, edge29})
12659: array273 = TypedArray("Double", New Object() {0.001, 0.001, 0.001, 0.001})
12660: round30 = model.Rounds.Add(4, array272, array273)
12661: stepName = "helpers.CheckFeature"
12662: CheckFeature(doc, round30, volume31, "change", "model.Rounds.Add", False)
12663: stepName = "helpers.BasePlane"
12664: plane32 = BasePlane(doc, "XZ")
12665: stepName = "helpers.BodyVolume"
12666: volume34 = BodyVolume(doc)
12667: stepName = "model.MirrorCopies.Add"
12668: array274 = TypedArray("Object", New Object() {feature24, round30})
12669: mirror33 = model.MirrorCopies.Add(plane32, 2, array274)
12670: stepName = "helpers.CheckFeature"
12671: CheckFeature(doc, mirror33, volume34, "change", "model.MirrorCopies.Add", False)
            Case "X14b"
12673: stepName = "helpers.BasePlane"
12674: plane1 = BasePlane(doc, "XY")
12675: stepName = "doc.ProfileSets.Add"
12676: ps2 = doc.ProfileSets.Add()
12677: stepName = "ps2.Profiles.Add"
12678: profile3 = ps2.Profiles.Add(plane1)
12679: stepName = "profile3.Lines2d.AddBy2Points"
12680: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
12681: stepName = "profile3.Lines2d.AddBy2Points"
12682: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
12683: stepName = "profile3.Lines2d.AddBy2Points"
12684: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
12685: stepName = "profile3.Lines2d.AddBy2Points"
12686: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
12687: stepName = "profile3.Relations2d.AddKeypoint"
12688: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
12689: stepName = "profile3.Relations2d.AddKeypoint"
12690: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
12691: stepName = "profile3.Relations2d.AddKeypoint"
12692: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
12693: stepName = "profile3.Relations2d.AddKeypoint"
12694: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
12695: stepName = "profile3.Relations2d.AddFix"
12696: profile3.Relations2d.AddFix(line4)
12697: stepName = "profile3.Relations2d.AddFix"
12698: profile3.Relations2d.AddFix(line6)
12699: stepName = "profile3.Dimensions.Constraint"
12700: profile3.Dimensions.Constraint = False
12701: stepName = "profile3.Dimensions.AddLength"
12702: dimension8 = profile3.Dimensions.AddLength(line4)
12703: stepName = "profile3.Dimensions.AddLength"
12704: dimension9 = profile3.Dimensions.AddLength(line5)
12705: stepName = "profile3.End"
12706: validation10 = profile3.[End](12)
12707: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
12708: stepName = "profile3.Visible"
12709: profile3.Visible = False
12710: stepName = "helpers.BodyVolume"
12711: volume11 = BodyVolume(doc)
12712: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
12713: array275 = TypedArray("Profile", New Object() {profile3})
12714: model = doc.Models.AddFiniteExtrudedProtrusion(1, array275, PlaneSide(plane1, 2, 2), 0.01)
12715: stepName = "helpers.CheckFeature"
12716: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
12717: stepName = "model.ExtrudedProtrusions.Item"
12718: feature12 = model.ExtrudedProtrusions.Item(1)
12719: stepName = "helpers.FaceAt"
12720: face13 = FaceAt(model, 0.0, 0.015, 0.005, 0, 1, 0)
12721: stepName = "doc.RefPlanes.AddParallelByDistance"
12722: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
12723: stepName = "doc.ProfileSets.Add"
12724: ps15 = doc.ProfileSets.Add()
12725: stepName = "ps15.Profiles.Add"
12726: profile16 = ps15.Profiles.Add(plane14)
12727: stepName = "profile16.Lines2d.AddBy2Points"
12728: line17 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, -0.0025, 0.015, 0.0025, 0), Coordinate(profile16, -0.0025, 0.015, 0.0025, 1), Coordinate(profile16, 0.0025, 0.015, 0.0025, 0), Coordinate(profile16, 0.0025, 0.015, 0.0025, 1))
12729: stepName = "profile16.Lines2d.AddBy2Points"
12730: line18 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, 0.0025, 0.015, 0.0025, 0), Coordinate(profile16, 0.0025, 0.015, 0.0025, 1), Coordinate(profile16, 0.0025, 0.015, 0.0075, 0), Coordinate(profile16, 0.0025, 0.015, 0.0075, 1))
12731: stepName = "profile16.Lines2d.AddBy2Points"
12732: line19 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, 0.0025, 0.015, 0.0075, 0), Coordinate(profile16, 0.0025, 0.015, 0.0075, 1), Coordinate(profile16, -0.0025, 0.015, 0.0075, 0), Coordinate(profile16, -0.0025, 0.015, 0.0075, 1))
12733: stepName = "profile16.Lines2d.AddBy2Points"
12734: line20 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, -0.0025, 0.015, 0.0075, 0), Coordinate(profile16, -0.0025, 0.015, 0.0075, 1), Coordinate(profile16, -0.0025, 0.015, 0.0025, 0), Coordinate(profile16, -0.0025, 0.015, 0.0025, 1))
12735: stepName = "profile16.Relations2d.AddKeypoint"
12736: profile16.Relations2d.AddKeypoint(line17, 1, line18, 0)
12737: stepName = "profile16.Relations2d.AddKeypoint"
12738: profile16.Relations2d.AddKeypoint(line18, 1, line19, 0)
12739: stepName = "profile16.Relations2d.AddKeypoint"
12740: profile16.Relations2d.AddKeypoint(line19, 1, line20, 0)
12741: stepName = "profile16.Relations2d.AddKeypoint"
12742: profile16.Relations2d.AddKeypoint(line20, 1, line17, 0)
12743: stepName = "profile16.Relations2d.AddFix"
12744: profile16.Relations2d.AddFix(line17)
12745: stepName = "profile16.Relations2d.AddFix"
12746: profile16.Relations2d.AddFix(line19)
12747: stepName = "profile16.Dimensions.Constraint"
12748: profile16.Dimensions.Constraint = False
12749: stepName = "profile16.Dimensions.AddLength"
12750: dimension21 = profile16.Dimensions.AddLength(line17)
12751: stepName = "profile16.Dimensions.AddLength"
12752: dimension22 = profile16.Dimensions.AddLength(line18)
12753: stepName = "profile16.End"
12754: validation23 = profile16.[End](1)
12755: If CInt(validation23) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation23))
12756: stepName = "profile16.Visible"
12757: profile16.Visible = False
12758: stepName = "helpers.BodyVolume"
12759: volume25 = BodyVolume(doc)
12760: stepName = "model.ExtrudedProtrusions.AddFinite"
12761: feature24 = model.ExtrudedProtrusions.AddFinite(profile16, 1, PlaneSide(plane14, 1, 2), 0.005)
12762: stepName = "helpers.CheckFeature"
12763: CheckFeature(doc, feature24, volume25, "add", "model.ExtrudedProtrusions.AddFinite", False)
12764: stepName = "helpers.EdgeAt"
12765: edge26 = EdgeAt(model, -0.0025, 0.0175, 0.0025, 1)
12766: stepName = "helpers.EdgeAt"
12767: edge27 = EdgeAt(model, -0.0025, 0.0175, 0.0075, 1)
12768: stepName = "helpers.EdgeAt"
12769: edge28 = EdgeAt(model, 0.0025, 0.0175, 0.0025, 1)
12770: stepName = "helpers.EdgeAt"
12771: edge29 = EdgeAt(model, 0.0025, 0.0175, 0.0075, 1)
12772: stepName = "helpers.BodyVolume"
12773: volume31 = BodyVolume(doc)
12774: stepName = "model.Rounds.Add"
12775: array276 = TypedArray("Edge", New Object() {edge26, edge27, edge28, edge29})
12776: array277 = TypedArray("Double", New Object() {0.001, 0.001, 0.001, 0.001})
12777: round30 = model.Rounds.Add(4, array276, array277)
12778: stepName = "helpers.CheckFeature"
12779: CheckFeature(doc, round30, volume31, "change", "model.Rounds.Add", False)
12780: stepName = "helpers.BasePlane"
12781: plane32 = BasePlane(doc, "XZ")
12782: stepName = "helpers.BodyVolume"
12783: volume34 = BodyVolume(doc)
12784: stepName = "model.MirrorCopies.Add"
12785: array278 = TypedArray("ExtrudedProtrusion", New Object() {feature24})
12786: mirror33 = model.MirrorCopies.Add(plane32, 1, array278)
12787: stepName = "helpers.CheckFeature"
12788: CheckFeature(doc, mirror33, volume34, "add", "model.MirrorCopies.Add", False)
            Case "X15a"
12790: stepName = "helpers.BasePlane"
12791: plane1 = BasePlane(doc, "XY")
12792: stepName = "doc.ProfileSets.Add"
12793: ps2 = doc.ProfileSets.Add()
12794: stepName = "ps2.Profiles.Add"
12795: profile3 = ps2.Profiles.Add(plane1)
12796: stepName = "profile3.Lines2d.AddBy2Points"
12797: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
12798: stepName = "profile3.Lines2d.AddBy2Points"
12799: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
12800: stepName = "profile3.Lines2d.AddBy2Points"
12801: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
12802: stepName = "profile3.Lines2d.AddBy2Points"
12803: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
12804: stepName = "profile3.Relations2d.AddKeypoint"
12805: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
12806: stepName = "profile3.Relations2d.AddKeypoint"
12807: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
12808: stepName = "profile3.Relations2d.AddKeypoint"
12809: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
12810: stepName = "profile3.Relations2d.AddKeypoint"
12811: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
12812: stepName = "profile3.Relations2d.AddFix"
12813: profile3.Relations2d.AddFix(line4)
12814: stepName = "profile3.Relations2d.AddFix"
12815: profile3.Relations2d.AddFix(line6)
12816: stepName = "profile3.Dimensions.Constraint"
12817: profile3.Dimensions.Constraint = False
12818: stepName = "profile3.Dimensions.AddLength"
12819: dimension8 = profile3.Dimensions.AddLength(line4)
12820: stepName = "profile3.Dimensions.AddLength"
12821: dimension9 = profile3.Dimensions.AddLength(line5)
12822: stepName = "profile3.End"
12823: validation10 = profile3.[End](12)
12824: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
12825: stepName = "profile3.Visible"
12826: profile3.Visible = False
12827: stepName = "helpers.BodyVolume"
12828: volume11 = BodyVolume(doc)
12829: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
12830: array279 = TypedArray("Profile", New Object() {profile3})
12831: model = doc.Models.AddFiniteExtrudedProtrusion(1, array279, PlaneSide(plane1, 2, 2), 0.01)
12832: stepName = "helpers.CheckFeature"
12833: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
12834: stepName = "model.ExtrudedProtrusions.Item"
12835: feature12 = model.ExtrudedProtrusions.Item(1)
12836: stepName = "helpers.EdgeAt"
12837: edge13 = EdgeAt(model, 0.01, 0.0, 0.01, 1)
12838: stepName = "helpers.BodyVolume"
12839: volume15 = BodyVolume(doc)
12840: stepName = "model.Chamfers.AddEqualSetback"
12841: array280 = TypedArray("Edge", New Object() {edge13})
12842: chamfer14 = model.Chamfers.AddEqualSetback(1, array280, 0.001)
12843: stepName = "helpers.CheckFeature"
12844: CheckFeature(doc, chamfer14, volume15, "change", "model.Chamfers.AddEqualSetback", False)
12845: stepName = "helpers.EdgeAt"
12846: edge16 = EdgeAt(model, 0.01, 0.015, 0.005, 2)
12847: stepName = "helpers.BodyVolume"
12848: volume18 = BodyVolume(doc)
12849: stepName = "model.Rounds.Add"
12850: array281 = TypedArray("Edge", New Object() {edge16})
12851: array282 = TypedArray("Double", New Object() {0.002})
12852: round17 = model.Rounds.Add(1, array281, array282)
12853: stepName = "helpers.CheckFeature"
12854: CheckFeature(doc, round17, volume18, "change", "model.Rounds.Add", False)
            Case "X15b"
12856: stepName = "helpers.BasePlane"
12857: plane1 = BasePlane(doc, "XY")
12858: stepName = "doc.ProfileSets.Add"
12859: ps2 = doc.ProfileSets.Add()
12860: stepName = "ps2.Profiles.Add"
12861: profile3 = ps2.Profiles.Add(plane1)
12862: stepName = "profile3.Lines2d.AddBy2Points"
12863: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
12864: stepName = "profile3.Lines2d.AddBy2Points"
12865: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
12866: stepName = "profile3.Lines2d.AddBy2Points"
12867: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
12868: stepName = "profile3.Lines2d.AddBy2Points"
12869: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
12870: stepName = "profile3.Relations2d.AddKeypoint"
12871: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
12872: stepName = "profile3.Relations2d.AddKeypoint"
12873: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
12874: stepName = "profile3.Relations2d.AddKeypoint"
12875: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
12876: stepName = "profile3.Relations2d.AddKeypoint"
12877: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
12878: stepName = "profile3.Relations2d.AddFix"
12879: profile3.Relations2d.AddFix(line4)
12880: stepName = "profile3.Relations2d.AddFix"
12881: profile3.Relations2d.AddFix(line6)
12882: stepName = "profile3.Dimensions.Constraint"
12883: profile3.Dimensions.Constraint = False
12884: stepName = "profile3.Dimensions.AddLength"
12885: dimension8 = profile3.Dimensions.AddLength(line4)
12886: stepName = "profile3.Dimensions.AddLength"
12887: dimension9 = profile3.Dimensions.AddLength(line5)
12888: stepName = "profile3.End"
12889: validation10 = profile3.[End](12)
12890: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
12891: stepName = "profile3.Visible"
12892: profile3.Visible = False
12893: stepName = "helpers.BodyVolume"
12894: volume11 = BodyVolume(doc)
12895: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
12896: array283 = TypedArray("Profile", New Object() {profile3})
12897: model = doc.Models.AddFiniteExtrudedProtrusion(1, array283, PlaneSide(plane1, 2, 2), 0.01)
12898: stepName = "helpers.CheckFeature"
12899: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
12900: stepName = "model.ExtrudedProtrusions.Item"
12901: feature12 = model.ExtrudedProtrusions.Item(1)
12902: stepName = "helpers.EdgeAt"
12903: edge13 = EdgeAt(model, 0.01, 0.015, 0.005, 2)
12904: stepName = "helpers.BodyVolume"
12905: volume15 = BodyVolume(doc)
12906: stepName = "model.Rounds.Add"
12907: array284 = TypedArray("Edge", New Object() {edge13})
12908: array285 = TypedArray("Double", New Object() {0.002})
12909: round14 = model.Rounds.Add(1, array284, array285)
12910: stepName = "helpers.CheckFeature"
12911: CheckFeature(doc, round14, volume15, "change", "model.Rounds.Add", False)
            Case "E01a"
12913: stepName = "helpers.BasePlane"
12914: plane1 = BasePlane(doc, "XY")
12915: stepName = "doc.RefPlanes.AddParallelByDistance"
12916: plane2 = doc.RefPlanes.AddParallelByDistance(plane1, 0.012, PlaneSide(plane1, 2, 2))
12917: stepName = "helpers.BasePlane"
12918: plane3 = BasePlane(doc, "XY")
12919: stepName = "doc.RefPlanes.AddParallelByDistance"
12920: plane4 = doc.RefPlanes.AddParallelByDistance(plane3, 0.003, PlaneSide(plane3, 2, 1))
12921: stepName = "helpers.BasePlane"
12922: plane5 = BasePlane(doc, "XY")
12923: stepName = "doc.ProfileSets.Add"
12924: ps6 = doc.ProfileSets.Add()
12925: stepName = "ps6.Profiles.Add"
12926: profile7 = ps6.Profiles.Add(plane5)
12927: stepName = "profile7.Lines2d.AddBy2Points"
12928: line8 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, -0.01, -0.015, 0.0, 0), Coordinate(profile7, -0.01, -0.015, 0.0, 1), Coordinate(profile7, 0.01, -0.015, 0.0, 0), Coordinate(profile7, 0.01, -0.015, 0.0, 1))
12929: stepName = "profile7.Lines2d.AddBy2Points"
12930: line9 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, 0.01, -0.015, 0.0, 0), Coordinate(profile7, 0.01, -0.015, 0.0, 1), Coordinate(profile7, 0.01, 0.015, 0.0, 0), Coordinate(profile7, 0.01, 0.015, 0.0, 1))
12931: stepName = "profile7.Lines2d.AddBy2Points"
12932: line10 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, 0.01, 0.015, 0.0, 0), Coordinate(profile7, 0.01, 0.015, 0.0, 1), Coordinate(profile7, -0.01, 0.015, 0.0, 0), Coordinate(profile7, -0.01, 0.015, 0.0, 1))
12933: stepName = "profile7.Lines2d.AddBy2Points"
12934: line11 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, -0.01, 0.015, 0.0, 0), Coordinate(profile7, -0.01, 0.015, 0.0, 1), Coordinate(profile7, -0.01, -0.015, 0.0, 0), Coordinate(profile7, -0.01, -0.015, 0.0, 1))
12935: stepName = "profile7.Relations2d.AddKeypoint"
12936: profile7.Relations2d.AddKeypoint(line8, 1, line9, 0)
12937: stepName = "profile7.Relations2d.AddKeypoint"
12938: profile7.Relations2d.AddKeypoint(line9, 1, line10, 0)
12939: stepName = "profile7.Relations2d.AddKeypoint"
12940: profile7.Relations2d.AddKeypoint(line10, 1, line11, 0)
12941: stepName = "profile7.Relations2d.AddKeypoint"
12942: profile7.Relations2d.AddKeypoint(line11, 1, line8, 0)
12943: stepName = "profile7.Relations2d.AddFix"
12944: profile7.Relations2d.AddFix(line8)
12945: stepName = "profile7.Relations2d.AddFix"
12946: profile7.Relations2d.AddFix(line10)
12947: stepName = "profile7.Dimensions.Constraint"
12948: profile7.Dimensions.Constraint = False
12949: stepName = "profile7.Dimensions.AddLength"
12950: dimension12 = profile7.Dimensions.AddLength(line8)
12951: stepName = "profile7.Dimensions.AddLength"
12952: dimension13 = profile7.Dimensions.AddLength(line9)
12953: stepName = "profile7.End"
12954: validation14 = profile7.[End](12)
12955: If CInt(validation14) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation14))
12956: stepName = "profile7.Visible"
12957: profile7.Visible = False
12958: stepName = "helpers.BodyVolume"
12959: volume15 = BodyVolume(doc)
12960: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
12961: array286 = TypedArray("Profile", New Object() {profile7})
12962: model = doc.Models.AddFiniteExtrudedProtrusion(1, array286, PlaneSide(plane5, 2, 2), 0.01)
12963: stepName = "helpers.CheckFeature"
12964: CheckFeature(doc, model, volume15, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
12965: stepName = "model.ExtrudedProtrusions.Item"
12966: feature16 = model.ExtrudedProtrusions.Item(1)
            Case "E01b"
12968: stepName = "helpers.BasePlane"
12969: plane1 = BasePlane(doc, "XY")
12970: stepName = "doc.RefPlanes.AddParallelByDistance"
12971: plane2 = doc.RefPlanes.AddParallelByDistance(plane1, 0.012, PlaneSide(plane1, 2, 2))
12972: stepName = "helpers.BasePlane"
12973: plane3 = BasePlane(doc, "XY")
12974: stepName = "doc.RefPlanes.AddParallelByDistance"
12975: plane4 = doc.RefPlanes.AddParallelByDistance(plane3, 0.003, PlaneSide(plane3, 2, 1))
12976: stepName = "helpers.BasePlane"
12977: plane5 = BasePlane(doc, "XY")
12978: stepName = "doc.ProfileSets.Add"
12979: ps6 = doc.ProfileSets.Add()
12980: stepName = "ps6.Profiles.Add"
12981: profile7 = ps6.Profiles.Add(plane5)
12982: stepName = "profile7.Lines2d.AddBy2Points"
12983: line8 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, -0.01, -0.015, 0.0, 0), Coordinate(profile7, -0.01, -0.015, 0.0, 1), Coordinate(profile7, 0.01, -0.015, 0.0, 0), Coordinate(profile7, 0.01, -0.015, 0.0, 1))
12984: stepName = "profile7.Lines2d.AddBy2Points"
12985: line9 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, 0.01, -0.015, 0.0, 0), Coordinate(profile7, 0.01, -0.015, 0.0, 1), Coordinate(profile7, 0.01, 0.015, 0.0, 0), Coordinate(profile7, 0.01, 0.015, 0.0, 1))
12986: stepName = "profile7.Lines2d.AddBy2Points"
12987: line10 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, 0.01, 0.015, 0.0, 0), Coordinate(profile7, 0.01, 0.015, 0.0, 1), Coordinate(profile7, -0.01, 0.015, 0.0, 0), Coordinate(profile7, -0.01, 0.015, 0.0, 1))
12988: stepName = "profile7.Lines2d.AddBy2Points"
12989: line11 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, -0.01, 0.015, 0.0, 0), Coordinate(profile7, -0.01, 0.015, 0.0, 1), Coordinate(profile7, -0.01, -0.015, 0.0, 0), Coordinate(profile7, -0.01, -0.015, 0.0, 1))
12990: stepName = "profile7.Relations2d.AddKeypoint"
12991: profile7.Relations2d.AddKeypoint(line8, 1, line9, 0)
12992: stepName = "profile7.Relations2d.AddKeypoint"
12993: profile7.Relations2d.AddKeypoint(line9, 1, line10, 0)
12994: stepName = "profile7.Relations2d.AddKeypoint"
12995: profile7.Relations2d.AddKeypoint(line10, 1, line11, 0)
12996: stepName = "profile7.Relations2d.AddKeypoint"
12997: profile7.Relations2d.AddKeypoint(line11, 1, line8, 0)
12998: stepName = "profile7.Relations2d.AddFix"
12999: profile7.Relations2d.AddFix(line8)
13000: stepName = "profile7.Relations2d.AddFix"
13001: profile7.Relations2d.AddFix(line10)
13002: stepName = "profile7.Dimensions.Constraint"
13003: profile7.Dimensions.Constraint = False
13004: stepName = "profile7.Dimensions.AddLength"
13005: dimension12 = profile7.Dimensions.AddLength(line8)
13006: stepName = "profile7.Dimensions.AddLength"
13007: dimension13 = profile7.Dimensions.AddLength(line9)
13008: stepName = "profile7.End"
13009: validation14 = profile7.[End](12)
13010: If CInt(validation14) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation14))
13011: stepName = "profile7.Visible"
13012: profile7.Visible = False
13013: stepName = "helpers.BodyVolume"
13014: volume15 = BodyVolume(doc)
13015: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
13016: array287 = TypedArray("Profile", New Object() {profile7})
13017: model = doc.Models.AddFiniteExtrudedProtrusion(1, array287, PlaneSide(plane5, 2, 3), 0.01)
13018: stepName = "helpers.CheckFeature"
13019: CheckFeature(doc, model, volume15, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
13020: stepName = "model.ExtrudedProtrusions.Item"
13021: feature16 = model.ExtrudedProtrusions.Item(1)
            Case "E01c"
13023: stepName = "helpers.BasePlane"
13024: plane1 = BasePlane(doc, "XY")
13025: stepName = "doc.RefPlanes.AddParallelByDistance"
13026: plane2 = doc.RefPlanes.AddParallelByDistance(plane1, 0.012, PlaneSide(plane1, 2, 2))
13027: stepName = "helpers.BasePlane"
13028: plane3 = BasePlane(doc, "XY")
13029: stepName = "doc.RefPlanes.AddParallelByDistance"
13030: plane4 = doc.RefPlanes.AddParallelByDistance(plane3, 0.003, PlaneSide(plane3, 2, 1))
13031: stepName = "helpers.BasePlane"
13032: plane5 = BasePlane(doc, "XY")
13033: stepName = "doc.ProfileSets.Add"
13034: ps6 = doc.ProfileSets.Add()
13035: stepName = "ps6.Profiles.Add"
13036: profile7 = ps6.Profiles.Add(plane5)
13037: stepName = "profile7.Lines2d.AddBy2Points"
13038: line8 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, -0.01, -0.015, 0.0, 0), Coordinate(profile7, -0.01, -0.015, 0.0, 1), Coordinate(profile7, 0.01, -0.015, 0.0, 0), Coordinate(profile7, 0.01, -0.015, 0.0, 1))
13039: stepName = "profile7.Lines2d.AddBy2Points"
13040: line9 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, 0.01, -0.015, 0.0, 0), Coordinate(profile7, 0.01, -0.015, 0.0, 1), Coordinate(profile7, 0.01, 0.015, 0.0, 0), Coordinate(profile7, 0.01, 0.015, 0.0, 1))
13041: stepName = "profile7.Lines2d.AddBy2Points"
13042: line10 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, 0.01, 0.015, 0.0, 0), Coordinate(profile7, 0.01, 0.015, 0.0, 1), Coordinate(profile7, -0.01, 0.015, 0.0, 0), Coordinate(profile7, -0.01, 0.015, 0.0, 1))
13043: stepName = "profile7.Lines2d.AddBy2Points"
13044: line11 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, -0.01, 0.015, 0.0, 0), Coordinate(profile7, -0.01, 0.015, 0.0, 1), Coordinate(profile7, -0.01, -0.015, 0.0, 0), Coordinate(profile7, -0.01, -0.015, 0.0, 1))
13045: stepName = "profile7.Relations2d.AddKeypoint"
13046: profile7.Relations2d.AddKeypoint(line8, 1, line9, 0)
13047: stepName = "profile7.Relations2d.AddKeypoint"
13048: profile7.Relations2d.AddKeypoint(line9, 1, line10, 0)
13049: stepName = "profile7.Relations2d.AddKeypoint"
13050: profile7.Relations2d.AddKeypoint(line10, 1, line11, 0)
13051: stepName = "profile7.Relations2d.AddKeypoint"
13052: profile7.Relations2d.AddKeypoint(line11, 1, line8, 0)
13053: stepName = "profile7.Relations2d.AddFix"
13054: profile7.Relations2d.AddFix(line8)
13055: stepName = "profile7.Relations2d.AddFix"
13056: profile7.Relations2d.AddFix(line10)
13057: stepName = "profile7.Dimensions.Constraint"
13058: profile7.Dimensions.Constraint = False
13059: stepName = "profile7.Dimensions.AddLength"
13060: dimension12 = profile7.Dimensions.AddLength(line8)
13061: stepName = "profile7.Dimensions.AddLength"
13062: dimension13 = profile7.Dimensions.AddLength(line9)
13063: stepName = "profile7.End"
13064: validation14 = profile7.[End](12)
13065: If CInt(validation14) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation14))
13066: stepName = "profile7.Visible"
13067: profile7.Visible = False
13068: stepName = "helpers.BodyVolume"
13069: volume15 = BodyVolume(doc)
13070: stepName = "helpers.ExtrudeTwoSided"
13071: model = ExtrudeTwoSided(doc, profile7, 0.01, 0.004)
13072: stepName = "helpers.CheckFeature"
13073: CheckFeature(doc, model, volume15, "add", "two-sided extrusion", True)
13074: stepName = "model.ExtrudedProtrusions.Item"
13075: feature16 = model.ExtrudedProtrusions.Item(1)
            Case "E01d"
13077: stepName = "helpers.BasePlane"
13078: plane1 = BasePlane(doc, "XY")
13079: stepName = "doc.RefPlanes.AddParallelByDistance"
13080: plane2 = doc.RefPlanes.AddParallelByDistance(plane1, 0.012, PlaneSide(plane1, 2, 2))
13081: stepName = "helpers.BasePlane"
13082: plane3 = BasePlane(doc, "XY")
13083: stepName = "doc.RefPlanes.AddParallelByDistance"
13084: plane4 = doc.RefPlanes.AddParallelByDistance(plane3, 0.003, PlaneSide(plane3, 2, 1))
13085: stepName = "helpers.BasePlane"
13086: plane5 = BasePlane(doc, "XY")
13087: stepName = "doc.ProfileSets.Add"
13088: ps6 = doc.ProfileSets.Add()
13089: stepName = "ps6.Profiles.Add"
13090: profile7 = ps6.Profiles.Add(plane5)
13091: stepName = "profile7.Lines2d.AddBy2Points"
13092: line8 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, -0.01, -0.015, 0.0, 0), Coordinate(profile7, -0.01, -0.015, 0.0, 1), Coordinate(profile7, 0.01, -0.015, 0.0, 0), Coordinate(profile7, 0.01, -0.015, 0.0, 1))
13093: stepName = "profile7.Lines2d.AddBy2Points"
13094: line9 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, 0.01, -0.015, 0.0, 0), Coordinate(profile7, 0.01, -0.015, 0.0, 1), Coordinate(profile7, 0.01, 0.015, 0.0, 0), Coordinate(profile7, 0.01, 0.015, 0.0, 1))
13095: stepName = "profile7.Lines2d.AddBy2Points"
13096: line10 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, 0.01, 0.015, 0.0, 0), Coordinate(profile7, 0.01, 0.015, 0.0, 1), Coordinate(profile7, -0.01, 0.015, 0.0, 0), Coordinate(profile7, -0.01, 0.015, 0.0, 1))
13097: stepName = "profile7.Lines2d.AddBy2Points"
13098: line11 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, -0.01, 0.015, 0.0, 0), Coordinate(profile7, -0.01, 0.015, 0.0, 1), Coordinate(profile7, -0.01, -0.015, 0.0, 0), Coordinate(profile7, -0.01, -0.015, 0.0, 1))
13099: stepName = "profile7.Relations2d.AddKeypoint"
13100: profile7.Relations2d.AddKeypoint(line8, 1, line9, 0)
13101: stepName = "profile7.Relations2d.AddKeypoint"
13102: profile7.Relations2d.AddKeypoint(line9, 1, line10, 0)
13103: stepName = "profile7.Relations2d.AddKeypoint"
13104: profile7.Relations2d.AddKeypoint(line10, 1, line11, 0)
13105: stepName = "profile7.Relations2d.AddKeypoint"
13106: profile7.Relations2d.AddKeypoint(line11, 1, line8, 0)
13107: stepName = "profile7.Relations2d.AddFix"
13108: profile7.Relations2d.AddFix(line8)
13109: stepName = "profile7.Relations2d.AddFix"
13110: profile7.Relations2d.AddFix(line10)
13111: stepName = "profile7.Dimensions.Constraint"
13112: profile7.Dimensions.Constraint = False
13113: stepName = "profile7.Dimensions.AddLength"
13114: dimension12 = profile7.Dimensions.AddLength(line8)
13115: stepName = "profile7.Dimensions.AddLength"
13116: dimension13 = profile7.Dimensions.AddLength(line9)
13117: stepName = "profile7.End"
13118: validation14 = profile7.[End](12)
13119: If CInt(validation14) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation14))
13120: stepName = "profile7.Visible"
13121: profile7.Visible = False
13122: stepName = "helpers.BasePlane"
13123: plane15 = BasePlane(doc, "XY")
13124: stepName = "doc.RefPlanes.AddParallelByDistance"
13125: plane16 = doc.RefPlanes.AddParallelByDistance(plane15, 0.012, PlaneSide(plane15, 2, 2))
13126: stepName = "helpers.BodyVolume"
13127: volume17 = BodyVolume(doc)
13128: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
13129: array288 = TypedArray("Profile", New Object() {profile7})
13130: model = doc.Models.AddFiniteExtrudedProtrusion(1, array288, PlaneSide(plane5, 2, 2), 0.01, System.Reflection.Missing.Value, System.Reflection.Missing.Value, plane5, plane16)
13131: stepName = "helpers.CheckFeature"
13132: CheckFeature(doc, model, volume17, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
13133: stepName = "model.ExtrudedProtrusions.Item"
13134: feature18 = model.ExtrudedProtrusions.Item(1)
            Case "E01e"
13136: stepName = "helpers.BasePlane"
13137: plane1 = BasePlane(doc, "XY")
13138: stepName = "doc.RefPlanes.AddParallelByDistance"
13139: plane2 = doc.RefPlanes.AddParallelByDistance(plane1, 0.012, PlaneSide(plane1, 2, 2))
13140: stepName = "helpers.BasePlane"
13141: plane3 = BasePlane(doc, "XY")
13142: stepName = "doc.RefPlanes.AddParallelByDistance"
13143: plane4 = doc.RefPlanes.AddParallelByDistance(plane3, 0.003, PlaneSide(plane3, 2, 1))
13144: stepName = "helpers.BasePlane"
13145: plane5 = BasePlane(doc, "XY")
13146: stepName = "doc.ProfileSets.Add"
13147: ps6 = doc.ProfileSets.Add()
13148: stepName = "ps6.Profiles.Add"
13149: profile7 = ps6.Profiles.Add(plane5)
13150: stepName = "profile7.Lines2d.AddBy2Points"
13151: line8 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, -0.01, -0.015, 0.0, 0), Coordinate(profile7, -0.01, -0.015, 0.0, 1), Coordinate(profile7, 0.01, -0.015, 0.0, 0), Coordinate(profile7, 0.01, -0.015, 0.0, 1))
13152: stepName = "profile7.Lines2d.AddBy2Points"
13153: line9 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, 0.01, -0.015, 0.0, 0), Coordinate(profile7, 0.01, -0.015, 0.0, 1), Coordinate(profile7, 0.01, 0.015, 0.0, 0), Coordinate(profile7, 0.01, 0.015, 0.0, 1))
13154: stepName = "profile7.Lines2d.AddBy2Points"
13155: line10 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, 0.01, 0.015, 0.0, 0), Coordinate(profile7, 0.01, 0.015, 0.0, 1), Coordinate(profile7, -0.01, 0.015, 0.0, 0), Coordinate(profile7, -0.01, 0.015, 0.0, 1))
13156: stepName = "profile7.Lines2d.AddBy2Points"
13157: line11 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, -0.01, 0.015, 0.0, 0), Coordinate(profile7, -0.01, 0.015, 0.0, 1), Coordinate(profile7, -0.01, -0.015, 0.0, 0), Coordinate(profile7, -0.01, -0.015, 0.0, 1))
13158: stepName = "profile7.Relations2d.AddKeypoint"
13159: profile7.Relations2d.AddKeypoint(line8, 1, line9, 0)
13160: stepName = "profile7.Relations2d.AddKeypoint"
13161: profile7.Relations2d.AddKeypoint(line9, 1, line10, 0)
13162: stepName = "profile7.Relations2d.AddKeypoint"
13163: profile7.Relations2d.AddKeypoint(line10, 1, line11, 0)
13164: stepName = "profile7.Relations2d.AddKeypoint"
13165: profile7.Relations2d.AddKeypoint(line11, 1, line8, 0)
13166: stepName = "profile7.Relations2d.AddFix"
13167: profile7.Relations2d.AddFix(line8)
13168: stepName = "profile7.Relations2d.AddFix"
13169: profile7.Relations2d.AddFix(line10)
13170: stepName = "profile7.Dimensions.Constraint"
13171: profile7.Dimensions.Constraint = False
13172: stepName = "profile7.Dimensions.AddLength"
13173: dimension12 = profile7.Dimensions.AddLength(line8)
13174: stepName = "profile7.Dimensions.AddLength"
13175: dimension13 = profile7.Dimensions.AddLength(line9)
13176: stepName = "profile7.End"
13177: validation14 = profile7.[End](12)
13178: If CInt(validation14) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation14))
13179: stepName = "profile7.Visible"
13180: profile7.Visible = False
13181: stepName = "helpers.BasePlane"
13182: plane15 = BasePlane(doc, "XY")
13183: stepName = "doc.RefPlanes.AddParallelByDistance"
13184: plane16 = doc.RefPlanes.AddParallelByDistance(plane15, 0.012, PlaneSide(plane15, 2, 2))
13185: stepName = "helpers.BasePlane"
13186: plane17 = BasePlane(doc, "XY")
13187: stepName = "doc.RefPlanes.AddParallelByDistance"
13188: plane18 = doc.RefPlanes.AddParallelByDistance(plane17, 0.003, PlaneSide(plane17, 2, 1))
13189: stepName = "helpers.BodyVolume"
13190: volume19 = BodyVolume(doc)
13191: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
13192: array289 = TypedArray("Profile", New Object() {profile7})
13193: model = doc.Models.AddFiniteExtrudedProtrusion(1, array289, PlaneSide(plane5, 2, 2), 0.01, System.Reflection.Missing.Value, System.Reflection.Missing.Value, plane18, plane16)
13194: stepName = "helpers.CheckFeature"
13195: CheckFeature(doc, model, volume19, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
13196: stepName = "model.ExtrudedProtrusions.Item"
13197: feature20 = model.ExtrudedProtrusions.Item(1)
            Case "E01f"
13199: stepName = "helpers.BasePlane"
13200: plane1 = BasePlane(doc, "XY")
13201: stepName = "doc.RefPlanes.AddParallelByDistance"
13202: plane2 = doc.RefPlanes.AddParallelByDistance(plane1, 0.012, PlaneSide(plane1, 2, 2))
13203: stepName = "helpers.BasePlane"
13204: plane3 = BasePlane(doc, "XY")
13205: stepName = "doc.RefPlanes.AddParallelByDistance"
13206: plane4 = doc.RefPlanes.AddParallelByDistance(plane3, 0.003, PlaneSide(plane3, 2, 1))
13207: stepName = "helpers.BasePlane"
13208: plane5 = BasePlane(doc, "XY")
13209: stepName = "doc.ProfileSets.Add"
13210: ps6 = doc.ProfileSets.Add()
13211: stepName = "ps6.Profiles.Add"
13212: profile7 = ps6.Profiles.Add(plane5)
13213: stepName = "profile7.Lines2d.AddBy2Points"
13214: line8 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, -0.01, -0.015, 0.0, 0), Coordinate(profile7, -0.01, -0.015, 0.0, 1), Coordinate(profile7, 0.01, -0.015, 0.0, 0), Coordinate(profile7, 0.01, -0.015, 0.0, 1))
13215: stepName = "profile7.Lines2d.AddBy2Points"
13216: line9 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, 0.01, -0.015, 0.0, 0), Coordinate(profile7, 0.01, -0.015, 0.0, 1), Coordinate(profile7, 0.01, 0.015, 0.0, 0), Coordinate(profile7, 0.01, 0.015, 0.0, 1))
13217: stepName = "profile7.Lines2d.AddBy2Points"
13218: line10 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, 0.01, 0.015, 0.0, 0), Coordinate(profile7, 0.01, 0.015, 0.0, 1), Coordinate(profile7, -0.01, 0.015, 0.0, 0), Coordinate(profile7, -0.01, 0.015, 0.0, 1))
13219: stepName = "profile7.Lines2d.AddBy2Points"
13220: line11 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, -0.01, 0.015, 0.0, 0), Coordinate(profile7, -0.01, 0.015, 0.0, 1), Coordinate(profile7, -0.01, -0.015, 0.0, 0), Coordinate(profile7, -0.01, -0.015, 0.0, 1))
13221: stepName = "profile7.Relations2d.AddKeypoint"
13222: profile7.Relations2d.AddKeypoint(line8, 1, line9, 0)
13223: stepName = "profile7.Relations2d.AddKeypoint"
13224: profile7.Relations2d.AddKeypoint(line9, 1, line10, 0)
13225: stepName = "profile7.Relations2d.AddKeypoint"
13226: profile7.Relations2d.AddKeypoint(line10, 1, line11, 0)
13227: stepName = "profile7.Relations2d.AddKeypoint"
13228: profile7.Relations2d.AddKeypoint(line11, 1, line8, 0)
13229: stepName = "profile7.Relations2d.AddFix"
13230: profile7.Relations2d.AddFix(line8)
13231: stepName = "profile7.Relations2d.AddFix"
13232: profile7.Relations2d.AddFix(line10)
13233: stepName = "profile7.Dimensions.Constraint"
13234: profile7.Dimensions.Constraint = False
13235: stepName = "profile7.Dimensions.AddLength"
13236: dimension12 = profile7.Dimensions.AddLength(line8)
13237: stepName = "profile7.Dimensions.AddLength"
13238: dimension13 = profile7.Dimensions.AddLength(line9)
13239: stepName = "profile7.End"
13240: validation14 = profile7.[End](12)
13241: If CInt(validation14) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation14))
13242: stepName = "profile7.Visible"
13243: profile7.Visible = False
13244: stepName = "helpers.BodyVolume"
13245: volume15 = BodyVolume(doc)
13246: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
13247: array290 = TypedArray("Profile", New Object() {profile7})
13248: model = doc.Models.AddFiniteExtrudedProtrusion(1, array290, PlaneSide(plane5, 2, 2), 0.01)
13249: stepName = "helpers.CheckFeature"
13250: CheckFeature(doc, model, volume15, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
13251: stepName = "model.ExtrudedProtrusions.Item"
13252: feature16 = model.ExtrudedProtrusions.Item(1)
13253: stepName = "helpers.BodyVolume"
13254: volume17 = BodyVolume(doc)
13255: stepName = "helpers.TaperExtrusion"
13256: TaperExtrusion(doc, feature16, 0.08726646259971647, True)
13257: stepName = "helpers.CheckFeature"
13258: CheckFeature(doc, model, volume17, "change", "taper", True)
            Case "E02a"
13260: stepName = "helpers.BasePlane"
13261: plane1 = BasePlane(doc, "XY")
13262: stepName = "doc.ProfileSets.Add"
13263: ps2 = doc.ProfileSets.Add()
13264: stepName = "ps2.Profiles.Add"
13265: profile3 = ps2.Profiles.Add(plane1)
13266: stepName = "profile3.Lines2d.AddBy2Points"
13267: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
13268: stepName = "profile3.Lines2d.AddBy2Points"
13269: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
13270: stepName = "profile3.Lines2d.AddBy2Points"
13271: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
13272: stepName = "profile3.Lines2d.AddBy2Points"
13273: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
13274: stepName = "profile3.Relations2d.AddKeypoint"
13275: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
13276: stepName = "profile3.Relations2d.AddKeypoint"
13277: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
13278: stepName = "profile3.Relations2d.AddKeypoint"
13279: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
13280: stepName = "profile3.Relations2d.AddKeypoint"
13281: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
13282: stepName = "profile3.Relations2d.AddFix"
13283: profile3.Relations2d.AddFix(line4)
13284: stepName = "profile3.Relations2d.AddFix"
13285: profile3.Relations2d.AddFix(line6)
13286: stepName = "profile3.Dimensions.Constraint"
13287: profile3.Dimensions.Constraint = False
13288: stepName = "profile3.Dimensions.AddLength"
13289: dimension8 = profile3.Dimensions.AddLength(line4)
13290: stepName = "profile3.Dimensions.AddLength"
13291: dimension9 = profile3.Dimensions.AddLength(line5)
13292: stepName = "profile3.End"
13293: validation10 = profile3.[End](12)
13294: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
13295: stepName = "profile3.Visible"
13296: profile3.Visible = False
13297: stepName = "helpers.BodyVolume"
13298: volume11 = BodyVolume(doc)
13299: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
13300: array291 = TypedArray("Profile", New Object() {profile3})
13301: model = doc.Models.AddFiniteExtrudedProtrusion(1, array291, PlaneSide(plane1, 2, 2), 0.01)
13302: stepName = "helpers.CheckFeature"
13303: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
13304: stepName = "model.ExtrudedProtrusions.Item"
13305: feature12 = model.ExtrudedProtrusions.Item(1)
13306: stepName = "helpers.BasePlane"
13307: plane13 = BasePlane(doc, "XY")
13308: stepName = "doc.ProfileSets.Add"
13309: ps14 = doc.ProfileSets.Add()
13310: stepName = "ps14.Profiles.Add"
13311: profile15 = ps14.Profiles.Add(plane13)
13312: stepName = "profile15.Circles2d.AddByCenterRadius"
13313: circle16 = profile15.Circles2d.AddByCenterRadius(Coordinate(profile15, 0.0, 0.0, 0.0, 0), Coordinate(profile15, 0.0, 0.0, 0.0, 1), 0.008)
13314: stepName = "profile15.Relations2d.AddFix"
13315: profile15.Relations2d.AddFix(circle16)
13316: stepName = "profile15.Dimensions.Constraint"
13317: profile15.Dimensions.Constraint = False
13318: stepName = "profile15.Dimensions.AddCircularDiameter"
13319: dimension17 = profile15.Dimensions.AddCircularDiameter(circle16)
13320: stepName = "profile15.End"
13321: validation18 = profile15.[End](12)
13322: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
13323: stepName = "profile15.Visible"
13324: profile15.Visible = False
13325: stepName = "helpers.NewBody"
13326: NewBody(doc, "Body3")
13327: stepName = "helpers.BodyVolume"
13328: volume19 = BodyVolume(doc)
13329: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
13330: array292 = TypedArray("Profile", New Object() {profile15})
13331: model = doc.Models.AddFiniteExtrudedProtrusion(1, array292, PlaneSide(plane13, 2, 2), 0.015)
13332: stepName = "helpers.CheckFeature"
13333: CheckFeature(doc, model, volume19, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
            Case "E02b"
13335: stepName = "helpers.BasePlane"
13336: plane1 = BasePlane(doc, "XY")
13337: stepName = "doc.ProfileSets.Add"
13338: ps2 = doc.ProfileSets.Add()
13339: stepName = "ps2.Profiles.Add"
13340: profile3 = ps2.Profiles.Add(plane1)
13341: stepName = "profile3.Lines2d.AddBy2Points"
13342: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
13343: stepName = "profile3.Lines2d.AddBy2Points"
13344: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
13345: stepName = "profile3.Lines2d.AddBy2Points"
13346: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
13347: stepName = "profile3.Lines2d.AddBy2Points"
13348: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
13349: stepName = "profile3.Relations2d.AddKeypoint"
13350: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
13351: stepName = "profile3.Relations2d.AddKeypoint"
13352: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
13353: stepName = "profile3.Relations2d.AddKeypoint"
13354: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
13355: stepName = "profile3.Relations2d.AddKeypoint"
13356: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
13357: stepName = "profile3.Relations2d.AddFix"
13358: profile3.Relations2d.AddFix(line4)
13359: stepName = "profile3.Relations2d.AddFix"
13360: profile3.Relations2d.AddFix(line6)
13361: stepName = "profile3.Dimensions.Constraint"
13362: profile3.Dimensions.Constraint = False
13363: stepName = "profile3.Dimensions.AddLength"
13364: dimension8 = profile3.Dimensions.AddLength(line4)
13365: stepName = "profile3.Dimensions.AddLength"
13366: dimension9 = profile3.Dimensions.AddLength(line5)
13367: stepName = "profile3.End"
13368: validation10 = profile3.[End](12)
13369: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
13370: stepName = "profile3.Visible"
13371: profile3.Visible = False
13372: stepName = "helpers.BodyVolume"
13373: volume11 = BodyVolume(doc)
13374: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
13375: array293 = TypedArray("Profile", New Object() {profile3})
13376: model = doc.Models.AddFiniteExtrudedProtrusion(1, array293, PlaneSide(plane1, 2, 2), 0.01)
13377: stepName = "helpers.CheckFeature"
13378: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
13379: stepName = "model.ExtrudedProtrusions.Item"
13380: feature12 = model.ExtrudedProtrusions.Item(1)
13381: stepName = "helpers.BasePlane"
13382: plane13 = BasePlane(doc, "XY")
13383: stepName = "doc.ProfileSets.Add"
13384: ps14 = doc.ProfileSets.Add()
13385: stepName = "ps14.Profiles.Add"
13386: profile15 = ps14.Profiles.Add(plane13)
13387: stepName = "profile15.Circles2d.AddByCenterRadius"
13388: circle16 = profile15.Circles2d.AddByCenterRadius(Coordinate(profile15, 0.0, 0.0, 0.0, 0), Coordinate(profile15, 0.0, 0.0, 0.0, 1), 0.008)
13389: stepName = "profile15.Relations2d.AddFix"
13390: profile15.Relations2d.AddFix(circle16)
13391: stepName = "profile15.Dimensions.Constraint"
13392: profile15.Dimensions.Constraint = False
13393: stepName = "profile15.Dimensions.AddCircularDiameter"
13394: dimension17 = profile15.Dimensions.AddCircularDiameter(circle16)
13395: stepName = "profile15.End"
13396: validation18 = profile15.[End](12)
13397: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
13398: stepName = "profile15.Visible"
13399: profile15.Visible = False
13400: stepName = "helpers.BodyVolume"
13401: volume20 = BodyVolume(doc)
13402: stepName = "model.ExtrudedProtrusions.AddFinite"
13403: feature19 = model.ExtrudedProtrusions.AddFinite(profile15, 1, PlaneSide(plane13, 2, 2), 0.015)
13404: stepName = "helpers.CheckFeature"
13405: CheckFeature(doc, feature19, volume20, "add", "model.ExtrudedProtrusions.AddFinite", False)
            Case "E02c"
13407: stepName = "helpers.BasePlane"
13408: plane1 = BasePlane(doc, "XY")
13409: stepName = "doc.ProfileSets.Add"
13410: ps2 = doc.ProfileSets.Add()
13411: stepName = "ps2.Profiles.Add"
13412: profile3 = ps2.Profiles.Add(plane1)
13413: stepName = "profile3.Lines2d.AddBy2Points"
13414: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
13415: stepName = "profile3.Lines2d.AddBy2Points"
13416: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
13417: stepName = "profile3.Lines2d.AddBy2Points"
13418: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
13419: stepName = "profile3.Lines2d.AddBy2Points"
13420: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
13421: stepName = "profile3.Relations2d.AddKeypoint"
13422: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
13423: stepName = "profile3.Relations2d.AddKeypoint"
13424: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
13425: stepName = "profile3.Relations2d.AddKeypoint"
13426: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
13427: stepName = "profile3.Relations2d.AddKeypoint"
13428: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
13429: stepName = "profile3.Relations2d.AddFix"
13430: profile3.Relations2d.AddFix(line4)
13431: stepName = "profile3.Relations2d.AddFix"
13432: profile3.Relations2d.AddFix(line6)
13433: stepName = "profile3.Dimensions.Constraint"
13434: profile3.Dimensions.Constraint = False
13435: stepName = "profile3.Dimensions.AddLength"
13436: dimension8 = profile3.Dimensions.AddLength(line4)
13437: stepName = "profile3.Dimensions.AddLength"
13438: dimension9 = profile3.Dimensions.AddLength(line5)
13439: stepName = "profile3.End"
13440: validation10 = profile3.[End](12)
13441: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
13442: stepName = "profile3.Visible"
13443: profile3.Visible = False
13444: stepName = "helpers.BodyVolume"
13445: volume11 = BodyVolume(doc)
13446: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
13447: array294 = TypedArray("Profile", New Object() {profile3})
13448: model = doc.Models.AddFiniteExtrudedProtrusion(1, array294, PlaneSide(plane1, 2, 2), 0.01)
13449: stepName = "helpers.CheckFeature"
13450: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
13451: stepName = "model.ExtrudedProtrusions.Item"
13452: feature12 = model.ExtrudedProtrusions.Item(1)
13453: stepName = "helpers.BasePlane"
13454: plane13 = BasePlane(doc, "XY")
13455: stepName = "doc.ProfileSets.Add"
13456: ps14 = doc.ProfileSets.Add()
13457: stepName = "ps14.Profiles.Add"
13458: profile15 = ps14.Profiles.Add(plane13)
13459: stepName = "profile15.Circles2d.AddByCenterRadius"
13460: circle16 = profile15.Circles2d.AddByCenterRadius(Coordinate(profile15, 0.0, 0.0, 0.0, 0), Coordinate(profile15, 0.0, 0.0, 0.0, 1), 0.008)
13461: stepName = "profile15.Relations2d.AddFix"
13462: profile15.Relations2d.AddFix(circle16)
13463: stepName = "profile15.Dimensions.Constraint"
13464: profile15.Dimensions.Constraint = False
13465: stepName = "profile15.Dimensions.AddCircularDiameter"
13466: dimension17 = profile15.Dimensions.AddCircularDiameter(circle16)
13467: stepName = "profile15.End"
13468: validation18 = profile15.[End](12)
13469: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
13470: stepName = "profile15.Visible"
13471: profile15.Visible = False
13472: stepName = "helpers.BodyVolume"
13473: volume20 = BodyVolume(doc)
13474: stepName = "model.ExtrudedCutouts.AddFinite"
13475: feature19 = model.ExtrudedCutouts.AddFinite(profile15, 1, PlaneSide(plane13, 2, 2), 0.015)
13476: stepName = "helpers.CheckFeature"
13477: CheckFeature(doc, feature19, volume20, "change", "model.ExtrudedCutouts.AddFinite", False)
            Case "E02d"
13479: stepName = "helpers.BasePlane"
13480: plane1 = BasePlane(doc, "XY")
13481: stepName = "doc.ProfileSets.Add"
13482: ps2 = doc.ProfileSets.Add()
13483: stepName = "ps2.Profiles.Add"
13484: profile3 = ps2.Profiles.Add(plane1)
13485: stepName = "profile3.Lines2d.AddBy2Points"
13486: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
13487: stepName = "profile3.Lines2d.AddBy2Points"
13488: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
13489: stepName = "profile3.Lines2d.AddBy2Points"
13490: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
13491: stepName = "profile3.Lines2d.AddBy2Points"
13492: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
13493: stepName = "profile3.Relations2d.AddKeypoint"
13494: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
13495: stepName = "profile3.Relations2d.AddKeypoint"
13496: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
13497: stepName = "profile3.Relations2d.AddKeypoint"
13498: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
13499: stepName = "profile3.Relations2d.AddKeypoint"
13500: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
13501: stepName = "profile3.Relations2d.AddFix"
13502: profile3.Relations2d.AddFix(line4)
13503: stepName = "profile3.Relations2d.AddFix"
13504: profile3.Relations2d.AddFix(line6)
13505: stepName = "profile3.Dimensions.Constraint"
13506: profile3.Dimensions.Constraint = False
13507: stepName = "profile3.Dimensions.AddLength"
13508: dimension8 = profile3.Dimensions.AddLength(line4)
13509: stepName = "profile3.Dimensions.AddLength"
13510: dimension9 = profile3.Dimensions.AddLength(line5)
13511: stepName = "profile3.End"
13512: validation10 = profile3.[End](12)
13513: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
13514: stepName = "profile3.Visible"
13515: profile3.Visible = False
13516: stepName = "helpers.BodyVolume"
13517: volume11 = BodyVolume(doc)
13518: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
13519: array295 = TypedArray("Profile", New Object() {profile3})
13520: model = doc.Models.AddFiniteExtrudedProtrusion(1, array295, PlaneSide(plane1, 2, 2), 0.01)
13521: stepName = "helpers.CheckFeature"
13522: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
13523: stepName = "model.ExtrudedProtrusions.Item"
13524: feature12 = model.ExtrudedProtrusions.Item(1)
13525: stepName = "helpers.BasePlane"
13526: plane13 = BasePlane(doc, "XY")
13527: stepName = "doc.ProfileSets.Add"
13528: ps14 = doc.ProfileSets.Add()
13529: stepName = "ps14.Profiles.Add"
13530: profile15 = ps14.Profiles.Add(plane13)
13531: stepName = "profile15.Circles2d.AddByCenterRadius"
13532: circle16 = profile15.Circles2d.AddByCenterRadius(Coordinate(profile15, 0.0, 0.0, 0.0, 0), Coordinate(profile15, 0.0, 0.0, 0.0, 1), 0.008)
13533: stepName = "profile15.Relations2d.AddFix"
13534: profile15.Relations2d.AddFix(circle16)
13535: stepName = "profile15.Dimensions.Constraint"
13536: profile15.Dimensions.Constraint = False
13537: stepName = "profile15.Dimensions.AddCircularDiameter"
13538: dimension17 = profile15.Dimensions.AddCircularDiameter(circle16)
13539: stepName = "profile15.End"
13540: validation18 = profile15.[End](12)
13541: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
13542: stepName = "profile15.Visible"
13543: profile15.Visible = False
13544: stepName = "helpers.NewBody"
13545: NewBody(doc, "Body3")
13546: stepName = "helpers.BodyVolume"
13547: volume19 = BodyVolume(doc)
13548: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
13549: array296 = TypedArray("Profile", New Object() {profile15})
13550: model = doc.Models.AddFiniteExtrudedProtrusion(1, array296, PlaneSide(plane13, 2, 2), 0.015)
13551: stepName = "helpers.CheckFeature"
13552: CheckFeature(doc, model, volume19, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
13553: stepName = "helpers.BodyVolume"
13554: volume20 = BodyVolume(doc)
13555: stepName = "helpers.IntersectBodies"
13556: IntersectBodies(doc, 1, 2)
13557: stepName = "helpers.CheckFeature"
13558: CheckFeature(doc, model, volume20, "change", "intersect", True)
            Case "E02e"
13560: stepName = "helpers.BasePlane"
13561: plane1 = BasePlane(doc, "XY")
13562: stepName = "doc.ProfileSets.Add"
13563: ps2 = doc.ProfileSets.Add()
13564: stepName = "ps2.Profiles.Add"
13565: profile3 = ps2.Profiles.Add(plane1)
13566: stepName = "profile3.Lines2d.AddBy2Points"
13567: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
13568: stepName = "profile3.Lines2d.AddBy2Points"
13569: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
13570: stepName = "profile3.Lines2d.AddBy2Points"
13571: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
13572: stepName = "profile3.Lines2d.AddBy2Points"
13573: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
13574: stepName = "profile3.Relations2d.AddKeypoint"
13575: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
13576: stepName = "profile3.Relations2d.AddKeypoint"
13577: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
13578: stepName = "profile3.Relations2d.AddKeypoint"
13579: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
13580: stepName = "profile3.Relations2d.AddKeypoint"
13581: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
13582: stepName = "profile3.Relations2d.AddFix"
13583: profile3.Relations2d.AddFix(line4)
13584: stepName = "profile3.Relations2d.AddFix"
13585: profile3.Relations2d.AddFix(line6)
13586: stepName = "profile3.Dimensions.Constraint"
13587: profile3.Dimensions.Constraint = False
13588: stepName = "profile3.Dimensions.AddLength"
13589: dimension8 = profile3.Dimensions.AddLength(line4)
13590: stepName = "profile3.Dimensions.AddLength"
13591: dimension9 = profile3.Dimensions.AddLength(line5)
13592: stepName = "profile3.End"
13593: validation10 = profile3.[End](12)
13594: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
13595: stepName = "profile3.Visible"
13596: profile3.Visible = False
13597: stepName = "helpers.BodyVolume"
13598: volume11 = BodyVolume(doc)
13599: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
13600: array297 = TypedArray("Profile", New Object() {profile3})
13601: model = doc.Models.AddFiniteExtrudedProtrusion(1, array297, PlaneSide(plane1, 2, 2), 0.01)
13602: stepName = "helpers.CheckFeature"
13603: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
13604: stepName = "model.ExtrudedProtrusions.Item"
13605: feature12 = model.ExtrudedProtrusions.Item(1)
13606: stepName = "helpers.BasePlane"
13607: plane13 = BasePlane(doc, "XY")
13608: stepName = "doc.ProfileSets.Add"
13609: ps14 = doc.ProfileSets.Add()
13610: stepName = "ps14.Profiles.Add"
13611: profile15 = ps14.Profiles.Add(plane13)
13612: stepName = "profile15.Circles2d.AddByCenterRadius"
13613: circle16 = profile15.Circles2d.AddByCenterRadius(Coordinate(profile15, 0.0, 0.0, 0.0, 0), Coordinate(profile15, 0.0, 0.0, 0.0, 1), 0.008)
13614: stepName = "profile15.Relations2d.AddFix"
13615: profile15.Relations2d.AddFix(circle16)
13616: stepName = "profile15.Dimensions.Constraint"
13617: profile15.Dimensions.Constraint = False
13618: stepName = "profile15.Dimensions.AddCircularDiameter"
13619: dimension17 = profile15.Dimensions.AddCircularDiameter(circle16)
13620: stepName = "profile15.End"
13621: validation18 = profile15.[End](12)
13622: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
13623: stepName = "profile15.Visible"
13624: profile15.Visible = False
13625: stepName = "helpers.BodyVolume"
13626: volume20 = BodyVolume(doc)
13627: stepName = "model.ExtrudedCutouts.AddThroughAll"
13628: feature19 = model.ExtrudedCutouts.AddThroughAll(profile15, 1, PlaneSide(plane13, 2, 2))
13629: stepName = "helpers.CheckFeature"
13630: CheckFeature(doc, feature19, volume20, "change", "model.ExtrudedCutouts.AddThroughAll", False)
            Case "E03a"
13632: stepName = "helpers.BasePlane"
13633: plane1 = BasePlane(doc, "XY")
13634: stepName = "doc.ProfileSets.Add"
13635: ps2 = doc.ProfileSets.Add()
13636: stepName = "ps2.Profiles.Add"
13637: profile3 = ps2.Profiles.Add(plane1)
13638: stepName = "profile3.Lines2d.AddBy2Points"
13639: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
13640: stepName = "profile3.Lines2d.AddBy2Points"
13641: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
13642: stepName = "profile3.Lines2d.AddBy2Points"
13643: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
13644: stepName = "profile3.Lines2d.AddBy2Points"
13645: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
13646: stepName = "profile3.Relations2d.AddKeypoint"
13647: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
13648: stepName = "profile3.Relations2d.AddKeypoint"
13649: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
13650: stepName = "profile3.Relations2d.AddKeypoint"
13651: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
13652: stepName = "profile3.Relations2d.AddKeypoint"
13653: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
13654: stepName = "profile3.Relations2d.AddFix"
13655: profile3.Relations2d.AddFix(line4)
13656: stepName = "profile3.Relations2d.AddFix"
13657: profile3.Relations2d.AddFix(line6)
13658: stepName = "profile3.Dimensions.Constraint"
13659: profile3.Dimensions.Constraint = False
13660: stepName = "profile3.Dimensions.AddLength"
13661: dimension8 = profile3.Dimensions.AddLength(line4)
13662: stepName = "profile3.Dimensions.AddLength"
13663: dimension9 = profile3.Dimensions.AddLength(line5)
13664: stepName = "profile3.End"
13665: validation10 = profile3.[End](12)
13666: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
13667: stepName = "profile3.Visible"
13668: profile3.Visible = False
13669: stepName = "helpers.BodyVolume"
13670: volume11 = BodyVolume(doc)
13671: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
13672: array298 = TypedArray("Profile", New Object() {profile3})
13673: model = doc.Models.AddFiniteExtrudedProtrusion(1, array298, PlaneSide(plane1, 2, 2), 0.01)
13674: stepName = "helpers.CheckFeature"
13675: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
13676: stepName = "model.ExtrudedProtrusions.Item"
13677: feature12 = model.ExtrudedProtrusions.Item(1)
13678: stepName = "helpers.BasePlane"
13679: plane13 = BasePlane(doc, "YZ")
13680: stepName = "doc.RefPlanes.AddParallelByDistance"
13681: plane14 = doc.RefPlanes.AddParallelByDistance(plane13, 0.03, PlaneSide(plane13, 0, 2))
13682: stepName = "helpers.BasePlane"
13683: plane15 = BasePlane(doc, "YZ")
13684: stepName = "doc.RefPlanes.AddParallelByDistance"
13685: plane16 = doc.RefPlanes.AddParallelByDistance(plane15, 0.03, PlaneSide(plane15, 0, 2))
13686: stepName = "helpers.SplitBody"
13687: SplitBody(doc, model, plane16)
            Case "E03b"
13689: stepName = "helpers.BasePlane"
13690: plane1 = BasePlane(doc, "XY")
13691: stepName = "doc.ProfileSets.Add"
13692: ps2 = doc.ProfileSets.Add()
13693: stepName = "ps2.Profiles.Add"
13694: profile3 = ps2.Profiles.Add(plane1)
13695: stepName = "profile3.Lines2d.AddBy2Points"
13696: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
13697: stepName = "profile3.Lines2d.AddBy2Points"
13698: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
13699: stepName = "profile3.Lines2d.AddBy2Points"
13700: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
13701: stepName = "profile3.Lines2d.AddBy2Points"
13702: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
13703: stepName = "profile3.Relations2d.AddKeypoint"
13704: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
13705: stepName = "profile3.Relations2d.AddKeypoint"
13706: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
13707: stepName = "profile3.Relations2d.AddKeypoint"
13708: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
13709: stepName = "profile3.Relations2d.AddKeypoint"
13710: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
13711: stepName = "profile3.Relations2d.AddFix"
13712: profile3.Relations2d.AddFix(line4)
13713: stepName = "profile3.Relations2d.AddFix"
13714: profile3.Relations2d.AddFix(line6)
13715: stepName = "profile3.Dimensions.Constraint"
13716: profile3.Dimensions.Constraint = False
13717: stepName = "profile3.Dimensions.AddLength"
13718: dimension8 = profile3.Dimensions.AddLength(line4)
13719: stepName = "profile3.Dimensions.AddLength"
13720: dimension9 = profile3.Dimensions.AddLength(line5)
13721: stepName = "profile3.End"
13722: validation10 = profile3.[End](12)
13723: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
13724: stepName = "profile3.Visible"
13725: profile3.Visible = False
13726: stepName = "helpers.BodyVolume"
13727: volume11 = BodyVolume(doc)
13728: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
13729: array299 = TypedArray("Profile", New Object() {profile3})
13730: model = doc.Models.AddFiniteExtrudedProtrusion(1, array299, PlaneSide(plane1, 2, 2), 0.01)
13731: stepName = "helpers.CheckFeature"
13732: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
13733: stepName = "model.ExtrudedProtrusions.Item"
13734: feature12 = model.ExtrudedProtrusions.Item(1)
13735: stepName = "helpers.BasePlane"
13736: plane13 = BasePlane(doc, "YZ")
13737: stepName = "doc.RefPlanes.AddParallelByDistance"
13738: plane14 = doc.RefPlanes.AddParallelByDistance(plane13, 0.03, PlaneSide(plane13, 0, 2))
13739: stepName = "helpers.BodyVolume"
13740: volume15 = BodyVolume(doc)
13741: stepName = "helpers.BasePlane"
13742: plane16 = BasePlane(doc, "YZ")
13743: stepName = "doc.RefPlanes.AddParallelByDistance"
13744: plane17 = doc.RefPlanes.AddParallelByDistance(plane16, 0.03, PlaneSide(plane16, 0, 2))
13745: stepName = "helpers.TrimBody"
13746: TrimBody(model, plane17, 5)
13747: stepName = "helpers.CheckFeature"
13748: CheckFeature(doc, model, volume15, "change", "trim", True)
            Case "E03c"
13750: stepName = "helpers.BasePlane"
13751: plane1 = BasePlane(doc, "XY")
13752: stepName = "doc.ProfileSets.Add"
13753: ps2 = doc.ProfileSets.Add()
13754: stepName = "ps2.Profiles.Add"
13755: profile3 = ps2.Profiles.Add(plane1)
13756: stepName = "profile3.Lines2d.AddBy2Points"
13757: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
13758: stepName = "profile3.Lines2d.AddBy2Points"
13759: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
13760: stepName = "profile3.Lines2d.AddBy2Points"
13761: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
13762: stepName = "profile3.Lines2d.AddBy2Points"
13763: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
13764: stepName = "profile3.Relations2d.AddKeypoint"
13765: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
13766: stepName = "profile3.Relations2d.AddKeypoint"
13767: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
13768: stepName = "profile3.Relations2d.AddKeypoint"
13769: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
13770: stepName = "profile3.Relations2d.AddKeypoint"
13771: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
13772: stepName = "profile3.Relations2d.AddFix"
13773: profile3.Relations2d.AddFix(line4)
13774: stepName = "profile3.Relations2d.AddFix"
13775: profile3.Relations2d.AddFix(line6)
13776: stepName = "profile3.Dimensions.Constraint"
13777: profile3.Dimensions.Constraint = False
13778: stepName = "profile3.Dimensions.AddLength"
13779: dimension8 = profile3.Dimensions.AddLength(line4)
13780: stepName = "profile3.Dimensions.AddLength"
13781: dimension9 = profile3.Dimensions.AddLength(line5)
13782: stepName = "profile3.End"
13783: validation10 = profile3.[End](12)
13784: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
13785: stepName = "profile3.Visible"
13786: profile3.Visible = False
13787: stepName = "helpers.BodyVolume"
13788: volume11 = BodyVolume(doc)
13789: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
13790: array300 = TypedArray("Profile", New Object() {profile3})
13791: model = doc.Models.AddFiniteExtrudedProtrusion(1, array300, PlaneSide(plane1, 2, 2), 0.01)
13792: stepName = "helpers.CheckFeature"
13793: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
13794: stepName = "model.ExtrudedProtrusions.Item"
13795: feature12 = model.ExtrudedProtrusions.Item(1)
13796: stepName = "helpers.BasePlane"
13797: plane13 = BasePlane(doc, "YZ")
13798: stepName = "doc.RefPlanes.AddParallelByDistance"
13799: plane14 = doc.RefPlanes.AddParallelByDistance(plane13, 0.03, PlaneSide(plane13, 0, 2))
13800: stepName = "helpers.BodyVolume"
13801: volume15 = BodyVolume(doc)
13802: stepName = "helpers.BasePlane"
13803: plane16 = BasePlane(doc, "YZ")
13804: stepName = "doc.RefPlanes.AddParallelByDistance"
13805: plane17 = doc.RefPlanes.AddParallelByDistance(plane16, 0.03, PlaneSide(plane16, 0, 2))
13806: stepName = "helpers.TrimBody"
13807: TrimBody(model, plane17, 4)
13808: stepName = "helpers.CheckFeature"
13809: CheckFeature(doc, model, volume15, "change", "trim", True)
            Case "E03d"
13811: stepName = "helpers.BasePlane"
13812: plane1 = BasePlane(doc, "XY")
13813: stepName = "doc.ProfileSets.Add"
13814: ps2 = doc.ProfileSets.Add()
13815: stepName = "ps2.Profiles.Add"
13816: profile3 = ps2.Profiles.Add(plane1)
13817: stepName = "profile3.Lines2d.AddBy2Points"
13818: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
13819: stepName = "profile3.Lines2d.AddBy2Points"
13820: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
13821: stepName = "profile3.Lines2d.AddBy2Points"
13822: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
13823: stepName = "profile3.Lines2d.AddBy2Points"
13824: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
13825: stepName = "profile3.Relations2d.AddKeypoint"
13826: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
13827: stepName = "profile3.Relations2d.AddKeypoint"
13828: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
13829: stepName = "profile3.Relations2d.AddKeypoint"
13830: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
13831: stepName = "profile3.Relations2d.AddKeypoint"
13832: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
13833: stepName = "profile3.Relations2d.AddFix"
13834: profile3.Relations2d.AddFix(line4)
13835: stepName = "profile3.Relations2d.AddFix"
13836: profile3.Relations2d.AddFix(line6)
13837: stepName = "profile3.Dimensions.Constraint"
13838: profile3.Dimensions.Constraint = False
13839: stepName = "profile3.Dimensions.AddLength"
13840: dimension8 = profile3.Dimensions.AddLength(line4)
13841: stepName = "profile3.Dimensions.AddLength"
13842: dimension9 = profile3.Dimensions.AddLength(line5)
13843: stepName = "profile3.End"
13844: validation10 = profile3.[End](12)
13845: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
13846: stepName = "profile3.Visible"
13847: profile3.Visible = False
13848: stepName = "helpers.BodyVolume"
13849: volume11 = BodyVolume(doc)
13850: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
13851: array301 = TypedArray("Profile", New Object() {profile3})
13852: model = doc.Models.AddFiniteExtrudedProtrusion(1, array301, PlaneSide(plane1, 2, 2), 0.01)
13853: stepName = "helpers.CheckFeature"
13854: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
13855: stepName = "model.ExtrudedProtrusions.Item"
13856: feature12 = model.ExtrudedProtrusions.Item(1)
13857: stepName = "helpers.BasePlane"
13858: plane13 = BasePlane(doc, "YZ")
13859: stepName = "doc.RefPlanes.AddParallelByDistance"
13860: plane14 = doc.RefPlanes.AddParallelByDistance(plane13, 0.03, PlaneSide(plane13, 0, 2))
13861: stepName = "helpers.FaceAt"
13862: face15 = FaceAt(model, 0.05, 0.03, 0.01, 0, 0, 1)
13863: stepName = "helpers.BasePlane"
13864: plane16 = BasePlane(doc, "YZ")
13865: stepName = "doc.RefPlanes.AddParallelByDistance"
13866: plane17 = doc.RefPlanes.AddParallelByDistance(plane16, 0.03, PlaneSide(plane16, 0, 2))
13867: stepName = "helpers.SplitFaceBy"
13868: SplitFaceBy(model, face15, plane17)
            Case "E03e"
13870: stepName = "helpers.BasePlane"
13871: plane1 = BasePlane(doc, "XY")
13872: stepName = "doc.ProfileSets.Add"
13873: ps2 = doc.ProfileSets.Add()
13874: stepName = "ps2.Profiles.Add"
13875: profile3 = ps2.Profiles.Add(plane1)
13876: stepName = "profile3.Lines2d.AddBy2Points"
13877: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
13878: stepName = "profile3.Lines2d.AddBy2Points"
13879: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
13880: stepName = "profile3.Lines2d.AddBy2Points"
13881: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
13882: stepName = "profile3.Lines2d.AddBy2Points"
13883: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
13884: stepName = "profile3.Relations2d.AddKeypoint"
13885: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
13886: stepName = "profile3.Relations2d.AddKeypoint"
13887: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
13888: stepName = "profile3.Relations2d.AddKeypoint"
13889: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
13890: stepName = "profile3.Relations2d.AddKeypoint"
13891: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
13892: stepName = "profile3.Relations2d.AddFix"
13893: profile3.Relations2d.AddFix(line4)
13894: stepName = "profile3.Relations2d.AddFix"
13895: profile3.Relations2d.AddFix(line6)
13896: stepName = "profile3.Dimensions.Constraint"
13897: profile3.Dimensions.Constraint = False
13898: stepName = "profile3.Dimensions.AddLength"
13899: dimension8 = profile3.Dimensions.AddLength(line4)
13900: stepName = "profile3.Dimensions.AddLength"
13901: dimension9 = profile3.Dimensions.AddLength(line5)
13902: stepName = "profile3.End"
13903: validation10 = profile3.[End](12)
13904: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
13905: stepName = "profile3.Visible"
13906: profile3.Visible = False
13907: stepName = "helpers.BodyVolume"
13908: volume11 = BodyVolume(doc)
13909: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
13910: array302 = TypedArray("Profile", New Object() {profile3})
13911: model = doc.Models.AddFiniteExtrudedProtrusion(1, array302, PlaneSide(plane1, 2, 2), 0.01)
13912: stepName = "helpers.CheckFeature"
13913: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
13914: stepName = "model.ExtrudedProtrusions.Item"
13915: feature12 = model.ExtrudedProtrusions.Item(1)
13916: stepName = "helpers.BasePlane"
13917: plane13 = BasePlane(doc, "YZ")
13918: stepName = "doc.RefPlanes.AddParallelByDistance"
13919: plane14 = doc.RefPlanes.AddParallelByDistance(plane13, 0.03, PlaneSide(plane13, 0, 2))
13920: stepName = "helpers.BasePlane"
13921: plane15 = BasePlane(doc, "XY")
13922: stepName = "doc.ProfileSets.Add"
13923: ps16 = doc.ProfileSets.Add()
13924: stepName = "ps16.Profiles.Add"
13925: profile17 = ps16.Profiles.Add(plane15)
13926: stepName = "profile17.Lines2d.AddBy2Points"
13927: line18 = profile17.Lines2d.AddBy2Points(Coordinate(profile17, 0.03, -0.01, 0.0, 0), Coordinate(profile17, 0.03, -0.01, 0.0, 1), Coordinate(profile17, 0.03, 0.07, 0.0, 0), Coordinate(profile17, 0.03, 0.07, 0.0, 1))
13928: stepName = "profile17.Dimensions.Constraint"
13929: profile17.Dimensions.Constraint = False
13930: stepName = "profile17.Dimensions.AddLength"
13931: dimension19 = profile17.Dimensions.AddLength(line18)
13932: stepName = "profile17.Relations2d.AddFix"
13933: profile17.Relations2d.AddFix(line18)
13934: stepName = "profile17.End"
13935: validation20 = profile17.[End](12)
13936: If CInt(validation20) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation20))
13937: stepName = "profile17.Visible"
13938: profile17.Visible = False
13939: stepName = "helpers.SurfaceBody"
13940: surface21 = SurfaceBody(doc, profile17, PlaneSide(plane15, 2, 3), 0.03)
13941: stepName = "helpers.SplitBody"
13942: SplitBody(doc, model, surface21)
            Case "F01a"
13944: stepName = "helpers.BasePlane"
13945: plane1 = BasePlane(doc, "XY")
13946: stepName = "doc.ProfileSets.Add"
13947: ps2 = doc.ProfileSets.Add()
13948: stepName = "ps2.Profiles.Add"
13949: profile3 = ps2.Profiles.Add(plane1)
13950: stepName = "profile3.Lines2d.AddBy2Points"
13951: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
13952: stepName = "profile3.Lines2d.AddBy2Points"
13953: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
13954: stepName = "profile3.Lines2d.AddBy2Points"
13955: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
13956: stepName = "profile3.Lines2d.AddBy2Points"
13957: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
13958: stepName = "profile3.Relations2d.AddKeypoint"
13959: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
13960: stepName = "profile3.Relations2d.AddKeypoint"
13961: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
13962: stepName = "profile3.Relations2d.AddKeypoint"
13963: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
13964: stepName = "profile3.Relations2d.AddKeypoint"
13965: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
13966: stepName = "profile3.Relations2d.AddFix"
13967: profile3.Relations2d.AddFix(line4)
13968: stepName = "profile3.Relations2d.AddFix"
13969: profile3.Relations2d.AddFix(line6)
13970: stepName = "profile3.Dimensions.Constraint"
13971: profile3.Dimensions.Constraint = False
13972: stepName = "profile3.Dimensions.AddLength"
13973: dimension8 = profile3.Dimensions.AddLength(line4)
13974: stepName = "profile3.Dimensions.AddLength"
13975: dimension9 = profile3.Dimensions.AddLength(line5)
13976: stepName = "profile3.End"
13977: validation10 = profile3.[End](12)
13978: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
13979: stepName = "profile3.Visible"
13980: profile3.Visible = False
13981: stepName = "helpers.BodyVolume"
13982: volume11 = BodyVolume(doc)
13983: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
13984: array303 = TypedArray("Profile", New Object() {profile3})
13985: model = doc.Models.AddFiniteExtrudedProtrusion(1, array303, PlaneSide(plane1, 2, 2), 0.01)
13986: stepName = "helpers.CheckFeature"
13987: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
13988: stepName = "model.ExtrudedProtrusions.Item"
13989: feature12 = model.ExtrudedProtrusions.Item(1)
            Case "F01b"
13991: stepName = "helpers.BasePlane"
13992: plane1 = BasePlane(doc, "XY")
13993: stepName = "doc.ProfileSets.Add"
13994: ps2 = doc.ProfileSets.Add()
13995: stepName = "ps2.Profiles.Add"
13996: profile3 = ps2.Profiles.Add(plane1)
13997: stepName = "profile3.Lines2d.AddBy2Points"
13998: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
13999: stepName = "profile3.Lines2d.AddBy2Points"
14000: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
14001: stepName = "profile3.Lines2d.AddBy2Points"
14002: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
14003: stepName = "profile3.Lines2d.AddBy2Points"
14004: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
14005: stepName = "profile3.Relations2d.AddKeypoint"
14006: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
14007: stepName = "profile3.Relations2d.AddKeypoint"
14008: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
14009: stepName = "profile3.Relations2d.AddKeypoint"
14010: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
14011: stepName = "profile3.Relations2d.AddKeypoint"
14012: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
14013: stepName = "profile3.Relations2d.AddFix"
14014: profile3.Relations2d.AddFix(line4)
14015: stepName = "profile3.Relations2d.AddFix"
14016: profile3.Relations2d.AddFix(line6)
14017: stepName = "profile3.Dimensions.Constraint"
14018: profile3.Dimensions.Constraint = False
14019: stepName = "profile3.Dimensions.AddLength"
14020: dimension8 = profile3.Dimensions.AddLength(line4)
14021: stepName = "profile3.Dimensions.AddLength"
14022: dimension9 = profile3.Dimensions.AddLength(line5)
14023: stepName = "profile3.End"
14024: validation10 = profile3.[End](12)
14025: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
14026: stepName = "profile3.Visible"
14027: profile3.Visible = False
14028: stepName = "helpers.BodyVolume"
14029: volume11 = BodyVolume(doc)
14030: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
14031: array304 = TypedArray("Profile", New Object() {profile3})
14032: model = doc.Models.AddFiniteExtrudedProtrusion(1, array304, PlaneSide(plane1, 2, 2), 0.012)
14033: stepName = "helpers.CheckFeature"
14034: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
14035: stepName = "model.ExtrudedProtrusions.Item"
14036: feature12 = model.ExtrudedProtrusions.Item(1)
            Case "F04a"
14038: stepName = "helpers.BasePlane"
14039: plane1 = BasePlane(doc, "XY")
14040: stepName = "doc.ProfileSets.Add"
14041: ps2 = doc.ProfileSets.Add()
14042: stepName = "ps2.Profiles.Add"
14043: profile3 = ps2.Profiles.Add(plane1)
14044: stepName = "profile3.Lines2d.AddBy2Points"
14045: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
14046: stepName = "profile3.Lines2d.AddBy2Points"
14047: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
14048: stepName = "profile3.Lines2d.AddBy2Points"
14049: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
14050: stepName = "profile3.Lines2d.AddBy2Points"
14051: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
14052: stepName = "profile3.Relations2d.AddKeypoint"
14053: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
14054: stepName = "profile3.Relations2d.AddKeypoint"
14055: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
14056: stepName = "profile3.Relations2d.AddKeypoint"
14057: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
14058: stepName = "profile3.Relations2d.AddKeypoint"
14059: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
14060: stepName = "profile3.Relations2d.AddFix"
14061: profile3.Relations2d.AddFix(line4)
14062: stepName = "profile3.Relations2d.AddFix"
14063: profile3.Relations2d.AddFix(line6)
14064: stepName = "profile3.Dimensions.Constraint"
14065: profile3.Dimensions.Constraint = False
14066: stepName = "profile3.Dimensions.AddLength"
14067: dimension8 = profile3.Dimensions.AddLength(line4)
14068: stepName = "profile3.Dimensions.AddLength"
14069: dimension9 = profile3.Dimensions.AddLength(line5)
14070: stepName = "profile3.End"
14071: validation10 = profile3.[End](12)
14072: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
14073: stepName = "profile3.Visible"
14074: profile3.Visible = False
14075: stepName = "helpers.BodyVolume"
14076: volume11 = BodyVolume(doc)
14077: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
14078: array305 = TypedArray("Profile", New Object() {profile3})
14079: model = doc.Models.AddFiniteExtrudedProtrusion(1, array305, PlaneSide(plane1, 2, 2), 0.01)
14080: stepName = "helpers.CheckFeature"
14081: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
14082: stepName = "model.ExtrudedProtrusions.Item"
14083: feature12 = model.ExtrudedProtrusions.Item(1)
14084: stepName = "helpers.FaceAt"
14085: face13 = FaceAt(model, 0.0, 0.0, 0.01, 0, 0, 1)
14086: stepName = "doc.RefPlanes.AddParallelByDistance"
14087: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
14088: stepName = "doc.ProfileSets.Add"
14089: ps15 = doc.ProfileSets.Add()
14090: stepName = "ps15.Profiles.Add"
14091: profile16 = ps15.Profiles.Add(plane14)
14092: stepName = "profile16.Holes2d.Add"
14093: point17 = profile16.Holes2d.Add(Coordinate(profile16, 0.0, 0.0, 0.01, 0), Coordinate(profile16, 0.0, 0.0, 0.01, 1))
14094: stepName = "profile16.End"
14095: validation18 = profile16.[End](1)
14096: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
14097: stepName = "profile16.Visible"
14098: profile16.Visible = False
14099: stepName = "doc.HoleDataCollection.Add"
14100: holedata19 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.005, 0.0, 0.0, 0.0, 0.0, 0)
14101: stepName = "helpers.BodyVolume"
14102: volume21 = BodyVolume(doc)
14103: stepName = "model.Holes.AddThroughAll"
14104: hole20 = model.Holes.AddThroughAll(profile16, 1, holedata19)
14105: stepName = "helpers.CheckFeature"
14106: CheckFeature(doc, hole20, volume21, "change", "model.Holes.AddThroughAll", False)
            Case "F04b"
14108: stepName = "helpers.BasePlane"
14109: plane1 = BasePlane(doc, "XY")
14110: stepName = "doc.ProfileSets.Add"
14111: ps2 = doc.ProfileSets.Add()
14112: stepName = "ps2.Profiles.Add"
14113: profile3 = ps2.Profiles.Add(plane1)
14114: stepName = "profile3.Lines2d.AddBy2Points"
14115: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
14116: stepName = "profile3.Lines2d.AddBy2Points"
14117: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
14118: stepName = "profile3.Lines2d.AddBy2Points"
14119: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
14120: stepName = "profile3.Lines2d.AddBy2Points"
14121: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
14122: stepName = "profile3.Relations2d.AddKeypoint"
14123: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
14124: stepName = "profile3.Relations2d.AddKeypoint"
14125: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
14126: stepName = "profile3.Relations2d.AddKeypoint"
14127: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
14128: stepName = "profile3.Relations2d.AddKeypoint"
14129: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
14130: stepName = "profile3.Relations2d.AddFix"
14131: profile3.Relations2d.AddFix(line4)
14132: stepName = "profile3.Relations2d.AddFix"
14133: profile3.Relations2d.AddFix(line6)
14134: stepName = "profile3.Dimensions.Constraint"
14135: profile3.Dimensions.Constraint = False
14136: stepName = "profile3.Dimensions.AddLength"
14137: dimension8 = profile3.Dimensions.AddLength(line4)
14138: stepName = "profile3.Dimensions.AddLength"
14139: dimension9 = profile3.Dimensions.AddLength(line5)
14140: stepName = "profile3.End"
14141: validation10 = profile3.[End](12)
14142: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
14143: stepName = "profile3.Visible"
14144: profile3.Visible = False
14145: stepName = "helpers.BodyVolume"
14146: volume11 = BodyVolume(doc)
14147: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
14148: array306 = TypedArray("Profile", New Object() {profile3})
14149: model = doc.Models.AddFiniteExtrudedProtrusion(1, array306, PlaneSide(plane1, 2, 2), 0.01)
14150: stepName = "helpers.CheckFeature"
14151: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
14152: stepName = "model.ExtrudedProtrusions.Item"
14153: feature12 = model.ExtrudedProtrusions.Item(1)
14154: stepName = "helpers.FaceAt"
14155: face13 = FaceAt(model, 0.0, 0.0, 0.01, 0, 0, 1)
14156: stepName = "doc.RefPlanes.AddParallelByDistance"
14157: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
14158: stepName = "doc.ProfileSets.Add"
14159: ps15 = doc.ProfileSets.Add()
14160: stepName = "ps15.Profiles.Add"
14161: profile16 = ps15.Profiles.Add(plane14)
14162: stepName = "profile16.Holes2d.Add"
14163: point17 = profile16.Holes2d.Add(Coordinate(profile16, 0.0, 0.0, 0.01, 0), Coordinate(profile16, 0.0, 0.0, 0.01, 1))
14164: stepName = "profile16.End"
14165: validation18 = profile16.[End](1)
14166: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
14167: stepName = "profile16.Visible"
14168: profile16.Visible = False
14169: stepName = "doc.HoleDataCollection.Add"
14170: holedata19 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igCounterboreHole"), 0.005, 0.009, 0.003, 0.0, 0.0, 0)
14171: stepName = "helpers.BodyVolume"
14172: volume21 = BodyVolume(doc)
14173: stepName = "model.Holes.AddThroughAll"
14174: hole20 = model.Holes.AddThroughAll(profile16, 1, holedata19)
14175: stepName = "helpers.CheckFeature"
14176: CheckFeature(doc, hole20, volume21, "change", "model.Holes.AddThroughAll", False)
            Case "F04c"
14178: stepName = "helpers.BasePlane"
14179: plane1 = BasePlane(doc, "XY")
14180: stepName = "doc.ProfileSets.Add"
14181: ps2 = doc.ProfileSets.Add()
14182: stepName = "ps2.Profiles.Add"
14183: profile3 = ps2.Profiles.Add(plane1)
14184: stepName = "profile3.Lines2d.AddBy2Points"
14185: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
14186: stepName = "profile3.Lines2d.AddBy2Points"
14187: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
14188: stepName = "profile3.Lines2d.AddBy2Points"
14189: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
14190: stepName = "profile3.Lines2d.AddBy2Points"
14191: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
14192: stepName = "profile3.Relations2d.AddKeypoint"
14193: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
14194: stepName = "profile3.Relations2d.AddKeypoint"
14195: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
14196: stepName = "profile3.Relations2d.AddKeypoint"
14197: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
14198: stepName = "profile3.Relations2d.AddKeypoint"
14199: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
14200: stepName = "profile3.Relations2d.AddFix"
14201: profile3.Relations2d.AddFix(line4)
14202: stepName = "profile3.Relations2d.AddFix"
14203: profile3.Relations2d.AddFix(line6)
14204: stepName = "profile3.Dimensions.Constraint"
14205: profile3.Dimensions.Constraint = False
14206: stepName = "profile3.Dimensions.AddLength"
14207: dimension8 = profile3.Dimensions.AddLength(line4)
14208: stepName = "profile3.Dimensions.AddLength"
14209: dimension9 = profile3.Dimensions.AddLength(line5)
14210: stepName = "profile3.End"
14211: validation10 = profile3.[End](12)
14212: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
14213: stepName = "profile3.Visible"
14214: profile3.Visible = False
14215: stepName = "helpers.BodyVolume"
14216: volume11 = BodyVolume(doc)
14217: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
14218: array307 = TypedArray("Profile", New Object() {profile3})
14219: model = doc.Models.AddFiniteExtrudedProtrusion(1, array307, PlaneSide(plane1, 2, 2), 0.01)
14220: stepName = "helpers.CheckFeature"
14221: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
14222: stepName = "model.ExtrudedProtrusions.Item"
14223: feature12 = model.ExtrudedProtrusions.Item(1)
14224: stepName = "helpers.FaceAt"
14225: face13 = FaceAt(model, 0.0, 0.0, 0.01, 0, 0, 1)
14226: stepName = "doc.RefPlanes.AddParallelByDistance"
14227: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
14228: stepName = "doc.ProfileSets.Add"
14229: ps15 = doc.ProfileSets.Add()
14230: stepName = "ps15.Profiles.Add"
14231: profile16 = ps15.Profiles.Add(plane14)
14232: stepName = "profile16.Holes2d.Add"
14233: point17 = profile16.Holes2d.Add(Coordinate(profile16, 0.0, 0.0, 0.01, 0), Coordinate(profile16, 0.0, 0.0, 0.01, 1))
14234: stepName = "profile16.End"
14235: validation18 = profile16.[End](1)
14236: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
14237: stepName = "profile16.Visible"
14238: profile16.Visible = False
14239: stepName = "doc.HoleDataCollection.Add"
14240: holedata19 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.005, 0.0, 0.0, 0.0, 0.0, 0)
14241: stepName = "helpers.BodyVolume"
14242: volume21 = BodyVolume(doc)
14243: stepName = "model.Holes.AddFinite"
14244: hole20 = model.Holes.AddFinite(profile16, 1, 0.006, holedata19)
14245: stepName = "helpers.CheckFeature"
14246: CheckFeature(doc, hole20, volume21, "change", "model.Holes.AddFinite", False)
            Case "F04d"
14248: stepName = "helpers.BasePlane"
14249: plane1 = BasePlane(doc, "XY")
14250: stepName = "doc.ProfileSets.Add"
14251: ps2 = doc.ProfileSets.Add()
14252: stepName = "ps2.Profiles.Add"
14253: profile3 = ps2.Profiles.Add(plane1)
14254: stepName = "profile3.Lines2d.AddBy2Points"
14255: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
14256: stepName = "profile3.Lines2d.AddBy2Points"
14257: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
14258: stepName = "profile3.Lines2d.AddBy2Points"
14259: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
14260: stepName = "profile3.Lines2d.AddBy2Points"
14261: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
14262: stepName = "profile3.Relations2d.AddKeypoint"
14263: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
14264: stepName = "profile3.Relations2d.AddKeypoint"
14265: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
14266: stepName = "profile3.Relations2d.AddKeypoint"
14267: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
14268: stepName = "profile3.Relations2d.AddKeypoint"
14269: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
14270: stepName = "profile3.Relations2d.AddFix"
14271: profile3.Relations2d.AddFix(line4)
14272: stepName = "profile3.Relations2d.AddFix"
14273: profile3.Relations2d.AddFix(line6)
14274: stepName = "profile3.Dimensions.Constraint"
14275: profile3.Dimensions.Constraint = False
14276: stepName = "profile3.Dimensions.AddLength"
14277: dimension8 = profile3.Dimensions.AddLength(line4)
14278: stepName = "profile3.Dimensions.AddLength"
14279: dimension9 = profile3.Dimensions.AddLength(line5)
14280: stepName = "profile3.End"
14281: validation10 = profile3.[End](12)
14282: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
14283: stepName = "profile3.Visible"
14284: profile3.Visible = False
14285: stepName = "helpers.BodyVolume"
14286: volume11 = BodyVolume(doc)
14287: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
14288: array308 = TypedArray("Profile", New Object() {profile3})
14289: model = doc.Models.AddFiniteExtrudedProtrusion(1, array308, PlaneSide(plane1, 2, 2), 0.01)
14290: stepName = "helpers.CheckFeature"
14291: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
14292: stepName = "model.ExtrudedProtrusions.Item"
14293: feature12 = model.ExtrudedProtrusions.Item(1)
14294: stepName = "helpers.FaceAt"
14295: face13 = FaceAt(model, 0.0, 0.0, 0.01, 0, 0, 1)
14296: stepName = "doc.RefPlanes.AddParallelByDistance"
14297: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
14298: stepName = "doc.ProfileSets.Add"
14299: ps15 = doc.ProfileSets.Add()
14300: stepName = "ps15.Profiles.Add"
14301: profile16 = ps15.Profiles.Add(plane14)
14302: stepName = "profile16.Holes2d.Add"
14303: point17 = profile16.Holes2d.Add(Coordinate(profile16, 0.0, 0.0, 0.01, 0), Coordinate(profile16, 0.0, 0.0, 0.01, 1))
14304: stepName = "profile16.End"
14305: validation18 = profile16.[End](1)
14306: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
14307: stepName = "profile16.Visible"
14308: profile16.Visible = False
14309: stepName = "doc.HoleDataCollection.Add"
14310: holedata19 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.005, 0.0, 0.0, 0.0, 0.0, 0)
14311: stepName = "helpers.FaceAt"
14312: face21 = FaceAt(model, 0.0, 0.0, 0.01, 0, 0, 1)
14313: stepName = "helpers.FaceAt"
14314: face22 = FaceAt(model, 0.0, 0.0, 0.0, 0, 0, -1)
14315: stepName = "helpers.BodyVolume"
14316: volume23 = BodyVolume(doc)
14317: stepName = "model.Holes.AddFromTo"
14318: hole20 = model.Holes.AddFromTo(profile16, face21, face22, holedata19)
14319: stepName = "helpers.CheckFeature"
14320: CheckFeature(doc, hole20, volume23, "change", "model.Holes.AddFromTo", False)
            Case "F04e"
14322: stepName = "helpers.BasePlane"
14323: plane1 = BasePlane(doc, "XY")
14324: stepName = "doc.ProfileSets.Add"
14325: ps2 = doc.ProfileSets.Add()
14326: stepName = "ps2.Profiles.Add"
14327: profile3 = ps2.Profiles.Add(plane1)
14328: stepName = "profile3.Lines2d.AddBy2Points"
14329: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
14330: stepName = "profile3.Lines2d.AddBy2Points"
14331: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
14332: stepName = "profile3.Lines2d.AddBy2Points"
14333: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
14334: stepName = "profile3.Lines2d.AddBy2Points"
14335: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
14336: stepName = "profile3.Relations2d.AddKeypoint"
14337: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
14338: stepName = "profile3.Relations2d.AddKeypoint"
14339: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
14340: stepName = "profile3.Relations2d.AddKeypoint"
14341: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
14342: stepName = "profile3.Relations2d.AddKeypoint"
14343: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
14344: stepName = "profile3.Relations2d.AddFix"
14345: profile3.Relations2d.AddFix(line4)
14346: stepName = "profile3.Relations2d.AddFix"
14347: profile3.Relations2d.AddFix(line6)
14348: stepName = "profile3.Dimensions.Constraint"
14349: profile3.Dimensions.Constraint = False
14350: stepName = "profile3.Dimensions.AddLength"
14351: dimension8 = profile3.Dimensions.AddLength(line4)
14352: stepName = "profile3.Dimensions.AddLength"
14353: dimension9 = profile3.Dimensions.AddLength(line5)
14354: stepName = "profile3.End"
14355: validation10 = profile3.[End](12)
14356: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
14357: stepName = "profile3.Visible"
14358: profile3.Visible = False
14359: stepName = "helpers.BodyVolume"
14360: volume11 = BodyVolume(doc)
14361: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
14362: array309 = TypedArray("Profile", New Object() {profile3})
14363: model = doc.Models.AddFiniteExtrudedProtrusion(1, array309, PlaneSide(plane1, 2, 2), 0.01)
14364: stepName = "helpers.CheckFeature"
14365: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
14366: stepName = "model.ExtrudedProtrusions.Item"
14367: feature12 = model.ExtrudedProtrusions.Item(1)
14368: stepName = "helpers.FaceAt"
14369: face13 = FaceAt(model, 0.0, 0.0, 0.01, 0, 0, 1)
14370: stepName = "doc.RefPlanes.AddParallelByDistance"
14371: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
14372: stepName = "doc.ProfileSets.Add"
14373: ps15 = doc.ProfileSets.Add()
14374: stepName = "ps15.Profiles.Add"
14375: profile16 = ps15.Profiles.Add(plane14)
14376: stepName = "profile16.Holes2d.Add"
14377: point17 = profile16.Holes2d.Add(Coordinate(profile16, 0.0, 0.0, 0.01, 0), Coordinate(profile16, 0.0, 0.0, 0.01, 1))
14378: stepName = "profile16.End"
14379: validation18 = profile16.[End](1)
14380: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
14381: stepName = "profile16.Visible"
14382: profile16.Visible = False
14383: stepName = "doc.HoleDataCollection.Add"
14384: holedata19 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.005, 0.0, 0.0, 0.0, 0.0, 118)
14385: stepName = "helpers.BodyVolume"
14386: volume21 = BodyVolume(doc)
14387: stepName = "model.Holes.AddFinite"
14388: hole20 = model.Holes.AddFinite(profile16, 1, 0.006, holedata19)
14389: stepName = "helpers.CheckFeature"
14390: CheckFeature(doc, hole20, volume21, "change", "model.Holes.AddFinite", False)
            Case "F10a"
14392: stepName = "helpers.ComponentFile"
14393: filename1 = ComponentFile(doc, "F10a-block")
14394: stepName = "doc.Occurrences.AddByFilename"
14395: occurrence2 = doc.Occurrences.AddByFilename(filename1)
14396: stepName = "helpers.ClearInitialRelations"
14397: ClearInitialRelations(occurrence2)
14398: stepName = "occurrence2.PutTransform"
14399: occurrence2.PutTransform(0, 0, 0, 0, 0, 0)
14400: stepName = "doc.Relations3d.AddGround"
14401: ground3 = doc.Relations3d.AddGround(occurrence2)
14402: stepName = "helpers.ComponentFile"
14403: filename4 = ComponentFile(doc, "F10a-pin")
14404: stepName = "doc.Occurrences.AddByFilename"
14405: occurrence5 = doc.Occurrences.AddByFilename(filename4)
14406: stepName = "helpers.ClearInitialRelations"
14407: ClearInitialRelations(occurrence5)
14408: stepName = "occurrence5.PutTransform"
14409: occurrence5.PutTransform(0, 0, 0, 0, 0, 0)
14410: stepName = "helpers.FusionJoint"
14411: FusionJoint(doc, occurrence2, occurrence5, "rigid", 0.0)
14412: stepName = "helpers.CheckAssembly"
14413: CheckAssembly(doc, 2, 4, 3)
            Case "F10b"
14415: stepName = "helpers.ComponentFile"
14416: filename1 = ComponentFile(doc, "F10b-block")
14417: stepName = "doc.Occurrences.AddByFilename"
14418: occurrence2 = doc.Occurrences.AddByFilename(filename1)
14419: stepName = "helpers.ClearInitialRelations"
14420: ClearInitialRelations(occurrence2)
14421: stepName = "occurrence2.PutTransform"
14422: occurrence2.PutTransform(0, 0, 0, 0, 0, 0)
14423: stepName = "doc.Relations3d.AddGround"
14424: ground3 = doc.Relations3d.AddGround(occurrence2)
14425: stepName = "helpers.ComponentFile"
14426: filename4 = ComponentFile(doc, "F10b-pin")
14427: stepName = "doc.Occurrences.AddByFilename"
14428: occurrence5 = doc.Occurrences.AddByFilename(filename4)
14429: stepName = "helpers.ClearInitialRelations"
14430: ClearInitialRelations(occurrence5)
14431: stepName = "occurrence5.PutTransform"
14432: occurrence5.PutTransform(0, 0, 0, 0, 0, 0)
14433: stepName = "helpers.FusionJoint"
14434: FusionJoint(doc, occurrence2, occurrence5, "revolute", 0.0)
14435: stepName = "helpers.CheckAssembly"
14436: CheckAssembly(doc, 2, 3, 2)
            Case "F10c"
14438: stepName = "helpers.ComponentFile"
14439: filename1 = ComponentFile(doc, "F10c-block")
14440: stepName = "doc.Occurrences.AddByFilename"
14441: occurrence2 = doc.Occurrences.AddByFilename(filename1)
14442: stepName = "helpers.ClearInitialRelations"
14443: ClearInitialRelations(occurrence2)
14444: stepName = "occurrence2.PutTransform"
14445: occurrence2.PutTransform(0, 0, 0, 0, 0, 0)
14446: stepName = "doc.Relations3d.AddGround"
14447: ground3 = doc.Relations3d.AddGround(occurrence2)
14448: stepName = "helpers.ComponentFile"
14449: filename4 = ComponentFile(doc, "F10c-pin")
14450: stepName = "doc.Occurrences.AddByFilename"
14451: occurrence5 = doc.Occurrences.AddByFilename(filename4)
14452: stepName = "helpers.ClearInitialRelations"
14453: ClearInitialRelations(occurrence5)
14454: stepName = "occurrence5.PutTransform"
14455: occurrence5.PutTransform(0, 0, 0, 0, 0, 0)
14456: stepName = "helpers.FusionJoint"
14457: FusionJoint(doc, occurrence2, occurrence5, "slider", 0.0)
14458: stepName = "helpers.CheckAssembly"
14459: CheckAssembly(doc, 2, 3, 2)
            Case "F10d"
14461: stepName = "helpers.ComponentFile"
14462: filename1 = ComponentFile(doc, "F10d-block")
14463: stepName = "doc.Occurrences.AddByFilename"
14464: occurrence2 = doc.Occurrences.AddByFilename(filename1)
14465: stepName = "helpers.ClearInitialRelations"
14466: ClearInitialRelations(occurrence2)
14467: stepName = "occurrence2.PutTransform"
14468: occurrence2.PutTransform(0, 0, 0, 0, 0, 0)
14469: stepName = "doc.Relations3d.AddGround"
14470: ground3 = doc.Relations3d.AddGround(occurrence2)
14471: stepName = "helpers.ComponentFile"
14472: filename4 = ComponentFile(doc, "F10d-pin")
14473: stepName = "doc.Occurrences.AddByFilename"
14474: occurrence5 = doc.Occurrences.AddByFilename(filename4)
14475: stepName = "helpers.ClearInitialRelations"
14476: ClearInitialRelations(occurrence5)
14477: stepName = "occurrence5.PutTransform"
14478: occurrence5.PutTransform(0, 0, 0, 0, 0, 0)
14479: stepName = "helpers.FusionJoint"
14480: FusionJoint(doc, occurrence2, occurrence5, "rigid", 0.0)
14481: stepName = "ground3.Delete"
14482: ground3.Delete()
14483: stepName = "helpers.CheckAssembly"
14484: CheckAssembly(doc, 2, 3, 3)
            Case "F10e"
14486: stepName = "helpers.ComponentFile"
14487: filename1 = ComponentFile(doc, "F10e-block")
14488: stepName = "doc.Occurrences.AddByFilename"
14489: occurrence2 = doc.Occurrences.AddByFilename(filename1)
14490: stepName = "helpers.ClearInitialRelations"
14491: ClearInitialRelations(occurrence2)
14492: stepName = "occurrence2.PutTransform"
14493: occurrence2.PutTransform(0, 0, 0, 0, 0, 0)
14494: stepName = "doc.Relations3d.AddGround"
14495: ground3 = doc.Relations3d.AddGround(occurrence2)
14496: stepName = "helpers.ComponentFile"
14497: filename4 = ComponentFile(doc, "F10e-pin")
14498: stepName = "doc.Occurrences.AddByFilename"
14499: occurrence5 = doc.Occurrences.AddByFilename(filename4)
14500: stepName = "helpers.ClearInitialRelations"
14501: ClearInitialRelations(occurrence5)
14502: stepName = "occurrence5.PutTransform"
14503: occurrence5.PutTransform(0, 0, 0, 0, 0, 0)
14504: stepName = "helpers.FusionJoint"
14505: FusionJoint(doc, occurrence2, occurrence5, "rigid", 0.0)
14506: stepName = "occurrence5.Visible"
14507: occurrence5.Visible = False
14508: stepName = "helpers.CheckAssembly"
14509: CheckAssembly(doc, 2, 4, 3)
            Case "F10f"
14511: stepName = "helpers.ComponentFile"
14512: filename1 = ComponentFile(doc, "F10f-block")
14513: stepName = "doc.Occurrences.AddByFilename"
14514: occurrence2 = doc.Occurrences.AddByFilename(filename1)
14515: stepName = "helpers.ClearInitialRelations"
14516: ClearInitialRelations(occurrence2)
14517: stepName = "occurrence2.PutTransform"
14518: occurrence2.PutTransform(0, 0, 0, 0, 0, 0)
14519: stepName = "doc.Relations3d.AddGround"
14520: ground3 = doc.Relations3d.AddGround(occurrence2)
14521: stepName = "helpers.ComponentFile"
14522: filename4 = ComponentFile(doc, "F10f-pin")
14523: stepName = "doc.Occurrences.AddByFilename"
14524: occurrence5 = doc.Occurrences.AddByFilename(filename4)
14525: stepName = "helpers.ClearInitialRelations"
14526: ClearInitialRelations(occurrence5)
14527: stepName = "occurrence5.PutTransform"
14528: occurrence5.PutTransform(0, 0, 0, 0, 0, 0)
14529: stepName = "helpers.FusionJoint"
14530: FusionJoint(doc, occurrence2, occurrence5, "slider", 0.0)
14531: stepName = "helpers.DriveJoint"
14532: DriveJoint(occurrence5, "slider", 0.005, 0)
14533: stepName = "helpers.CheckAssembly"
14534: CheckAssembly(doc, 2, 3, 2)
            Case "F10g"
14536: stepName = "helpers.ComponentFile"
14537: filename1 = ComponentFile(doc, "F10g-block")
14538: stepName = "doc.Occurrences.AddByFilename"
14539: occurrence2 = doc.Occurrences.AddByFilename(filename1)
14540: stepName = "helpers.ClearInitialRelations"
14541: ClearInitialRelations(occurrence2)
14542: stepName = "occurrence2.PutTransform"
14543: occurrence2.PutTransform(0, 0, 0, 0, 0, 0)
14544: stepName = "doc.Relations3d.AddGround"
14545: ground3 = doc.Relations3d.AddGround(occurrence2)
14546: stepName = "helpers.ComponentFile"
14547: filename4 = ComponentFile(doc, "F10g-pin")
14548: stepName = "doc.Occurrences.AddByFilename"
14549: occurrence5 = doc.Occurrences.AddByFilename(filename4)
14550: stepName = "helpers.ClearInitialRelations"
14551: ClearInitialRelations(occurrence5)
14552: stepName = "occurrence5.PutTransform"
14553: occurrence5.PutTransform(0, 0, 0, 0, 0, 0)
14554: stepName = "helpers.FusionJoint"
14555: FusionJoint(doc, occurrence2, occurrence5, "revolute", 0.0)
14556: stepName = "helpers.DriveJoint"
14557: DriveJoint(occurrence5, "revolute", 0.0, 90)
14558: stepName = "helpers.CheckAssembly"
14559: CheckAssembly(doc, 2, 3, 2)
            Case "D01a"
            Case "D01b"
            Case "D01c"
            Case "D01d"
            Case "D01e"
            Case "D01f"
            Case "D01g"
            Case "D01h"
            Case "D02a"
            Case "D03a"
            Case "D03b"
            Case "D03c"
            Case "D04a"
14573: stepName = "helpers.BasePlane"
14574: plane1 = BasePlane(doc, "XZ")
14575: stepName = "doc.ProfileSets.Add"
14576: ps2 = doc.ProfileSets.Add()
14577: stepName = "ps2.Profiles.Add"
14578: profile3 = ps2.Profiles.Add(plane1)
14579: stepName = "profile3.Lines2d.AddBy2Points"
14580: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.04, 0.0, 0.0, 0), Coordinate(profile3, 0.04, 0.0, 0.0, 1))
14581: stepName = "profile3.Dimensions.Constraint"
14582: profile3.Dimensions.Constraint = False
14583: stepName = "profile3.Dimensions.AddLength"
14584: dimension5 = profile3.Dimensions.AddLength(line4)
14585: stepName = "profile3.Lines2d.AddBy2Points"
14586: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.04, 0.0, 0.0, 0), Coordinate(profile3, 0.04, 0.0, 0.0, 1), Coordinate(profile3, 0.04, 0.0, 0.005, 0), Coordinate(profile3, 0.04, 0.0, 0.005, 1))
14587: stepName = "profile3.Dimensions.Constraint"
14588: profile3.Dimensions.Constraint = False
14589: stepName = "profile3.Dimensions.AddLength"
14590: dimension7 = profile3.Dimensions.AddLength(line6)
14591: stepName = "profile3.Lines2d.AddBy2Points"
14592: line8 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.04, 0.0, 0.005, 0), Coordinate(profile3, 0.04, 0.0, 0.005, 1), Coordinate(profile3, 0.005, 0.0, 0.005, 0), Coordinate(profile3, 0.005, 0.0, 0.005, 1))
14593: stepName = "profile3.Dimensions.Constraint"
14594: profile3.Dimensions.Constraint = False
14595: stepName = "profile3.Dimensions.AddLength"
14596: dimension9 = profile3.Dimensions.AddLength(line8)
14597: stepName = "profile3.Lines2d.AddBy2Points"
14598: line10 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.005, 0.0, 0.005, 0), Coordinate(profile3, 0.005, 0.0, 0.005, 1), Coordinate(profile3, 0.005, 0.0, 0.03, 0), Coordinate(profile3, 0.005, 0.0, 0.03, 1))
14599: stepName = "profile3.Dimensions.Constraint"
14600: profile3.Dimensions.Constraint = False
14601: stepName = "profile3.Dimensions.AddLength"
14602: dimension11 = profile3.Dimensions.AddLength(line10)
14603: stepName = "profile3.Lines2d.AddBy2Points"
14604: line12 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.005, 0.0, 0.03, 0), Coordinate(profile3, 0.005, 0.0, 0.03, 1), Coordinate(profile3, 0.0, 0.0, 0.03, 0), Coordinate(profile3, 0.0, 0.0, 0.03, 1))
14605: stepName = "profile3.Dimensions.Constraint"
14606: profile3.Dimensions.Constraint = False
14607: stepName = "profile3.Dimensions.AddLength"
14608: dimension13 = profile3.Dimensions.AddLength(line12)
14609: stepName = "profile3.Lines2d.AddBy2Points"
14610: line14 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.03, 0), Coordinate(profile3, 0.0, 0.0, 0.03, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
14611: stepName = "profile3.Dimensions.Constraint"
14612: profile3.Dimensions.Constraint = False
14613: stepName = "profile3.Dimensions.AddLength"
14614: dimension15 = profile3.Dimensions.AddLength(line14)
14615: stepName = "profile3.Relations2d.AddKeypoint"
14616: profile3.Relations2d.AddKeypoint(line4, 1, line6, 0)
14617: stepName = "profile3.Relations2d.AddKeypoint"
14618: profile3.Relations2d.AddKeypoint(line6, 1, line8, 0)
14619: stepName = "profile3.Relations2d.AddKeypoint"
14620: profile3.Relations2d.AddKeypoint(line8, 1, line10, 0)
14621: stepName = "profile3.Relations2d.AddKeypoint"
14622: profile3.Relations2d.AddKeypoint(line10, 1, line12, 0)
14623: stepName = "profile3.Relations2d.AddKeypoint"
14624: profile3.Relations2d.AddKeypoint(line12, 1, line14, 0)
14625: stepName = "profile3.Relations2d.AddFix"
14626: profile3.Relations2d.AddFix(line4)
14627: stepName = "profile3.End"
14628: validation16 = profile3.[End](12)
14629: If CInt(validation16) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation16))
14630: stepName = "profile3.Visible"
14631: profile3.Visible = False
14632: stepName = "helpers.BodyVolume"
14633: volume17 = BodyVolume(doc)
14634: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
14635: array310 = TypedArray("Profile", New Object() {profile3})
14636: model = doc.Models.AddFiniteExtrudedProtrusion(1, array310, PlaneSide(plane1, 1, 2), 0.03)
14637: stepName = "helpers.CheckFeature"
14638: CheckFeature(doc, model, volume17, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
14639: stepName = "model.ExtrudedProtrusions.Item"
14640: feature18 = model.ExtrudedProtrusions.Item(1)
14641: stepName = "helpers.FaceAt"
14642: face19 = FaceAt(model, 0.025, 0.015, 0.005, 0, 0, 1)
14643: stepName = "doc.RefPlanes.AddParallelByDistance"
14644: plane20 = doc.RefPlanes.AddParallelByDistance(face19, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
14645: stepName = "doc.ProfileSets.Add"
14646: ps21 = doc.ProfileSets.Add()
14647: stepName = "ps21.Profiles.Add"
14648: profile22 = ps21.Profiles.Add(plane20)
14649: stepName = "profile22.Holes2d.Add"
14650: point23 = profile22.Holes2d.Add(Coordinate(profile22, 0.025, 0.015, 0.005, 0), Coordinate(profile22, 0.025, 0.015, 0.005, 1))
14651: stepName = "profile22.End"
14652: validation24 = profile22.[End](1)
14653: If CInt(validation24) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation24))
14654: stepName = "profile22.Visible"
14655: profile22.Visible = False
14656: stepName = "doc.HoleDataCollection.Add"
14657: holedata25 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.006, 0.0, 0.0, 0.0, 0.0, 0)
14658: stepName = "helpers.BodyVolume"
14659: volume27 = BodyVolume(doc)
14660: stepName = "model.Holes.AddThroughAll"
14661: hole26 = model.Holes.AddThroughAll(profile22, 1, holedata25)
14662: stepName = "helpers.CheckFeature"
14663: CheckFeature(doc, hole26, volume27, "change", "model.Holes.AddThroughAll", False)
            Case "D05a"
            Case "D06a"
14666: stepName = "helpers.BasePlane"
14667: plane1 = BasePlane(doc, "XY")
14668: stepName = "doc.ProfileSets.Add"
14669: ps2 = doc.ProfileSets.Add()
14670: stepName = "ps2.Profiles.Add"
14671: profile3 = ps2.Profiles.Add(plane1)
14672: stepName = "profile3.Lines2d.AddBy2Points"
14673: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.06, 0.0, 0.0, 0), Coordinate(profile3, 0.06, 0.0, 0.0, 1))
14674: stepName = "profile3.Dimensions.Constraint"
14675: profile3.Dimensions.Constraint = False
14676: stepName = "profile3.Dimensions.AddLength"
14677: dimension5 = profile3.Dimensions.AddLength(line4)
14678: stepName = "profile3.Lines2d.AddBy2Points"
14679: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.06, 0.0, 0.0, 0), Coordinate(profile3, 0.06, 0.0, 0.0, 1), Coordinate(profile3, 0.06, 0.02, 0.0, 0), Coordinate(profile3, 0.06, 0.02, 0.0, 1))
14680: stepName = "profile3.Dimensions.Constraint"
14681: profile3.Dimensions.Constraint = False
14682: stepName = "profile3.Dimensions.AddLength"
14683: dimension7 = profile3.Dimensions.AddLength(line6)
14684: stepName = "profile3.Lines2d.AddBy2Points"
14685: line8 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.06, 0.02, 0.0, 0), Coordinate(profile3, 0.06, 0.02, 0.0, 1), Coordinate(profile3, 0.04, 0.04, 0.0, 0), Coordinate(profile3, 0.04, 0.04, 0.0, 1))
14686: stepName = "profile3.Dimensions.Constraint"
14687: profile3.Dimensions.Constraint = False
14688: stepName = "profile3.Dimensions.AddLength"
14689: dimension9 = profile3.Dimensions.AddLength(line8)
14690: stepName = "profile3.Lines2d.AddBy2Points"
14691: line10 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.04, 0.04, 0.0, 0), Coordinate(profile3, 0.04, 0.04, 0.0, 1), Coordinate(profile3, 0.0, 0.04, 0.0, 0), Coordinate(profile3, 0.0, 0.04, 0.0, 1))
14692: stepName = "profile3.Dimensions.Constraint"
14693: profile3.Dimensions.Constraint = False
14694: stepName = "profile3.Dimensions.AddLength"
14695: dimension11 = profile3.Dimensions.AddLength(line10)
14696: stepName = "profile3.Lines2d.AddBy2Points"
14697: line12 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.04, 0.0, 0), Coordinate(profile3, 0.0, 0.04, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
14698: stepName = "profile3.Dimensions.Constraint"
14699: profile3.Dimensions.Constraint = False
14700: stepName = "profile3.Dimensions.AddLength"
14701: dimension13 = profile3.Dimensions.AddLength(line12)
14702: stepName = "profile3.Relations2d.AddKeypoint"
14703: profile3.Relations2d.AddKeypoint(line4, 1, line6, 0)
14704: stepName = "profile3.Relations2d.AddKeypoint"
14705: profile3.Relations2d.AddKeypoint(line6, 1, line8, 0)
14706: stepName = "profile3.Relations2d.AddKeypoint"
14707: profile3.Relations2d.AddKeypoint(line8, 1, line10, 0)
14708: stepName = "profile3.Relations2d.AddKeypoint"
14709: profile3.Relations2d.AddKeypoint(line10, 1, line12, 0)
14710: stepName = "profile3.Relations2d.AddFix"
14711: profile3.Relations2d.AddFix(line4)
14712: stepName = "profile3.End"
14713: validation14 = profile3.[End](12)
14714: If CInt(validation14) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation14))
14715: stepName = "profile3.Visible"
14716: profile3.Visible = False
14717: stepName = "helpers.BodyVolume"
14718: volume15 = BodyVolume(doc)
14719: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
14720: array311 = TypedArray("Profile", New Object() {profile3})
14721: model = doc.Models.AddFiniteExtrudedProtrusion(1, array311, PlaneSide(plane1, 2, 2), 0.01)
14722: stepName = "helpers.CheckFeature"
14723: CheckFeature(doc, model, volume15, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
14724: stepName = "model.ExtrudedProtrusions.Item"
14725: feature16 = model.ExtrudedProtrusions.Item(1)
14726: stepName = "helpers.FaceAt"
14727: face17 = FaceAt(model, 0.02, 0.02, 0.01, 0, 0, 1)
14728: stepName = "doc.RefPlanes.AddParallelByDistance"
14729: plane18 = doc.RefPlanes.AddParallelByDistance(face17, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
14730: stepName = "doc.ProfileSets.Add"
14731: ps19 = doc.ProfileSets.Add()
14732: stepName = "ps19.Profiles.Add"
14733: profile20 = ps19.Profiles.Add(plane18)
14734: stepName = "profile20.Holes2d.Add"
14735: point21 = profile20.Holes2d.Add(Coordinate(profile20, 0.02, 0.02, 0.01, 0), Coordinate(profile20, 0.02, 0.02, 0.01, 1))
14736: stepName = "profile20.End"
14737: validation22 = profile20.[End](1)
14738: If CInt(validation22) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation22))
14739: stepName = "profile20.Visible"
14740: profile20.Visible = False
14741: stepName = "doc.HoleDataCollection.Add"
14742: holedata23 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.01, 0.0, 0.0, 0.0, 0.0, 0)
14743: stepName = "helpers.BodyVolume"
14744: volume25 = BodyVolume(doc)
14745: stepName = "model.Holes.AddThroughAll"
14746: hole24 = model.Holes.AddThroughAll(profile20, 1, holedata23)
14747: stepName = "helpers.CheckFeature"
14748: CheckFeature(doc, hole24, volume25, "change", "model.Holes.AddThroughAll", False)
            Case "D08a"
            Case "D08b"
            Case "D09a"
            Case "D09b"
            Case "A12a/A12-sub"
14754: stepName = "helpers.Dependency"
14755: filename1 = Dependency("P01a")
14756: stepName = "doc.Occurrences.AddByFilename"
14757: occurrence2 = doc.Occurrences.AddByFilename(filename1)
14758: stepName = "helpers.ClearInitialRelations"
14759: ClearInitialRelations(occurrence2)
14760: stepName = "occurrence2.PutTransform"
14761: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
14762: stepName = "doc.Relations3d.AddGround"
14763: ground3 = doc.Relations3d.AddGround(occurrence2)
14764: stepName = "helpers.Dependency"
14765: filename4 = Dependency("P16a")
14766: stepName = "doc.Occurrences.AddByFilename"
14767: occurrence5 = doc.Occurrences.AddByFilename(filename4)
14768: stepName = "helpers.ClearInitialRelations"
14769: ClearInitialRelations(occurrence5)
14770: stepName = "occurrence5.PutTransform"
14771: occurrence5.PutTransform(0.0, 0.0, 0.01, 0, 0, 0)
14772: stepName = "doc.Relations3d.AddGround"
14773: ground6 = doc.Relations3d.AddGround(occurrence5)
14774: stepName = "helpers.CheckAssembly"
14775: CheckAssembly(doc, 2, 2, 0)
            Case "A12b/A12-sub"
14777: stepName = "helpers.Dependency"
14778: filename1 = Dependency("P01a")
14779: stepName = "doc.Occurrences.AddByFilename"
14780: occurrence2 = doc.Occurrences.AddByFilename(filename1)
14781: stepName = "helpers.ClearInitialRelations"
14782: ClearInitialRelations(occurrence2)
14783: stepName = "occurrence2.PutTransform"
14784: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
14785: stepName = "doc.Relations3d.AddGround"
14786: ground3 = doc.Relations3d.AddGround(occurrence2)
14787: stepName = "helpers.Dependency"
14788: filename4 = Dependency("P16a")
14789: stepName = "doc.Occurrences.AddByFilename"
14790: occurrence5 = doc.Occurrences.AddByFilename(filename4)
14791: stepName = "helpers.ClearInitialRelations"
14792: ClearInitialRelations(occurrence5)
14793: stepName = "occurrence5.PutTransform"
14794: occurrence5.PutTransform(0.0, 0.0, 0.01, 0, 0, 0)
14795: stepName = "doc.Relations3d.AddGround"
14796: ground6 = doc.Relations3d.AddGround(occurrence5)
14797: stepName = "helpers.CheckAssembly"
14798: CheckAssembly(doc, 2, 2, 0)
            Case "A12c/A12-sub"
14800: stepName = "helpers.Dependency"
14801: filename1 = Dependency("P01a")
14802: stepName = "doc.Occurrences.AddByFilename"
14803: occurrence2 = doc.Occurrences.AddByFilename(filename1)
14804: stepName = "helpers.ClearInitialRelations"
14805: ClearInitialRelations(occurrence2)
14806: stepName = "occurrence2.PutTransform"
14807: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
14808: stepName = "doc.Relations3d.AddGround"
14809: ground3 = doc.Relations3d.AddGround(occurrence2)
14810: stepName = "helpers.Dependency"
14811: filename4 = Dependency("P16a")
14812: stepName = "doc.Occurrences.AddByFilename"
14813: occurrence5 = doc.Occurrences.AddByFilename(filename4)
14814: stepName = "helpers.ClearInitialRelations"
14815: ClearInitialRelations(occurrence5)
14816: stepName = "occurrence5.PutTransform"
14817: occurrence5.PutTransform(0.0, 0.0, 0.01, 0, 0, 0)
14818: stepName = "doc.Relations3d.AddGround"
14819: ground6 = doc.Relations3d.AddGround(occurrence5)
14820: stepName = "helpers.CheckAssembly"
14821: CheckAssembly(doc, 2, 2, 0)
            Case "A13a/A13-pair"
14823: stepName = "helpers.Dependency"
14824: filename1 = Dependency("P01a")
14825: stepName = "doc.Occurrences.AddByFilename"
14826: occurrence2 = doc.Occurrences.AddByFilename(filename1)
14827: stepName = "helpers.ClearInitialRelations"
14828: ClearInitialRelations(occurrence2)
14829: stepName = "occurrence2.PutTransform"
14830: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
14831: stepName = "doc.Relations3d.AddGround"
14832: ground3 = doc.Relations3d.AddGround(occurrence2)
14833: stepName = "helpers.Dependency"
14834: filename4 = Dependency("P16a")
14835: stepName = "doc.Occurrences.AddByFilename"
14836: occurrence5 = doc.Occurrences.AddByFilename(filename4)
14837: stepName = "helpers.ClearInitialRelations"
14838: ClearInitialRelations(occurrence5)
14839: stepName = "occurrence5.PutTransform"
14840: occurrence5.PutTransform(0.0, 0.0, 0.01, 0, 0, 0)
14841: stepName = "doc.Relations3d.AddGround"
14842: ground6 = doc.Relations3d.AddGround(occurrence5)
14843: stepName = "helpers.CheckAssembly"
14844: CheckAssembly(doc, 2, 2, 0)
            Case "A13a/A13-mid"
14846: stepName = "helpers.Dependency"
14847: filename1 = Dependency("P02a")
14848: stepName = "doc.Occurrences.AddByFilename"
14849: occurrence2 = doc.Occurrences.AddByFilename(filename1)
14850: stepName = "helpers.ClearInitialRelations"
14851: ClearInitialRelations(occurrence2)
14852: stepName = "occurrence2.PutTransform"
14853: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
14854: stepName = "doc.Relations3d.AddGround"
14855: ground3 = doc.Relations3d.AddGround(occurrence2)
14856: stepName = "helpers.SubAssemblyFile"
14857: filename4 = SubAssemblyFile(doc, "A13a/A13-pair", "A13-pair")
14858: stepName = "doc.Occurrences.AddByFilename"
14859: occurrence5 = doc.Occurrences.AddByFilename(filename4)
14860: stepName = "helpers.ClearInitialRelations"
14861: ClearInitialRelations(occurrence5)
14862: stepName = "occurrence5.PutTransform"
14863: occurrence5.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
14864: stepName = "doc.Relations3d.AddGround"
14865: ground6 = doc.Relations3d.AddGround(occurrence5)
14866: stepName = "helpers.CheckAssembly"
14867: CheckAssembly(doc, 2, 2, 0)
            Case "A13b/A13-pair"
14869: stepName = "helpers.Dependency"
14870: filename1 = Dependency("P01a")
14871: stepName = "doc.Occurrences.AddByFilename"
14872: occurrence2 = doc.Occurrences.AddByFilename(filename1)
14873: stepName = "helpers.ClearInitialRelations"
14874: ClearInitialRelations(occurrence2)
14875: stepName = "occurrence2.PutTransform"
14876: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
14877: stepName = "doc.Relations3d.AddGround"
14878: ground3 = doc.Relations3d.AddGround(occurrence2)
14879: stepName = "helpers.Dependency"
14880: filename4 = Dependency("P16a")
14881: stepName = "doc.Occurrences.AddByFilename"
14882: occurrence5 = doc.Occurrences.AddByFilename(filename4)
14883: stepName = "helpers.ClearInitialRelations"
14884: ClearInitialRelations(occurrence5)
14885: stepName = "occurrence5.PutTransform"
14886: occurrence5.PutTransform(0.0, 0.0, 0.01, 0, 0, 0)
14887: stepName = "doc.Relations3d.AddGround"
14888: ground6 = doc.Relations3d.AddGround(occurrence5)
14889: stepName = "helpers.CheckAssembly"
14890: CheckAssembly(doc, 2, 2, 0)
            Case "A13b/A13-mid"
14892: stepName = "helpers.Dependency"
14893: filename1 = Dependency("P02a")
14894: stepName = "doc.Occurrences.AddByFilename"
14895: occurrence2 = doc.Occurrences.AddByFilename(filename1)
14896: stepName = "helpers.ClearInitialRelations"
14897: ClearInitialRelations(occurrence2)
14898: stepName = "occurrence2.PutTransform"
14899: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
14900: stepName = "doc.Relations3d.AddGround"
14901: ground3 = doc.Relations3d.AddGround(occurrence2)
14902: stepName = "helpers.SubAssemblyFile"
14903: filename4 = SubAssemblyFile(doc, "A13b/A13-pair", "A13-pair")
14904: stepName = "doc.Occurrences.AddByFilename"
14905: occurrence5 = doc.Occurrences.AddByFilename(filename4)
14906: stepName = "helpers.ClearInitialRelations"
14907: ClearInitialRelations(occurrence5)
14908: stepName = "occurrence5.PutTransform"
14909: occurrence5.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
14910: stepName = "doc.Relations3d.AddGround"
14911: ground6 = doc.Relations3d.AddGround(occurrence5)
14912: stepName = "helpers.CheckAssembly"
14913: CheckAssembly(doc, 2, 2, 0)
            Case "A21a/A21-pair"
14915: stepName = "helpers.Dependency"
14916: filename1 = Dependency("P01a")
14917: stepName = "doc.Occurrences.AddByFilename"
14918: occurrence2 = doc.Occurrences.AddByFilename(filename1)
14919: stepName = "helpers.ClearInitialRelations"
14920: ClearInitialRelations(occurrence2)
14921: stepName = "occurrence2.PutTransform"
14922: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
14923: stepName = "doc.Relations3d.AddGround"
14924: ground3 = doc.Relations3d.AddGround(occurrence2)
14925: stepName = "helpers.Dependency"
14926: filename4 = Dependency("P16a")
14927: stepName = "doc.Occurrences.AddByFilename"
14928: occurrence5 = doc.Occurrences.AddByFilename(filename4)
14929: stepName = "helpers.ClearInitialRelations"
14930: ClearInitialRelations(occurrence5)
14931: stepName = "occurrence5.PutTransform"
14932: occurrence5.PutTransform(0.0, 0.0, 0.01, 0, 0, 0)
14933: stepName = "doc.Relations3d.AddGround"
14934: ground6 = doc.Relations3d.AddGround(occurrence5)
14935: stepName = "helpers.CheckAssembly"
14936: CheckAssembly(doc, 2, 2, 0)
            Case "A21b/A21-pair"
14938: stepName = "helpers.Dependency"
14939: filename1 = Dependency("P01a")
14940: stepName = "doc.Occurrences.AddByFilename"
14941: occurrence2 = doc.Occurrences.AddByFilename(filename1)
14942: stepName = "helpers.ClearInitialRelations"
14943: ClearInitialRelations(occurrence2)
14944: stepName = "occurrence2.PutTransform"
14945: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
14946: stepName = "doc.Relations3d.AddGround"
14947: ground3 = doc.Relations3d.AddGround(occurrence2)
14948: stepName = "helpers.Dependency"
14949: filename4 = Dependency("P16a")
14950: stepName = "doc.Occurrences.AddByFilename"
14951: occurrence5 = doc.Occurrences.AddByFilename(filename4)
14952: stepName = "helpers.ClearInitialRelations"
14953: ClearInitialRelations(occurrence5)
14954: stepName = "occurrence5.PutTransform"
14955: occurrence5.PutTransform(0.0, 0.0, 0.01, 0, 0, 0)
14956: stepName = "doc.Relations3d.AddGround"
14957: ground6 = doc.Relations3d.AddGround(occurrence5)
14958: stepName = "helpers.CheckAssembly"
14959: CheckAssembly(doc, 2, 2, 0)
            Case "A21c/A21-pair"
14961: stepName = "helpers.Dependency"
14962: filename1 = Dependency("P01a")
14963: stepName = "doc.Occurrences.AddByFilename"
14964: occurrence2 = doc.Occurrences.AddByFilename(filename1)
14965: stepName = "helpers.ClearInitialRelations"
14966: ClearInitialRelations(occurrence2)
14967: stepName = "occurrence2.PutTransform"
14968: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
14969: stepName = "doc.Relations3d.AddGround"
14970: ground3 = doc.Relations3d.AddGround(occurrence2)
14971: stepName = "helpers.Dependency"
14972: filename4 = Dependency("P16a")
14973: stepName = "doc.Occurrences.AddByFilename"
14974: occurrence5 = doc.Occurrences.AddByFilename(filename4)
14975: stepName = "helpers.ClearInitialRelations"
14976: ClearInitialRelations(occurrence5)
14977: stepName = "occurrence5.PutTransform"
14978: occurrence5.PutTransform(0.0, 0.0, 0.01, 0, 0, 0)
14979: stepName = "doc.Relations3d.AddGround"
14980: ground6 = doc.Relations3d.AddGround(occurrence5)
14981: stepName = "helpers.CheckAssembly"
14982: CheckAssembly(doc, 2, 2, 0)
            Case "A22a/A21-pair"
14984: stepName = "helpers.Dependency"
14985: filename1 = Dependency("P01a")
14986: stepName = "doc.Occurrences.AddByFilename"
14987: occurrence2 = doc.Occurrences.AddByFilename(filename1)
14988: stepName = "helpers.ClearInitialRelations"
14989: ClearInitialRelations(occurrence2)
14990: stepName = "occurrence2.PutTransform"
14991: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
14992: stepName = "doc.Relations3d.AddGround"
14993: ground3 = doc.Relations3d.AddGround(occurrence2)
14994: stepName = "helpers.Dependency"
14995: filename4 = Dependency("P16a")
14996: stepName = "doc.Occurrences.AddByFilename"
14997: occurrence5 = doc.Occurrences.AddByFilename(filename4)
14998: stepName = "helpers.ClearInitialRelations"
14999: ClearInitialRelations(occurrence5)
15000: stepName = "occurrence5.PutTransform"
15001: occurrence5.PutTransform(0.0, 0.0, 0.01, 0, 0, 0)
15002: stepName = "doc.Relations3d.AddGround"
15003: ground6 = doc.Relations3d.AddGround(occurrence5)
15004: stepName = "helpers.CheckAssembly"
15005: CheckAssembly(doc, 2, 2, 0)
            Case "A22b/A21-pair"
15007: stepName = "helpers.Dependency"
15008: filename1 = Dependency("P01a")
15009: stepName = "doc.Occurrences.AddByFilename"
15010: occurrence2 = doc.Occurrences.AddByFilename(filename1)
15011: stepName = "helpers.ClearInitialRelations"
15012: ClearInitialRelations(occurrence2)
15013: stepName = "occurrence2.PutTransform"
15014: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
15015: stepName = "doc.Relations3d.AddGround"
15016: ground3 = doc.Relations3d.AddGround(occurrence2)
15017: stepName = "helpers.Dependency"
15018: filename4 = Dependency("P16a")
15019: stepName = "doc.Occurrences.AddByFilename"
15020: occurrence5 = doc.Occurrences.AddByFilename(filename4)
15021: stepName = "helpers.ClearInitialRelations"
15022: ClearInitialRelations(occurrence5)
15023: stepName = "occurrence5.PutTransform"
15024: occurrence5.PutTransform(0.0, 0.0, 0.01, 0, 0, 0)
15025: stepName = "doc.Relations3d.AddGround"
15026: ground6 = doc.Relations3d.AddGround(occurrence5)
15027: stepName = "helpers.CheckAssembly"
15028: CheckAssembly(doc, 2, 2, 0)
            Case "A24a/A24-pair"
15030: stepName = "helpers.Dependency"
15031: filename1 = Dependency("P01a")
15032: stepName = "doc.Occurrences.AddByFilename"
15033: occurrence2 = doc.Occurrences.AddByFilename(filename1)
15034: stepName = "helpers.ClearInitialRelations"
15035: ClearInitialRelations(occurrence2)
15036: stepName = "occurrence2.PutTransform"
15037: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
15038: stepName = "doc.Relations3d.AddGround"
15039: ground3 = doc.Relations3d.AddGround(occurrence2)
15040: stepName = "helpers.Dependency"
15041: filename4 = Dependency("P16a")
15042: stepName = "doc.Occurrences.AddByFilename"
15043: occurrence5 = doc.Occurrences.AddByFilename(filename4)
15044: stepName = "helpers.ClearInitialRelations"
15045: ClearInitialRelations(occurrence5)
15046: stepName = "occurrence5.PutTransform"
15047: occurrence5.PutTransform(0.0, 0.0, 0.01, 0, 0, 0)
15048: stepName = "occurrence5.OccurrenceDocument.Models.Item"
15049: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
15050: stepName = "helpers.FaceAt"
15051: face7 = FaceAt(componentmodel6, 0.0, 0.0, 0.0, 0, 0, -1)
15052: stepName = "doc.CreateReference"
15053: reference8 = doc.CreateReference(occurrence5, face7)
15054: stepName = "occurrence2.OccurrenceDocument.Models.Item"
15055: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
15056: stepName = "helpers.FaceAt"
15057: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.01, 0, 0, 1)
15058: stepName = "doc.CreateReference"
15059: reference11 = doc.CreateReference(occurrence2, face10)
15060: stepName = "doc.Relations3d.AddPlanar"
15061: array312 = TypedArray("Double", New Object() {0.0, 0.0, 0.0})
15062: array313 = TypedArray("Double", New Object() {0.0, 0.0, 0.01})
15063: relation12 = doc.Relations3d.AddPlanar(reference8, reference11, False, array312, array313)
15064: stepName = "relation12.FixedOffset"
15065: relation12.FixedOffset = True
15066: stepName = "relation12.Offset"
15067: relation12.Offset = 0.0
15068: stepName = "relation12.NormalsAligned"
15069: relation12.NormalsAligned = False
15070: stepName = "helpers.CheckJoint"
15071: CheckJoint(relation12, "planar", 0.0, 0.0, False)
15072: stepName = "helpers.CheckAssembly"
15073: CheckAssembly(doc, 2, 2, 1)
            Case "A24b/A24-pair"
15075: stepName = "helpers.Dependency"
15076: filename1 = Dependency("P01a")
15077: stepName = "doc.Occurrences.AddByFilename"
15078: occurrence2 = doc.Occurrences.AddByFilename(filename1)
15079: stepName = "helpers.ClearInitialRelations"
15080: ClearInitialRelations(occurrence2)
15081: stepName = "occurrence2.PutTransform"
15082: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
15083: stepName = "doc.Relations3d.AddGround"
15084: ground3 = doc.Relations3d.AddGround(occurrence2)
15085: stepName = "helpers.Dependency"
15086: filename4 = Dependency("P16a")
15087: stepName = "doc.Occurrences.AddByFilename"
15088: occurrence5 = doc.Occurrences.AddByFilename(filename4)
15089: stepName = "helpers.ClearInitialRelations"
15090: ClearInitialRelations(occurrence5)
15091: stepName = "occurrence5.PutTransform"
15092: occurrence5.PutTransform(0.0, 0.0, 0.01, 0, 0, 0)
15093: stepName = "occurrence5.OccurrenceDocument.Models.Item"
15094: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
15095: stepName = "helpers.FaceAt"
15096: face7 = FaceAt(componentmodel6, 0.0, 0.0, 0.0, 0, 0, -1)
15097: stepName = "doc.CreateReference"
15098: reference8 = doc.CreateReference(occurrence5, face7)
15099: stepName = "occurrence2.OccurrenceDocument.Models.Item"
15100: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
15101: stepName = "helpers.FaceAt"
15102: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.01, 0, 0, 1)
15103: stepName = "doc.CreateReference"
15104: reference11 = doc.CreateReference(occurrence2, face10)
15105: stepName = "doc.Relations3d.AddPlanar"
15106: array314 = TypedArray("Double", New Object() {0.0, 0.0, 0.0})
15107: array315 = TypedArray("Double", New Object() {0.0, 0.0, 0.01})
15108: relation12 = doc.Relations3d.AddPlanar(reference8, reference11, False, array314, array315)
15109: stepName = "relation12.FixedOffset"
15110: relation12.FixedOffset = True
15111: stepName = "relation12.Offset"
15112: relation12.Offset = 0.0
15113: stepName = "relation12.NormalsAligned"
15114: relation12.NormalsAligned = False
15115: stepName = "helpers.CheckJoint"
15116: CheckJoint(relation12, "planar", 0.0, 0.0, False)
15117: stepName = "helpers.CheckAssembly"
15118: CheckAssembly(doc, 2, 2, 1)
            Case "F10a-block"
15120: stepName = "helpers.BasePlane"
15121: plane1 = BasePlane(doc, "XY")
15122: stepName = "doc.ProfileSets.Add"
15123: ps2 = doc.ProfileSets.Add()
15124: stepName = "ps2.Profiles.Add"
15125: profile3 = ps2.Profiles.Add(plane1)
15126: stepName = "profile3.Lines2d.AddBy2Points"
15127: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
15128: stepName = "profile3.Lines2d.AddBy2Points"
15129: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
15130: stepName = "profile3.Lines2d.AddBy2Points"
15131: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
15132: stepName = "profile3.Lines2d.AddBy2Points"
15133: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
15134: stepName = "profile3.Relations2d.AddKeypoint"
15135: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
15136: stepName = "profile3.Relations2d.AddKeypoint"
15137: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
15138: stepName = "profile3.Relations2d.AddKeypoint"
15139: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
15140: stepName = "profile3.Relations2d.AddKeypoint"
15141: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
15142: stepName = "profile3.Relations2d.AddFix"
15143: profile3.Relations2d.AddFix(line4)
15144: stepName = "profile3.Relations2d.AddFix"
15145: profile3.Relations2d.AddFix(line6)
15146: stepName = "profile3.Dimensions.Constraint"
15147: profile3.Dimensions.Constraint = False
15148: stepName = "profile3.Dimensions.AddLength"
15149: dimension8 = profile3.Dimensions.AddLength(line4)
15150: stepName = "profile3.Dimensions.AddLength"
15151: dimension9 = profile3.Dimensions.AddLength(line5)
15152: stepName = "profile3.End"
15153: validation10 = profile3.[End](12)
15154: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
15155: stepName = "profile3.Visible"
15156: profile3.Visible = False
15157: stepName = "helpers.BodyVolume"
15158: volume11 = BodyVolume(doc)
15159: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
15160: array316 = TypedArray("Profile", New Object() {profile3})
15161: model = doc.Models.AddFiniteExtrudedProtrusion(1, array316, PlaneSide(plane1, 2, 2), 0.01)
15162: stepName = "helpers.CheckFeature"
15163: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
15164: stepName = "model.ExtrudedProtrusions.Item"
15165: feature12 = model.ExtrudedProtrusions.Item(1)
            Case "F10a-pin"
15167: stepName = "helpers.BasePlane"
15168: plane1 = BasePlane(doc, "XY")
15169: stepName = "doc.ProfileSets.Add"
15170: ps2 = doc.ProfileSets.Add()
15171: stepName = "ps2.Profiles.Add"
15172: profile3 = ps2.Profiles.Add(plane1)
15173: stepName = "profile3.Circles2d.AddByCenterRadius"
15174: circle4 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), 0.0025)
15175: stepName = "profile3.Relations2d.AddFix"
15176: profile3.Relations2d.AddFix(circle4)
15177: stepName = "profile3.Dimensions.Constraint"
15178: profile3.Dimensions.Constraint = False
15179: stepName = "profile3.Dimensions.AddCircularDiameter"
15180: dimension5 = profile3.Dimensions.AddCircularDiameter(circle4)
15181: stepName = "profile3.End"
15182: validation6 = profile3.[End](12)
15183: If CInt(validation6) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation6))
15184: stepName = "profile3.Visible"
15185: profile3.Visible = False
15186: stepName = "helpers.BodyVolume"
15187: volume7 = BodyVolume(doc)
15188: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
15189: array317 = TypedArray("Profile", New Object() {profile3})
15190: model = doc.Models.AddFiniteExtrudedProtrusion(1, array317, PlaneSide(plane1, 2, 2), 0.02)
15191: stepName = "helpers.CheckFeature"
15192: CheckFeature(doc, model, volume7, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
15193: stepName = "model.ExtrudedProtrusions.Item"
15194: feature8 = model.ExtrudedProtrusions.Item(1)
            Case "F10b-block"
15196: stepName = "helpers.BasePlane"
15197: plane1 = BasePlane(doc, "XY")
15198: stepName = "doc.ProfileSets.Add"
15199: ps2 = doc.ProfileSets.Add()
15200: stepName = "ps2.Profiles.Add"
15201: profile3 = ps2.Profiles.Add(plane1)
15202: stepName = "profile3.Lines2d.AddBy2Points"
15203: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
15204: stepName = "profile3.Lines2d.AddBy2Points"
15205: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
15206: stepName = "profile3.Lines2d.AddBy2Points"
15207: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
15208: stepName = "profile3.Lines2d.AddBy2Points"
15209: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
15210: stepName = "profile3.Relations2d.AddKeypoint"
15211: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
15212: stepName = "profile3.Relations2d.AddKeypoint"
15213: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
15214: stepName = "profile3.Relations2d.AddKeypoint"
15215: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
15216: stepName = "profile3.Relations2d.AddKeypoint"
15217: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
15218: stepName = "profile3.Relations2d.AddFix"
15219: profile3.Relations2d.AddFix(line4)
15220: stepName = "profile3.Relations2d.AddFix"
15221: profile3.Relations2d.AddFix(line6)
15222: stepName = "profile3.Dimensions.Constraint"
15223: profile3.Dimensions.Constraint = False
15224: stepName = "profile3.Dimensions.AddLength"
15225: dimension8 = profile3.Dimensions.AddLength(line4)
15226: stepName = "profile3.Dimensions.AddLength"
15227: dimension9 = profile3.Dimensions.AddLength(line5)
15228: stepName = "profile3.End"
15229: validation10 = profile3.[End](12)
15230: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
15231: stepName = "profile3.Visible"
15232: profile3.Visible = False
15233: stepName = "helpers.BodyVolume"
15234: volume11 = BodyVolume(doc)
15235: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
15236: array318 = TypedArray("Profile", New Object() {profile3})
15237: model = doc.Models.AddFiniteExtrudedProtrusion(1, array318, PlaneSide(plane1, 2, 2), 0.01)
15238: stepName = "helpers.CheckFeature"
15239: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
15240: stepName = "model.ExtrudedProtrusions.Item"
15241: feature12 = model.ExtrudedProtrusions.Item(1)
            Case "F10b-pin"
15243: stepName = "helpers.BasePlane"
15244: plane1 = BasePlane(doc, "XY")
15245: stepName = "doc.ProfileSets.Add"
15246: ps2 = doc.ProfileSets.Add()
15247: stepName = "ps2.Profiles.Add"
15248: profile3 = ps2.Profiles.Add(plane1)
15249: stepName = "profile3.Circles2d.AddByCenterRadius"
15250: circle4 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), 0.0025)
15251: stepName = "profile3.Relations2d.AddFix"
15252: profile3.Relations2d.AddFix(circle4)
15253: stepName = "profile3.Dimensions.Constraint"
15254: profile3.Dimensions.Constraint = False
15255: stepName = "profile3.Dimensions.AddCircularDiameter"
15256: dimension5 = profile3.Dimensions.AddCircularDiameter(circle4)
15257: stepName = "profile3.End"
15258: validation6 = profile3.[End](12)
15259: If CInt(validation6) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation6))
15260: stepName = "profile3.Visible"
15261: profile3.Visible = False
15262: stepName = "helpers.BodyVolume"
15263: volume7 = BodyVolume(doc)
15264: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
15265: array319 = TypedArray("Profile", New Object() {profile3})
15266: model = doc.Models.AddFiniteExtrudedProtrusion(1, array319, PlaneSide(plane1, 2, 2), 0.02)
15267: stepName = "helpers.CheckFeature"
15268: CheckFeature(doc, model, volume7, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
15269: stepName = "model.ExtrudedProtrusions.Item"
15270: feature8 = model.ExtrudedProtrusions.Item(1)
            Case "F10c-block"
15272: stepName = "helpers.BasePlane"
15273: plane1 = BasePlane(doc, "XY")
15274: stepName = "doc.ProfileSets.Add"
15275: ps2 = doc.ProfileSets.Add()
15276: stepName = "ps2.Profiles.Add"
15277: profile3 = ps2.Profiles.Add(plane1)
15278: stepName = "profile3.Lines2d.AddBy2Points"
15279: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
15280: stepName = "profile3.Lines2d.AddBy2Points"
15281: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
15282: stepName = "profile3.Lines2d.AddBy2Points"
15283: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
15284: stepName = "profile3.Lines2d.AddBy2Points"
15285: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
15286: stepName = "profile3.Relations2d.AddKeypoint"
15287: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
15288: stepName = "profile3.Relations2d.AddKeypoint"
15289: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
15290: stepName = "profile3.Relations2d.AddKeypoint"
15291: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
15292: stepName = "profile3.Relations2d.AddKeypoint"
15293: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
15294: stepName = "profile3.Relations2d.AddFix"
15295: profile3.Relations2d.AddFix(line4)
15296: stepName = "profile3.Relations2d.AddFix"
15297: profile3.Relations2d.AddFix(line6)
15298: stepName = "profile3.Dimensions.Constraint"
15299: profile3.Dimensions.Constraint = False
15300: stepName = "profile3.Dimensions.AddLength"
15301: dimension8 = profile3.Dimensions.AddLength(line4)
15302: stepName = "profile3.Dimensions.AddLength"
15303: dimension9 = profile3.Dimensions.AddLength(line5)
15304: stepName = "profile3.End"
15305: validation10 = profile3.[End](12)
15306: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
15307: stepName = "profile3.Visible"
15308: profile3.Visible = False
15309: stepName = "helpers.BodyVolume"
15310: volume11 = BodyVolume(doc)
15311: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
15312: array320 = TypedArray("Profile", New Object() {profile3})
15313: model = doc.Models.AddFiniteExtrudedProtrusion(1, array320, PlaneSide(plane1, 2, 2), 0.01)
15314: stepName = "helpers.CheckFeature"
15315: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
15316: stepName = "model.ExtrudedProtrusions.Item"
15317: feature12 = model.ExtrudedProtrusions.Item(1)
            Case "F10c-pin"
15319: stepName = "helpers.BasePlane"
15320: plane1 = BasePlane(doc, "XY")
15321: stepName = "doc.ProfileSets.Add"
15322: ps2 = doc.ProfileSets.Add()
15323: stepName = "ps2.Profiles.Add"
15324: profile3 = ps2.Profiles.Add(plane1)
15325: stepName = "profile3.Circles2d.AddByCenterRadius"
15326: circle4 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), 0.0025)
15327: stepName = "profile3.Relations2d.AddFix"
15328: profile3.Relations2d.AddFix(circle4)
15329: stepName = "profile3.Dimensions.Constraint"
15330: profile3.Dimensions.Constraint = False
15331: stepName = "profile3.Dimensions.AddCircularDiameter"
15332: dimension5 = profile3.Dimensions.AddCircularDiameter(circle4)
15333: stepName = "profile3.End"
15334: validation6 = profile3.[End](12)
15335: If CInt(validation6) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation6))
15336: stepName = "profile3.Visible"
15337: profile3.Visible = False
15338: stepName = "helpers.BodyVolume"
15339: volume7 = BodyVolume(doc)
15340: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
15341: array321 = TypedArray("Profile", New Object() {profile3})
15342: model = doc.Models.AddFiniteExtrudedProtrusion(1, array321, PlaneSide(plane1, 2, 2), 0.02)
15343: stepName = "helpers.CheckFeature"
15344: CheckFeature(doc, model, volume7, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
15345: stepName = "model.ExtrudedProtrusions.Item"
15346: feature8 = model.ExtrudedProtrusions.Item(1)
            Case "F10d-block"
15348: stepName = "helpers.BasePlane"
15349: plane1 = BasePlane(doc, "XY")
15350: stepName = "doc.ProfileSets.Add"
15351: ps2 = doc.ProfileSets.Add()
15352: stepName = "ps2.Profiles.Add"
15353: profile3 = ps2.Profiles.Add(plane1)
15354: stepName = "profile3.Lines2d.AddBy2Points"
15355: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
15356: stepName = "profile3.Lines2d.AddBy2Points"
15357: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
15358: stepName = "profile3.Lines2d.AddBy2Points"
15359: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
15360: stepName = "profile3.Lines2d.AddBy2Points"
15361: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
15362: stepName = "profile3.Relations2d.AddKeypoint"
15363: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
15364: stepName = "profile3.Relations2d.AddKeypoint"
15365: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
15366: stepName = "profile3.Relations2d.AddKeypoint"
15367: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
15368: stepName = "profile3.Relations2d.AddKeypoint"
15369: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
15370: stepName = "profile3.Relations2d.AddFix"
15371: profile3.Relations2d.AddFix(line4)
15372: stepName = "profile3.Relations2d.AddFix"
15373: profile3.Relations2d.AddFix(line6)
15374: stepName = "profile3.Dimensions.Constraint"
15375: profile3.Dimensions.Constraint = False
15376: stepName = "profile3.Dimensions.AddLength"
15377: dimension8 = profile3.Dimensions.AddLength(line4)
15378: stepName = "profile3.Dimensions.AddLength"
15379: dimension9 = profile3.Dimensions.AddLength(line5)
15380: stepName = "profile3.End"
15381: validation10 = profile3.[End](12)
15382: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
15383: stepName = "profile3.Visible"
15384: profile3.Visible = False
15385: stepName = "helpers.BodyVolume"
15386: volume11 = BodyVolume(doc)
15387: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
15388: array322 = TypedArray("Profile", New Object() {profile3})
15389: model = doc.Models.AddFiniteExtrudedProtrusion(1, array322, PlaneSide(plane1, 2, 2), 0.01)
15390: stepName = "helpers.CheckFeature"
15391: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
15392: stepName = "model.ExtrudedProtrusions.Item"
15393: feature12 = model.ExtrudedProtrusions.Item(1)
            Case "F10d-pin"
15395: stepName = "helpers.BasePlane"
15396: plane1 = BasePlane(doc, "XY")
15397: stepName = "doc.ProfileSets.Add"
15398: ps2 = doc.ProfileSets.Add()
15399: stepName = "ps2.Profiles.Add"
15400: profile3 = ps2.Profiles.Add(plane1)
15401: stepName = "profile3.Circles2d.AddByCenterRadius"
15402: circle4 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), 0.0025)
15403: stepName = "profile3.Relations2d.AddFix"
15404: profile3.Relations2d.AddFix(circle4)
15405: stepName = "profile3.Dimensions.Constraint"
15406: profile3.Dimensions.Constraint = False
15407: stepName = "profile3.Dimensions.AddCircularDiameter"
15408: dimension5 = profile3.Dimensions.AddCircularDiameter(circle4)
15409: stepName = "profile3.End"
15410: validation6 = profile3.[End](12)
15411: If CInt(validation6) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation6))
15412: stepName = "profile3.Visible"
15413: profile3.Visible = False
15414: stepName = "helpers.BodyVolume"
15415: volume7 = BodyVolume(doc)
15416: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
15417: array323 = TypedArray("Profile", New Object() {profile3})
15418: model = doc.Models.AddFiniteExtrudedProtrusion(1, array323, PlaneSide(plane1, 2, 2), 0.02)
15419: stepName = "helpers.CheckFeature"
15420: CheckFeature(doc, model, volume7, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
15421: stepName = "model.ExtrudedProtrusions.Item"
15422: feature8 = model.ExtrudedProtrusions.Item(1)
            Case "F10e-block"
15424: stepName = "helpers.BasePlane"
15425: plane1 = BasePlane(doc, "XY")
15426: stepName = "doc.ProfileSets.Add"
15427: ps2 = doc.ProfileSets.Add()
15428: stepName = "ps2.Profiles.Add"
15429: profile3 = ps2.Profiles.Add(plane1)
15430: stepName = "profile3.Lines2d.AddBy2Points"
15431: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
15432: stepName = "profile3.Lines2d.AddBy2Points"
15433: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
15434: stepName = "profile3.Lines2d.AddBy2Points"
15435: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
15436: stepName = "profile3.Lines2d.AddBy2Points"
15437: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
15438: stepName = "profile3.Relations2d.AddKeypoint"
15439: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
15440: stepName = "profile3.Relations2d.AddKeypoint"
15441: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
15442: stepName = "profile3.Relations2d.AddKeypoint"
15443: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
15444: stepName = "profile3.Relations2d.AddKeypoint"
15445: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
15446: stepName = "profile3.Relations2d.AddFix"
15447: profile3.Relations2d.AddFix(line4)
15448: stepName = "profile3.Relations2d.AddFix"
15449: profile3.Relations2d.AddFix(line6)
15450: stepName = "profile3.Dimensions.Constraint"
15451: profile3.Dimensions.Constraint = False
15452: stepName = "profile3.Dimensions.AddLength"
15453: dimension8 = profile3.Dimensions.AddLength(line4)
15454: stepName = "profile3.Dimensions.AddLength"
15455: dimension9 = profile3.Dimensions.AddLength(line5)
15456: stepName = "profile3.End"
15457: validation10 = profile3.[End](12)
15458: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
15459: stepName = "profile3.Visible"
15460: profile3.Visible = False
15461: stepName = "helpers.BodyVolume"
15462: volume11 = BodyVolume(doc)
15463: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
15464: array324 = TypedArray("Profile", New Object() {profile3})
15465: model = doc.Models.AddFiniteExtrudedProtrusion(1, array324, PlaneSide(plane1, 2, 2), 0.01)
15466: stepName = "helpers.CheckFeature"
15467: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
15468: stepName = "model.ExtrudedProtrusions.Item"
15469: feature12 = model.ExtrudedProtrusions.Item(1)
            Case "F10e-pin"
15471: stepName = "helpers.BasePlane"
15472: plane1 = BasePlane(doc, "XY")
15473: stepName = "doc.ProfileSets.Add"
15474: ps2 = doc.ProfileSets.Add()
15475: stepName = "ps2.Profiles.Add"
15476: profile3 = ps2.Profiles.Add(plane1)
15477: stepName = "profile3.Circles2d.AddByCenterRadius"
15478: circle4 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), 0.0025)
15479: stepName = "profile3.Relations2d.AddFix"
15480: profile3.Relations2d.AddFix(circle4)
15481: stepName = "profile3.Dimensions.Constraint"
15482: profile3.Dimensions.Constraint = False
15483: stepName = "profile3.Dimensions.AddCircularDiameter"
15484: dimension5 = profile3.Dimensions.AddCircularDiameter(circle4)
15485: stepName = "profile3.End"
15486: validation6 = profile3.[End](12)
15487: If CInt(validation6) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation6))
15488: stepName = "profile3.Visible"
15489: profile3.Visible = False
15490: stepName = "helpers.BodyVolume"
15491: volume7 = BodyVolume(doc)
15492: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
15493: array325 = TypedArray("Profile", New Object() {profile3})
15494: model = doc.Models.AddFiniteExtrudedProtrusion(1, array325, PlaneSide(plane1, 2, 2), 0.02)
15495: stepName = "helpers.CheckFeature"
15496: CheckFeature(doc, model, volume7, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
15497: stepName = "model.ExtrudedProtrusions.Item"
15498: feature8 = model.ExtrudedProtrusions.Item(1)
            Case "F10f-block"
15500: stepName = "helpers.BasePlane"
15501: plane1 = BasePlane(doc, "XY")
15502: stepName = "doc.ProfileSets.Add"
15503: ps2 = doc.ProfileSets.Add()
15504: stepName = "ps2.Profiles.Add"
15505: profile3 = ps2.Profiles.Add(plane1)
15506: stepName = "profile3.Lines2d.AddBy2Points"
15507: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
15508: stepName = "profile3.Lines2d.AddBy2Points"
15509: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
15510: stepName = "profile3.Lines2d.AddBy2Points"
15511: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
15512: stepName = "profile3.Lines2d.AddBy2Points"
15513: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
15514: stepName = "profile3.Relations2d.AddKeypoint"
15515: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
15516: stepName = "profile3.Relations2d.AddKeypoint"
15517: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
15518: stepName = "profile3.Relations2d.AddKeypoint"
15519: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
15520: stepName = "profile3.Relations2d.AddKeypoint"
15521: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
15522: stepName = "profile3.Relations2d.AddFix"
15523: profile3.Relations2d.AddFix(line4)
15524: stepName = "profile3.Relations2d.AddFix"
15525: profile3.Relations2d.AddFix(line6)
15526: stepName = "profile3.Dimensions.Constraint"
15527: profile3.Dimensions.Constraint = False
15528: stepName = "profile3.Dimensions.AddLength"
15529: dimension8 = profile3.Dimensions.AddLength(line4)
15530: stepName = "profile3.Dimensions.AddLength"
15531: dimension9 = profile3.Dimensions.AddLength(line5)
15532: stepName = "profile3.End"
15533: validation10 = profile3.[End](12)
15534: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
15535: stepName = "profile3.Visible"
15536: profile3.Visible = False
15537: stepName = "helpers.BodyVolume"
15538: volume11 = BodyVolume(doc)
15539: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
15540: array326 = TypedArray("Profile", New Object() {profile3})
15541: model = doc.Models.AddFiniteExtrudedProtrusion(1, array326, PlaneSide(plane1, 2, 2), 0.01)
15542: stepName = "helpers.CheckFeature"
15543: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
15544: stepName = "model.ExtrudedProtrusions.Item"
15545: feature12 = model.ExtrudedProtrusions.Item(1)
            Case "F10f-pin"
15547: stepName = "helpers.BasePlane"
15548: plane1 = BasePlane(doc, "XY")
15549: stepName = "doc.ProfileSets.Add"
15550: ps2 = doc.ProfileSets.Add()
15551: stepName = "ps2.Profiles.Add"
15552: profile3 = ps2.Profiles.Add(plane1)
15553: stepName = "profile3.Circles2d.AddByCenterRadius"
15554: circle4 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), 0.0025)
15555: stepName = "profile3.Relations2d.AddFix"
15556: profile3.Relations2d.AddFix(circle4)
15557: stepName = "profile3.Dimensions.Constraint"
15558: profile3.Dimensions.Constraint = False
15559: stepName = "profile3.Dimensions.AddCircularDiameter"
15560: dimension5 = profile3.Dimensions.AddCircularDiameter(circle4)
15561: stepName = "profile3.End"
15562: validation6 = profile3.[End](12)
15563: If CInt(validation6) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation6))
15564: stepName = "profile3.Visible"
15565: profile3.Visible = False
15566: stepName = "helpers.BodyVolume"
15567: volume7 = BodyVolume(doc)
15568: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
15569: array327 = TypedArray("Profile", New Object() {profile3})
15570: model = doc.Models.AddFiniteExtrudedProtrusion(1, array327, PlaneSide(plane1, 2, 2), 0.02)
15571: stepName = "helpers.CheckFeature"
15572: CheckFeature(doc, model, volume7, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
15573: stepName = "model.ExtrudedProtrusions.Item"
15574: feature8 = model.ExtrudedProtrusions.Item(1)
            Case "F10g-block"
15576: stepName = "helpers.BasePlane"
15577: plane1 = BasePlane(doc, "XY")
15578: stepName = "doc.ProfileSets.Add"
15579: ps2 = doc.ProfileSets.Add()
15580: stepName = "ps2.Profiles.Add"
15581: profile3 = ps2.Profiles.Add(plane1)
15582: stepName = "profile3.Lines2d.AddBy2Points"
15583: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
15584: stepName = "profile3.Lines2d.AddBy2Points"
15585: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
15586: stepName = "profile3.Lines2d.AddBy2Points"
15587: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
15588: stepName = "profile3.Lines2d.AddBy2Points"
15589: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
15590: stepName = "profile3.Relations2d.AddKeypoint"
15591: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
15592: stepName = "profile3.Relations2d.AddKeypoint"
15593: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
15594: stepName = "profile3.Relations2d.AddKeypoint"
15595: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
15596: stepName = "profile3.Relations2d.AddKeypoint"
15597: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
15598: stepName = "profile3.Relations2d.AddFix"
15599: profile3.Relations2d.AddFix(line4)
15600: stepName = "profile3.Relations2d.AddFix"
15601: profile3.Relations2d.AddFix(line6)
15602: stepName = "profile3.Dimensions.Constraint"
15603: profile3.Dimensions.Constraint = False
15604: stepName = "profile3.Dimensions.AddLength"
15605: dimension8 = profile3.Dimensions.AddLength(line4)
15606: stepName = "profile3.Dimensions.AddLength"
15607: dimension9 = profile3.Dimensions.AddLength(line5)
15608: stepName = "profile3.End"
15609: validation10 = profile3.[End](12)
15610: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
15611: stepName = "profile3.Visible"
15612: profile3.Visible = False
15613: stepName = "helpers.BodyVolume"
15614: volume11 = BodyVolume(doc)
15615: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
15616: array328 = TypedArray("Profile", New Object() {profile3})
15617: model = doc.Models.AddFiniteExtrudedProtrusion(1, array328, PlaneSide(plane1, 2, 2), 0.01)
15618: stepName = "helpers.CheckFeature"
15619: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
15620: stepName = "model.ExtrudedProtrusions.Item"
15621: feature12 = model.ExtrudedProtrusions.Item(1)
            Case "F10g-pin"
15623: stepName = "helpers.BasePlane"
15624: plane1 = BasePlane(doc, "XY")
15625: stepName = "doc.ProfileSets.Add"
15626: ps2 = doc.ProfileSets.Add()
15627: stepName = "ps2.Profiles.Add"
15628: profile3 = ps2.Profiles.Add(plane1)
15629: stepName = "profile3.Circles2d.AddByCenterRadius"
15630: circle4 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), 0.0025)
15631: stepName = "profile3.Relations2d.AddFix"
15632: profile3.Relations2d.AddFix(circle4)
15633: stepName = "profile3.Dimensions.Constraint"
15634: profile3.Dimensions.Constraint = False
15635: stepName = "profile3.Dimensions.AddCircularDiameter"
15636: dimension5 = profile3.Dimensions.AddCircularDiameter(circle4)
15637: stepName = "profile3.End"
15638: validation6 = profile3.[End](12)
15639: If CInt(validation6) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation6))
15640: stepName = "profile3.Visible"
15641: profile3.Visible = False
15642: stepName = "helpers.BodyVolume"
15643: volume7 = BodyVolume(doc)
15644: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
15645: array329 = TypedArray("Profile", New Object() {profile3})
15646: model = doc.Models.AddFiniteExtrudedProtrusion(1, array329, PlaneSide(plane1, 2, 2), 0.02)
15647: stepName = "helpers.CheckFeature"
15648: CheckFeature(doc, model, volume7, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
15649: stepName = "model.ExtrudedProtrusions.Item"
15650: feature8 = model.ExtrudedProtrusions.Item(1)
            Case "D09a-D09-part"
15652: stepName = "helpers.BasePlane"
15653: plane1 = BasePlane(doc, "XY")
15654: stepName = "doc.ProfileSets.Add"
15655: ps2 = doc.ProfileSets.Add()
15656: stepName = "ps2.Profiles.Add"
15657: profile3 = ps2.Profiles.Add(plane1)
15658: stepName = "profile3.Lines2d.AddBy2Points"
15659: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
15660: stepName = "profile3.Lines2d.AddBy2Points"
15661: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
15662: stepName = "profile3.Lines2d.AddBy2Points"
15663: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
15664: stepName = "profile3.Lines2d.AddBy2Points"
15665: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
15666: stepName = "profile3.Relations2d.AddKeypoint"
15667: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
15668: stepName = "profile3.Relations2d.AddKeypoint"
15669: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
15670: stepName = "profile3.Relations2d.AddKeypoint"
15671: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
15672: stepName = "profile3.Relations2d.AddKeypoint"
15673: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
15674: stepName = "profile3.Relations2d.AddFix"
15675: profile3.Relations2d.AddFix(line4)
15676: stepName = "profile3.Relations2d.AddFix"
15677: profile3.Relations2d.AddFix(line6)
15678: stepName = "profile3.Dimensions.Constraint"
15679: profile3.Dimensions.Constraint = False
15680: stepName = "profile3.Dimensions.AddLength"
15681: dimension8 = profile3.Dimensions.AddLength(line4)
15682: stepName = "profile3.Dimensions.AddLength"
15683: dimension9 = profile3.Dimensions.AddLength(line5)
15684: stepName = "profile3.End"
15685: validation10 = profile3.[End](12)
15686: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
15687: stepName = "profile3.Visible"
15688: profile3.Visible = False
15689: stepName = "helpers.BodyVolume"
15690: volume11 = BodyVolume(doc)
15691: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
15692: array330 = TypedArray("Profile", New Object() {profile3})
15693: model = doc.Models.AddFiniteExtrudedProtrusion(1, array330, PlaneSide(plane1, 2, 2), 0.01)
15694: stepName = "helpers.CheckFeature"
15695: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
15696: stepName = "model.ExtrudedProtrusions.Item"
15697: feature12 = model.ExtrudedProtrusions.Item(1)
            Case "D09b-D09-part"
15699: stepName = "helpers.BasePlane"
15700: plane1 = BasePlane(doc, "XY")
15701: stepName = "doc.ProfileSets.Add"
15702: ps2 = doc.ProfileSets.Add()
15703: stepName = "ps2.Profiles.Add"
15704: profile3 = ps2.Profiles.Add(plane1)
15705: stepName = "profile3.Lines2d.AddBy2Points"
15706: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
15707: stepName = "profile3.Lines2d.AddBy2Points"
15708: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
15709: stepName = "profile3.Lines2d.AddBy2Points"
15710: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
15711: stepName = "profile3.Lines2d.AddBy2Points"
15712: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
15713: stepName = "profile3.Relations2d.AddKeypoint"
15714: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
15715: stepName = "profile3.Relations2d.AddKeypoint"
15716: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
15717: stepName = "profile3.Relations2d.AddKeypoint"
15718: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
15719: stepName = "profile3.Relations2d.AddKeypoint"
15720: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
15721: stepName = "profile3.Relations2d.AddFix"
15722: profile3.Relations2d.AddFix(line4)
15723: stepName = "profile3.Relations2d.AddFix"
15724: profile3.Relations2d.AddFix(line6)
15725: stepName = "profile3.Dimensions.Constraint"
15726: profile3.Dimensions.Constraint = False
15727: stepName = "profile3.Dimensions.AddLength"
15728: dimension8 = profile3.Dimensions.AddLength(line4)
15729: stepName = "profile3.Dimensions.AddLength"
15730: dimension9 = profile3.Dimensions.AddLength(line5)
15731: stepName = "profile3.End"
15732: validation10 = profile3.[End](12)
15733: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
15734: stepName = "profile3.Visible"
15735: profile3.Visible = False
15736: stepName = "helpers.BodyVolume"
15737: volume11 = BodyVolume(doc)
15738: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
15739: array331 = TypedArray("Profile", New Object() {profile3})
15740: model = doc.Models.AddFiniteExtrudedProtrusion(1, array331, PlaneSide(plane1, 2, 2), 0.01)
15741: stepName = "helpers.CheckFeature"
15742: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
15743: stepName = "model.ExtrudedProtrusions.Item"
15744: feature12 = model.ExtrudedProtrusions.Item(1)
            Case Else
15746: Throw New Exception("No emitted design: " & id)
        End Select
        Catch ex As Exception
15749: If flangeDiagnosticText <> "" Then LogMessage(id & ": " & flangeDiagnosticText)
15750: If Not ex.Data.Contains("FixtureLine") Then ex.Data("FixtureLine") = Erl()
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
15761: Return ConvertLibrary(DirectCast(library, System.Runtime.InteropServices.ComTypes.ITypeLib))
    End Function
    Public Shared Function ConvertLibrary(ByVal library As System.Runtime.InteropServices.ComTypes.ITypeLib) As System.Reflection.Assembly
15764: Dim name As String = System.Runtime.InteropServices.Marshal.GetTypeLibName(library)
15765: If Cache.ContainsKey(name) Then Return Cache(name)
15766: Dim converter As New System.Runtime.InteropServices.TypeLibConverter()
15767: Dim result As System.Reflection.Assembly = converter.ConvertTypeLibToAssembly(library, "Interop." & name & ".dll", System.Runtime.InteropServices.TypeLibImporterFlags.None, New InteropSink(), Nothing, Nothing, "Interop." & name, Nothing)
        Cache.Add(name, result)
15769: Return result
    End Function
End Class

'@
Add-Type -TypeDefinition $source -Language VisualBasic -ReferencedAssemblies 'System.dll','System.Core.dll','Microsoft.VisualBasic.dll','System.Web.Extensions.dll'
[SolidEdgeFixtureBuilder]::DiagnoseFlange($OutputFolder)
