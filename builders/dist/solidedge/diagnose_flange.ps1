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
    ' A subassembly: its own case <design>/<name>, saved once per run as <name>.asm beside the assembly that places it.
    Private Function SubAssemblyFile(ByVal doc As Object, ByVal caseId As String, ByVal name As String) As String
1091: Dim target As String = Path.Combine(RunFolder, name & ".asm")
1092: If File.Exists(target) Then Return target
1093: Dim keepRecipe As String = currentRecipe
1094: Dim keepJoints As New List(Of Object)(jointRecords)
1095: Dim subDoc As Object = Nothing
1096: Dim done As Boolean = False
        Try
1098: stepName = "subassembly " & name
            subDoc = doc.Application.Documents.Add("SolidEdge.AssemblyDocument")
1100: BlankProperties(subDoc)
            subDoc.SaveAs(target)
1102: BuildDesign(subDoc, caseId)
1103: BlankProperties(subDoc)
            subDoc.Save()
            done = True
        Finally
1107: If subDoc IsNot Nothing Then subDoc.Close(False, System.Reflection.Missing.Value, False)
1108: If Not done AndAlso File.Exists(target) Then File.Delete(target)
            jointRecords.Clear()
            jointRecords.AddRange(keepJoints)
            currentRecipe = keepRecipe
        End Try
1113: Return target
    End Function
    ' Family of Parts (A26): a w x d x h block plus a top step of the extra height; "Default" suppresses the step, "Tall" keeps it.
    Private Function FamilyPartFile(ByVal doc As Object, ByVal name As String, ByVal w As Double, ByVal d As Double, ByVal h As Double, ByVal extra As Double) As String
1117: Dim target As String = Path.Combine(RunFolder, name & ".par")
1118: If File.Exists(target) Then Return target
1119: Dim part As Object = Nothing
1120: Dim done As Boolean = False
        Try
1122: stepName = "family part " & name
            part = doc.Application.Documents.Add("SolidEdge.PartDocument")
            part.ModelingMode = 2
1125: Dim xy As Object = BasePlane(part, "XY")
1126: Dim stepFeature As Object = Nothing
            For Each level As Integer In New Integer() {0, 1}
1128: Dim plane As Object = If(level = 0, xy, part.RefPlanes.AddParallelByDistance(xy, h, ApiConstant("ReferenceElementConstants", "igNormalSide"), False, False, True))
1129: Dim profile As Object = part.ProfileSets.Add().Profiles.Add(plane)
1130: Dim corners As Double()() = {New Double() {-w / 2, -d / 2}, New Double() {w / 2, -d / 2}, New Double() {w / 2, d / 2}, New Double() {-w / 2, d / 2}}
1131: Dim lines(3) As Object
                For i As Integer = 0 To 3
1133: Dim a As Double() = corners(i), b As Double() = corners((i + 1) Mod 4)
                    lines(i) = profile.Lines2d.AddBy2Points(Coordinate(profile, a(0), a(1), 0, 0), Coordinate(profile, a(0), a(1), 0, 1), Coordinate(profile, b(0), b(1), 0, 0), Coordinate(profile, b(0), b(1), 0, 1))
                Next
                For i As Integer = 0 To 3
                    profile.Relations2d.AddKeypoint(lines(i), 1, lines((i + 1) Mod 4), 0)
                Next
1139: If CInt(profile.[End](1)) <> 0 Then Throw New Exception("family part profile did not close")
                profile.Visible = False
1141: If level = 0 Then
1142: Dim profiles As Array = Array.CreateInstance(ApiType("Profile"), 1)
                    profiles.SetValue(profile, 0)
                    part.Models.AddFiniteExtrudedProtrusion(1, profiles, 2, h)
                Else
                    stepFeature = part.Models.Item(1).ExtrudedProtrusions.AddFinite(profile, 2, 2, extra)
                End If
            Next
1149: BlankProperties(part)
            part.SaveAs(target)
1151: Dim members As Object = part.FamilyMembers
1152: Dim tall As Object = members.Add("Tall")
1153: Dim normal As Object = members.Add("Default")
            normal.AddSuppressedFeature(stepFeature)
1155: Dim lo(2), hi(2) As Double
            normal.Apply()
            part.Models.Item(1).Body.GetExactRange(lo, hi)
1158: If Math.Abs(hi(2) - h) > 0.0000001 Then Throw New Exception("family member Default is " & CStr(hi(2) * 1000) & " mm high, expected " & CStr(h * 1000))
            ' Each member's own file (<name>_<member>.par), written by Populate: an assembly places the member file
            ' (measured on z87: AddFamilyByFilename(master, member) places the master's active state, 12 high for Default).
            For Each member As Object In New Object() {normal, tall}
                member.DocumentName = Path.Combine(RunFolder, name & "_" & CStr(member.Name) & ".par")
                member.Populate()
1164: If Not File.Exists(CStr(member.DocumentName)) Then Throw New Exception("family member file " & CStr(member.DocumentName) & " was not written")
            Next
            tall.Apply()
            part.Models.Item(1).Body.GetExactRange(lo, hi)
1168: If Math.Abs(hi(2) - h - extra) > 0.0000001 Then Throw New Exception("family member Tall is " & CStr(hi(2) * 1000) & " mm high, expected " & CStr((h + extra) * 1000))
1169: BlankProperties(part)
            part.Save()
            done = True
        Finally
1173: If part IsNot Nothing Then part.Close(False, System.Reflection.Missing.Value, False)
1174: If Not done AndAlso File.Exists(target) Then File.Delete(target)
        End Try
1176: Return target
    End Function
    ' Occurrences.AddFamilyByFilename places the named member (switching an existing occurrence to the other member
    ' fails: SwapFamilyMember E_FAIL, Replace leaves it unchanged), so each twin places its member directly.
    Private Function PlaceFamilyMember(ByVal doc As Object, ByVal filename As String, ByVal member As String) As Object
1181: Dim memberFile As String = Path.Combine(Path.GetDirectoryName(filename), Path.GetFileNameWithoutExtension(filename) & "_" & member & ".par")
1182: Dim occurrence As Object = doc.Occurrences.AddByFilename(memberFile)
1183: If Not CBool(occurrence.IsFamilyOfParts) Then Throw Mismatch("placed member " & member & " is not a family member")
1184: Return occurrence
    End Function
    Private Function CopyPartFile(ByVal source As String, ByVal name As String) As String
1187: Dim target As String = Path.Combine(RunFolder, name & ".par")
        File.Copy(source, target, True)
1189: Return target
    End Function
    ' The source part edited in place after the assembly references it (A23c): its first extrusion set to the height,
    ' saved, and the assembly then shows the new height.
    Private Sub EditPartHeight(ByVal doc As Object, ByVal occurrence As Object, ByVal height As Double)
1194: stepName = "edit source part"
        doc.Save()
1196: Dim filename As String = CStr(occurrence.OccurrenceFileName)
1197: Dim part As Object = doc.Application.Documents.Open(filename)
        Try
1199: Dim lo0(2), hi0(2) As Double
        part.Models.Item(1).Body.GetExactRange(lo0, hi0)
1201: Dim extrusion As Object = part.Models.Item(1).ExtrudedProtrusions.Item(1)
        ' Measured on z87: ExtrudedProtrusion has no Get/SetDistanceExtent; its finite extent is the Depth property.
        extrusion.Depth = height
        part.Models.Item(1).Recompute()
1205: Dim lo1(2), hi1(2) As Double
        part.Models.Item(1).Body.GetExactRange(lo1, hi1)
1207: If Math.Abs(hi1(2) - lo1(2) - height) > 0.0000001 Then Throw Mismatch("edited source part is " & CStr((hi1(2) - lo1(2)) * 1000) & " mm high, expected " & CStr(height * 1000))
1208: BlankProperties(part)
        part.Save()
        Finally
            part.Close(False, System.Reflection.Missing.Value, False)
        End Try
1213: Dim lo(2), hi(2) As Double
        occurrence.OccurrenceDocument.Models.Item(1).Body.GetExactRange(lo, hi)
1215: If Math.Abs(hi(2) - lo(2) - height) > 0.0000001 Then Throw Mismatch("the assembly still shows the source part " & CStr((hi(2) - lo(2)) * 1000) & " mm high after the edit")
    End Sub
    ' A new mirrored part file (A20c): the source design rebuilt, then Mirror Part of its body about a base plane, the original removed.
    Private Function MirroredPartFile(ByVal doc As Object, ByVal sourceId As String, ByVal name As String, ByVal plane As String) As String
1219: Dim target As String = Path.Combine(RunFolder, name & ".par")
1220: If File.Exists(target) Then Return target
1221: Dim keepRecipe As String = currentRecipe
1222: Dim keepJoints As New List(Of Object)(jointRecords)
1223: Dim part As Object = Nothing
1224: Dim done As Boolean = False
        Try
1226: stepName = "mirrored part " & name
            part = doc.Application.Documents.Add("SolidEdge.PartDocument")
            part.ModelingMode = 2
1229: BuildDesign(part, sourceId)
1230: Dim model As Object = part.Models.Item(1)
1231: Dim before As Double = ExactVolume(model.Body)
1232: Dim lo(2), hi(2) As Double
            model.Body.GetExactRange(lo, hi)
1234: Dim owner As Object = Nothing
            Try
                owner = model.MirrorParts
            Catch
                owner = part.MirrorParts
            End Try
1240: Dim bodies() As Object = {model.Body}
            InvokeByRef("MirrorParts", owner, "AddByBodies", New Object() {BasePlane(part, plane), 1, bodies, True})
            model = part.Models.Item(1)
1243: Dim after As Double = ExactVolume(model.Body)
1244: Dim lo2(2), hi2(2) As Double
            model.Body.GetExactRange(lo2, hi2)
1246: Dim k As Integer = If(plane = "YZ", 0, If(plane = "XZ", 1, 2))
1247: If Math.Abs(after - before) > before * 0.000001 OrElse Math.Abs(lo2(k) + hi(k)) > 0.0000001 OrElse Math.Abs(hi2(k) + lo(k)) > 0.0000001 Then
                Throw Mismatch("mirrored part: volume " & CStr(after * 1.0E9) & " (was " & CStr(before * 1.0E9) & ") mm3, range on the mirror axis " & CStr(lo2(k) * 1000) & ".." & CStr(hi2(k) * 1000) & " mm")
            End If
1250: BlankProperties(part)
            part.SaveAs(target)
1252: BlankProperties(part)
            part.SaveAs(Path.ChangeExtension(target, ".step"))
            done = True
        Finally
1256: If part IsNot Nothing Then part.Close(False, System.Reflection.Missing.Value, False)
1257: If Not done AndAlso File.Exists(target) Then File.Delete(target)
            jointRecords.Clear()
            jointRecords.AddRange(keepJoints)
            currentRecipe = keepRecipe
        End Try
1262: Return target
    End Function
    ' The assembly's own base plane normal to an axis (X -> the YZ plane), found by its normal like BasePlane.
    Private Function AsmBasePlane(ByVal doc As Object, ByVal axisName As String) As Object
1266: Dim axis As Integer = "XYZ".IndexOf(axisName)
1267: Dim matches As New List(Of Object)()
        Try
            For i As Integer = 1 To 3
1270: Dim candidate As Object = doc.AsmRefPlanes.Item(i)
1271: Dim normal(2), root(2) As Double
1272: candidate.GetNormal(normal)
1273: candidate.GetRootPoint(root)
1274: If Math.Abs(normal(axis)) > 0.999999 AndAlso Math.Abs(root(axis)) < 0.0000001 Then matches.Add(candidate)
            Next
        Catch ex As Exception
            ' Measured order of a new assembly's base planes: 1 = XY (top), 2 = YZ (right), 3 = XZ (front).
            matches.Clear()
            matches.Add(doc.AsmRefPlanes.Item(If(axis = 2, 1, If(axis = 0, 2, 3))))
        End Try
1281: If matches.Count <> 1 Then Throw New Exception("Expected one assembly base plane normal to " & axisName & "; found " & matches.Count)
1282: Return matches(0)
    End Function
    ' Occurrence.Mirror makes a new instance of the same file, turned 180 degrees about an axis in the plane (no
    ' reflection: AssemblyMirrors has no Add). Its box must be the original's mirrored across the plane.
    Private Function MirrorOccurrence(ByVal doc As Object, ByVal occurrence As Object, ByVal axisName As String, ByVal offset As Double) As Object
1287: Dim count As Integer = CInt(doc.Occurrences.Count)
1288: Dim basePlane As Object = AsmBasePlane(doc, axisName)
1289: Dim normal(2) As Double
1290: Dim side As Double = 1
        Try
            basePlane.GetNormal(normal)
            side = Math.Sign(normal("XYZ".IndexOf(axisName)))
        Catch
        End Try
        ' Measured on z87: the assembly XZ base plane's normal is -Y, so the offset is taken along the plane's own normal.
1297: Dim plane As Object = doc.AsmRefPlanes.AddParallelByDistance(basePlane, offset * side, ApiConstant("ReferenceElementConstants", "igNormalSide"), False, False)
        occurrence.Mirror(plane)
1299: If CInt(doc.Occurrences.Count) <> count + 1 Then Throw Mismatch("Mirror added " & CStr(CInt(doc.Occurrences.Count) - count) & " occurrences, expected 1")
1300: Dim made As Object = doc.Occurrences.Item(CInt(doc.Occurrences.Count))
1301: Dim lo(2), hi(2), lo2(2), hi2(2) As Double
        occurrence.GetRangeBox(lo, hi)
        made.GetRangeBox(lo2, hi2)
1304: Dim k As Integer = "XYZ".IndexOf(axisName)
        For i As Integer = 0 To 2
1306: Dim wantLo As Double = If(i = k, 2 * offset - hi(i), lo(i)), wantHi As Double = If(i = k, 2 * offset - lo(i), hi(i))
1307: If Math.Abs(lo2(i) - wantLo) > 0.000001 OrElse Math.Abs(hi2(i) - wantHi) > 0.000001 Then Throw Mismatch("mirrored occurrence box axis " & CStr(i) & ": " & CStr(lo2(i) * 1000) & ".." & CStr(hi2(i) * 1000) & " mm, expected " & CStr(wantLo * 1000) & ".." & CStr(wantHi * 1000))
        Next
        For i As Integer = CInt(made.Relations3d.Count) To 1 Step -1
            made.Relations3d.Item(i).Delete()
        Next
1312: Return made
    End Function
    ' Pattern Parts on an occurrence (a part or a subassembly): a Layout sketch on the assembly XY plane holds a circle at
    ' the occurrence and a rectangular or circular sketch pattern of it; AssemblyPatterns.Create copies the occurrence.
    Private Sub PatternOccurrence(ByVal doc As Object, ByVal occurrence As Object, ByVal kind As String, ByVal count As Integer, ByVal stepValue As Double, ByVal direction As String)
1317: stepName = "pattern " & kind
1318: Dim x, y, z, ax, ay, az As Double
        occurrence.GetTransform(x, y, z, ax, ay, az)
1320: Dim layout As Object = doc.Layouts.Add(AsmBasePlane(doc, "Z"))
1321: Dim profile As Object = layout.Profile
1322: Dim circle As Object
1323: Dim sketchPattern As Object
1324: Dim items(0) As Object
1325: If kind = "linear" Then
1326: Dim px As Double = Coordinate(profile, x, y, 0, 0), py As Double = Coordinate(profile, x, y, 0, 1)
            circle = profile.Circles2d.AddByCenterRadius(px, py, 0.002)
            items(0) = circle
1329: Dim span As Double = stepValue * (count - 1)
            ' Fixed offset: the spacing is used as given (fit spreads the count over the span, which lost a copy for 2 and off-origin masters).
1331: If direction = "X" Then
                sketchPattern = profile.RectangularPatterns2d.AddEx(items, 1, px, py, span, 0.01, 0, ApiConstant("PatternOffsetTypeConstants", "sePatternFixedOffset"), count, 1, stepValue, 0.01)
            Else
                sketchPattern = profile.RectangularPatterns2d.AddEx(items, 1, px, py, 0.01, span, 0, ApiConstant("PatternOffsetTypeConstants", "sePatternFixedOffset"), 1, count, 0.01, stepValue)
            End If
        Else
1337: Dim px As Double = Coordinate(profile, x, y, 0, 0), py As Double = Coordinate(profile, x, y, 0, 1)
            circle = profile.Circles2d.AddByCenterRadius(px, py, 0.002)
            items(0) = circle
            sketchPattern = profile.CircularPatterns2d.AddByCircleEx(items, 1, 0, 0, Math.Sqrt(x * x + y * y), Math.Atan2(py, px), ApiConstant("Geom2dOrientationConstants", "igGeom2dOrientCounterClockwise"), ApiConstant("PatternOffsetTypeConstants", "sePatternFixedOffset"), count, stepValue)
        End If
        Try
            profile.[End](1)
        Catch ex As Exception
            LogMessage(currentRecipe & " pattern layout End: " & SafeError(ex))
        End Try
1347: Dim masters(0) As Object
        masters(0) = occurrence
1349: Dim before As Integer = CInt(doc.AssemblyPatterns.Count)
1350: Dim occurrencesBefore As Integer = CInt(doc.Occurrences.Count)
        InvokeByRef("AssemblyPatterns", doc.AssemblyPatterns, "Create", New Object() {"Pattern" & CStr(before + 1), masters, sketchPattern, circle})
1352: Dim made As Object = doc.AssemblyPatterns.Item(before + 1)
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
1367: If attempt = 3 Then Throw
                System.Threading.Thread.Sleep(2000)
            End Try
        Next
    End Sub
    ' Move a part inside a flexible subassembly occurrence (SubOccurrence matrices are in the top assembly frame).
    Private Sub MoveSubOccurrence(ByVal occurrence As Object, ByVal index As Integer, ByVal dx As Double, ByVal dy As Double, ByVal dz As Double)
1374: stepName = "move in flexible subassembly"
1375: Dim child As Object = occurrence.SubOccurrences.Item(index)
1376: Dim m(15) As Double
        child.GetMatrix(m)
1378: Dim want As Double() = {m(12) + dx, m(13) + dy, m(14) + dz}
        m(12) = want(0) : m(13) = want(1) : m(14) = want(2)
1380: Dim got(15) As Double
        child.PutMatrix(m, True)
        occurrence.SubOccurrences.Item(index).GetMatrix(got)
        For i As Integer = 0 To 2
1384: If Math.Abs(got(12 + i) - want(i)) > 0.000001 Then Throw Mismatch("part in the flexible subassembly is at " & CStr(got(12) * 1000) & ", " & CStr(got(13) * 1000) & ", " & CStr(got(14) * 1000) & " mm after the move")
        Next
    End Sub
    Private Sub SuppressRelation(ByVal relation As Object)
        relation.Suppress = True
1389: If Not CBool(relation.Suppress) Then Throw Mismatch("relationship suppression did not stay")
    End Sub
    ' Axial align of the two parts' base coordinate-system Z axes; FixedRotate False leaves the turn about it free (it defaults to True).
    Private Function AxialZ(ByVal doc As Object, ByVal a As Object, ByVal b As Object, ByVal free As Boolean) As Object
1393: Dim relation As Object = doc.Relations3d.AddAxial(doc.CreateReference(a, a.OccurrenceDocument.CoordinateSystems.Item(1).Axis(3)), doc.CreateReference(b, b.OccurrenceDocument.CoordinateSystems.Item(1).Axis(3)), True)
        relation.FixedRotate = Not free
1395: If CBool(relation.FixedRotate) = free Then Throw Mismatch("axial FixedRotate did not stay " & CStr(Not free))
1396: Return relation
    End Function
    ' Planar align of two base reference planes, flush or opposed, at a fixed offset or with a travel range (RangedOffset,
    ' RangeLow/RangeHigh: measured to clamp the travel and to stay after reopening).
    Private Function PlaneAlign(ByVal doc As Object, ByVal a As Object, ByVal planeA As String, ByVal b As Object, ByVal planeB As String, ByVal aligned As Boolean, ByVal offset As Double, ByVal low As Double, ByVal high As Double, ByVal ranged As Boolean) As Object
1401: Dim origin As Double() = {0, 0, 0}
1402: Dim relation As Object = doc.Relations3d.AddPlanar(doc.CreateReference(a, BasePlane(a.OccurrenceDocument, planeA)), doc.CreateReference(b, BasePlane(b.OccurrenceDocument, planeB)), aligned, origin, origin)
        relation.NormalsAligned = aligned
1404: If ranged Then
            relation.FixedOffset = False
            relation.RangedOffset = True
            relation.RangeLow = low
            relation.RangeHigh = high
1409: If Not CBool(relation.RangedOffset) OrElse Math.Abs(CDbl(relation.RangeLow) - low) > 0.0000001 OrElse Math.Abs(CDbl(relation.RangeHigh) - high) > 0.0000001 Then Throw Mismatch("travel range did not stay")
        Else
            relation.FixedOffset = True
            relation.Offset = offset
        End If
1414: Return relation
    End Function
    ' Ball (A19): the pin's origin point (the centre of its bottom circle edge) held on the block's top face and on its
    ' YZ and XZ base planes: three point-on-plane connects leave the three turns free and lock the translation.
    Private Sub BallJoint(ByVal doc As Object, ByVal pin As Object, ByVal block As Object, ByVal ex As Double, ByVal ey As Double, ByVal ez As Double, ByVal px As Double, ByVal py As Double, ByVal pz As Double)
1419: stepName = "ball joint"
1420: Dim circle As Object = CurvedEdgeAt(pin.OccurrenceDocument.Models.Item(1), ex, ey, ez, 0, 1, 0)
1421: Dim centre As Object = ApiConstant("Relation3dGeometryConstants", "igRelation3dCenterPoint")
1422: Dim onPlane As Object = ApiConstant("Relation3dGeometryConstants", "igRelation3dGeometryPlane")
1423: Dim top As Object = FaceAt(block.OccurrenceDocument.Models.Item(1), px, py, pz, 0, 0, 1)
1424: Dim names As String() = {"top face", "YZ", "XZ"}
1425: Dim targets As Object() = {top, BasePlane(block.OccurrenceDocument, "YZ"), BasePlane(block.OccurrenceDocument, "XZ")}
1426: Dim assemblyPlanes As Object() = {Nothing, AsmBasePlane(doc, "X"), AsmBasePlane(doc, "Y")}
        For i As Integer = 0 To 2
1428: Dim relation As Object = Nothing
1429: Dim tries As New List(Of String)()
            ' Measured on z87 (seb-b3): AddPoint solves only with the connect key point left out (Missing); every typed
            ' value, as an enum or an integer, raises E_FAIL.
1432: Dim candidates As New List(Of Object()) From {New Object() {"part reference", doc.CreateReference(block, targets(i))}}
1433: If assemblyPlanes(i) IsNot Nothing Then candidates.Add(New Object() {"assembly plane", assemblyPlanes(i)})
            For Each candidate As Object In candidates
1435: Dim c As Object() = CType(candidate, Object())
                Try
                    relation = doc.Relations3d.AddPoint(doc.CreateReference(pin, circle), centre, c(1), System.Reflection.Missing.Value)
                    tries.Add(CStr(c(0)) & " ok")
                    Exit For
                Catch failure As Exception
                    tries.Add(CStr(c(0)) & " " & SafeError(failure))
                End Try
            Next
            LogMessage(currentRecipe & " ball " & names(i) & ": " & String.Join("; ", tries.ToArray()))
1445: If relation Is Nothing Then Throw New Exception("ball: no point-on-plane connect to the " & names(i))
            CheckJoint(relation, "point", 0, 0, False)
        Next
    End Sub
    ' Free motion, proved like the F10 joints: each coordinate of the pose is moved both ways with PutTransform; a free one
    ' keeps a new pose (a limited one at least one way), a locked one snaps back. rot/trans name the free world axes.
    Private Function SamePose(ByVal a As Double(), ByVal b As Double()) As Boolean
        For i As Integer = 0 To 5
1453: Dim d As Double = Math.Abs(a(i) - b(i))
1454: If i >= 3 Then d = Math.Min(d, Math.Abs(d - 2 * Math.PI))
1455: If d > If(i < 3, 0.000001, 0.00001) Then Return False
        Next
1457: Return True
    End Function
    Private Sub CheckFree(ByVal occurrence As Object, ByVal name As String, ByVal rot As String, ByVal trans As String)
1460: stepName = "free motion " & name
1461: Dim pose As Double() = PoseOf(occurrence)
1462: Dim original(15) As Double
        occurrence.GetMatrix(original)
        ' At a 90 degree turn about Y the X and Z turns are one Euler freedom: there a turn counts as free when the matrix changes.
1465: Dim gimbal As Boolean = Math.Abs(Math.Cos(pose(4))) < 0.000001
1466: Dim misses As New List(Of String)()
1467: Dim found As New List(Of String)()
        For k As Integer = 0 To 5
1469: Dim axisName As String = "XYZ".Substring(k Mod 3, 1)
1470: Dim free As Boolean = If(k < 3, trans, rot).Contains(axisName)
1471: Dim kept As Boolean = False
1472: Dim result As String = ""
            For Each sign As Double In New Double() {1, -1}
1474: Dim target As Double() = CType(pose.Clone(), Double())
                target(k) += sign * If(k < 3, 0.003, 10 * Math.PI / 180)
                occurrence.PutTransform(target(0), target(1), target(2), target(3), target(4), target(5))
1477: Dim got As Double() = PoseOf(occurrence)
1478: Dim now(15) As Double
                occurrence.GetMatrix(now)
1480: Dim changed As Boolean = False
                For i As Integer = 0 To 15
1482: If Math.Abs(now(i) - original(i)) * If(i >= 12, 1000, 1) > 0.001 Then changed = True
                Next
1484: If SamePose(got, target) OrElse (gimbal AndAlso k <> 4 AndAlso k >= 3 AndAlso changed) Then kept = True
                result &= If(sign > 0, "+", "-") & If(SamePose(got, target), "kept", If(changed, "elsewhere", "back")) & " "
                occurrence.PutTransform(pose(0), pose(1), pose(2), pose(3), pose(4), pose(5))
            Next
            found.Add(If(k < 3, "move ", "turn ") & axisName & If(kept, " free", " locked") & " (" & result.Trim() & ")")
1489: If kept <> free Then misses.Add(name & ": " & If(k < 3, "move along ", "turn about ") & axisName & " should be " & If(free, "free", "locked") & " but is " & If(kept, "free", "locked"))
        Next
1491: If Not SamePose(PoseOf(occurrence), pose) Then misses.Add(name & ": did not return to its saved pose after the free-motion check")
        LogMessage(currentRecipe & " " & name & ": " & String.Join(", ", found.ToArray()))
1493: If misses.Count > 0 Then Throw Mismatch(String.Join("; ", misses.ToArray()))
    End Sub
    Private Sub CollectLeaves(ByVal occurrence As Object, ByVal leaves As List(Of Double()), ByVal seen As HashSet(Of String))
1496: Dim children As Object = Nothing
        Try
            children = occurrence.SubOccurrences
        Catch
        End Try
1501: If children IsNot Nothing AndAlso CInt(children.Count) > 0 Then
            For i As Integer = 1 To CInt(children.Count)
                CollectLeaves(children.Item(i), leaves, seen)
            Next
            Return
        End If
1507: Dim m(15) As Double
        occurrence.GetMatrix(m)
        ' world point = R * local + t; m holds the columns of R (images of the local X, Y, Z axes), then t in metres
1510: Dim leaf As Double() = {m(12) * 1000, m(13) * 1000, m(14) * 1000, m(0), m(4), m(8), m(1), m(5), m(9), m(2), m(6), m(10)}
1511: Dim key As String = ""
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
1524: If seen.Add(key) Then leaves.Add(leaf)
    End Sub
    ' Every leaf part's placement in the top assembly against the answer key: per expected leaf t(3), R(9) row-major and
    ' two flags (check t, check R). Leaves are matched as a set (Solid Edge does not keep the recipe's names).
    Private Sub CheckPlacements(ByVal doc As Object, ByVal expected As Array)
1529: stepName = "placements"
1530: Dim leaves As New List(Of Double())()
1531: Dim seen As New HashSet(Of String)()
        For i As Integer = 1 To CInt(doc.Occurrences.Count)
            CollectLeaves(doc.Occurrences.Item(i), leaves, seen)
        Next
1535: Dim count As Integer = expected.Length \ 14
1536: Dim used(leaves.Count - 1) As Boolean
1537: Dim misses As New List(Of String)()
        For e As Integer = 0 To count - 1
1539: Dim checkT As Boolean = CDbl(expected.GetValue(e * 14 + 12)) <> 0, checkR As Boolean = CDbl(expected.GetValue(e * 14 + 13)) <> 0
1540: Dim hit As Integer = -1
            For l As Integer = 0 To leaves.Count - 1
1542: If used(l) Then Continue For
1543: Dim ok As Boolean = True
                For j As Integer = 0 To 11
1545: If (j < 3 AndAlso checkT AndAlso Math.Abs(leaves(l)(j) - CDbl(expected.GetValue(e * 14 + j))) > 0.01) OrElse (j >= 3 AndAlso checkR AndAlso Math.Abs(leaves(l)(j) - CDbl(expected.GetValue(e * 14 + j))) > 0.00001) Then ok = False
                Next
1547: If ok Then
                    hit = l
                    Exit For
                End If
            Next
1552: If hit < 0 Then
                misses.Add("no part placed at t=(" & CStr(expected.GetValue(e * 14)) & ", " & CStr(expected.GetValue(e * 14 + 1)) & ", " & CStr(expected.GetValue(e * 14 + 2)) & ")" & If(checkR, " with the expected rotation", ""))
            Else
                used(hit) = True
            End If
        Next
1558: Dim text As New List(Of String)()
        For Each leaf As Double() In leaves
1560: Dim parts As New List(Of String)()
            For Each v As Double In leaf
                parts.Add(Math.Round(v, 4).ToString(System.Globalization.CultureInfo.InvariantCulture))
            Next
            text.Add("[" & String.Join(",", parts.ToArray()) & "]")
        Next
        LogMessage(currentRecipe & " placements: " & String.Join(" ", text.ToArray()))
1567: If leaves.Count <> count Then misses.Add(CStr(leaves.Count) & " part placements, expected " & CStr(count))
1568: If misses.Count > 0 Then Throw Mismatch(String.Join("; ", misses.ToArray()))
    End Sub
    Private Sub SuppressOccurrence(ByVal occurrence As Object, ByVal suppress As Boolean)
1571: Dim variable As Object=If(CBool(occurrence.HasSuppressionVariable()),occurrence.GetSuppressionVariable(),occurrence.AddSuppressionVariable())
        variable.Suppress=suppress
1573: If CBool(variable.Suppress)<>suppress Then Throw New Exception("Occurrence suppression did not persist")
    End Sub
    Private Sub AssemblyState(ByVal doc As Object, ByVal occurrences As Array, ByVal name As String, ByVal active As String, ByVal modelState As Boolean)
1576: BlankProperties(doc)
        doc.Save()
1578: If modelState Then
            stepName="CreateFamilyFile"
            doc.CreateFamilyFile("master",name,False)
1581: Dim members As Object=doc.AssemblyFamilyMembers
            stepName="Family.ActivateMember/second"
            members.ActivateMember(name)
            For Each occurrence As Object In occurrences
                stepName="Family.ExcludeObject"
                members.Item(name).ExcludeObject(occurrence)
            Next
            stepName="Family.ActivateMember/final"
            members.ActivateMember(active)
1590: If CStr(members.ActiveMember)<>active Then Throw New Exception("Assembly member activation did not persist")
        Else
            ' Measured on Solid Edge 2026 (z87, 2026-11-23): Configurations.Apply changes the occurrences' display state only when Solid Edge
            ' has a visible window. Hidden (Application.Visible = False) every occurrence stays Visible = True after Apply, so the view
            ' representation cannot be applied and read back; the recipe is then reported as not scripted, never as built.
1595: If Not CBool(doc.Application.Visible) Then
1596: Dim hidden As New Exception("View representations need a visible Solid Edge window: with Application.Visible = False, Configurations.Apply leaves every occurrence Visible = True (measured on Solid Edge 2026), so the hidden view cannot be applied and read back. Start Solid Edge visibly to build this recipe")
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
1612: If CBool(occurrence.Visible)<>(active="Default") Then Throw New Exception("View representation visibility did not persist")
            Next
        End If
    End Sub

    Private Function MultiFlange(ByVal doc As Object, ByVal model As Object, ByVal payload As String, ByVal thickness As Double, ByVal radius As Double, ByVal neutral As Double) As Object
1618: Dim serializer As New JavaScriptSerializer(),settings As Object=serializer.DeserializeObject(payload)
1619: Dim originalLow(2),originalHigh(2) As Double:model.Body.GetExactRange(originalLow,originalHigh)
1620: If settings.ContainsKey("bend_radius") Then radius=CDbl(settings("bend_radius"))/1000
        For Each selector As Object In settings("edges")
            stepName="multi-edge MultiEdgeFlanges.Add"
1623: Dim geometry As Object=selector("edge"),point As Object=geometry("through")
1624: Dim edge As Object=EdgeAt(model,CDbl(point(0))/1000,CDbl(point(1))/1000,CDbl(point(2))/1000,"XYZ".IndexOf(CStr(geometry("dir"))))
1625: Dim before As Double=BodyVolume(doc),m As Object=System.Reflection.Missing.Value
1626: Dim feature As Object=InvokeMultiEdgeFlange(model.MultiEdgeFlanges,New Object(){1,New Object(){edge},If(CStr(settings("direction"))="+Z",2,1),CDbl(settings("height"))/1000,m,m,ApiConstant("FeaturePropertyConstants","igOutsideDimension"),m,m,m,m,m,m,m,m,CDbl(settings("angle"))*Math.PI/180,134,m,m,m,m,m,m,m,m,m})
            CheckFeature(doc,feature,before,"add","multi flange edge",False)
1628: Dim grownLow(2),grownHigh(2) As Double:model.Body.GetExactRange(grownLow,grownHigh)
1629: Dim z1 As Double=grownLow(2),z2 As Double=grownHigh(2)
1630: If CStr(settings("direction"))="+Z" AndAlso (z2<=originalHigh(2)+0.0000001 OrElse z1<originalLow(2)-0.0000001) Then Throw New Exception("Multi-edge flange direction differs from +Z")
1631: Dim relief As String=If(settings.ContainsKey("bend_relief"),CStr(settings("bend_relief")),"default")
1632: Dim width As Double=-1
1633: If settings.ContainsKey("bend_relief_width") AndAlso Not TypeOf settings("bend_relief_width") Is String Then width=CDbl(settings("bend_relief_width"))/1000
1634: If relief<>"default" OrElse width>=0 Then FlangeRelief(feature,relief,width,-1)
        Next
        stepName="CloseCorners.Add/base thickness edge"
1637: Dim input As Object=EdgeAt(model,originalHigh(0)-radius-thickness,originalHigh(1)-radius-thickness,(originalLow(2)+originalHigh(2))/2,2)
1638: Dim treatment As Integer
        Select Case CStr(settings("corner_relief"))
        Case "round":treatment=5
        Case "square":treatment=8
        Case "tear":treatment=4
        Case Else:Throw New Exception("Unknown corner relief shape")
        End Select
1645: Dim size As Double=CDbl(settings("corner_relief_size"))/1000,gap As Double=CDbl(settings("corner_gap"))/1000
1646: Dim previous As Double=BodyVolume(doc)
1647: Dim corner As Object=ApiType("CloseCorners").GetMethod("Add").Invoke(model.CloseCorners,New Object(){input,1,treatment,size,gap,0.5,0.0,size,Math.PI/4})
1648: If CInt(corner.Status)<>ApiConstant("FeatureStatusConstants","igFeatureOK") Then Throw New Exception("Corner relief Status=" & corner.Status)
        CheckFeature(doc,corner,previous,"change","corner relief",False)
1650: If CInt(corner.TreatmentType)<>treatment OrElse Math.Abs(CDbl(corner.CornerGap)-gap)>0.000000001 Then Throw New Exception("Corner relief type/gap differs from recipe")
1651: If treatment=5 AndAlso Math.Abs(CDbl(corner.TreatmentDiameter)-size)>0.000000001 Then Throw New Exception("Corner relief diameter differs from recipe")
1652: If treatment=8 AndAlso Math.Abs(CDbl(corner.SquareSize)-size)>0.000000001 Then Throw New Exception("Square corner relief size differs from recipe")
1653: Return corner
    End Function

    Private Function MakeHem(ByVal doc As Object, ByVal model As Object, ByVal kind As String, ByVal direction As String, ByVal gap As Double, ByVal length As Double, ByVal thickness As Double, ByVal neutral As Double) As Object
        stepName="Hems.Add"
1658: Dim low(2),high(2) As Double:model.Body.GetExactRange(low,high)
1659: Dim y As Double=If(direction="-Y",high(1)-thickness,high(1))
1660: Dim edge As Object=EdgeAt(model,(low(0)+high(0))/2,y,high(2),0)
1661: Dim radius As Double,straight As Double,hemType As Integer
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
1673: Throw New Exception("Unknown hem type " & kind)
        End Select
1675: If radius<=0 OrElse straight<=0 Then Throw New Exception("Invalid hem radius or straight length")
1676: Dim method As System.Reflection.MethodInfo=ApiType("Hems").GetMethod("Add")
1677: Dim args As Object()={edge,hemType,radius,straight,9,11,14,thickness/2,4*thickness,1.5*Math.PI,0.0,thickness,thickness,neutral}
1678: Dim feature As Object=method.Invoke(model.Hems,BindFlangeArguments(method,args))
1679: If CInt(feature.Status)<>ApiConstant("FeatureStatusConstants","igFeatureOK") Then Throw New Exception("Hem feature Status=" & feature.Status & "; type=" & hemType & ", radius=" & radius & ", straight=" & straight)
1680: Dim afterLow(2),afterHigh(2) As Double:model.Body.GetExactRange(afterLow,afterHigh)
1681: If direction="-Y" AndAlso afterHigh(1)>high(1)+0.0000001 Then Throw New Exception("Hem grew in +Y; expected -Y")
1682: If direction="+Y" AndAlso afterHigh(1)<=high(1)+0.0000001 Then Throw New Exception("Hem did not grow in +Y")
1683: Return feature
    End Function

    Private Function UpperFlangeBounds(ByVal model As Object) As Double()
1687: Dim bodyLow(2),bodyHigh(2) As Double
        model.Body.GetExactRange(bodyLow,bodyHigh)
1689: Dim matches As New List(Of Double())(),faces As Object=model.Body.Faces(ApiConstant("FeatureTopologyQueryTypeConstants","igQueryAll"))
        For i As Integer=1 To CInt(faces.Count)
1691: Dim low(2),high(2) As Double
            faces.Item(i).GetRange(low,high)
1693: If Math.Abs(low(1)-bodyHigh(1))<0.0000001 AndAlso Math.Abs(high(1)-bodyHigh(1))<0.0000001 AndAlso high(2)>0.01 AndAlso high(0)-low(0)>0.0000001 Then matches.Add(New Double(){low(0),high(0)})
        Next
1695: If matches.Count<>1 Then Throw New Exception("Partial flange outer face expected one match; measured " & matches.Count)
1696: Return matches(0)
    End Function
    Private Sub PartialFlange(ByVal doc As Object, ByVal model As Object, ByVal firstOffset As Double, ByVal width As Double, ByVal secondOffset As Double)
        stepName="partial flange extent"
        ' The extent was set in the MultiEdgeFlanges.Add call (this edge type has no editable width variables); read it
        ' back from the faces of the body: the flange's outer face must span the requested x range.
1702: Dim low(2),high(2) As Double:model.Body.GetExactRange(low,high)
1703: Dim span As Double=high(0)-low(0)
1704: Dim wantedHigh As Double=If(width>=0,firstOffset+width,span-secondOffset)
1705: Dim actual() As Double=UpperFlangeBounds(model)
1706: If Math.Abs(actual(0)-(low(0)+firstOffset))>0.0000001 OrElse Math.Abs(actual(1)-(low(0)+wantedHigh))>0.0000001 Then Throw New Exception("Partial flange X bounds: measured " & actual(0)*1000 & "," & actual(1)*1000 & "; expected " & (low(0)+firstOffset)*1000 & "," & (low(0)+wantedHigh)*1000 & " mm")
        ' CheckFeature already gated the Status and the volume. Installed 2026 CE sometimes raises E_FAIL when a feature's
        ' Status is read right after the add, so this second read is best effort: the face bounds above are the gate.
1709: Dim healthy As Integer = -1
        For attempt As Integer = 1 To 3
            Try
                healthy = CInt(model.MultiEdgeFlanges.Item(model.MultiEdgeFlanges.Count).Status)
                Exit For
            Catch ex As Exception
                LogMessage("Partial flange Status unreadable (attempt " & CStr(attempt) & "): " & SafeError(ex))
                System.Threading.Thread.Sleep(300)
            End Try
        Next
1719: If healthy <> -1 AndAlso healthy <> CInt(ApiConstant("FeatureStatusConstants","igFeatureOK")) Then Throw New Exception("Partial flange edit left an unhealthy feature")
    End Sub
    Private Sub MakeFlatPattern(ByVal doc As Object, ByVal model As Object)
        stepName="FlatPatternModels.Add"
1723: Dim flat As Object=doc.FlatPatternModels.Add(model)
1724: Dim edge As Object=EdgeAt(model,0.05,0,0,0)
1725: Dim face As Object=FaceAt(model,0.05,0.03,0.002,0,0,1)
1726: Dim method As System.Reflection.MethodInfo=ApiType("FlatPatterns").GetMethod("Add")
        stepName="FlatPatterns.Add"
1728: Dim feature As Object=method.Invoke(flat.FlatPatterns,New Object(){edge,face,edge.StartVertex,0})
1729: If CInt(feature.Status)<>ApiConstant("FeatureStatusConstants","igFeatureOK") Then Throw New Exception("Flat pattern feature Status=" & feature.Status)
1730: Dim low(2),high(2) As Double
        flat.Body.GetExactRange(low,high)
1732: If (high(0)-low(0))*(high(1)-low(1))*(high(2)-low(2))<=0 Then Throw New Exception("Flat pattern has no solid bounds")
        model.MakeActive()
1734: If Not CBool(model.IsModelActive) Then Throw New Exception("Folded model did not reactivate")
    End Sub

    Private contourNote As String = ""
    Private Function InvokeTyped(ByVal owner As Object, ByVal typeName As String, ByVal member As String, ByVal values As Object()) As Object
1739: Dim method As System.Reflection.MethodInfo = ApiType(typeName).GetMethod(member)
1740: If method Is Nothing Then Throw New Exception("Installed " & typeName & "." & member & " signature missing")
1741: If method.GetParameters().Length <> values.Length Then Throw New Exception(typeName & "." & member & " has " & CStr(method.GetParameters().Length) & " parameters; expected " & CStr(values.Length))
1742: Return method.Invoke(owner, BindFlangeArguments(method, values))
    End Function
    ' Contour flange as the first feature. The L profile is the outer face when the thickness goes to the inside of the
    ' corner and the inner face when it goes to the outside; both cross sections are computed here from the legs, the
    ' bend radius and the thickness, and the measured volume and bounds must equal one of them. Real z87 run
    ' (2026-11-22): thickness inside gave 6171.327 mm3 and bounds x 0..50, z 0..30; outside 6491.327 and z -2..30, x to 52.
    Private Sub CheckContourBase(ByVal doc As Object, ByVal model As Object, ByVal legA As Double, ByVal legB As Double, ByVal width As Double, ByVal thickness As Double, ByVal radius As Double)
        stepName="contour flange geometry"
1750: Dim measured As Double=ExactVolume(model.Body)
1751: Dim bend As Double=(Math.PI/2)*(radius+thickness/2)
1752: Dim inside As Double=width*thickness*((legA-radius-thickness)+(legB-radius-thickness)+bend)
1753: Dim outside As Double=width*thickness*((legA-radius)+(legB-radius)+bend)
1754: Dim low(2),high(2) As Double:model.Body.GetExactRange(low,high)
1755: Dim insideBox As Boolean=Math.Abs(low(2))<0.0000001 AndAlso Math.Abs(high(0)-legA)<0.0000001
1756: Dim outsideBox As Boolean=Math.Abs(low(2)+thickness)<0.0000001 AndAlso Math.Abs(high(0)-legA-thickness)<0.0000001
1757: If insideBox AndAlso Math.Abs(measured-inside)<=inside*0.0001 Then
            contourNote="thickness inside the corner"
        ElseIf outsideBox AndAlso Math.Abs(measured-outside)<=outside*0.0001 Then
            contourNote="thickness outside the corner"
        Else
1762: Throw New Exception("Contour flange volume " & CStr(measured*1000000000.0) & " mm3 matches neither side of the L: inside " & CStr(inside*1000000000.0) & ", outside " & CStr(outside*1000000000.0))
        End If
1764: If Math.Abs(high(1)-low(1)-width)>0.0000001 Then Throw New Exception("Contour flange width " & CStr((high(1)-low(1))*1000) & " mm; expected " & CStr(width*1000))
        LogMessage("Contour flange: " & contourNote)
    End Sub
    ' The flange's bend: the first of its two cylindrical faces (inner and outer). Unbends.Add takes one bend face and
    ' unfolds the whole bend (real run: S11a volume 15390.619, flat y to 76.953).
    Private Function BendFace(ByVal model As Object) As Object
        stepName="bend face lookup"
1771: Dim found As New List(Of Object)()
1772: Dim faces As Object=model.Body.Faces(ApiConstant("FeatureTopologyQueryTypeConstants","igQueryAll"))
        For i As Integer=1 To CInt(faces.Count)
1774: Dim face As Object=faces.Item(i)
1775: If IsBendFace(face) Then found.Add(face)
        Next
1777: If found.Count<>2 Then Throw New Exception("Expected the inner and outer bend face of one bend; found " & CStr(found.Count))
1778: Return found(0)
    End Function
    ' The flat face of an unfolded bend zone: a planar face on the top plane (z = thickness) that is narrower than 10 mm along y.
    ' Rebends.Add takes this one face and folds the whole bend back (real run on Solid Edge 2026).
    Private Function FlatBendFace(ByVal model As Object, ByVal thickness As Double) As Object
        stepName="flat bend face lookup"
1784: Dim found As New List(Of Object)()
1785: Dim faces As Object=model.Body.Faces(ApiConstant("FeatureTopologyQueryTypeConstants","igQueryAll"))
        For i As Integer=1 To CInt(faces.Count)
1787: Dim face As Object=faces.Item(i)
1788: Dim low(2),high(2) As Double
1789: face.GetRange(low,high)
1790: If high(2)-low(2)<0.0000001 AndAlso Math.Abs(low(2)-thickness)<0.0000001 AndAlso high(1)-low(1)>0.0001 AndAlso high(1)-low(1)<0.01 Then found.Add(face)
        Next
1792: If found.Count=0 Then Throw New Exception("No flat bend face on the unfolded sheet")
1793: Return found(0)
    End Function
    Private Function IsBendFace(ByVal face As Object) As Boolean
1796: Dim low(2),high(2) As Double
1797: face.GetRange(low,high)
1798: Dim spans As Integer=0
        For k As Integer=0 To 2
1800: If high(k)-low(k)>0.0000001 Then spans+=1
        Next
        ' a planar face of this part is flat in one axis; a bend face is curved in two
1803: Dim a1 As Double=high(1)-low(1),a2 As Double=high(2)-low(2),a0 As Double=high(0)-low(0)
1804: Return spans=3 OrElse (spans=2 AndAlso a0>0.0000001 AndAlso a1>0.0000001 AndAlso a2>0.0000001)
    End Function

    Private Function ParametricPlate(ByVal doc As Object, ByVal name As String, ByVal width As Double, ByVal height As Double, ByVal distance As Double, ByVal expression As String) As Object
        stepName="Variables.Add/plate_w"
1809: Dim variable As Object=doc.Variables.Add(name,width.ToString("R",Globalization.CultureInfo.InvariantCulture) & " mm",1)
1810: Dim profile As Object=doc.ProfileSets.Add().Profiles.Add(BasePlane(doc,"XY"))
1811: Dim points As Double(,)={{-width/2000,-height/2000},{width/2000,-height/2000},{width/2000,height/2000},{-width/2000,height/2000}}
1812: Dim lines(3) As Object
        For i As Integer=0 To 3
1814: Dim j As Integer=(i+1) Mod 4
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
1826: Dim dimension As Object=profile.Dimensions.AddLength(lines(0))
        dimension.Value=width/1000
        dimension.Formula=name
1829: If CInt(profile.End(1))<>0 Then Throw New Exception("Parametric rectangle invalid")
1830: Dim profiles As Array=TypedArray("Profile",New Object(){profile})
1831: Dim model As Object=doc.Models.AddFiniteExtrudedProtrusion(1,profiles,PlaneSide(profile.Plane,2,2),distance/1000)
        stepName="depth variable query"
1833: Dim variables As Object=doc.Variables.Query("*")
1834: Dim bound As Integer=0
        For i As Integer=1 To CInt(variables.Count)
1836: Dim candidate As Object=variables.Item(i)
            Try
1838: Dim variableName As String=CStr(doc.Variables.GetName(candidate))
1839: If variableName<>name AndAlso Math.Abs(CDbl(candidate.Value)-distance/1000)<0.000000001 Then
1840: candidate.Formula=expression
1841: If CStr(candidate.Formula).Replace(" ","").ToLowerInvariant()<>expression.Replace(" ","").ToLowerInvariant() Then Throw New Exception("Depth formula did not persist")
                    bound+=1
                End If
            Catch ex As System.MissingMemberException
                ' Query can include non-numeric table rows; those cannot be depth dimensions.
            End Try
        Next
1848: If bound<>1 Then Throw New Exception("Depth expression expected one dimension; bound " & bound)
1849: If Math.Abs(CDbl(variable.Value)-width/1000)>0.000000001 OrElse CStr(dimension.Formula).ToLowerInvariant()<>name.ToLowerInvariant() Then Throw New Exception("Native width parameter binding differs from recipe")
1850: Return model
    End Function

    Private Sub FlangeRelief(ByVal feature As Object, ByVal relief As String, ByVal width As Double, ByVal depth As Double)
1854: If relief<>"default" Then
1855: Dim value As Integer=ApiConstant("FlangeFeatureConstants",If(relief="round","seFlangeBendReliefRound","seFlangeBendReliefSquare"))
            stepName="FlangeRelief/Type"
            feature.BendReliefType=value
1858: If CInt(feature.BendReliefType)<>value Then Throw New Exception("Flange relief type did not persist")
        End If
1860: If width>=0 Then
            stepName="FlangeRelief/UseGlobalWidth"
            feature.UseGlobalBendReliefWidth=False
            stepName="FlangeRelief/Width"
            feature.BendReliefWidth=width
1865: If Math.Abs(CDbl(feature.BendReliefWidth)-width)>0.00000001 Then Throw New Exception("Flange relief width did not persist")
        End If
1867: If depth>=0 Then
            feature.UseGlobalBendReliefDepth=False
            stepName="FlangeRelief/Depth"
            feature.BendReliefDepth=depth
1871: If Math.Abs(CDbl(feature.BendReliefDepth)-depth)>0.00000001 Then Throw New Exception("Flange relief depth did not persist")
        End If
1873: If CInt(feature.Status)<>ApiConstant("FeatureStatusConstants","igFeatureOK") Then Throw New Exception("Flange relief edit left unhealthy feature Status=" & feature.Status)
    End Sub

    Private Sub ApplyAppearance(ByVal doc As Object, ByVal target As Object, ByVal color As String, ByVal kind As String)
        stepName="FaceStyles.Add"
1878: Dim parent As String = ""
1879: Dim style As Object=Nothing
        Try
            style=doc.FaceStyles.Item("FixtureBuilderSE_" & color)
        Catch ex As Exception
            style=doc.FaceStyles.Add("FixtureBuilderSE_" & color,parent)
        End Try
1885: Dim red As Single = If(color = "red", CSng(1), CSng(0)), blue As Single = If(color = "blue", CSng(1), CSng(0))
1886: Dim green As Single = If(color = "green", CSng(1), CSng(0))
        stepName="FaceStyle.SetDiffuse"
        style.SetDiffuse(red, green, blue)
        stepName="ApplyAppearance/" & kind
1890: If kind = "model" Then
            ApiType("Body").GetProperty("Style").SetValue(target.Body, style, Nothing)
        ElseIf kind = "occurrence" Then
            ApiType("Occurrence").GetProperty("FaceStyle").SetValue(target, style, Nothing)
        Else
            ApiType("Face").GetProperty("Style").SetValue(target, style, Nothing)
        End If
1897: Dim assigned As Object
1898: If kind="model" Then
            assigned=ApiType("Body").GetProperty("Style").GetValue(target.Body,Nothing)
        ElseIf kind="occurrence" Then
            assigned=ApiType("Occurrence").GetProperty("FaceStyle").GetValue(target,Nothing)
        Else
            assigned=ApiType("Face").GetProperty("Style").GetValue(target,Nothing)
        End If
1905: Dim r, g, b As Single
        assigned.GetDiffuse(r,g,b)
1907: If Math.Abs(r-red) > 0.00001 OrElse Math.Abs(g-green) > 0.00001 OrElse Math.Abs(b-blue) > 0.00001 Then Throw New Exception("Appearance did not retain requested RGB")
    End Sub

    Private Function Dependency(ByVal id As String) As String
        Try
1912: Dim filename As String = Path.Combine(RunFolder, id & ".par")
1913: If Not File.Exists(filename) Then Throw New Exception("Missing successful native dependency " & id)
1914: Return filename
        Catch ex As Exception
1916: If Not ex.Data.Contains("FixtureLine") Then ex.Data("FixtureLine") = Erl()
            Throw
        End Try
    End Function
    Private Sub ClearInitialRelations(ByVal occurrence As Object)
        Try
        ' Newly inserted occurrence has no user relations; remove automatic ground.
        For i As Integer = occurrence.Relations3d.Count To 1 Step -1
1924: occurrence.Relations3d.Item(i).Delete()
        Next
        Catch ex As Exception
1927: If Not ex.Data.Contains("FixtureLine") Then ex.Data("FixtureLine") = Erl()
            Throw
        End Try
    End Sub
    Private Function SafeError(ByVal ex As Exception) As String
        While ex.InnerException IsNot Nothing
            ex = ex.InnerException
        End While
1935: Dim message As String = ex.Message
        message = System.Text.RegularExpressions.Regex.Replace(message, "(?i)[A-Z]:\\[^\r\n""<>|]*|\\\\[^\r\n""<>|]+", "<path>")
        message = System.Text.RegularExpressions.Regex.Replace(message, "/(?:[^\s/]+/)+[^\s]*", "<path>")
        For Each value As String In New String() {Environment.UserName, Environment.MachineName}
1939: If value.Length > 0 Then message = System.Text.RegularExpressions.Regex.Replace(message, "(?i)\b" & System.Text.RegularExpressions.Regex.Escape(value) & "\b", "<private>")
        Next
1941: Return message
    End Function

    Private Sub BlankProperties(ByVal doc As Object)
1945: Dim sets As Object = doc.Properties
1946: Dim summary As Object = doc.SummaryInfo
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
1961: If prop Is Nothing Then Continue For
                Try
1963: Dim key As String = CStr(prop.Name).Replace(" ", "").Replace("-", "").ToLowerInvariant()
1964: If New List(Of String)(New String() {"author", "company", "lastauthor", "lastsavedby", "manager", "username", "hardware"}).Contains(key) Then prop.Value = ""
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
1976: Dim low() As Double = {Double.PositiveInfinity, Double.PositiveInfinity, Double.PositiveInfinity}
1977: Dim high() As Double = {Double.NegativeInfinity, Double.NegativeInfinity, Double.NegativeInfinity}
1978: Dim volume As Double = 0, bodies As Integer = 0, faces As Integer = 0, edges As Integer = 0
1979: Dim vertices As New SortedSet(Of String)()
1980: Dim readable As New List(Of Object)()
        For i As Integer = 1 To CInt(doc.Models.Count)
            Try
1983: Dim candidate As Object = doc.Models.Item(i).Body
1984: Dim probe(2), probe2(2) As Double
1985: candidate.GetExactRange(probe, probe2)
                readable.Add(candidate)
            Catch readFailure As System.Runtime.InteropServices.COMException
                LogMessage("model " & CStr(i) & " has no readable body; skipped in the measurement")
            End Try
        Next
        For Each body As Object In readable
1992: Dim a(2), b(2) As Double
            body.GetExactRange(a, b)
            ' Measured on z87: with several bodies the exact physical-properties call reports the whole part for each body,
            ' so each body is read with its own Body.Volume (exact for planar and cylindrical solids) instead.
            volume += If(readable.Count > 1, CDbl(body.Volume), ExactVolume(body)) * 1000000000.0
            bodies += 1
            faces += CInt(body.Faces(ApiConstant("FeatureTopologyQueryTypeConstants", "igQueryAll")).Count)
            edges += CInt(body.Edges(ApiConstant("FeatureTopologyQueryTypeConstants", "igQueryAll")).Count)
            For j As Integer=1 To CInt(body.Vertices.Count)
2001: Dim point(2) As Double
                body.Vertices.Item(j).GetPointData(point)
                vertices.Add(String.Join(",",Array.ConvertAll(point,Function(v) Math.Round(v*1000,6).ToString("F6",Globalization.CultureInfo.InvariantCulture))))
            Next
            For k As Integer = 0 To 2
                low(k) = Math.Min(low(k), a(k) * 1000.0)
                high(k) = Math.Max(high(k), b(k) * 1000.0)
            Next
        Next
2010: If bodies = 0 OrElse Double.IsNaN(volume) OrElse Double.IsInfinity(volume) OrElse volume <= 0 Then Throw New Exception("Invalid measured solid volume")
        For k As Integer = 0 To 2
2012: If Double.IsNaN(low(k)) OrElse Double.IsInfinity(low(k)) OrElse Double.IsNaN(high(k)) OrElse Double.IsInfinity(high(k)) OrElse low(k) > high(k) Then Throw New Exception("Invalid measured bounds")
        Next
2014: Dim fingerprint As String
        Using hash As System.Security.Cryptography.SHA256=System.Security.Cryptography.SHA256.Create()
            fingerprint=Convert.ToBase64String(hash.ComputeHash(System.Text.Encoding.UTF8.GetBytes(String.Join(";",vertices))))
        End Using
2018: Return New Dictionary(Of String, Object) From {{"vertex_fingerprint",fingerprint},{"volume", volume}, {"bbox", New Object() {low, high}}, {"size", New Double() {high(0)-low(0), high(1)-low(1), high(2)-low(2)}}, {"bodies", bodies}, {"faces", faces}, {"edges", edges}}
    End Function
    Private acceptedMeasurements As New Dictionary(Of String,Dictionary(Of String,Object))()
    Private Sub MeasureSheet(ByVal doc As Object, ByVal measured As Dictionary(Of String,Object))
2022: Dim settings As New Dictionary(Of String,Object)()
        For Each entry As String() In New String()(){New String(){"thickness","seSheetMetalGlobalMaterialThickness"},New String(){"bend_radius","seSheetMetalGlobalBendRadius"},New String(){"k_factor","seSheetMetalGlobalNeutralFactor"}}
2024: Dim value As Object=Nothing
            doc.GetGlobalParameter(ApiConstant("SheetMetalGlobalConstants",entry(1)),value)
            settings(entry(0))=CDbl(value)*If(entry(0)="k_factor",1,1000)
        Next
        measured("solidworks_sheet")=settings
2029: If CInt(doc.FlatPatternModels.Count)>0 Then
2030: Dim low(2),high(2) As Double
            doc.FlatPatternModels.Item(1).Body.GetExactRange(low,high)
2032: Dim sizes() As Double={(high(0)-low(0))*1000,(high(1)-low(1))*1000,(high(2)-low(2))*1000}
            Array.Sort(sizes)
            measured("flat")=New Double(){sizes(2),sizes(1)}
        End If
    End Sub
    Private Sub CompareTwin(ByVal id As String, ByVal measured As Dictionary(Of String,Object), ByVal expected As Object, ByVal misses As List(Of String))
2038: Dim baseId As String=Nothing
2039: If expected.ContainsKey("differs_from") Then baseId=id.Substring(0,id.Length-1) & CStr(expected("differs_from"))
2040: If expected.ContainsKey("manual") AndAlso (id="P05d" OrElse id="P05f") Then baseId=If(id="P05d","P05c","P05e")
2041: If baseId Is Nothing Then Return
2042: If Not acceptedMeasurements.ContainsKey(baseId) Then
            misses.Add("differs_from: measured missing successful " & baseId & ", expected own base measurement")
            Return
        End If
2046: Dim previous As Dictionary(Of String,Object)=acceptedMeasurements(baseId)
2047: Dim same As Boolean=CDbl(previous("faces"))=CDbl(measured("faces")) AndAlso Math.Abs(CDbl(previous("volume"))-CDbl(measured("volume")))<=Math.Abs(CDbl(previous("volume")))*VolumeTolerance
        For i As Integer=0 To 1
            For k As Integer=0 To 2
2050: If Math.Abs(CDbl(previous("bbox")(i)(k))-CDbl(measured("bbox")(i)(k)))>LengthTolerance Then same=False
            Next
        Next
2053: If CStr(previous("vertex_fingerprint"))<>CStr(measured("vertex_fingerprint")) Then same=False
2054: If same Then misses.Add("differs_from " & baseId & ": measured identical volume=" & measured("volume") & ", faces=" & measured("faces") & " and bounds/vertices; expected changed geometry")
    End Sub

    Private Sub CompareNumber(ByVal misses As List(Of String), ByVal label As String, ByVal actual As Object, ByVal expected As Object, ByVal tolerance As Double)
2058: If expected Is Nothing Then Return
2059: Dim a As Double = CDbl(actual), b As Double = CDbl(expected)
2060: If Double.IsNaN(a) OrElse Double.IsInfinity(a) OrElse Math.Abs(a-b) > tolerance Then misses.Add(label & ": measured " & a.ToString("R", Globalization.CultureInfo.InvariantCulture) & ", expected " & b.ToString("R", Globalization.CultureInfo.InvariantCulture))
    End Sub
    Private Function ImportTemplate(ByVal pattern As String) As String
        ' STEP import needs a template; any installed metric template of the right kind works, ANSI Metric preferred.
2064: Dim root As String = Path.Combine(Path.GetDirectoryName(programFolder), "Template")
2065: If Not Directory.Exists(root) Then Return Nothing
2066: Dim found As New List(Of String)(Directory.GetFiles(root, pattern, SearchOption.AllDirectories))
        found.Sort(StringComparer.OrdinalIgnoreCase)
        For Each candidate As String In found
2069: If candidate.IndexOf("ANSI Metric", StringComparison.OrdinalIgnoreCase) >= 0 Then Return candidate
        Next
2071: Return If(found.Count > 0, found(0), Nothing)
    End Function
    Private Function BytesContain(ByVal data As Byte(), ByVal needle As Byte()) As Boolean
        For i As Integer = 0 To data.Length - needle.Length
2075: If data(i) = needle(0) Then
2076: Dim j As Integer = 1
                While j < needle.Length AndAlso data(i + j) = needle(j)
                    j += 1
                End While
2080: If j = needle.Length Then Return True
            End If
        Next
2083: Return False
    End Function
    Private Function StepSolidCount(ByVal stepPath As String) As Integer
2086: Return System.Text.RegularExpressions.Regex.Matches(File.ReadAllText(stepPath), "=\s*MANIFOLD_SOLID_BREP\s*\(").Count
    End Function
    ' Measured on z87 (Solid Edge 2026): the STEP export of a part split into two bodies writes only one of them (E03a holds
    ' 42000 + 18000 mm3; its STEP held one 18000 solid; the Parasolid export holds both; hiding, activating, renaming or
    ' recomputing a body changes nothing). When the STEP holds fewer solids than the part has bodies, every body is exported
    ' on its own (Model.SaveBody to Parasolid, re-entered through the metric part template, saved as STEP by Solid Edge) and
    ' those solids are joined into one shape representation of one STEP file.
    Private Sub CompleteStepBodies(ByVal app As Object, ByVal doc As Object, ByVal id As String, ByVal row As Dictionary(Of String, Object))
        ' The bodies are the models MeasurePart counts: a model whose body has no readable range (the tool body an
        ' intersect consumed, E02d) is not a body of the part.
2096: Dim models As New List(Of Object)()
        For i As Integer = 1 To CInt(doc.Models.Count)
            Try
2099: Dim probe(2), probe2(2) As Double
                doc.Models.Item(i).Body.GetExactRange(probe, probe2)
                models.Add(doc.Models.Item(i))
            Catch unreadable As System.Runtime.InteropServices.COMException
            End Try
        Next
2105: Dim bodies As Integer = models.Count
2106: Dim stepPath As String = Path.Combine(RunFolder, id & ".step")
2107: If bodies <= 1 OrElse StepSolidCount(stepPath) >= bodies Then Return
2108: stepName = "STEP/each body"
2109: Dim written As Integer = StepSolidCount(stepPath)
2110: Dim template As String = ImportTemplate("*metric part.par")
2111: If template Is Nothing Then Throw New Exception("the STEP holds " & CStr(written) & " of " & CStr(bodies) & " bodies, and no installed metric part template can re-enter one body")
2112: Dim pieces As New List(Of String)()
2113: Dim scratch As New List(Of String)()
        Try
            For i As Integer = 1 To bodies
2116: Dim stem As String = Path.Combine(RunFolder, id & "-body" & CStr(i))
                models(i - 1).SaveBody(stem, System.Reflection.Missing.Value, System.Reflection.Missing.Value)
2118: Dim xt As String = stem & ".x_t"
2119: If Not File.Exists(xt) Then xt = stem
2120: If Not File.Exists(xt) Then Throw New Exception("Model.SaveBody wrote no Parasolid file for body " & CStr(i))
                scratch.Add(xt)
                scratch.Add(stem & ".log")
                scratch.Add(stem & ".step")
2124: Dim one As Object = app.Documents.OpenWithTemplate(xt, template, False)
                Try
2126: BlankProperties(one)
                    one.SaveAs(stem & ".step")
                Finally
                    one.Close(False, System.Reflection.Missing.Value, False)
                End Try
2131: If StepSolidCount(stem & ".step") <> 1 Then Throw New Exception("the STEP of body " & CStr(i) & " alone holds " & CStr(StepSolidCount(stem & ".step")) & " solids")
                pieces.Add(File.ReadAllText(stem & ".step"))
            Next
            File.WriteAllText(stepPath, MergeStepSolids(pieces), New System.Text.UTF8Encoding(False))
        Finally
            For Each f As String In scratch
                Try
2138: If File.Exists(f) Then File.Delete(f)
                Catch
                End Try
            Next
        End Try
2143: If StepSolidCount(stepPath) <> bodies Then Throw New Exception("the joined STEP holds " & CStr(StepSolidCount(stepPath)) & " solids, expected " & CStr(bodies))
        row("step_note") = "Solid Edge's STEP export wrote " & CStr(written) & " of the " & CStr(bodies) & " bodies; the STEP joins each body's own Solid Edge STEP"
        LogMessage(id & ": " & CStr(row("step_note")))
    End Sub
    ' Joins the solids of several STEP files written by Solid Edge into the first file: every entity reachable from each
    ' further MANIFOLD_SOLID_BREP is renumbered past the first file's numbers and appended, and the solids are added to the
    ' first file's ADVANCED_BREP_SHAPE_REPRESENTATION. Units and context are the first file's (every piece is a metric part).
    Private Function MergeStepSolids(ByVal texts As List(Of String)) As String
2151: Dim entityPattern As New System.Text.RegularExpressions.Regex("#(\d+)\s*=\s*(.*?);\s*(?=#\d+\s*=|ENDSEC\s*;)", System.Text.RegularExpressions.RegexOptions.Singleline)
2152: Dim refPattern As New System.Text.RegularExpressions.Regex("#(\d+)")
2153: Dim baseText As String = texts(0)
2154: Dim maxId As Integer = 0
        For Each m As System.Text.RegularExpressions.Match In entityPattern.Matches(baseText)
            maxId = Math.Max(maxId, CInt(m.Groups(1).Value))
        Next
2158: Dim added As New System.Text.StringBuilder()
2159: Dim newSolids As New List(Of String)()
        For t As Integer = 1 To texts.Count - 1
2161: Dim entities As New Dictionary(Of Integer, String)()
            For Each m As System.Text.RegularExpressions.Match In entityPattern.Matches(texts(t))
                entities(CInt(m.Groups(1).Value)) = m.Groups(2).Value
            Next
2165: Dim keep As New SortedSet(Of Integer)()
2166: Dim todo As New Stack(Of Integer)()
            For Each kv As KeyValuePair(Of Integer, String) In entities
2168: If System.Text.RegularExpressions.Regex.IsMatch(kv.Value, "^MANIFOLD_SOLID_BREP\s*\(") Then
                    todo.Push(kv.Key)
                    newSolids.Add("#" & CStr(kv.Key + maxId))
                End If
            Next
2173: If todo.Count = 0 Then Throw New Exception("a body's STEP holds no MANIFOLD_SOLID_BREP")
            While todo.Count > 0
2175: Dim n As Integer = todo.Pop()
2176: If keep.Contains(n) Then Continue While
2177: If Not entities.ContainsKey(n) Then Throw New Exception("a body's STEP refers to #" & CStr(n) & ", which it does not define")
                keep.Add(n)
                For Each r As System.Text.RegularExpressions.Match In refPattern.Matches(entities(n))
                    todo.Push(CInt(r.Groups(1).Value))
                Next
            End While
2183: Dim offset As Integer = maxId
            For Each n As Integer In keep
2185: Dim body As String = refPattern.Replace(entities(n), Function(r As System.Text.RegularExpressions.Match) "#" & CStr(CInt(r.Groups(1).Value) + offset))
                added.Append("#" & CStr(n + offset) & "=" & body & ";" & vbLf)
            Next
            For Each kv As KeyValuePair(Of Integer, String) In entities
                maxId = Math.Max(maxId, offset + kv.Key)
            Next
        Next
2192: Dim shape As New System.Text.RegularExpressions.Regex("(=\s*ADVANCED_BREP_SHAPE_REPRESENTATION\s*\(\s*'[^']*'\s*,\s*\()([^)]*)(\))")
2193: If shape.Matches(baseText).Count <> 1 Then Throw New Exception("the first body's STEP has " & CStr(shape.Matches(baseText).Count) & " ADVANCED_BREP_SHAPE_REPRESENTATION entities, expected 1")
2194: Dim merged As String = shape.Replace(baseText, Function(m As System.Text.RegularExpressions.Match) m.Groups(1).Value & m.Groups(2).Value & "," & String.Join(",", newSolids.ToArray()) & m.Groups(3).Value)
2195: Dim dataEnd As Integer = merged.LastIndexOf("ENDSEC;")
2196: If dataEnd < 0 Then Throw New Exception("the first body's STEP has no ENDSEC")
2197: Return merged.Substring(0, dataEnd) & added.ToString() & merged.Substring(dataEnd)
    End Function
    Private Sub Readback(ByVal app As Object, ByVal id As String, ByVal nativeSuffix As String, ByVal row As Dictionary(Of String, Object))
        ' Reopen what was just saved (native, then the STEP translated back in) and compare with the pre-save measurement.
2201: Dim measured As Dictionary(Of String, Object) = CType(row("measured"), Dictionary(Of String, Object))
2202: Dim report As New Dictionary(Of String, Object)()
        For Each suffix As String In New String() {nativeSuffix, ".step"}
2204: Dim doc As Object = Nothing
2205: Dim misses As New List(Of String)()
2206: Dim kind As String = If(suffix = ".step", "STEP", "native")
            Try
2208: stepName = "readback/open " & kind
2209: Dim target As String = Path.Combine(RunFolder, id & suffix)
2210: If suffix <> ".step" AndAlso nativeSuffix <> ".asm" Then
                    ' A saved part or sheet metal file always carries its solid in the PARASOLID storage (stream STREAM0.P_B, stored as UTF-16 names in the
                    ' directory). A file without it opens as an empty part (a loft once saved that way), so it never counts as built.
2213: If Not BytesContain(File.ReadAllBytes(target), System.Text.Encoding.Unicode.GetBytes("STREAM0.P_B")) Then Throw New Exception(id & " saved native file has no solid body stream (PARASOLID/STREAM0.P_B)")
                End If
2215: If suffix = ".step" Then
2216: Dim template As String = ImportTemplate(If(nativeSuffix = ".asm", "*metric assembly.asm", "*metric part.par"))
2217: If template Is Nothing Then
                        report(kind) = "skipped: no installed metric template for STEP import"
                        Continue For
                    End If
2221: doc = app.Documents.OpenWithTemplate(target, template, False)
                Else
2223: doc = app.Documents.Open(target)
                End If
2225: stepName = "readback/measure " & kind
2226: If nativeSuffix = ".asm" Then
                    ' A suppressed or excluded occurrence is not counted by the live session but is stored in the file, so a
                    ' reopened assembly may hold more occurrences, never fewer.
2229: If CInt(doc.Occurrences.Count) < CInt(measured("components")) Then misses.Add(id & " " & kind & " components: measured " & CStr(doc.Occurrences.Count) & ", expected at least " & CStr(measured("components")))
2230: If suffix <> ".step" Then CompareNumber(misses, id & " native relationships", doc.Relations3d.Count, measured("relationships"), 0)
                    report(kind) = New Dictionary(Of String, Object) From {{"components", CInt(doc.Occurrences.Count)}}
                Else
2233: Dim got As Dictionary(Of String, Object) = MeasurePart(doc)
2234: If suffix = ".step" AndAlso CInt(measured("bodies")) > 1 Then
                        ' Measured on z87: Solid Edge re-enters a STEP of several bodies as one body (Import Boolean Solids joins them), so the
                        ' reopened STEP only has to be a solid no bigger than the part; the file itself must hold one solid per body.
2237: Dim solids As Integer = StepSolidCount(target)
2238: If solids <> CInt(measured("bodies")) Then misses.Add(id & " STEP solids: " & CStr(solids) & " in the file, expected " & CStr(measured("bodies")))
2239: If CDbl(got("volume")) <= 0 OrElse CDbl(got("volume")) > CDbl(measured("volume")) * 1.0001 Then misses.Add(id & " STEP volume: measured " & CStr(got("volume")) & ", expected a solid of at most " & CStr(measured("volume")))
                        report(kind) = New Dictionary(Of String, Object) From {{"volume", got("volume")}, {"bbox", got("bbox")}, {"faces", got("faces")}, {"solids", solids}, {"note", "several-body part: the file holds one solid per body; Solid Edge re-enters it as one body, so only a size bound is checked on the reopened STEP"}}
2241: If misses.Count > 0 Then Throw New Exception("saved " & kind & " readback differs: " & String.Join("; ", misses.ToArray()))
                        Continue For
                    End If
                    CompareNumber(misses, id & " " & kind & " volume", got("volume"), measured("volume"), Math.Abs(CDbl(measured("volume"))) * 0.0001)
2245: Dim lowGot As Double() = DirectCast(DirectCast(got("bbox"), Object())(0), Double()), highGot As Double() = DirectCast(DirectCast(got("bbox"), Object())(1), Double())
2246: Dim lowWant As Double() = DirectCast(DirectCast(measured("bbox"), Object())(0), Double()), highWant As Double() = DirectCast(DirectCast(measured("bbox"), Object())(1), Double())
                    For k As Integer = 0 To 2
                        CompareNumber(misses, id & " " & kind & " bbox low[" & CStr(k) & "]", lowGot(k), lowWant(k), 0.01)
                        CompareNumber(misses, id & " " & kind & " bbox high[" & CStr(k) & "]", highGot(k), highWant(k), 0.01)
                    Next
2251: If suffix <> ".step" Then CompareNumber(misses, id & " native faces", got("faces"), measured("faces"), 0)
                    report(kind) = New Dictionary(Of String, Object) From {{"volume", got("volume")}, {"bbox", got("bbox")}, {"faces", got("faces")}}
                End If
            Finally
2255: If doc IsNot Nothing Then doc.Close(False, System.Reflection.Missing.Value, False)
            End Try
2257: If misses.Count > 0 Then Throw New Exception("saved " & kind & " readback differs: " & String.Join("; ", misses.ToArray()))
        Next
        row("readback") = report
    End Sub
    Private Function CompareExpected(ByVal measured As Dictionary(Of String, Object), ByVal expected As Object) As List(Of String)
2262: Dim misses As New List(Of String)()
2263: If expected.ContainsKey("volume") AndAlso expected("volume") IsNot Nothing Then CompareNumber(misses, "volume", measured("volume"), expected("volume"), Math.Abs(CDbl(expected("volume"))) * VolumeTolerance)
2264: If expected.ContainsKey("bbox") AndAlso expected("bbox") IsNot Nothing Then
            For i As Integer = 0 To 1
                For k As Integer = 0 To 2
                    CompareNumber(misses, "bbox[" & i & "][" & k & "]", measured("bbox")(i)(k), expected("bbox")(i)(k), LengthTolerance)
                Next
            Next
        End If
2271: If expected.ContainsKey("size") AndAlso expected("size") IsNot Nothing Then
            For k As Integer = 0 To 2
                CompareNumber(misses, "size[" & k & "]", measured("size")(k), expected("size")(k), LengthTolerance)
            Next
        End If
        For Each key As String In New String() {"bodies", "faces", "edges"}
2277: If expected.ContainsKey(key) Then CompareNumber(misses, key, measured(key), expected(key), 0)
        Next
2279: If expected.ContainsKey("solidworks_sheet") Then
2280: If Not measured.ContainsKey("solidworks_sheet") Then
                misses.Add("sheet settings: measured missing, expected native sheet settings")
            Else
                For Each key As String In New String(){"thickness","bend_radius","k_factor"}
2284: If expected("solidworks_sheet").ContainsKey(key) Then CompareNumber(misses,"sheet." & key,measured("solidworks_sheet")(key),expected("solidworks_sheet")(key),If(key="k_factor",0.00000001,LengthTolerance))
                Next
            End If
        End If
2288: If expected.ContainsKey("flat") AndAlso expected("flat") IsNot Nothing Then
2289: If Not measured.ContainsKey("flat") Then
                misses.Add("flat: measured missing, expected flat dimensions")
            Else
                For k As Integer=0 To 1
                    CompareNumber(misses,"flat[" & k & "]",measured("flat")(k),expected("flat")(k),LengthTolerance)
                Next
            End If
        End If
2297: Return misses
    End Function

    ' ---- Drawings (Draft documents). Everything below is read by the emitter from solidedge_draft.vb. Lengths are metres in the API.
    Private draftDims As New List(Of Object)()

    Private Function DNum(ByVal v As Object) As Double
2304: Return Convert.ToDouble(v, Globalization.CultureInfo.InvariantCulture)
    End Function
    Private Function DDict(ByVal v As Object) As Dictionary(Of String, Object)
2307: Return CType(v, Dictionary(Of String, Object))
    End Function
    Private Function DList(ByVal v As Object) As Object()
2310: If v Is Nothing Then Return New Object() {}
2311: Return CType(v, Object())
    End Function
    Private Function DHas(ByVal d As Dictionary(Of String, Object), ByVal key As String) As Boolean
2314: Return d.ContainsKey(key) AndAlso d(key) IsNot Nothing
    End Function
    Private Function DScale(ByVal text As Object) As Double
2317: If text Is Nothing Then Return 1.0
2318: Dim p As String() = CStr(text).Split(":"c)
2319: Return DNum(p(0)) / DNum(p(1))
    End Function
    Private Function DSheetCode(ByVal size As String, ByVal orientation As String) As Integer
2322: Dim tall As Boolean = orientation.StartsWith("portrait")
2323: If size = "A4" Then Return If(tall, 28, 29)
2324: If size = "A3" Then Return If(tall, 30, 31)
2325: If size = "Letter" Then Return If(tall, 12, 13)
2326: Throw New Exception("Sheet size " & size & " is not mapped")
    End Function
    Private Function DTemplate() As String
2329: Dim p As String = Path.Combine(Path.GetDirectoryName(programFolder), "Template", "ISO Metric", "iso metric draft.dft")
2330: If Not File.Exists(p) Then Throw New Exception("The installed Solid Edge has no ISO Metric draft template")
2331: Return p
    End Function
    Private Sub DBuildPart(ByVal app As Object, ByVal partId As String)
2334: Dim target As String = Path.Combine(RunFolder, partId & ".par")
2335: If File.Exists(target) Then Return
2336: Dim doc As Object = Nothing
        Try
2338: stepName = "draft model " & partId
            currentRecipe = partId
2340: doc = app.Documents.Add("SolidEdge.PartDocument")
2341: doc.ModelingMode = 2
            InitializeInterop(app)
2343: BuildDesign(doc, partId)
2344: BlankProperties(doc)
2345: doc.SaveAs(target)
            ' The STEP copy is the reference a reader's result is compared with, as for every other recipe.
2347: stepName = "draft model STEP " & partId
2348: BlankProperties(doc)
2349: doc.SaveAs(Path.ChangeExtension(target, ".step"))
        Finally
            currentRecipe = ""
2352: If doc IsNot Nothing Then doc.Close(False, System.Reflection.Missing.Value, False)
        End Try
    End Sub
    Private Sub DBuildModel(ByVal app As Object, ByVal model As Dictionary(Of String, Object))
        For Each part As Object In DList(model("parts"))
            DBuildPart(app, CStr(DDict(part)("id")))
        Next
2359: If CStr(model("kind")) <> "assembly" Then Return
2360: Dim target As String = Path.Combine(RunFolder, CStr(model("file")))
2361: If File.Exists(target) Then Return
2362: Dim doc As Object = Nothing
        Try
2364: stepName = "draft assembly " & CStr(model("name"))
2365: doc = app.Documents.Add("SolidEdge.AssemblyDocument")
2366: BlankProperties(doc)
2367: doc.SaveAs(target)
            For Each c As Object In DList(model("components"))
2369: Dim comp As Dictionary(Of String, Object) = DDict(c)
2370: Dim occ As Object = doc.Occurrences.AddByFilename(Dependency(Path.GetFileNameWithoutExtension(CStr(comp("file")))))
                ClearInitialRelations(occ)
2372: Dim at As Object() = DList(comp("at"))
                occ.PutTransform(DNum(at(0)) / 1000, DNum(at(1)) / 1000, DNum(at(2)) / 1000, 0, 0, 0)
2374: If CBool(comp("grounded")) Then doc.Relations3d.AddGround(occ)
            Next
2376: BlankProperties(doc)
2377: doc.SaveAs(target)
2378: stepName = "draft assembly STEP " & CStr(model("name"))
2379: BlankProperties(doc)
2380: doc.SaveAs(Path.ChangeExtension(target, ".step"))
        Finally
2382: If doc IsNot Nothing Then doc.Close(False, System.Reflection.Missing.Value, False)
        End Try
    End Sub
    Private Function DLines(ByVal view As Object) As List(Of Double())
        ' straight edges of a view: x1,y1,x2,y2 in metres in the view's own sheet frame
2387: Dim result As New List(Of Double())()
2388: Dim lines As Object = view.DVLines2d
        For i As Integer = 1 To CInt(lines.Count)
2390: Dim x1, y1, x2, y2 As Double
            lines.Item(i).GetStartPoint(x1, y1)
            lines.Item(i).GetEndPoint(x2, y2)
            result.Add(New Double() {x1, y1, x2, y2})
        Next
2395: Return result
    End Function
    Private Function DLineIndex(ByVal view As Object, ByVal horizontal As Boolean, ByVal length As Double, ByVal pick As String) As Integer
        ' index (1 based) of the horizontal or vertical edge of the wanted length; pick = min/max of the cross coordinate
2399: Dim best As Integer = 0, bestCross As Double = 0
2400: Dim all As List(Of Double()) = DLines(view)
        For i As Integer = 0 To all.Count - 1
2402: Dim l As Double() = all(i)
2403: Dim len As Double = Math.Sqrt((l(2) - l(0)) ^ 2 + (l(3) - l(1)) ^ 2)
2404: Dim isH As Boolean = Math.Abs(l(3) - l(1)) < 0.0000001
2405: Dim isV As Boolean = Math.Abs(l(2) - l(0)) < 0.0000001
2406: If Math.Abs(len - length) > 0.00001 Then Continue For
2407: If horizontal AndAlso Not isH Then Continue For
2408: If Not horizontal AndAlso Not isV Then Continue For
2409: Dim cross As Double = If(horizontal, l(1), l(0))
2410: If best = 0 OrElse (pick = "min" AndAlso cross < bestCross) OrElse (pick = "max" AndAlso cross > bestCross) Then
                best = i + 1
                bestCross = cross
            End If
        Next
2415: If best = 0 Then Throw New Exception("no " & If(horizontal, "horizontal", "vertical") & " edge of length " & CStr(Math.Round(length * 1000, 3)) & " mm in the view")
2416: Return best
    End Function
    Private Function DDump(ByVal view As Object) As String
2419: Dim parts As New List(Of String)()
        For Each l As Double() In DLines(view)
            parts.Add("(" & CStr(Math.Round(l(0) * 1000, 2)) & "," & CStr(Math.Round(l(1) * 1000, 2)) & ")-(" & CStr(Math.Round(l(2) * 1000, 2)) & "," & CStr(Math.Round(l(3) * 1000, 2)) & ")")
        Next
2423: Dim circles As Object = view.DVCircles2d
        For i As Integer = 1 To CInt(circles.Count)
2425: Dim cx, cy As Double
            circles.Item(i).GetCenterPoint(cx, cy)
            parts.Add("circle@" & CStr(Math.Round(cx * 1000, 2)) & "," & CStr(Math.Round(cy * 1000, 2)))
        Next
2429: Return String.Join(" ", parts.ToArray())
    End Function
    Private Function DDimValue(ByVal d As Object) As Double
2432: Return CDbl(d.Value)
    End Function
    Private Sub DMakeHoleCenterline(ByVal sh As Object, ByVal view As Object)
        ' The centerline of a hole seen in section: Centerlines.AddBetweenTwoParallelLines on the two wall edges (the two vertical edges closest to the view centre line).
2436: Dim all As List(Of Double()) = DLines(view)
2437: Dim first As Integer = 0, second As Integer = 0
        For i As Integer = 0 To all.Count - 1
2439: If Math.Abs(all(i)(2) - all(i)(0)) < 0.0000001 AndAlso Math.Abs(all(i)(3) - all(i)(1)) > 0.0000001 Then
2440: If first = 0 OrElse Math.Abs(all(i)(0)) < Math.Abs(all(first - 1)(0)) - 0.0000001 Then
                    second = first
                    first = i + 1
                ElseIf second = 0 OrElse Math.Abs(all(i)(0)) < Math.Abs(all(second - 1)(0)) - 0.0000001 Then
                    second = i + 1
                End If
            End If
        Next
2448: If first = 0 OrElse second = 0 Then Throw New Exception("the section view shows no pair of hole wall edges for a centerline")
        ' Measured on Solid Edge 2026: AddBetweenTwoParallelLines, AddBetweenTwoLines, AddByStart(End) and CenterMarks all raise the TabletPC
        ' inking error and leave the document unsaveable; Add with two points saves and reads back. The line runs along the hole axis (the middle
        ' of the two walls), 2 mm past the walls at both ends, in sheet coordinates (the edge lists are relative to the view origin).
2452: Dim ox, oy As Double
        view.GetOrigin(ox, oy)
2454: Dim axisX As Double = (all(first - 1)(0) + all(second - 1)(0)) / 2
2455: Dim lowY As Double = Math.Min(Math.Min(all(first - 1)(1), all(first - 1)(3)), Math.Min(all(second - 1)(1), all(second - 1)(3)))
2456: Dim highY As Double = Math.Max(Math.Max(all(first - 1)(1), all(first - 1)(3)), Math.Max(all(second - 1)(1), all(second - 1)(3)))
        sh.CenterLines.Add(ox + axisX, oy + lowY - 0.002, 0, ox + axisX, oy + highY + 0.002, 0)
    End Sub
    Private Function DMakeDimension(ByVal sh As Object, ByVal views As List(Of Object), ByVal spec As Dictionary(Of String, Object), ByVal model As String) As Dictionary(Of String, Object)
2460: Dim kind As String = CStr(spec("type"))
2461: stepName = "dimension " & kind & If(DHas(spec, "across"), " across the hole", If(DHas(spec, "between"), " between points", ""))
2462: Dim want As Double = If(DHas(spec, "value"), DNum(spec("value")), 0.0)
2463: Dim view As Object = views(0)
2464: Dim d As Object = Nothing
2465: Dim record As New Dictionary(Of String, Object) From {{"type", kind}, {"want", want}}
2466: If DHas(spec, "view") AndAlso views.Count > 1 Then view = views(views.Count - 1)
2467: If DHas(spec, "across") Then
            ' distance between the two wall edges of the hole in the section view
2469: Dim verticals As New List(Of Integer)()
2470: Dim all As List(Of Double()) = DLines(view)
            For i As Integer = 0 To all.Count - 1
2472: If Math.Abs(all(i)(2) - all(i)(0)) < 0.0000001 AndAlso Math.Abs(Math.Abs(all(i)(3) - all(i)(1)) - 0.01) < 0.00001 AndAlso Math.Abs(all(i)(0)) < want / 1000 * 0.51 Then verticals.Add(i + 1)
            Next
2474: If verticals.Count < 2 Then Throw New Exception("the section view shows " & CStr(verticals.Count) & " hole wall edges, expected 2")
2475: Dim a As Object = view.DVLines2d.Item(verticals(0)), b As Object = view.DVLines2d.Item(verticals(1))
            ' Measured on Solid Edge 2026: with keyPoint False the call reads the whole 10 mm height of the walls, not the gap between them;
            ' with keyPoint True on the lower end point of each wall it reads the gap (5 mm).
2478: Dim xa, ya, xb, yb, xe, ye As Double
            a.GetStartPoint(xa, ya)
            a.GetEndPoint(xe, ye)
2481: If ye < ya Then
                xa = xe
                ya = ye
            End If
            b.GetStartPoint(xb, yb)
            b.GetEndPoint(xe, ye)
2487: If ye < yb Then
                xb = xe
                yb = ye
            End If
            d = sh.Dimensions.AddDistanceBetweenObjects(a, xa, ya, 0, True, b, xb, yb, 0, True)
        ElseIf kind = "radius" Then
            For Each candidate As Object In views
2494: If CInt(candidate.DVCircles2d.Count) > 0 Then view = candidate
            Next
2496: Dim circles As Object = view.DVCircles2d
2497: If CInt(circles.Count) < 1 Then Throw New Exception("the view shows no circle for a radius dimension")
            d = sh.Dimensions.AddRadius(circles.Item(1))
        ElseIf kind = "angle" Then
2500: Dim all As List(Of Double()) = DLines(view)
2501: Dim topIdx As Integer = 0, slopeIdx As Integer = 0
            For i As Integer = 0 To all.Count - 1
2503: Dim l As Double() = all(i)
2504: If Math.Abs(l(3) - l(1)) < 0.0000001 AndAlso (topIdx = 0 OrElse l(1) > all(topIdx - 1)(1)) Then topIdx = i + 1
2505: If Math.Abs(l(3) - l(1)) > 0.0000001 AndAlso Math.Abs(l(2) - l(0)) > 0.0000001 Then slopeIdx = i + 1
            Next
2507: If topIdx = 0 OrElse slopeIdx = 0 Then Throw New Exception("the view has no sloped edge or top edge for an angle")
2508: Dim t As Object = view.DVLines2d.Item(topIdx), s As Object = view.DVLines2d.Item(slopeIdx)
2509: Dim tx, ty, sx, sy As Double
            t.GetStartPoint(tx, ty)
            s.GetEndPoint(sx, sy)
            d = sh.Dimensions.AddAngleBetweenObjects(t, tx, ty, 0, False, s, sx, sy, 0, False)
        ElseIf kind = "aligned" Then
2514: Dim all As List(Of Double()) = DLines(view)
2515: Dim idx As Integer = 0
            For i As Integer = 0 To all.Count - 1
2517: Dim l As Double() = all(i)
2518: If Math.Abs(l(3) - l(1)) > 0.0000001 AndAlso Math.Abs(l(2) - l(0)) > 0.0000001 Then idx = i + 1
            Next
2520: If idx = 0 Then Throw New Exception("the view shows no sloped edge")
            d = sh.Dimensions.AddLength(view.DVLines2d.Item(idx))
        ElseIf DHas(spec, "between") Then
2523: Dim p As Object() = DList(spec("between"))
2524: Dim p0 As Object() = DList(p(0)), p1 As Object() = DList(p(1))
2525: Dim dx As Double = Math.Abs(DNum(p1(0)) - DNum(p0(0))), dy As Double = Math.Abs(DNum(p1(1)) - DNum(p0(1))), dz As Double = Math.Abs(DNum(p1(2)) - DNum(p0(2)))
2526: If model = "D04a" AndAlso Math.Abs(DNum(p0(1)) - 15) < 0.001 AndAlso Math.Abs(DNum(p1(1)) - 15) < 0.001 Then
                For Each candidate As Object In views
2528: If CInt(candidate.DVCircles2d.Count) > 0 Then view = candidate
                Next
                ' hole centre from the back face (x = 0): in the top view, the left edge to the circle centre. Measured on Solid Edge 2026: keyPoint True on both
                ' objects reads the horizontal distance (25); keyPoint False on the edge reads 15 (the distance to the far edge).
2532: Dim circles As Object = view.DVCircles2d
2533: If CInt(circles.Count) < 1 Then Throw New Exception("the view shows no hole circle")
2534: Dim cx, cy As Double
                circles.Item(1).GetCenterPoint(cx, cy)
2536: Dim all As List(Of Double()) = DLines(view)
2537: Dim li As Integer = 0
                For i As Integer = 0 To all.Count - 1
2539: If Math.Abs(all(i)(2) - all(i)(0)) < 0.0000001 AndAlso (li = 0 OrElse all(i)(0) < all(li - 1)(0)) Then li = i + 1
                Next
2541: Dim le As Object = view.DVLines2d.Item(li)
2542: Dim lx, ly As Double
                le.GetStartPoint(lx, ly)
                d = sh.Dimensions.AddDistanceBetweenObjects(le, lx, cy, 0, True, circles.Item(1), cx, cy, 0, True)
            Else
                ' an edge of the model: pick the horizontal / vertical edge of that length, in the view that shows it
2547: Dim horizontal As Boolean = (dx > dz)
2548: Dim length As Double = Math.Max(dx, dz) / 1000
2549: Dim pickView As Object = view
2550: Dim index As Integer = 0
                For Each candidate As Object In views
                    Try
                        index = DLineIndex(candidate, horizontal, length, If(horizontal, "min", If(dz > 0 AndAlso Math.Abs(DNum(p0(0))) < 0.001, "min", "max")))
                        pickView = candidate
                        Exit For
                    Catch
                    End Try
                Next
2559: If index = 0 Then Throw New Exception("no view shows an edge of " & CStr(Math.Max(dx, dz)) & " mm")
                d = sh.Dimensions.AddLength(pickView.DVLines2d.Item(index))
            End If
        Else
            ' linear: width (horizontal) or height (vertical) of the view; without an axis, the bottom horizontal edge of that length
2564: Dim horizontal As Boolean = (Not DHas(spec, "axis")) OrElse (CStr(spec("axis")) = "width")
2565: Dim index As Integer = DLineIndex(view, horizontal, want / 1000, "min")
            d = sh.Dimensions.AddLength(view.DVLines2d.Item(index))
        End If
2568: Dim got As Double = DDimValue(d)
2569: If kind = "angle" Then
            record("got") = got * 180.0 / Math.PI
            record("unit") = "deg"
        Else
            record("got") = got * 1000
            record("unit") = "mm"
        End If
2576: Dim wantCmp As Double = want
2577: If kind = "angle" Then
            ' between the top edge and the sloped edge of the plate: 135 degrees inside the part (45 as the supplement)
2579: Dim g As Double = CDbl(record("got"))
            record("want") = 135.0
2581: If Math.Abs(g - 135.0) > 0.05 AndAlso Math.Abs(g - 45.0) > 0.05 Then Throw New Exception("angle dimension reads " & CStr(Math.Round(g, 4)) & " degrees, expected 135 (or 45)")
        Else
2583: If Math.Abs(CDbl(record("got")) - want) > 0.01 Then Throw New Exception(kind & " dimension reads " & CStr(Math.Round(CDbl(record("got")), 4)) & " mm, expected " & CStr(want) & "; view edges " & DDump(view))
        End If
2585: Return record
    End Function

    Private Sub DDraftRun(ByVal app As Object, ByVal id As String, ByVal data As Dictionary(Of String, Object), ByVal row As Dictionary(Of String, Object))
2589: Dim notes As New List(Of String)()
2590: Dim models As New Dictionary(Of String, Dictionary(Of String, Object))()
        For Each m As Object In DList(data("models"))
2592: Dim md As Dictionary(Of String, Object) = DDict(m)
            models(CStr(md("name"))) = md
            DBuildModel(app, md)
        Next
2596: Dim dft As Object = Nothing
2597: Dim sheetsData As Object() = DList(data("sheets"))
2598: Dim dftPath As String = Path.Combine(RunFolder, id & ".dft")
2599: Dim pdfPath As String = Path.Combine(RunFolder, id & ".pdf")
2600: Dim files As New List(Of String)()
2601: Dim dimRecords As New List(Of Object)()
2602: Dim viewCounts As New List(Of Object)()
2603: Dim extentBefore As String = ""
        Try
2605: stepName = "Documents.Add draft"
            dft = app.Documents.Add("SolidEdge.DraftDocument", DTemplate())
2607: Dim links As New Dictionary(Of String, Object)()
2608: Dim projection As String = ""
            Try
2610: Dim pv As Integer = CInt(dft.FilePreferences.DVProjectionAngle)
                projection = Convert.ToString([Enum].GetName(ApiType("DrawingViewProjectionAngleConstants"), pv)) & "=" & CStr(pv)
            Catch ex As Exception
                projection = "unknown"
            End Try
            notes.Add("projection angle " & projection)
2616: Dim firstAngle As Boolean = projection.ToLowerInvariant().Contains("first")
2617: Dim number As Integer = 0
            For Each s As Object In sheetsData
                number += 1
2620: Dim sd As Dictionary(Of String, Object) = DDict(s)
2621: stepName = "sheet " & CStr(number)
2622: Dim sh As Object
2623: If number = 1 Then
                    sh = dft.ActiveSheet
                Else
                    sh = dft.Sheets.Add("Sheet" & CStr(number), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value)
                    sh.Activate()
                End If
                sh.SheetSetup.SheetSizeOption = DSheetCode(CStr(sd("size")), CStr(sd("orientation")))
2630: Dim w As Double = CDbl(sh.SheetSetup.SheetWidth), h As Double = CDbl(sh.SheetSetup.SheetHeight)
2631: Dim modelName As String = CStr(sd("model"))
2632: Dim model As Dictionary(Of String, Object) = models(modelName)
2633: Dim modelPath As String = Path.Combine(RunFolder, CStr(model("file")))
2634: If Not links.ContainsKey(modelPath) Then links(modelPath) = dft.ModelLinks.Add(modelPath)
2635: Dim ml As Object = links(modelPath)
2636: Dim isAssembly As Boolean = (CStr(model("kind")) = "assembly")
2637: Dim viewObjs As New List(Of Object)()
2638: Dim baseView As Object = Nothing
2639: Dim baseScale As Double = 1.0
2640: Dim bw As Double = 0, bh As Double = 0
2641: Dim bx As Double = 0, by As Double = h * 0.5
                For Each vv As Object In DList(sd("views"))
2643: Dim v As Dictionary(Of String, Object) = DDict(vv)
2644: Dim t As String = CStr(v("type"))
2645: stepName = "sheet " & CStr(number) & " view " & t
2646: Dim scale As Double = If(DHas(v, "scale"), DScale(v("scale")), baseScale)
2647: Dim dv As Object = Nothing
2648: If t = "base" Then
2649: Dim orient As Integer = 4
2650: If DHas(v, "orientation") Then
2651: Dim o As String = CStr(v("orientation"))
2652: If o = "Top" Then orient = 1
2653: If o = "Front" Then orient = 4
                        ElseIf modelName = "D06a" Then
                            orient = 1
                        End If
                        bx = 0.05 + 0.04
2658: If baseView Is Nothing AndAlso viewObjs.Count = 0 Then
                            bx = If(w > 0.25, w * 0.30, w * 0.38)
                        End If
2661: If isAssembly Then
                            dv = sh.DrawingViews.AddAssemblyView(ml, orient, scale, bx, by, 0, "", False, 0)
                        Else
                            dv = sh.DrawingViews.AddPartView(ml, orient, scale, bx, by, 0)
                        End If
2666: If baseView Is Nothing Then
                            baseView = dv
                            baseScale = scale
                        End If
2670: Dim x0, y0, x1, y1 As Double
                        dv.Range(x0, y0, x1, y1)
                        bw = x1 - x0
                        bh = y1 - y0
                    ElseIf t = "projected" Then
2675: If baseView Is Nothing Then Throw New Exception("a projected view needs a base view")
2676: Dim ratio As Double = scale / baseScale
2677: Dim fold As Integer
2678: Dim px As Double, py As Double
2679: Dim dir As String = If(DHas(v, "direction"), CStr(v("direction")), If(CStr(v("orientation")) = "Top", "vertical", If(CStr(v("orientation")) = "Right", "beside", "iso")))
2680: If dir = "iso" Then
                            dv = sh.DrawingViews.AddPartView(ml, 9, scale, w * 0.75, h * 0.62, 0)
                        Else
2683: Dim wantTop As Boolean = (dir = "vertical")
2684: If wantTop Then
                                fold = If(firstAngle AndAlso DHas(v, "orientation"), 2, 1)
                                px = bx
                                py = by + If(fold = 1, 1, -1) * (bh / 2 + Math.Max(bw, bh) * ratio / 2 + 0.02)
                            Else
                                fold = If(firstAngle AndAlso DHas(v, "orientation"), 4, 3)
                                px = bx + If(fold = 3, 1, -1) * (bw / 2 + Math.Max(bw, bh) * ratio / 2 + 0.02)
                                py = by
                            End If
                            dv = sh.DrawingViews.AddByFold(baseView, fold, px, py)
2694: If Math.Abs(ratio - 1.0) > 0.000001 Then
                                dv.ScaleFactor = scale
                            End If
                        End If
                    ElseIf t = "section" Then
2699: Dim cp As Object = baseView.CuttingPlanes.Add()
2700: Dim bx0, by0 As Double
                        baseView.GetOrigin(bx0, by0)
2702: Dim lx As Double = bx0 + DNum(DDict(v("line"))("x")) / 1000 * baseScale
                        cp.Profile.Lines2d.AddBy2Points(lx, by0 - bh / 2 - 0.01, lx, by0 + bh / 2 + 0.01)
                        cp.Caption = "A"
                        dv = cp.CreateView(0)
                        dv.SetOrigin(bx0 + bw / 2 + 0.04 + bw / 2, by0)
                    ElseIf t = "detail" Then
2708: Dim bx0, by0 As Double
                        baseView.GetOrigin(bx0, by0)
2710: Dim radius As Double = DNum(v("diameter")) / 2000 * baseScale
2711: Dim cx As Double = bx0 + bw / 2, cy As Double = by0 + bh / 2
                        dv = sh.DrawingViews.AddDetailView(baseView, cx, cy, radius, scale, bx0 + bw / 2 + 0.05, by0 + bh / 2 + 0.03, False)
                    Else
2714: Throw New Exception("view type " & t)
                    End If
                    viewObjs.Add(dv)
2717: If DHas(v, "labels") AndAlso CBool(v("labels")) Then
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
2732: stepName = "sheet " & CStr(number) & " dimension"
2733: Dim spec As Dictionary(Of String, Object) = DDict(dd)
2734: Dim target As New List(Of Object)()
2735: If DHas(spec, "view") AndAlso viewObjs.Count > 1 Then target.Add(viewObjs(0))
                    target.Add(viewObjs(If(DHas(spec, "view") AndAlso viewObjs.Count > 1, viewObjs.Count - 1, 0)))
2737: If Not DHas(spec, "view") Then
                        target.Clear()
                        For Each vo As Object In viewObjs
                            target.Add(vo)
                        Next
                    End If
                    dimRecords.Add(DMakeDimension(sh, target, spec, modelName))
                Next
                For Each cc As Object In DList(sd("centerlines"))
2746: stepName = "sheet " & CStr(number) & " centerline"
2747: Dim cview As Object = viewObjs(viewObjs.Count - 1)
                    DMakeHoleCenterline(sh, cview)
                Next
2750: If DHas(sd, "note") Then
2751: stepName = "sheet " & CStr(number) & " note"
2752: Dim note As Dictionary(Of String, Object) = DDict(sd("note"))
2753: Dim x0, y0, x1, y1 As Double
                    baseView.Range(x0, y0, x1, y1)
2755: Dim topIdx As Integer = 0
2756: Dim allLines As List(Of Double()) = DLines(baseView)
                    For i As Integer = 0 To allLines.Count - 1
2758: If Math.Abs(allLines(i)(3) - allLines(i)(1)) < 0.0000001 AndAlso (topIdx = 0 OrElse allLines(i)(1) > allLines(topIdx - 1)(1)) Then topIdx = i + 1
                    Next
2760: If topIdx = 0 Then Throw New Exception("the base view has no horizontal top edge")
2761: Dim tl As Object = baseView.DVLines2d.Item(topIdx)
2762: Dim tx, ty As Double
                    tl.GetStartPoint(tx, ty)
                    ' The note: a rectangle balloon whose text is the note and whose leader ends on the top edge. Measured on Solid Edge 2026:
                    ' Leaders.Add leaves the document unsaveable (TabletPC inking error), the rectangle balloon saves, exports to PDF and reads back.
2766: Dim balloonTypes As Type = ApiType("DimBalloonTypeConstants")
2767: Dim calloutType As Object = [Enum].Parse(balloonTypes, "igDimBalloonRectangle")
                    notes.Add("note drawn as a rectangle balloon with a leader to the top edge")
2769: Dim bal As Object = sh.Balloons.AddByTerminator(tl, (x0 + x1) / 2, ty, 0, True)
                    bal.BalloonType = CInt(calloutType)
                    bal.BalloonText = CStr(note("text"))
                    bal.SetFreeSpacePoint(x1 + 0.03, y1 + 0.02, 0)
                End If
2774: If DHas(sd, "parts_list") Then
2775: stepName = "sheet " & CStr(number) & " parts list"
2776: Dim pls As Object = Nothing
2777: Dim last As String = ""
                    For Each holder As Object In New Object() {dft, sh, baseView}
                        Try
                            pls = holder.PartsLists
2781: If pls IsNot Nothing Then Exit For
                        Catch ex As Exception
                            last = ex.Message
                        End Try
                    Next
2786: If pls Is Nothing Then Throw New Exception("no PartsLists collection on the draft document, sheet or view: " & last)
2787: Dim balloons As Integer = If(DList(sd("balloons")).Length > 0, 1, 0)
2788: Dim pl As Object = pls.Add(baseView, "", balloons, 1)
                    pl.SetOrigin(w - 0.12, h - 0.03)
                    pl.Update()
                End If
            Next
2793: If DHas(data, "edit") Then
2794: stepName = "edit the part and update the drawing"
2795: Dim edit As Dictionary(Of String, Object) = DDict(data("edit"))
2796: Dim v1 As Object = dft.Sheets.Item(1).DrawingViews.Item(1)
2797: Dim a0, b0, a1, b1 As Double
                v1.Range(a0, b0, a1, b1)
                extentBefore = CStr(Math.Round((a1 - a0) * 1000, 3)) & " x " & CStr(Math.Round((b1 - b0) * 1000, 3))
2800: Dim partFile As String = Path.Combine(RunFolder, CStr(DDict(DList(data("models"))(0))("file")))
2801: Dim partDoc As Object = app.Documents.Open(partFile)
                Try
2803: Dim ext As Object = partDoc.Models.Item(1).ExtrudedProtrusions.Item(1)
                    Try
                        ext.Depth = DNum(edit("distance")) / 1000
                    Catch ex As Exception
2807: Dim names As New List(Of String)()
                        For Each mi As System.Reflection.MemberInfo In ApiType("ExtrudedProtrusion").GetMembers()
2809: If System.Text.RegularExpressions.Regex.IsMatch(mi.Name, "Depth|Length|Distance|Extent|Dimension|Offset") Then names.Add(mi.Name)
                        Next
2811: Throw New Exception("ExtrudedProtrusion length not settable (" & ex.Message & "); members: " & String.Join(" ", names.ToArray()))
                    End Try
2813: BlankProperties(partDoc)
                    partDoc.Save()
                    ' The part's STEP copy follows the edit, so it stays the reference for the saved part.
2816: BlankProperties(partDoc)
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
2829: Dim extentAfter As String = CStr(Math.Round((a1 - a0) * 1000, 3)) & " x " & CStr(Math.Round((b1 - b0) * 1000, 3))
                notes.Add("view extent before the part edit " & extentBefore & " mm, after " & extentAfter & " mm")
2831: If extentBefore = extentAfter Then Throw New Exception("the drawing view did not change when its part was edited (" & extentBefore & " mm)")
            End If
            ' title block fields: the recipe's own values; author and company are the fixed builder identity
2834: stepName = "title block"
2835: BlankProperties(dft)
            dft.SummaryInfo.Author = "Fixture Builder"
            dft.SummaryInfo.Company = "Fixture Builder"
2838: Dim tb2 As Object = data("title_block")
2839: If TypeOf tb2 Is Dictionary(Of String, Object) Then
2840: Dim t2 As Dictionary(Of String, Object) = DDict(tb2)
2841: If DHas(t2, "title") Then dft.SummaryInfo.Title = CStr(t2("title"))
2842: If DHas(t2, "part_number") Then dft.SummaryInfo.DocumentNumber = CStr(t2("part_number"))
2843: If DHas(t2, "designer") Then dft.SummaryInfo.Manager = CStr(t2("designer"))
            End If
2845: stepName = "SaveAs draft"
            dft.SaveAs(dftPath)
            files.Add(id & ".dft")
2848: stepName = "SaveAs PDF"
            dft.SaveAs(pdfPath)
            files.Add(id & ".pdf")
2851: If DHas(data, "export") Then
2852: stepName = "export DXF"
                files.AddRange(DExportDxf(dft, id, sheetsData.Length))
            End If
        Finally
2856: If dft IsNot Nothing Then dft.Close(False, System.Reflection.Missing.Value, False)
        End Try
2858: stepName = "draft readback"
2859: Dim problems As List(Of String) = DReadback(app, id, dftPath, data, dimRecords, notes, pdfPath)
2860: Dim pdfInfo As New FileInfo(pdfPath)
2861: If Not pdfInfo.Exists OrElse pdfInfo.Length < 600 Then problems.Add("the exported PDF is empty (" & CStr(If(pdfInfo.Exists, pdfInfo.Length, -1)) & " bytes)")
        row("measured") = New Dictionary(Of String, Object) From {{"sheets", sheetsData.Length}, {"views", viewCounts.ToArray()}, {"dimensions", dimRecords.ToArray()}, {"pdf_bytes", pdfInfo.Length}}
        row("observations") = notes.ToArray()
2864: If problems.Count > 0 Then
            row("status") = "fail"
            row("mismatches") = problems
2867: Throw New Exception(String.Join("; ", problems.ToArray()))
        End If
        For Each m As Object In DList(data("models"))
2870: Dim md As Dictionary(Of String, Object) = DDict(m)
            For Each part As Object In DList(md("parts"))
                files.Add(CStr(DDict(part)("id")) & ".par")
2873: If File.Exists(Path.Combine(RunFolder, CStr(DDict(part)("id")) & ".step")) Then files.Add(CStr(DDict(part)("id")) & ".step")
            Next
2875: If CStr(md("kind")) = "assembly" Then
                files.Add(CStr(md("file")))
2877: If File.Exists(Path.Combine(RunFolder, Path.ChangeExtension(CStr(md("file")), ".step"))) Then files.Add(Path.ChangeExtension(CStr(md("file")), ".step"))
            End If
        Next
        row("files") = files.ToArray()
    End Sub
    Private Function DExportDxf(ByVal dft As Object, ByVal id As String, ByVal sheetCount As Integer) As List(Of String)
2883: Dim made As New List(Of String)()
2884: If sheetCount <= 1 Then
            dft.SaveCopyAs(Path.Combine(RunFolder, id & ".dxf"))
            made.Add(id & ".dxf")
        Else
2888: Dim folder As String = Path.Combine(RunFolder, id & "-dxf")
            Directory.CreateDirectory(folder)
            For n As Integer = 1 To sheetCount
                dft.Sheets.Item(n).Activate()
                dft.SaveCopyAs(Path.Combine(folder, id & "-sheet" & CStr(n) & ".dxf"))
            Next
2894: Dim asm As System.Reflection.Assembly = System.Reflection.Assembly.Load("System.IO.Compression.FileSystem, Version=4.0.0.0, Culture=neutral, PublicKeyToken=b77a5c561934e089")
2895: Dim zipType As Type = asm.GetType("System.IO.Compression.ZipFile")
            zipType.GetMethod("CreateFromDirectory", New Type() {GetType(String), GetType(String)}).Invoke(Nothing, New Object() {folder, Path.Combine(RunFolder, id & ".zip")})
            made.Add(id & ".zip")
        End If
        For Each f As String In made
2900: If New FileInfo(Path.Combine(RunFolder, f)).Length = 0 Then Throw New Exception("export " & f & " is empty")
        Next
2902: Return made
    End Function
    Private Function DReadback(ByVal app As Object, ByVal id As String, ByVal path As String, ByVal data As Dictionary(Of String, Object), ByVal dimRecords As List(Of Object), ByVal notes As List(Of String), ByVal pdfPath As String) As List(Of String)
2905: Dim problems As New List(Of String)()
2906: Dim doc As Object = Nothing
        Try
2908: doc = app.Documents.Open(path)
2909: Dim sheetsData As Object() = DList(data("sheets"))
2910: Dim sheetCount As Integer = CInt(doc.Sheets.Count)
2911: Dim workSheets As New List(Of Object)()
            For i As Integer = 1 To sheetCount
2913: Dim sh As Object = doc.Sheets.Item(i)
2914: If CInt(sh.SectionType) = 0 Then workSheets.Add(sh)
            Next
2916: If workSheets.Count <> sheetsData.Length Then problems.Add("sheets: read back " & CStr(workSheets.Count) & ", expected " & CStr(sheetsData.Length))
2917: Dim dimsTotal As Integer = 0
            For i As Integer = 0 To Math.Min(workSheets.Count, sheetsData.Length) - 1
2919: Dim sh As Object = workSheets(i)
2920: Dim sd As Dictionary(Of String, Object) = DDict(sheetsData(i))
2921: Dim expectViews As Integer = DList(sd("views")).Length
2922: Dim gotViews As Integer = CInt(sh.DrawingViews.Count)
2923: If gotViews <> expectViews Then problems.Add("sheet " & CStr(i + 1) & " views: read back " & CStr(gotViews) & ", expected " & CStr(expectViews))
2924: Dim code As Integer = DSheetCode(CStr(sd("size")), CStr(sd("orientation")))
2925: If CInt(sh.SheetSetup.SheetSizeOption) <> code Then problems.Add("sheet " & CStr(i + 1) & " size code: read back " & CStr(sh.SheetSetup.SheetSizeOption) & ", expected " & CStr(code))
2926: Dim types As New List(Of String)()
                For k As Integer = 1 To gotViews
2928: Dim vw As Object = sh.DrawingViews.Item(k)
2929: Dim cap As String = ""
2930: If CInt(vw.DrawingViewType) = 4 Then
                        Try
                            cap = " caption " & CStr(vw.CaptionDisplayedTextPrimary)
                        Catch ex As Exception
                        End Try
                    End If
                    types.Add(CStr(CInt(vw.DrawingViewType)) & "@" & CStr(Math.Round(CDbl(vw.ScaleFactor), 4)) & cap)
                Next
                notes.Add("sheet " & CStr(i + 1) & " " & CStr(sd("size")) & " " & CStr(sd("orientation")) & " " & CStr(Math.Round(CDbl(sh.SheetSetup.SheetWidth) * 1000, 1)) & "x" & CStr(Math.Round(CDbl(sh.SheetSetup.SheetHeight) * 1000, 1)) & " mm, view type@scale: " & String.Join(", ", types.ToArray()))
2939: Dim expectScales As New List(Of Double)()
2940: Dim baseScale As Double = 1.0
                For Each vv As Object In DList(sd("views"))
2942: Dim v As Dictionary(Of String, Object) = DDict(vv)
2943: If DHas(v, "scale") Then
                        expectScales.Add(DScale(v("scale")))
2945: If CStr(v("type")) = "base" Then baseScale = DScale(v("scale"))
                    ElseIf CStr(v("type")) = "projected" OrElse CStr(v("type")) = "section" Then
                        expectScales.Add(baseScale)
                    End If
                Next
2950: Dim expectCenterlines As Integer = DList(sd("centerlines")).Length
2951: If expectCenterlines > 0 AndAlso CInt(sh.CenterLines.Count) <> expectCenterlines Then problems.Add("sheet " & CStr(i + 1) & " centerlines: read back " & CStr(sh.CenterLines.Count) & ", expected " & CStr(expectCenterlines))
2952: Dim gotDims As Integer = CInt(sh.Dimensions.Count)
                dimsTotal += gotDims
2954: Dim expectDims As Integer = DList(sd("dimensions")).Length
2955: If gotDims <> expectDims Then problems.Add("sheet " & CStr(i + 1) & " dimensions: read back " & CStr(gotDims) & ", expected " & CStr(expectDims))
2956: If DHas(sd, "note") Then
2957: Dim found As Boolean = False
                    For k As Integer = 1 To CInt(sh.Balloons.Count)
2959: If CStr(sh.Balloons.Item(k).BalloonText).Contains(CStr(DDict(sd("note"))("text"))) Then found = True
                    Next
2961: If Not found Then problems.Add("note text " & CStr(DDict(sd("note"))("text")) & " not found on the reopened sheet")
                End If
2963: If DHas(sd, "parts_list") Then
2964: Dim plc As Integer = 0
                    For Each holder As Object In New Object() {doc, sh}
                        Try
                            plc = Math.Max(plc, CInt(holder.PartsLists.Count))
                        Catch ex As Exception
                        End Try
                    Next
2971: If plc < 1 Then problems.Add("parts list missing after reopen")
2972: Dim expectBalloons As Integer = DList(sd("balloons")).Length
2973: If expectBalloons > 0 Then
2974: Dim bc As Integer = CInt(sh.Balloons.Count)
2975: If bc < expectBalloons Then problems.Add("balloons: read back " & CStr(bc) & ", expected " & CStr(expectBalloons))
                    End If
                End If
                ' dimension values as stored
2979: Dim stored As New List(Of String)()
                For k As Integer = 1 To gotDims
2981: Dim dm As Object = sh.Dimensions.Item(k)
                    stored.Add(CStr(Math.Round(CDbl(dm.Value) * 1000, 4)))
                Next
                notes.Add("sheet " & CStr(i + 1) & " dimension values as stored (m x 1000; an angle is in radians x 1000): " & String.Join(", ", stored.ToArray()))
2985: Dim recorded As Integer = 0
                For Each rec As Object In dimRecords
                    recorded += 1
                Next
            Next
2990: Dim tbd As Object = data("title_block")
2991: If TypeOf tbd Is Dictionary(Of String, Object) Then
2992: Dim t2 As Dictionary(Of String, Object) = DDict(tbd)
2993: If DHas(t2, "title") AndAlso CStr(doc.SummaryInfo.Title) <> CStr(t2("title")) Then problems.Add("title: read back " & CStr(doc.SummaryInfo.Title) & ", expected " & CStr(t2("title")))
2994: If DHas(t2, "part_number") AndAlso CStr(doc.SummaryInfo.DocumentNumber) <> CStr(t2("part_number")) Then problems.Add("part number: read back " & CStr(doc.SummaryInfo.DocumentNumber) & ", expected " & CStr(t2("part_number")))
2995: If DHas(t2, "designer") AndAlso CStr(doc.SummaryInfo.Manager) <> CStr(t2("designer")) Then problems.Add("designer: read back " & CStr(doc.SummaryInfo.Manager) & ", expected " & CStr(t2("designer")))
            End If
            notes.Add("author/company read back: " & CStr(doc.SummaryInfo.Author) & " / " & CStr(doc.SummaryInfo.Company))
2998: If DHas(data, "edit") Then
                ' Measured on Solid Edge 2026: a PDF saved from the drawing in the session that updated it after a part edit is 16 bytes;
                ' the same export from the reopened drawing is the full page.
                doc.UpdateAll(True)
3002: doc.SaveAs(pdfPath)
            End If
        Finally
3005: If doc IsNot Nothing Then doc.Close(False, System.Reflection.Missing.Value, False)
        End Try
3007: Return problems
    End Function

    Public Sub Run(ByVal output As String, ByVal payload As String)
3011: Dim app As Object = System.Runtime.InteropServices.Marshal.GetActiveObject("SolidEdge.Application")
3012: Dim oldAlerts As Boolean = CBool(app.DisplayAlerts)
3013: Dim serializer As New JavaScriptSerializer()
        serializer.MaxJsonLength = Integer.MaxValue
3015: Dim rows As New List(Of Object)()
        acceptedMeasurements.Clear()
        Try
            app.DisplayAlerts = False
3019: Dim version As String = CStr(app.Version)
3020: Dim parts As String() = version.Split("."c)
3021: If parts.Length <> 4 Then Throw New Exception("Expected Solid Edge aa.bb.cc.dd version")
3022: Dim build As String = parts(2) & "." & parts(3)
            ' Never reuse, empty or overwrite an existing folder: take the first free build_solidedge-<version>[-n].
3024: Dim stem As String = "build_solidedge-SolidEdge-" & BuilderVersion
3025: Dim attempt As Integer = 1
            Do
                RunFolder = Path.Combine(output, If(attempt = 1, stem, stem & "-" & CStr(attempt)))
3028: If Not Directory.Exists(RunFolder) AndAlso Not File.Exists(RunFolder) AndAlso Not File.Exists(RunFolder & ".zip") Then Exit Do
                attempt += 1
            Loop
            Directory.CreateDirectory(RunFolder)
            RunFolder = Path.GetFullPath(RunFolder)
            LogMessage("Output folder: " & RunFolder)
            For Each design As Object In CType(serializer.DeserializeObject(payload), Object())
3035: Dim id As String = CStr(design("id"))
                currentRecipe=id
                cardNotes.Clear()
3038: Dim row As New Dictionary(Of String, Object) From {{"id", id}, {"app", "SolidEdge"}, {"version", version}, {"build", build}, {"output", System.IO.Path.GetFileName(RunFolder)}, {"status", "not_scripted"}, {"error", CStr(design("why_not"))}, {"files", New String() {}}, {"seconds", 0.0}}
3039: Dim nativeSuffix As String = CStr(design("suffix"))
3040: Dim clock As System.Diagnostics.Stopwatch = System.Diagnostics.Stopwatch.StartNew()
3041: Dim doc As Object = Nothing
                Try
3043: If CBool(design("scripted")) AndAlso design.ContainsKey("draft") Then
                        DDraftRun(app, id, CType(design("draft"), Dictionary(Of String, Object)), row)
                        row("status") = "ok"
                        row("error") = ""
                    ElseIf CBool(design("scripted")) Then
3048: stepName = "Documents.Add"
3049: doc = app.Documents.Add(CStr(design("progid")))
3050: stepName = "ModelingMode"
3051: If CStr(design("suffix")) <> ".asm" Then doc.ModelingMode = 2
3052: stepName = "runtime interop"
                        InitializeInterop(app)
3054: If nativeSuffix=".asm" Then
                            stepName="privacy/initial assembly save"
3056: BlankProperties(doc)
3057: doc.SaveAs(Path.Combine(RunFolder,id & nativeSuffix))
                        End If
3059: BuildDesign(doc, id)
3060: If nativeSuffix=".asm" Then row("measured")=New Dictionary(Of String,Object) From {{"components",CInt(doc.Occurrences.Count)},{"relationships",CInt(doc.Relations3d.Count)},{"joints",jointRecords.ToArray()}}
3061: If cardNotes.Count>0 Then row("notes")=cardNotes.ToArray()
3062: stepName = "measure/expect"
3063: If nativeSuffix <> ".asm" Then
3064: Dim measured As Dictionary(Of String, Object) = MeasurePart(doc)
3065: If nativeSuffix=".psm" Then MeasureSheet(doc,measured)
                            row("measured") = measured
3067: Dim misses As List(Of String) = CompareExpected(measured, design("expect"))
                            CompareTwin(id,measured,design("expect"),misses)
                            row("mismatches") = misses
3070: If misses.Count > 0 Then
                                row("status") = "fail"
3072: Throw New Exception(String.Join("; ", misses.ToArray()))
                            End If
                        End If
3075: stepName = "privacy/native"
3076: BlankProperties(doc)
3077: stepName = "SaveAs/native"
3078: doc.SaveAs(Path.Combine(RunFolder, id & nativeSuffix))
3079: stepName = "privacy/STEP"
3080: BlankProperties(doc)
3081: stepName = "SaveAs/STEP"
3082: doc.SaveAs(Path.Combine(RunFolder, id & ".step"))
3083: If nativeSuffix <> ".asm" Then CompleteStepBodies(app, doc, id, row)
                        For Each suffix As String In New String() {nativeSuffix, ".step"}
3085: Dim saved As New FileInfo(Path.Combine(RunFolder, id & suffix))
3086: If Not saved.Exists OrElse saved.Length = 0 Then Throw New Exception("Save did not produce " & id & suffix)
                        Next
                        row("status") = "ok"
                        row("error") = ""
                        row("files") = New String() {id & nativeSuffix, id & ".step"}
3091: If nativeSuffix<>".asm" Then acceptedMeasurements(id)=CType(row("measured"),Dictionary(Of String,Object))
                    End If
                Catch ex As Exception
                    LogDispatchFailure(ex, stepName)
3095: Dim location As Integer = Erl()
3096: If ex.Data.Contains("FixtureLine") Then location = CInt(ex.Data("FixtureLine"))
3097: Dim errorText As String = id & ": " & stepName & ": line " & CStr(location) & ": " & SafeError(ex)
                    File.AppendAllText(Path.Combine(RunFolder, "FixtureBuilder.log"), errorText & Environment.NewLine)
3099: If CStr(row("status")) <> "fail" Then row("status") = If(ex.Data.Contains("ExpectationMismatch"),"fail",If(ex.Data.Contains("NotScripted"),"not_scripted","failed"))
3100: If nativeSuffix=".asm" Then row("joints")=jointRecords.ToArray()
                    row("error") = If(ex.Data.Contains("NotScripted"), SafeError(ex), errorText)
                Finally
3103: If doc IsNot Nothing Then
                        Try
3105: stepName = "Close"
3106: doc.Close(False, System.Reflection.Missing.Value, False)
                        Catch ex As Exception
3108: Dim errorText As String = id & ": Close: line " & CStr(Erl()) & ": " & SafeError(ex)
                            File.AppendAllText(Path.Combine(RunFolder, "FixtureBuilder.log"), errorText & Environment.NewLine)
                            row("status") = "failed"
                            row("error") = If(CStr(row("error")) = "", errorText, CStr(row("error")) & "; " & errorText)
                        End Try
                    End If
3114: If CStr(row("status")) = "ok" AndAlso nativeSuffix <> ".dft" Then
                        Try
                            Readback(app, id, nativeSuffix, row)
                        Catch ex As Exception
3118: Dim location As Integer = Erl()
3119: If ex.Data.Contains("FixtureLine") Then location = CInt(ex.Data("FixtureLine"))
3120: Dim errorText As String = id & ": " & stepName & ": line " & CStr(location) & ": " & SafeError(ex)
                            File.AppendAllText(Path.Combine(RunFolder, "FixtureBuilder.log"), errorText & Environment.NewLine)
                            row("status") = "failed"
                            row("error") = errorText
                        End Try
                    End If
3126: If CStr(row("status")) = "failed" OrElse CStr(row("status")) = "fail" OrElse (CStr(row("status")) = "not_scripted" AndAlso CBool(design("scripted"))) Then
                        ' Close first: Windows may lock a partially saved document.
                        For Each suffix As String In New String() {nativeSuffix, ".step", ".pdf", ".dxf", ".zip"}
                            Try
                                File.Delete(Path.Combine(RunFolder, id & suffix))
                            Catch ex As Exception
3132: Dim errorText As String = id & ": cleanup: line " & CStr(Erl()) & ": " & SafeError(ex)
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
3154: Dim arc10, arc6, arc8, axial18, axial6, axis12, axis7, axisline11, axisline6, bend18, bend21, bend34, chamfer14, chamfer15, chamfer16, circle10, circle14, circle15, circle16, circle4, circle5, componentmodel10, componentmodel12, componentmodel13, componentmodel15, componentmodel16, componentmodel19, componentmodel20, componentmodel22, componentmodel23, componentmodel6, componentmodel7, componentmodel9, corner13, diagnostic13, diagnostic16, dimension11, dimension12, dimension13, dimension14, dimension15, dimension16, dimension17, dimension18, dimension19, dimension20, dimension21, dimension22, dimension24, dimension25, dimension28, dimension29, dimension5, dimension6, dimension7, dimension8, dimension9, edge10, edge12, edge13, edge14, edge15, edge16, edge23, edge26, edge27, edge28, edge29, edge7, extent13, face10, face11, face12, face13, face14, face15, face16, face17, face19, face20, face21, face22, face23, face24, face7, face8, face9, feature10, feature12, feature14, feature16, feature18, feature19, feature20, feature22, feature24, feature25, feature27, feature31, feature7, feature8, feature9, filename1, filename13, filename2, filename4, filename5, flange14, flange17, ground15, ground3, ground4, ground5, ground6, hem17, hole16, hole19, hole20, hole24, hole26, holedata15, holedata18, holedata19, holedata23, holedata25, line10, line11, line12, line13, line14, line15, line16, line17, line18, line19, line20, line21, line22, line23, line24, line25, line26, line27, line4, line5, line6, line7, line8, line9, mirror20, mirror27, mirror28, mirror33, model, occurrence14, occurrence2, occurrence3, occurrence4, occurrence5, occurrence6, path1, pattern19, pattern22, pattern23, plane1, plane10, plane11, plane12, plane13, plane14, plane15, plane16, plane17, plane18, plane19, plane2, plane20, plane21, plane22, plane24, plane25, plane26, plane27, plane3, plane32, plane4, plane5, point13, point16, point17, point21, point23, profile12, profile13, profile14, profile15, profile16, profile17, profile19, profile20, profile22, profile23, profile3, profile4, profile7, ps11, ps12, ps13, ps14, ps15, ps16, ps18, ps19, ps2, ps21, ps22, ps3, ps6, rebend20, rebend33, reference11, reference12, reference14, reference15, reference17, reference18, reference21, reference22, reference24, reference25, reference8, reference9, relation12, relation13, relation14, relation19, relation25, relation26, relation7, round13, round14, round15, round16, round17, round30, spline4, surface21, thinwall13, unbend16, validation10, validation12, validation14, validation16, validation17, validation18, validation20, validation21, validation22, validation23, validation24, validation26, validation30, validation5, validation6, validation7, validation8, vertex14, vertex15, volume11, volume12, volume13, volume14, volume15, volume16, volume17, volume18, volume19, volume20, volume21, volume22, volume23, volume24, volume25, volume26, volume27, volume28, volume29, volume31, volume32, volume34, volume35, volume6, volume7, volume8, volume9, width114, width215 As Object
3155: Dim array1, array10, array100, array101, array102, array103, array104, array105, array106, array107, array108, array109, array11, array110, array111, array112, array113, array114, array115, array116, array117, array118, array119, array12, array120, array121, array122, array123, array124, array125, array126, array127, array128, array129, array13, array130, array131, array132, array133, array134, array135, array136, array137, array138, array139, array14, array140, array141, array142, array143, array144, array145, array146, array147, array148, array149, array15, array150, array151, array152, array153, array154, array155, array156, array157, array158, array159, array16, array160, array161, array162, array163, array164, array165, array166, array167, array168, array169, array17, array170, array171, array172, array173, array174, array175, array176, array177, array178, array179, array18, array180, array181, array182, array183, array184, array185, array186, array187, array188, array189, array19, array190, array191, array192, array193, array194, array195, array196, array197, array198, array199, array2, array20, array200, array201, array202, array203, array204, array205, array206, array207, array208, array209, array21, array210, array211, array212, array213, array214, array215, array216, array217, array218, array219, array22, array220, array221, array222, array223, array224, array225, array226, array227, array228, array229, array23, array230, array231, array232, array233, array234, array235, array236, array237, array238, array239, array24, array240, array241, array242, array243, array244, array245, array246, array247, array248, array249, array25, array250, array251, array252, array253, array254, array255, array256, array257, array258, array259, array26, array260, array261, array262, array263, array264, array265, array266, array267, array268, array269, array27, array270, array271, array272, array273, array274, array275, array276, array277, array278, array279, array28, array280, array281, array282, array283, array284, array285, array286, array287, array288, array289, array29, array290, array291, array292, array293, array294, array295, array296, array297, array298, array299, array3, array30, array300, array301, array302, array303, array304, array305, array306, array307, array308, array309, array31, array310, array311, array312, array313, array314, array315, array316, array317, array318, array319, array32, array320, array321, array322, array323, array324, array325, array326, array327, array328, array329, array33, array330, array331, array34, array35, array36, array37, array38, array39, array4, array40, array41, array42, array43, array44, array45, array46, array47, array48, array49, array5, array50, array51, array52, array53, array54, array55, array56, array57, array58, array59, array6, array60, array61, array62, array63, array64, array65, array66, array67, array68, array69, array7, array70, array71, array72, array73, array74, array75, array76, array77, array78, array79, array8, array80, array81, array82, array83, array84, array85, array86, array87, array88, array89, array9, array90, array91, array92, array93, array94, array95, array96, array97, array98, array99 As Array
        Try
        flangeDiagnosticText = ""
        jointRecords.Clear()
        Select Case id
            Case "P01a"
3161: stepName = "helpers.BasePlane"
3162: plane1 = BasePlane(doc, "XY")
3163: stepName = "doc.ProfileSets.Add"
3164: ps2 = doc.ProfileSets.Add()
3165: stepName = "ps2.Profiles.Add"
3166: profile3 = ps2.Profiles.Add(plane1)
3167: stepName = "profile3.Lines2d.AddBy2Points"
3168: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
3169: stepName = "profile3.Lines2d.AddBy2Points"
3170: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
3171: stepName = "profile3.Lines2d.AddBy2Points"
3172: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
3173: stepName = "profile3.Lines2d.AddBy2Points"
3174: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
3175: stepName = "profile3.Relations2d.AddKeypoint"
3176: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
3177: stepName = "profile3.Relations2d.AddKeypoint"
3178: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
3179: stepName = "profile3.Relations2d.AddKeypoint"
3180: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
3181: stepName = "profile3.Relations2d.AddKeypoint"
3182: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
3183: stepName = "profile3.Relations2d.AddFix"
3184: profile3.Relations2d.AddFix(line4)
3185: stepName = "profile3.Relations2d.AddFix"
3186: profile3.Relations2d.AddFix(line6)
3187: stepName = "profile3.Dimensions.Constraint"
3188: profile3.Dimensions.Constraint = False
3189: stepName = "profile3.Dimensions.AddLength"
3190: dimension8 = profile3.Dimensions.AddLength(line4)
3191: stepName = "profile3.Dimensions.AddLength"
3192: dimension9 = profile3.Dimensions.AddLength(line5)
3193: stepName = "profile3.End"
3194: validation10 = profile3.[End](12)
3195: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
3196: stepName = "profile3.Visible"
3197: profile3.Visible = False
3198: stepName = "helpers.BodyVolume"
3199: volume11 = BodyVolume(doc)
3200: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
3201: array1 = TypedArray("Profile", New Object() {profile3})
3202: model = doc.Models.AddFiniteExtrudedProtrusion(1, array1, PlaneSide(plane1, 2, 2), 0.01)
3203: stepName = "helpers.CheckFeature"
3204: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
3205: stepName = "model.ExtrudedProtrusions.Item"
3206: feature12 = model.ExtrudedProtrusions.Item(1)
            Case "P01b"
3208: stepName = "helpers.BasePlane"
3209: plane1 = BasePlane(doc, "XY")
3210: stepName = "doc.ProfileSets.Add"
3211: ps2 = doc.ProfileSets.Add()
3212: stepName = "ps2.Profiles.Add"
3213: profile3 = ps2.Profiles.Add(plane1)
3214: stepName = "profile3.Lines2d.AddBy2Points"
3215: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
3216: stepName = "profile3.Lines2d.AddBy2Points"
3217: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
3218: stepName = "profile3.Lines2d.AddBy2Points"
3219: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
3220: stepName = "profile3.Lines2d.AddBy2Points"
3221: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
3222: stepName = "profile3.Relations2d.AddKeypoint"
3223: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
3224: stepName = "profile3.Relations2d.AddKeypoint"
3225: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
3226: stepName = "profile3.Relations2d.AddKeypoint"
3227: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
3228: stepName = "profile3.Relations2d.AddKeypoint"
3229: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
3230: stepName = "profile3.Relations2d.AddFix"
3231: profile3.Relations2d.AddFix(line4)
3232: stepName = "profile3.Relations2d.AddFix"
3233: profile3.Relations2d.AddFix(line6)
3234: stepName = "profile3.Dimensions.Constraint"
3235: profile3.Dimensions.Constraint = False
3236: stepName = "profile3.Dimensions.AddLength"
3237: dimension8 = profile3.Dimensions.AddLength(line4)
3238: stepName = "profile3.Dimensions.AddLength"
3239: dimension9 = profile3.Dimensions.AddLength(line5)
3240: stepName = "profile3.End"
3241: validation10 = profile3.[End](12)
3242: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
3243: stepName = "profile3.Visible"
3244: profile3.Visible = False
3245: stepName = "helpers.BodyVolume"
3246: volume11 = BodyVolume(doc)
3247: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
3248: array2 = TypedArray("Profile", New Object() {profile3})
3249: model = doc.Models.AddFiniteExtrudedProtrusion(1, array2, PlaneSide(plane1, 2, 2), 0.012)
3250: stepName = "helpers.CheckFeature"
3251: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
3252: stepName = "model.ExtrudedProtrusions.Item"
3253: feature12 = model.ExtrudedProtrusions.Item(1)
            Case "P02a"
3255: stepName = "helpers.BasePlane"
3256: plane1 = BasePlane(doc, "XZ")
3257: stepName = "doc.ProfileSets.Add"
3258: ps2 = doc.ProfileSets.Add()
3259: stepName = "ps2.Profiles.Add"
3260: profile3 = ps2.Profiles.Add(plane1)
3261: stepName = "profile3.Lines2d.AddBy2Points"
3262: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1))
3263: stepName = "profile3.Lines2d.AddBy2Points"
3264: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.04, 0), Coordinate(profile3, 0.03, 0.0, 0.04, 1))
3265: stepName = "profile3.Lines2d.AddBy2Points"
3266: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.0, 0.04, 0), Coordinate(profile3, 0.03, 0.0, 0.04, 1), Coordinate(profile3, 0.02, 0.0, 0.04, 0), Coordinate(profile3, 0.02, 0.0, 0.04, 1))
3267: stepName = "profile3.Lines2d.AddBy2Points"
3268: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.0, 0.04, 0), Coordinate(profile3, 0.02, 0.0, 0.04, 1), Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1))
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
3288: validation10 = profile3.[End](12)
3289: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
3290: stepName = "profile3.Visible"
3291: profile3.Visible = False
3292: stepName = "profile3.Lines2d.AddBy2Points"
3293: axisline11 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.1, 0), Coordinate(profile3, 0.0, 0.0, 0.1, 1))
3294: stepName = "profile3.SetAxisOfRevolution"
3295: axis12 = profile3.SetAxisOfRevolution(axisline11)
3296: stepName = "helpers.BodyVolume"
3297: volume13 = BodyVolume(doc)
3298: stepName = "doc.Models.AddFiniteRevolvedProtrusion"
3299: array3 = TypedArray("Profile", New Object() {profile3})
3300: model = doc.Models.AddFiniteRevolvedProtrusion(1, array3, axis12, 2, 6.283185307179586)
3301: stepName = "helpers.CheckFeature"
3302: CheckFeature(doc, model, volume13, "add", "doc.Models.AddFiniteRevolvedProtrusion", True)
3303: stepName = "model.RevolvedProtrusions.Item"
3304: feature14 = model.RevolvedProtrusions.Item(1)
            Case "P02b"
3306: stepName = "helpers.BasePlane"
3307: plane1 = BasePlane(doc, "XZ")
3308: stepName = "doc.ProfileSets.Add"
3309: ps2 = doc.ProfileSets.Add()
3310: stepName = "ps2.Profiles.Add"
3311: profile3 = ps2.Profiles.Add(plane1)
3312: stepName = "profile3.Lines2d.AddBy2Points"
3313: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1))
3314: stepName = "profile3.Lines2d.AddBy2Points"
3315: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.04, 0), Coordinate(profile3, 0.03, 0.0, 0.04, 1))
3316: stepName = "profile3.Lines2d.AddBy2Points"
3317: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.0, 0.04, 0), Coordinate(profile3, 0.03, 0.0, 0.04, 1), Coordinate(profile3, 0.02, 0.0, 0.04, 0), Coordinate(profile3, 0.02, 0.0, 0.04, 1))
3318: stepName = "profile3.Lines2d.AddBy2Points"
3319: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.0, 0.04, 0), Coordinate(profile3, 0.02, 0.0, 0.04, 1), Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1))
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
3339: validation10 = profile3.[End](12)
3340: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
3341: stepName = "profile3.Visible"
3342: profile3.Visible = False
3343: stepName = "profile3.Lines2d.AddBy2Points"
3344: axisline11 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.1, 0), Coordinate(profile3, 0.0, 0.0, 0.1, 1))
3345: stepName = "profile3.SetAxisOfRevolution"
3346: axis12 = profile3.SetAxisOfRevolution(axisline11)
3347: stepName = "helpers.BodyVolume"
3348: volume13 = BodyVolume(doc)
3349: stepName = "doc.Models.AddFiniteRevolvedProtrusion"
3350: array4 = TypedArray("Profile", New Object() {profile3})
3351: model = doc.Models.AddFiniteRevolvedProtrusion(1, array4, axis12, 2, 4.71238898038469)
3352: stepName = "helpers.CheckFeature"
3353: CheckFeature(doc, model, volume13, "add", "doc.Models.AddFiniteRevolvedProtrusion", True)
3354: stepName = "model.RevolvedProtrusions.Item"
3355: feature14 = model.RevolvedProtrusions.Item(1)
            Case "P03a"
3357: stepName = "helpers.BasePlane"
3358: plane1 = BasePlane(doc, "XY")
3359: stepName = "doc.ProfileSets.Add"
3360: ps2 = doc.ProfileSets.Add()
3361: stepName = "ps2.Profiles.Add"
3362: profile3 = ps2.Profiles.Add(plane1)
3363: stepName = "profile3.Lines2d.AddBy2Points"
3364: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
3365: stepName = "profile3.Lines2d.AddBy2Points"
3366: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
3367: stepName = "profile3.Lines2d.AddBy2Points"
3368: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
3369: stepName = "profile3.Lines2d.AddBy2Points"
3370: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
3371: stepName = "profile3.Relations2d.AddKeypoint"
3372: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
3373: stepName = "profile3.Relations2d.AddKeypoint"
3374: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
3375: stepName = "profile3.Relations2d.AddKeypoint"
3376: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
3377: stepName = "profile3.Relations2d.AddKeypoint"
3378: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
3379: stepName = "profile3.Relations2d.AddFix"
3380: profile3.Relations2d.AddFix(line4)
3381: stepName = "profile3.Relations2d.AddFix"
3382: profile3.Relations2d.AddFix(line6)
3383: stepName = "profile3.Dimensions.Constraint"
3384: profile3.Dimensions.Constraint = False
3385: stepName = "profile3.Dimensions.AddLength"
3386: dimension8 = profile3.Dimensions.AddLength(line4)
3387: stepName = "profile3.Dimensions.AddLength"
3388: dimension9 = profile3.Dimensions.AddLength(line5)
3389: stepName = "profile3.End"
3390: validation10 = profile3.[End](12)
3391: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
3392: stepName = "profile3.Visible"
3393: profile3.Visible = False
3394: stepName = "helpers.BodyVolume"
3395: volume11 = BodyVolume(doc)
3396: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
3397: array5 = TypedArray("Profile", New Object() {profile3})
3398: model = doc.Models.AddFiniteExtrudedProtrusion(1, array5, PlaneSide(plane1, 2, 2), 0.01)
3399: stepName = "helpers.CheckFeature"
3400: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
3401: stepName = "model.ExtrudedProtrusions.Item"
3402: feature12 = model.ExtrudedProtrusions.Item(1)
3403: stepName = "helpers.FaceAt"
3404: face13 = FaceAt(model, 0.0, 0.0, 0.01, 0, 0, 1)
3405: stepName = "doc.RefPlanes.AddParallelByDistance"
3406: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
3407: stepName = "doc.ProfileSets.Add"
3408: ps15 = doc.ProfileSets.Add()
3409: stepName = "ps15.Profiles.Add"
3410: profile16 = ps15.Profiles.Add(plane14)
3411: stepName = "profile16.Holes2d.Add"
3412: point17 = profile16.Holes2d.Add(Coordinate(profile16, 0.0, 0.0, 0.01, 0), Coordinate(profile16, 0.0, 0.0, 0.01, 1))
3413: stepName = "profile16.End"
3414: validation18 = profile16.[End](1)
3415: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
3416: stepName = "profile16.Visible"
3417: profile16.Visible = False
3418: stepName = "doc.HoleDataCollection.Add"
3419: holedata19 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.005, 0.0, 0.0, 0.0, 0.0, 0)
3420: stepName = "helpers.BodyVolume"
3421: volume21 = BodyVolume(doc)
3422: stepName = "model.Holes.AddThroughAll"
3423: hole20 = model.Holes.AddThroughAll(profile16, 1, holedata19)
3424: stepName = "helpers.CheckFeature"
3425: CheckFeature(doc, hole20, volume21, "change", "model.Holes.AddThroughAll", False)
            Case "P03b"
3427: stepName = "helpers.BasePlane"
3428: plane1 = BasePlane(doc, "XY")
3429: stepName = "doc.ProfileSets.Add"
3430: ps2 = doc.ProfileSets.Add()
3431: stepName = "ps2.Profiles.Add"
3432: profile3 = ps2.Profiles.Add(plane1)
3433: stepName = "profile3.Lines2d.AddBy2Points"
3434: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
3435: stepName = "profile3.Lines2d.AddBy2Points"
3436: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
3437: stepName = "profile3.Lines2d.AddBy2Points"
3438: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
3439: stepName = "profile3.Lines2d.AddBy2Points"
3440: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
3441: stepName = "profile3.Relations2d.AddKeypoint"
3442: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
3443: stepName = "profile3.Relations2d.AddKeypoint"
3444: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
3445: stepName = "profile3.Relations2d.AddKeypoint"
3446: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
3447: stepName = "profile3.Relations2d.AddKeypoint"
3448: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
3449: stepName = "profile3.Relations2d.AddFix"
3450: profile3.Relations2d.AddFix(line4)
3451: stepName = "profile3.Relations2d.AddFix"
3452: profile3.Relations2d.AddFix(line6)
3453: stepName = "profile3.Dimensions.Constraint"
3454: profile3.Dimensions.Constraint = False
3455: stepName = "profile3.Dimensions.AddLength"
3456: dimension8 = profile3.Dimensions.AddLength(line4)
3457: stepName = "profile3.Dimensions.AddLength"
3458: dimension9 = profile3.Dimensions.AddLength(line5)
3459: stepName = "profile3.End"
3460: validation10 = profile3.[End](12)
3461: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
3462: stepName = "profile3.Visible"
3463: profile3.Visible = False
3464: stepName = "helpers.BodyVolume"
3465: volume11 = BodyVolume(doc)
3466: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
3467: array6 = TypedArray("Profile", New Object() {profile3})
3468: model = doc.Models.AddFiniteExtrudedProtrusion(1, array6, PlaneSide(plane1, 2, 2), 0.01)
3469: stepName = "helpers.CheckFeature"
3470: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
3471: stepName = "model.ExtrudedProtrusions.Item"
3472: feature12 = model.ExtrudedProtrusions.Item(1)
3473: stepName = "helpers.FaceAt"
3474: face13 = FaceAt(model, 0.0, 0.0, 0.01, 0, 0, 1)
3475: stepName = "doc.RefPlanes.AddParallelByDistance"
3476: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
3477: stepName = "doc.ProfileSets.Add"
3478: ps15 = doc.ProfileSets.Add()
3479: stepName = "ps15.Profiles.Add"
3480: profile16 = ps15.Profiles.Add(plane14)
3481: stepName = "profile16.Holes2d.Add"
3482: point17 = profile16.Holes2d.Add(Coordinate(profile16, 0.0, 0.0, 0.01, 0), Coordinate(profile16, 0.0, 0.0, 0.01, 1))
3483: stepName = "profile16.End"
3484: validation18 = profile16.[End](1)
3485: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
3486: stepName = "profile16.Visible"
3487: profile16.Visible = False
3488: stepName = "doc.HoleDataCollection.Add"
3489: holedata19 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igCounterboreHole"), 0.005, 0.009, 0.003, 0.0, 0.0, 0)
3490: stepName = "helpers.BodyVolume"
3491: volume21 = BodyVolume(doc)
3492: stepName = "model.Holes.AddThroughAll"
3493: hole20 = model.Holes.AddThroughAll(profile16, 1, holedata19)
3494: stepName = "helpers.CheckFeature"
3495: CheckFeature(doc, hole20, volume21, "change", "model.Holes.AddThroughAll", False)
            Case "P04a"
3497: stepName = "helpers.BasePlane"
3498: plane1 = BasePlane(doc, "XY")
3499: stepName = "doc.ProfileSets.Add"
3500: ps2 = doc.ProfileSets.Add()
3501: stepName = "ps2.Profiles.Add"
3502: profile3 = ps2.Profiles.Add(plane1)
3503: stepName = "profile3.Lines2d.AddBy2Points"
3504: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
3505: stepName = "profile3.Lines2d.AddBy2Points"
3506: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
3507: stepName = "profile3.Lines2d.AddBy2Points"
3508: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
3509: stepName = "profile3.Lines2d.AddBy2Points"
3510: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
3511: stepName = "profile3.Relations2d.AddKeypoint"
3512: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
3513: stepName = "profile3.Relations2d.AddKeypoint"
3514: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
3515: stepName = "profile3.Relations2d.AddKeypoint"
3516: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
3517: stepName = "profile3.Relations2d.AddKeypoint"
3518: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
3519: stepName = "profile3.Relations2d.AddFix"
3520: profile3.Relations2d.AddFix(line4)
3521: stepName = "profile3.Relations2d.AddFix"
3522: profile3.Relations2d.AddFix(line6)
3523: stepName = "profile3.Dimensions.Constraint"
3524: profile3.Dimensions.Constraint = False
3525: stepName = "profile3.Dimensions.AddLength"
3526: dimension8 = profile3.Dimensions.AddLength(line4)
3527: stepName = "profile3.Dimensions.AddLength"
3528: dimension9 = profile3.Dimensions.AddLength(line5)
3529: stepName = "profile3.End"
3530: validation10 = profile3.[End](12)
3531: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
3532: stepName = "profile3.Visible"
3533: profile3.Visible = False
3534: stepName = "helpers.BodyVolume"
3535: volume11 = BodyVolume(doc)
3536: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
3537: array7 = TypedArray("Profile", New Object() {profile3})
3538: model = doc.Models.AddFiniteExtrudedProtrusion(1, array7, PlaneSide(plane1, 2, 2), 0.01)
3539: stepName = "helpers.CheckFeature"
3540: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
3541: stepName = "model.ExtrudedProtrusions.Item"
3542: feature12 = model.ExtrudedProtrusions.Item(1)
3543: stepName = "helpers.EdgeAt"
3544: edge13 = EdgeAt(model, 0.01, 0.015, 0.005, 2)
3545: stepName = "helpers.BodyVolume"
3546: volume15 = BodyVolume(doc)
3547: stepName = "model.Rounds.Add"
3548: array8 = TypedArray("Edge", New Object() {edge13})
3549: array9 = TypedArray("Double", New Object() {0.002})
3550: round14 = model.Rounds.Add(1, array8, array9)
3551: stepName = "helpers.CheckFeature"
3552: CheckFeature(doc, round14, volume15, "change", "model.Rounds.Add", False)
            Case "P04b"
3554: stepName = "helpers.BasePlane"
3555: plane1 = BasePlane(doc, "XY")
3556: stepName = "doc.ProfileSets.Add"
3557: ps2 = doc.ProfileSets.Add()
3558: stepName = "ps2.Profiles.Add"
3559: profile3 = ps2.Profiles.Add(plane1)
3560: stepName = "profile3.Lines2d.AddBy2Points"
3561: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
3562: stepName = "profile3.Lines2d.AddBy2Points"
3563: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
3564: stepName = "profile3.Lines2d.AddBy2Points"
3565: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
3566: stepName = "profile3.Lines2d.AddBy2Points"
3567: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
3568: stepName = "profile3.Relations2d.AddKeypoint"
3569: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
3570: stepName = "profile3.Relations2d.AddKeypoint"
3571: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
3572: stepName = "profile3.Relations2d.AddKeypoint"
3573: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
3574: stepName = "profile3.Relations2d.AddKeypoint"
3575: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
3576: stepName = "profile3.Relations2d.AddFix"
3577: profile3.Relations2d.AddFix(line4)
3578: stepName = "profile3.Relations2d.AddFix"
3579: profile3.Relations2d.AddFix(line6)
3580: stepName = "profile3.Dimensions.Constraint"
3581: profile3.Dimensions.Constraint = False
3582: stepName = "profile3.Dimensions.AddLength"
3583: dimension8 = profile3.Dimensions.AddLength(line4)
3584: stepName = "profile3.Dimensions.AddLength"
3585: dimension9 = profile3.Dimensions.AddLength(line5)
3586: stepName = "profile3.End"
3587: validation10 = profile3.[End](12)
3588: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
3589: stepName = "profile3.Visible"
3590: profile3.Visible = False
3591: stepName = "helpers.BodyVolume"
3592: volume11 = BodyVolume(doc)
3593: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
3594: array10 = TypedArray("Profile", New Object() {profile3})
3595: model = doc.Models.AddFiniteExtrudedProtrusion(1, array10, PlaneSide(plane1, 2, 2), 0.01)
3596: stepName = "helpers.CheckFeature"
3597: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
3598: stepName = "model.ExtrudedProtrusions.Item"
3599: feature12 = model.ExtrudedProtrusions.Item(1)
3600: stepName = "helpers.EdgeAt"
3601: edge13 = EdgeAt(model, 0.01, 0.015, 0.005, 2)
3602: stepName = "helpers.BodyVolume"
3603: volume15 = BodyVolume(doc)
3604: stepName = "model.Rounds.Add"
3605: array11 = TypedArray("Edge", New Object() {edge13})
3606: array12 = TypedArray("Double", New Object() {0.003})
3607: round14 = model.Rounds.Add(1, array11, array12)
3608: stepName = "helpers.CheckFeature"
3609: CheckFeature(doc, round14, volume15, "change", "model.Rounds.Add", False)
            Case "P04c"
3611: stepName = "helpers.BasePlane"
3612: plane1 = BasePlane(doc, "XY")
3613: stepName = "doc.ProfileSets.Add"
3614: ps2 = doc.ProfileSets.Add()
3615: stepName = "ps2.Profiles.Add"
3616: profile3 = ps2.Profiles.Add(plane1)
3617: stepName = "profile3.Lines2d.AddBy2Points"
3618: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
3619: stepName = "profile3.Lines2d.AddBy2Points"
3620: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
3621: stepName = "profile3.Lines2d.AddBy2Points"
3622: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
3623: stepName = "profile3.Lines2d.AddBy2Points"
3624: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
3625: stepName = "profile3.Relations2d.AddKeypoint"
3626: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
3627: stepName = "profile3.Relations2d.AddKeypoint"
3628: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
3629: stepName = "profile3.Relations2d.AddKeypoint"
3630: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
3631: stepName = "profile3.Relations2d.AddKeypoint"
3632: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
3633: stepName = "profile3.Relations2d.AddFix"
3634: profile3.Relations2d.AddFix(line4)
3635: stepName = "profile3.Relations2d.AddFix"
3636: profile3.Relations2d.AddFix(line6)
3637: stepName = "profile3.Dimensions.Constraint"
3638: profile3.Dimensions.Constraint = False
3639: stepName = "profile3.Dimensions.AddLength"
3640: dimension8 = profile3.Dimensions.AddLength(line4)
3641: stepName = "profile3.Dimensions.AddLength"
3642: dimension9 = profile3.Dimensions.AddLength(line5)
3643: stepName = "profile3.End"
3644: validation10 = profile3.[End](12)
3645: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
3646: stepName = "profile3.Visible"
3647: profile3.Visible = False
3648: stepName = "helpers.BodyVolume"
3649: volume11 = BodyVolume(doc)
3650: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
3651: array13 = TypedArray("Profile", New Object() {profile3})
3652: model = doc.Models.AddFiniteExtrudedProtrusion(1, array13, PlaneSide(plane1, 2, 2), 0.01)
3653: stepName = "helpers.CheckFeature"
3654: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
3655: stepName = "model.ExtrudedProtrusions.Item"
3656: feature12 = model.ExtrudedProtrusions.Item(1)
3657: stepName = "helpers.EdgeAt"
3658: edge13 = EdgeAt(model, 0.01, 0.015, 0.005, 2)
3659: stepName = "helpers.EdgeAt"
3660: edge14 = EdgeAt(model, -0.01, 0.015, 0.005, 2)
3661: stepName = "helpers.BodyVolume"
3662: volume16 = BodyVolume(doc)
3663: stepName = "model.Rounds.Add"
3664: array14 = TypedArray("Edge", New Object() {edge13, edge14})
3665: array15 = TypedArray("Double", New Object() {0.002, 0.002})
3666: round15 = model.Rounds.Add(2, array14, array15)
3667: stepName = "helpers.CheckFeature"
3668: CheckFeature(doc, round15, volume16, "change", "model.Rounds.Add", False)
            Case "P04d"
3670: stepName = "helpers.BasePlane"
3671: plane1 = BasePlane(doc, "XY")
3672: stepName = "doc.ProfileSets.Add"
3673: ps2 = doc.ProfileSets.Add()
3674: stepName = "ps2.Profiles.Add"
3675: profile3 = ps2.Profiles.Add(plane1)
3676: stepName = "profile3.Lines2d.AddBy2Points"
3677: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
3678: stepName = "profile3.Lines2d.AddBy2Points"
3679: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
3680: stepName = "profile3.Lines2d.AddBy2Points"
3681: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
3682: stepName = "profile3.Lines2d.AddBy2Points"
3683: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
3684: stepName = "profile3.Relations2d.AddKeypoint"
3685: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
3686: stepName = "profile3.Relations2d.AddKeypoint"
3687: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
3688: stepName = "profile3.Relations2d.AddKeypoint"
3689: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
3690: stepName = "profile3.Relations2d.AddKeypoint"
3691: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
3692: stepName = "profile3.Relations2d.AddFix"
3693: profile3.Relations2d.AddFix(line4)
3694: stepName = "profile3.Relations2d.AddFix"
3695: profile3.Relations2d.AddFix(line6)
3696: stepName = "profile3.Dimensions.Constraint"
3697: profile3.Dimensions.Constraint = False
3698: stepName = "profile3.Dimensions.AddLength"
3699: dimension8 = profile3.Dimensions.AddLength(line4)
3700: stepName = "profile3.Dimensions.AddLength"
3701: dimension9 = profile3.Dimensions.AddLength(line5)
3702: stepName = "profile3.End"
3703: validation10 = profile3.[End](12)
3704: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
3705: stepName = "profile3.Visible"
3706: profile3.Visible = False
3707: stepName = "helpers.BodyVolume"
3708: volume11 = BodyVolume(doc)
3709: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
3710: array16 = TypedArray("Profile", New Object() {profile3})
3711: model = doc.Models.AddFiniteExtrudedProtrusion(1, array16, PlaneSide(plane1, 2, 2), 0.01)
3712: stepName = "helpers.CheckFeature"
3713: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
3714: stepName = "model.ExtrudedProtrusions.Item"
3715: feature12 = model.ExtrudedProtrusions.Item(1)
3716: stepName = "helpers.EdgeAt"
3717: edge13 = EdgeAt(model, 0.01, 0.015, 0.005, 2)
3718: stepName = "helpers.VertexAt"
3719: vertex14 = VertexAt(edge13, 0.01, 0.015, 0.0)
3720: stepName = "helpers.VertexAt"
3721: vertex15 = VertexAt(edge13, 0.01, 0.015, 0.01)
3722: stepName = "helpers.BodyVolume"
3723: volume17 = BodyVolume(doc)
3724: stepName = "model.Rounds.AddVariable"
3725: array17 = TypedArray("Edge", New Object() {edge13})
3726: array18 = TypedArray("Vertex", New Object() {vertex14, vertex15})
3727: array19 = TypedArray("Double", New Object() {0.001, 0.003})
3728: round16 = model.Rounds.AddVariable(1, array17, 2, array18, array19)
3729: stepName = "helpers.CheckFeature"
3730: CheckFeature(doc, round16, volume17, "change", "model.Rounds.AddVariable", False)
            Case "P04e"
3732: stepName = "helpers.BasePlane"
3733: plane1 = BasePlane(doc, "XY")
3734: stepName = "doc.ProfileSets.Add"
3735: ps2 = doc.ProfileSets.Add()
3736: stepName = "ps2.Profiles.Add"
3737: profile3 = ps2.Profiles.Add(plane1)
3738: stepName = "profile3.Lines2d.AddBy2Points"
3739: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
3740: stepName = "profile3.Lines2d.AddBy2Points"
3741: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
3742: stepName = "profile3.Lines2d.AddBy2Points"
3743: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
3744: stepName = "profile3.Lines2d.AddBy2Points"
3745: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
3746: stepName = "profile3.Relations2d.AddKeypoint"
3747: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
3748: stepName = "profile3.Relations2d.AddKeypoint"
3749: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
3750: stepName = "profile3.Relations2d.AddKeypoint"
3751: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
3752: stepName = "profile3.Relations2d.AddKeypoint"
3753: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
3754: stepName = "profile3.Relations2d.AddFix"
3755: profile3.Relations2d.AddFix(line4)
3756: stepName = "profile3.Relations2d.AddFix"
3757: profile3.Relations2d.AddFix(line6)
3758: stepName = "profile3.Dimensions.Constraint"
3759: profile3.Dimensions.Constraint = False
3760: stepName = "profile3.Dimensions.AddLength"
3761: dimension8 = profile3.Dimensions.AddLength(line4)
3762: stepName = "profile3.Dimensions.AddLength"
3763: dimension9 = profile3.Dimensions.AddLength(line5)
3764: stepName = "profile3.End"
3765: validation10 = profile3.[End](12)
3766: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
3767: stepName = "profile3.Visible"
3768: profile3.Visible = False
3769: stepName = "helpers.BodyVolume"
3770: volume11 = BodyVolume(doc)
3771: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
3772: array20 = TypedArray("Profile", New Object() {profile3})
3773: model = doc.Models.AddFiniteExtrudedProtrusion(1, array20, PlaneSide(plane1, 2, 2), 0.01)
3774: stepName = "helpers.CheckFeature"
3775: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
3776: stepName = "model.ExtrudedProtrusions.Item"
3777: feature12 = model.ExtrudedProtrusions.Item(1)
3778: stepName = "helpers.EdgeAt"
3779: edge13 = EdgeAt(model, 0.01, 0.015, 0.005, 2)
3780: stepName = "helpers.VertexAt"
3781: vertex14 = VertexAt(edge13, 0.01, 0.015, 0.0)
3782: stepName = "helpers.VertexAt"
3783: vertex15 = VertexAt(edge13, 0.01, 0.015, 0.01)
3784: stepName = "helpers.BodyVolume"
3785: volume17 = BodyVolume(doc)
3786: stepName = "model.Rounds.AddVariable"
3787: array21 = TypedArray("Edge", New Object() {edge13})
3788: array22 = TypedArray("Vertex", New Object() {vertex14, vertex15})
3789: array23 = TypedArray("Double", New Object() {0.003, 0.001})
3790: round16 = model.Rounds.AddVariable(1, array21, 2, array22, array23)
3791: stepName = "helpers.CheckFeature"
3792: CheckFeature(doc, round16, volume17, "change", "model.Rounds.AddVariable", False)
            Case "P05a"
3794: stepName = "helpers.BasePlane"
3795: plane1 = BasePlane(doc, "XY")
3796: stepName = "doc.ProfileSets.Add"
3797: ps2 = doc.ProfileSets.Add()
3798: stepName = "ps2.Profiles.Add"
3799: profile3 = ps2.Profiles.Add(plane1)
3800: stepName = "profile3.Lines2d.AddBy2Points"
3801: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
3802: stepName = "profile3.Lines2d.AddBy2Points"
3803: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
3804: stepName = "profile3.Lines2d.AddBy2Points"
3805: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
3806: stepName = "profile3.Lines2d.AddBy2Points"
3807: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
3808: stepName = "profile3.Relations2d.AddKeypoint"
3809: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
3810: stepName = "profile3.Relations2d.AddKeypoint"
3811: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
3812: stepName = "profile3.Relations2d.AddKeypoint"
3813: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
3814: stepName = "profile3.Relations2d.AddKeypoint"
3815: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
3816: stepName = "profile3.Relations2d.AddFix"
3817: profile3.Relations2d.AddFix(line4)
3818: stepName = "profile3.Relations2d.AddFix"
3819: profile3.Relations2d.AddFix(line6)
3820: stepName = "profile3.Dimensions.Constraint"
3821: profile3.Dimensions.Constraint = False
3822: stepName = "profile3.Dimensions.AddLength"
3823: dimension8 = profile3.Dimensions.AddLength(line4)
3824: stepName = "profile3.Dimensions.AddLength"
3825: dimension9 = profile3.Dimensions.AddLength(line5)
3826: stepName = "profile3.End"
3827: validation10 = profile3.[End](12)
3828: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
3829: stepName = "profile3.Visible"
3830: profile3.Visible = False
3831: stepName = "helpers.BodyVolume"
3832: volume11 = BodyVolume(doc)
3833: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
3834: array24 = TypedArray("Profile", New Object() {profile3})
3835: model = doc.Models.AddFiniteExtrudedProtrusion(1, array24, PlaneSide(plane1, 2, 2), 0.01)
3836: stepName = "helpers.CheckFeature"
3837: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
3838: stepName = "model.ExtrudedProtrusions.Item"
3839: feature12 = model.ExtrudedProtrusions.Item(1)
3840: stepName = "helpers.EdgeAt"
3841: edge13 = EdgeAt(model, 0.0, 0.015, 0.01, 0)
3842: stepName = "helpers.BodyVolume"
3843: volume15 = BodyVolume(doc)
3844: stepName = "model.Chamfers.AddEqualSetback"
3845: array25 = TypedArray("Edge", New Object() {edge13})
3846: chamfer14 = model.Chamfers.AddEqualSetback(1, array25, 0.001)
3847: stepName = "helpers.CheckFeature"
3848: CheckFeature(doc, chamfer14, volume15, "change", "model.Chamfers.AddEqualSetback", False)
            Case "P05b"
3850: stepName = "helpers.BasePlane"
3851: plane1 = BasePlane(doc, "XY")
3852: stepName = "doc.ProfileSets.Add"
3853: ps2 = doc.ProfileSets.Add()
3854: stepName = "ps2.Profiles.Add"
3855: profile3 = ps2.Profiles.Add(plane1)
3856: stepName = "profile3.Lines2d.AddBy2Points"
3857: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
3858: stepName = "profile3.Lines2d.AddBy2Points"
3859: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
3860: stepName = "profile3.Lines2d.AddBy2Points"
3861: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
3862: stepName = "profile3.Lines2d.AddBy2Points"
3863: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
3864: stepName = "profile3.Relations2d.AddKeypoint"
3865: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
3866: stepName = "profile3.Relations2d.AddKeypoint"
3867: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
3868: stepName = "profile3.Relations2d.AddKeypoint"
3869: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
3870: stepName = "profile3.Relations2d.AddKeypoint"
3871: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
3872: stepName = "profile3.Relations2d.AddFix"
3873: profile3.Relations2d.AddFix(line4)
3874: stepName = "profile3.Relations2d.AddFix"
3875: profile3.Relations2d.AddFix(line6)
3876: stepName = "profile3.Dimensions.Constraint"
3877: profile3.Dimensions.Constraint = False
3878: stepName = "profile3.Dimensions.AddLength"
3879: dimension8 = profile3.Dimensions.AddLength(line4)
3880: stepName = "profile3.Dimensions.AddLength"
3881: dimension9 = profile3.Dimensions.AddLength(line5)
3882: stepName = "profile3.End"
3883: validation10 = profile3.[End](12)
3884: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
3885: stepName = "profile3.Visible"
3886: profile3.Visible = False
3887: stepName = "helpers.BodyVolume"
3888: volume11 = BodyVolume(doc)
3889: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
3890: array26 = TypedArray("Profile", New Object() {profile3})
3891: model = doc.Models.AddFiniteExtrudedProtrusion(1, array26, PlaneSide(plane1, 2, 2), 0.01)
3892: stepName = "helpers.CheckFeature"
3893: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
3894: stepName = "model.ExtrudedProtrusions.Item"
3895: feature12 = model.ExtrudedProtrusions.Item(1)
3896: stepName = "helpers.EdgeAt"
3897: edge13 = EdgeAt(model, 0.0, 0.015, 0.01, 0)
3898: stepName = "helpers.BodyVolume"
3899: volume15 = BodyVolume(doc)
3900: stepName = "model.Chamfers.AddEqualSetback"
3901: array27 = TypedArray("Edge", New Object() {edge13})
3902: chamfer14 = model.Chamfers.AddEqualSetback(1, array27, 0.0015)
3903: stepName = "helpers.CheckFeature"
3904: CheckFeature(doc, chamfer14, volume15, "change", "model.Chamfers.AddEqualSetback", False)
            Case "P05c"
3906: stepName = "helpers.BasePlane"
3907: plane1 = BasePlane(doc, "XY")
3908: stepName = "doc.ProfileSets.Add"
3909: ps2 = doc.ProfileSets.Add()
3910: stepName = "ps2.Profiles.Add"
3911: profile3 = ps2.Profiles.Add(plane1)
3912: stepName = "profile3.Lines2d.AddBy2Points"
3913: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
3914: stepName = "profile3.Lines2d.AddBy2Points"
3915: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
3916: stepName = "profile3.Lines2d.AddBy2Points"
3917: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
3918: stepName = "profile3.Lines2d.AddBy2Points"
3919: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
3920: stepName = "profile3.Relations2d.AddKeypoint"
3921: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
3922: stepName = "profile3.Relations2d.AddKeypoint"
3923: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
3924: stepName = "profile3.Relations2d.AddKeypoint"
3925: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
3926: stepName = "profile3.Relations2d.AddKeypoint"
3927: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
3928: stepName = "profile3.Relations2d.AddFix"
3929: profile3.Relations2d.AddFix(line4)
3930: stepName = "profile3.Relations2d.AddFix"
3931: profile3.Relations2d.AddFix(line6)
3932: stepName = "profile3.Dimensions.Constraint"
3933: profile3.Dimensions.Constraint = False
3934: stepName = "profile3.Dimensions.AddLength"
3935: dimension8 = profile3.Dimensions.AddLength(line4)
3936: stepName = "profile3.Dimensions.AddLength"
3937: dimension9 = profile3.Dimensions.AddLength(line5)
3938: stepName = "profile3.End"
3939: validation10 = profile3.[End](12)
3940: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
3941: stepName = "profile3.Visible"
3942: profile3.Visible = False
3943: stepName = "helpers.BodyVolume"
3944: volume11 = BodyVolume(doc)
3945: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
3946: array28 = TypedArray("Profile", New Object() {profile3})
3947: model = doc.Models.AddFiniteExtrudedProtrusion(1, array28, PlaneSide(plane1, 2, 2), 0.01)
3948: stepName = "helpers.CheckFeature"
3949: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
3950: stepName = "model.ExtrudedProtrusions.Item"
3951: feature12 = model.ExtrudedProtrusions.Item(1)
3952: stepName = "helpers.EdgeAt"
3953: edge13 = EdgeAt(model, 0.0, 0.015, 0.01, 0)
3954: stepName = "helpers.ChamferFace"
3955: face14 = ChamferFace(model, edge13, False)
3956: stepName = "helpers.BodyVolume"
3957: volume16 = BodyVolume(doc)
3958: stepName = "model.Chamfers.AddUnequalSetback"
3959: array29 = TypedArray("Edge", New Object() {edge13})
3960: chamfer15 = model.Chamfers.AddUnequalSetback(face14, 1, array29, 0.001, 0.002)
3961: stepName = "helpers.CheckFeature"
3962: CheckFeature(doc, chamfer15, volume16, "change", "model.Chamfers.AddUnequalSetback", False)
            Case "P05d"
3964: stepName = "helpers.BasePlane"
3965: plane1 = BasePlane(doc, "XY")
3966: stepName = "doc.ProfileSets.Add"
3967: ps2 = doc.ProfileSets.Add()
3968: stepName = "ps2.Profiles.Add"
3969: profile3 = ps2.Profiles.Add(plane1)
3970: stepName = "profile3.Lines2d.AddBy2Points"
3971: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
3972: stepName = "profile3.Lines2d.AddBy2Points"
3973: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
3974: stepName = "profile3.Lines2d.AddBy2Points"
3975: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
3976: stepName = "profile3.Lines2d.AddBy2Points"
3977: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
3978: stepName = "profile3.Relations2d.AddKeypoint"
3979: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
3980: stepName = "profile3.Relations2d.AddKeypoint"
3981: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
3982: stepName = "profile3.Relations2d.AddKeypoint"
3983: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
3984: stepName = "profile3.Relations2d.AddKeypoint"
3985: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
3986: stepName = "profile3.Relations2d.AddFix"
3987: profile3.Relations2d.AddFix(line4)
3988: stepName = "profile3.Relations2d.AddFix"
3989: profile3.Relations2d.AddFix(line6)
3990: stepName = "profile3.Dimensions.Constraint"
3991: profile3.Dimensions.Constraint = False
3992: stepName = "profile3.Dimensions.AddLength"
3993: dimension8 = profile3.Dimensions.AddLength(line4)
3994: stepName = "profile3.Dimensions.AddLength"
3995: dimension9 = profile3.Dimensions.AddLength(line5)
3996: stepName = "profile3.End"
3997: validation10 = profile3.[End](12)
3998: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
3999: stepName = "profile3.Visible"
4000: profile3.Visible = False
4001: stepName = "helpers.BodyVolume"
4002: volume11 = BodyVolume(doc)
4003: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
4004: array30 = TypedArray("Profile", New Object() {profile3})
4005: model = doc.Models.AddFiniteExtrudedProtrusion(1, array30, PlaneSide(plane1, 2, 2), 0.01)
4006: stepName = "helpers.CheckFeature"
4007: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
4008: stepName = "model.ExtrudedProtrusions.Item"
4009: feature12 = model.ExtrudedProtrusions.Item(1)
4010: stepName = "helpers.EdgeAt"
4011: edge13 = EdgeAt(model, 0.0, 0.015, 0.01, 0)
4012: stepName = "helpers.ChamferFace"
4013: face14 = ChamferFace(model, edge13, True)
4014: stepName = "helpers.BodyVolume"
4015: volume16 = BodyVolume(doc)
4016: stepName = "model.Chamfers.AddUnequalSetback"
4017: array31 = TypedArray("Edge", New Object() {edge13})
4018: chamfer15 = model.Chamfers.AddUnequalSetback(face14, 1, array31, 0.001, 0.002)
4019: stepName = "helpers.CheckFeature"
4020: CheckFeature(doc, chamfer15, volume16, "change", "model.Chamfers.AddUnequalSetback", False)
            Case "P05e"
4022: stepName = "helpers.BasePlane"
4023: plane1 = BasePlane(doc, "XY")
4024: stepName = "doc.ProfileSets.Add"
4025: ps2 = doc.ProfileSets.Add()
4026: stepName = "ps2.Profiles.Add"
4027: profile3 = ps2.Profiles.Add(plane1)
4028: stepName = "profile3.Lines2d.AddBy2Points"
4029: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
4030: stepName = "profile3.Lines2d.AddBy2Points"
4031: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
4032: stepName = "profile3.Lines2d.AddBy2Points"
4033: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
4034: stepName = "profile3.Lines2d.AddBy2Points"
4035: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
4036: stepName = "profile3.Relations2d.AddKeypoint"
4037: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
4038: stepName = "profile3.Relations2d.AddKeypoint"
4039: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
4040: stepName = "profile3.Relations2d.AddKeypoint"
4041: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
4042: stepName = "profile3.Relations2d.AddKeypoint"
4043: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
4044: stepName = "profile3.Relations2d.AddFix"
4045: profile3.Relations2d.AddFix(line4)
4046: stepName = "profile3.Relations2d.AddFix"
4047: profile3.Relations2d.AddFix(line6)
4048: stepName = "profile3.Dimensions.Constraint"
4049: profile3.Dimensions.Constraint = False
4050: stepName = "profile3.Dimensions.AddLength"
4051: dimension8 = profile3.Dimensions.AddLength(line4)
4052: stepName = "profile3.Dimensions.AddLength"
4053: dimension9 = profile3.Dimensions.AddLength(line5)
4054: stepName = "profile3.End"
4055: validation10 = profile3.[End](12)
4056: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
4057: stepName = "profile3.Visible"
4058: profile3.Visible = False
4059: stepName = "helpers.BodyVolume"
4060: volume11 = BodyVolume(doc)
4061: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
4062: array32 = TypedArray("Profile", New Object() {profile3})
4063: model = doc.Models.AddFiniteExtrudedProtrusion(1, array32, PlaneSide(plane1, 2, 2), 0.01)
4064: stepName = "helpers.CheckFeature"
4065: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
4066: stepName = "model.ExtrudedProtrusions.Item"
4067: feature12 = model.ExtrudedProtrusions.Item(1)
4068: stepName = "helpers.EdgeAt"
4069: edge13 = EdgeAt(model, 0.0, 0.015, 0.01, 0)
4070: stepName = "helpers.FaceAt"
4071: face14 = FaceAt(model, 0.0, 0.0, 0.01, 0, 0, 1)
4072: stepName = "helpers.BodyVolume"
4073: volume16 = BodyVolume(doc)
4074: stepName = "model.Chamfers.AddSetbackAngle"
4075: array33 = TypedArray("Edge", New Object() {edge13})
4076: chamfer15 = model.Chamfers.AddSetbackAngle(face14, 1, array33, 0.002, 0.5235987755982988)
4077: stepName = "helpers.CheckFeature"
4078: CheckFeature(doc, chamfer15, volume16, "change", "model.Chamfers.AddSetbackAngle", False)
            Case "P05f"
4080: stepName = "helpers.BasePlane"
4081: plane1 = BasePlane(doc, "XY")
4082: stepName = "doc.ProfileSets.Add"
4083: ps2 = doc.ProfileSets.Add()
4084: stepName = "ps2.Profiles.Add"
4085: profile3 = ps2.Profiles.Add(plane1)
4086: stepName = "profile3.Lines2d.AddBy2Points"
4087: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
4088: stepName = "profile3.Lines2d.AddBy2Points"
4089: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
4090: stepName = "profile3.Lines2d.AddBy2Points"
4091: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
4092: stepName = "profile3.Lines2d.AddBy2Points"
4093: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
4094: stepName = "profile3.Relations2d.AddKeypoint"
4095: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
4096: stepName = "profile3.Relations2d.AddKeypoint"
4097: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
4098: stepName = "profile3.Relations2d.AddKeypoint"
4099: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
4100: stepName = "profile3.Relations2d.AddKeypoint"
4101: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
4102: stepName = "profile3.Relations2d.AddFix"
4103: profile3.Relations2d.AddFix(line4)
4104: stepName = "profile3.Relations2d.AddFix"
4105: profile3.Relations2d.AddFix(line6)
4106: stepName = "profile3.Dimensions.Constraint"
4107: profile3.Dimensions.Constraint = False
4108: stepName = "profile3.Dimensions.AddLength"
4109: dimension8 = profile3.Dimensions.AddLength(line4)
4110: stepName = "profile3.Dimensions.AddLength"
4111: dimension9 = profile3.Dimensions.AddLength(line5)
4112: stepName = "profile3.End"
4113: validation10 = profile3.[End](12)
4114: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
4115: stepName = "profile3.Visible"
4116: profile3.Visible = False
4117: stepName = "helpers.BodyVolume"
4118: volume11 = BodyVolume(doc)
4119: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
4120: array34 = TypedArray("Profile", New Object() {profile3})
4121: model = doc.Models.AddFiniteExtrudedProtrusion(1, array34, PlaneSide(plane1, 2, 2), 0.01)
4122: stepName = "helpers.CheckFeature"
4123: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
4124: stepName = "model.ExtrudedProtrusions.Item"
4125: feature12 = model.ExtrudedProtrusions.Item(1)
4126: stepName = "helpers.EdgeAt"
4127: edge13 = EdgeAt(model, 0.0, 0.015, 0.01, 0)
4128: stepName = "helpers.FaceAt"
4129: face14 = FaceAt(model, 0.0, 0.0, 0.01, 0, 0, 1)
4130: stepName = "helpers.OtherFace"
4131: face15 = OtherFace(model, edge13, face14)
4132: stepName = "helpers.BodyVolume"
4133: volume17 = BodyVolume(doc)
4134: stepName = "model.Chamfers.AddSetbackAngle"
4135: array35 = TypedArray("Edge", New Object() {edge13})
4136: chamfer16 = model.Chamfers.AddSetbackAngle(face15, 1, array35, 0.002, 0.5235987755982988)
4137: stepName = "helpers.CheckFeature"
4138: CheckFeature(doc, chamfer16, volume17, "change", "model.Chamfers.AddSetbackAngle", False)
            Case "P06a"
4140: stepName = "helpers.BasePlane"
4141: plane1 = BasePlane(doc, "XY")
4142: stepName = "doc.ProfileSets.Add"
4143: ps2 = doc.ProfileSets.Add()
4144: stepName = "ps2.Profiles.Add"
4145: profile3 = ps2.Profiles.Add(plane1)
4146: stepName = "profile3.Lines2d.AddBy2Points"
4147: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
4148: stepName = "profile3.Lines2d.AddBy2Points"
4149: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
4150: stepName = "profile3.Lines2d.AddBy2Points"
4151: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
4152: stepName = "profile3.Lines2d.AddBy2Points"
4153: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
4154: stepName = "profile3.Relations2d.AddKeypoint"
4155: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
4156: stepName = "profile3.Relations2d.AddKeypoint"
4157: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
4158: stepName = "profile3.Relations2d.AddKeypoint"
4159: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
4160: stepName = "profile3.Relations2d.AddKeypoint"
4161: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
4162: stepName = "profile3.Relations2d.AddFix"
4163: profile3.Relations2d.AddFix(line4)
4164: stepName = "profile3.Relations2d.AddFix"
4165: profile3.Relations2d.AddFix(line6)
4166: stepName = "profile3.Dimensions.Constraint"
4167: profile3.Dimensions.Constraint = False
4168: stepName = "profile3.Dimensions.AddLength"
4169: dimension8 = profile3.Dimensions.AddLength(line4)
4170: stepName = "profile3.Dimensions.AddLength"
4171: dimension9 = profile3.Dimensions.AddLength(line5)
4172: stepName = "profile3.End"
4173: validation10 = profile3.[End](12)
4174: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
4175: stepName = "profile3.Visible"
4176: profile3.Visible = False
4177: stepName = "helpers.BodyVolume"
4178: volume11 = BodyVolume(doc)
4179: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
4180: array36 = TypedArray("Profile", New Object() {profile3})
4181: model = doc.Models.AddFiniteExtrudedProtrusion(1, array36, PlaneSide(plane1, 2, 2), 0.01)
4182: stepName = "helpers.CheckFeature"
4183: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
4184: stepName = "model.ExtrudedProtrusions.Item"
4185: feature12 = model.ExtrudedProtrusions.Item(1)
4186: stepName = "helpers.FaceAt"
4187: face14 = FaceAt(model, 0.0, 0.0, 0.01, 0, 0, 1)
4188: stepName = "helpers.BodyVolume"
4189: volume15 = BodyVolume(doc)
4190: stepName = "model.Thinwalls.Add"
4191: array37 = TypedArray("Face", New Object() {face14})
4192: thinwall13 = model.Thinwalls.Add(ApiConstant("FeaturePropertyConstants", "igInside"), 0.0015, array37)
4193: stepName = "helpers.CheckFeature"
4194: CheckFeature(doc, thinwall13, volume15, "change", "model.Thinwalls.Add", False)
            Case "P06b"
4196: stepName = "helpers.BasePlane"
4197: plane1 = BasePlane(doc, "XY")
4198: stepName = "doc.ProfileSets.Add"
4199: ps2 = doc.ProfileSets.Add()
4200: stepName = "ps2.Profiles.Add"
4201: profile3 = ps2.Profiles.Add(plane1)
4202: stepName = "profile3.Lines2d.AddBy2Points"
4203: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
4204: stepName = "profile3.Lines2d.AddBy2Points"
4205: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
4206: stepName = "profile3.Lines2d.AddBy2Points"
4207: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
4208: stepName = "profile3.Lines2d.AddBy2Points"
4209: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
4210: stepName = "profile3.Relations2d.AddKeypoint"
4211: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
4212: stepName = "profile3.Relations2d.AddKeypoint"
4213: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
4214: stepName = "profile3.Relations2d.AddKeypoint"
4215: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
4216: stepName = "profile3.Relations2d.AddKeypoint"
4217: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
4218: stepName = "profile3.Relations2d.AddFix"
4219: profile3.Relations2d.AddFix(line4)
4220: stepName = "profile3.Relations2d.AddFix"
4221: profile3.Relations2d.AddFix(line6)
4222: stepName = "profile3.Dimensions.Constraint"
4223: profile3.Dimensions.Constraint = False
4224: stepName = "profile3.Dimensions.AddLength"
4225: dimension8 = profile3.Dimensions.AddLength(line4)
4226: stepName = "profile3.Dimensions.AddLength"
4227: dimension9 = profile3.Dimensions.AddLength(line5)
4228: stepName = "profile3.End"
4229: validation10 = profile3.[End](12)
4230: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
4231: stepName = "profile3.Visible"
4232: profile3.Visible = False
4233: stepName = "helpers.BodyVolume"
4234: volume11 = BodyVolume(doc)
4235: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
4236: array38 = TypedArray("Profile", New Object() {profile3})
4237: model = doc.Models.AddFiniteExtrudedProtrusion(1, array38, PlaneSide(plane1, 2, 2), 0.01)
4238: stepName = "helpers.CheckFeature"
4239: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
4240: stepName = "model.ExtrudedProtrusions.Item"
4241: feature12 = model.ExtrudedProtrusions.Item(1)
4242: stepName = "helpers.FaceAt"
4243: face14 = FaceAt(model, 0.0, 0.0, 0.01, 0, 0, 1)
4244: stepName = "helpers.BodyVolume"
4245: volume15 = BodyVolume(doc)
4246: stepName = "model.Thinwalls.Add"
4247: array39 = TypedArray("Face", New Object() {face14})
4248: thinwall13 = model.Thinwalls.Add(ApiConstant("FeaturePropertyConstants", "igInside"), 0.002, array39)
4249: stepName = "helpers.CheckFeature"
4250: CheckFeature(doc, thinwall13, volume15, "change", "model.Thinwalls.Add", False)
            Case "P07a"
4252: stepName = "helpers.BasePlane"
4253: plane1 = BasePlane(doc, "XY")
4254: stepName = "doc.ProfileSets.Add"
4255: ps2 = doc.ProfileSets.Add()
4256: stepName = "ps2.Profiles.Add"
4257: profile3 = ps2.Profiles.Add(plane1)
4258: stepName = "profile3.Lines2d.AddBy2Points"
4259: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.06, 0.0, 0.0, 0), Coordinate(profile3, 0.06, 0.0, 0.0, 1))
4260: stepName = "profile3.Lines2d.AddBy2Points"
4261: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.06, 0.0, 0.0, 0), Coordinate(profile3, 0.06, 0.0, 0.0, 1), Coordinate(profile3, 0.06, 0.04, 0.0, 0), Coordinate(profile3, 0.06, 0.04, 0.0, 1))
4262: stepName = "profile3.Lines2d.AddBy2Points"
4263: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.06, 0.04, 0.0, 0), Coordinate(profile3, 0.06, 0.04, 0.0, 1), Coordinate(profile3, 0.0, 0.04, 0.0, 0), Coordinate(profile3, 0.0, 0.04, 0.0, 1))
4264: stepName = "profile3.Lines2d.AddBy2Points"
4265: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.04, 0.0, 0), Coordinate(profile3, 0.0, 0.04, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
4266: stepName = "profile3.Relations2d.AddKeypoint"
4267: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
4268: stepName = "profile3.Relations2d.AddKeypoint"
4269: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
4270: stepName = "profile3.Relations2d.AddKeypoint"
4271: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
4272: stepName = "profile3.Relations2d.AddKeypoint"
4273: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
4274: stepName = "profile3.Relations2d.AddFix"
4275: profile3.Relations2d.AddFix(line4)
4276: stepName = "profile3.Relations2d.AddFix"
4277: profile3.Relations2d.AddFix(line6)
4278: stepName = "profile3.Dimensions.Constraint"
4279: profile3.Dimensions.Constraint = False
4280: stepName = "profile3.Dimensions.AddLength"
4281: dimension8 = profile3.Dimensions.AddLength(line4)
4282: stepName = "profile3.Dimensions.AddLength"
4283: dimension9 = profile3.Dimensions.AddLength(line5)
4284: stepName = "profile3.End"
4285: validation10 = profile3.[End](12)
4286: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
4287: stepName = "profile3.Visible"
4288: profile3.Visible = False
4289: stepName = "helpers.BodyVolume"
4290: volume11 = BodyVolume(doc)
4291: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
4292: array40 = TypedArray("Profile", New Object() {profile3})
4293: model = doc.Models.AddFiniteExtrudedProtrusion(1, array40, PlaneSide(plane1, 2, 2), 0.005)
4294: stepName = "helpers.CheckFeature"
4295: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
4296: stepName = "model.ExtrudedProtrusions.Item"
4297: feature12 = model.ExtrudedProtrusions.Item(1)
4298: stepName = "helpers.FaceAt"
4299: face13 = FaceAt(model, 0.005, 0.005, 0.005, 0, 0, 1)
4300: stepName = "doc.RefPlanes.AddParallelByDistance"
4301: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
4302: stepName = "doc.ProfileSets.Add"
4303: ps15 = doc.ProfileSets.Add()
4304: stepName = "ps15.Profiles.Add"
4305: profile16 = ps15.Profiles.Add(plane14)
4306: stepName = "profile16.Holes2d.Add"
4307: point17 = profile16.Holes2d.Add(Coordinate(profile16, 0.005, 0.005, 0.005, 0), Coordinate(profile16, 0.005, 0.005, 0.005, 1))
4308: stepName = "profile16.End"
4309: validation18 = profile16.[End](1)
4310: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
4311: stepName = "profile16.Visible"
4312: profile16.Visible = False
4313: stepName = "doc.HoleDataCollection.Add"
4314: holedata19 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.004, 0.0, 0.0, 0.0, 0.0, 0)
4315: stepName = "helpers.BodyVolume"
4316: volume21 = BodyVolume(doc)
4317: stepName = "model.Holes.AddThroughAll"
4318: hole20 = model.Holes.AddThroughAll(profile16, 1, holedata19)
4319: stepName = "helpers.CheckFeature"
4320: CheckFeature(doc, hole20, volume21, "change", "model.Holes.AddThroughAll", False)
4321: stepName = "helpers.BasePlane"
4322: plane22 = BasePlane(doc, "XY")
4323: stepName = "helpers.BodyVolume"
4324: volume24 = BodyVolume(doc)
4325: stepName = "model.Patterns.AddByRectangular"
4326: array41 = TypedArray("Hole", New Object() {hole20})
4327: pattern23 = model.Patterns.AddByRectangular(1, array41, plane22, 3, 2, 0.01, 0.01, 0, ApiConstant("PatternOffsetTypeConstants", "sePatternFixedOffset"), 0)
4328: stepName = "helpers.CheckFeature"
4329: CheckFeature(doc, pattern23, volume24, "change", "model.Patterns.AddByRectangular", False)
            Case "P07b"
4331: stepName = "helpers.BasePlane"
4332: plane1 = BasePlane(doc, "XY")
4333: stepName = "doc.ProfileSets.Add"
4334: ps2 = doc.ProfileSets.Add()
4335: stepName = "ps2.Profiles.Add"
4336: profile3 = ps2.Profiles.Add(plane1)
4337: stepName = "profile3.Lines2d.AddBy2Points"
4338: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.06, 0.0, 0.0, 0), Coordinate(profile3, 0.06, 0.0, 0.0, 1))
4339: stepName = "profile3.Lines2d.AddBy2Points"
4340: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.06, 0.0, 0.0, 0), Coordinate(profile3, 0.06, 0.0, 0.0, 1), Coordinate(profile3, 0.06, 0.04, 0.0, 0), Coordinate(profile3, 0.06, 0.04, 0.0, 1))
4341: stepName = "profile3.Lines2d.AddBy2Points"
4342: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.06, 0.04, 0.0, 0), Coordinate(profile3, 0.06, 0.04, 0.0, 1), Coordinate(profile3, 0.0, 0.04, 0.0, 0), Coordinate(profile3, 0.0, 0.04, 0.0, 1))
4343: stepName = "profile3.Lines2d.AddBy2Points"
4344: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.04, 0.0, 0), Coordinate(profile3, 0.0, 0.04, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
4345: stepName = "profile3.Relations2d.AddKeypoint"
4346: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
4347: stepName = "profile3.Relations2d.AddKeypoint"
4348: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
4349: stepName = "profile3.Relations2d.AddKeypoint"
4350: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
4351: stepName = "profile3.Relations2d.AddKeypoint"
4352: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
4353: stepName = "profile3.Relations2d.AddFix"
4354: profile3.Relations2d.AddFix(line4)
4355: stepName = "profile3.Relations2d.AddFix"
4356: profile3.Relations2d.AddFix(line6)
4357: stepName = "profile3.Dimensions.Constraint"
4358: profile3.Dimensions.Constraint = False
4359: stepName = "profile3.Dimensions.AddLength"
4360: dimension8 = profile3.Dimensions.AddLength(line4)
4361: stepName = "profile3.Dimensions.AddLength"
4362: dimension9 = profile3.Dimensions.AddLength(line5)
4363: stepName = "profile3.End"
4364: validation10 = profile3.[End](12)
4365: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
4366: stepName = "profile3.Visible"
4367: profile3.Visible = False
4368: stepName = "helpers.BodyVolume"
4369: volume11 = BodyVolume(doc)
4370: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
4371: array42 = TypedArray("Profile", New Object() {profile3})
4372: model = doc.Models.AddFiniteExtrudedProtrusion(1, array42, PlaneSide(plane1, 2, 2), 0.005)
4373: stepName = "helpers.CheckFeature"
4374: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
4375: stepName = "model.ExtrudedProtrusions.Item"
4376: feature12 = model.ExtrudedProtrusions.Item(1)
4377: stepName = "helpers.FaceAt"
4378: face13 = FaceAt(model, 0.005, 0.005, 0.005, 0, 0, 1)
4379: stepName = "doc.RefPlanes.AddParallelByDistance"
4380: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
4381: stepName = "doc.ProfileSets.Add"
4382: ps15 = doc.ProfileSets.Add()
4383: stepName = "ps15.Profiles.Add"
4384: profile16 = ps15.Profiles.Add(plane14)
4385: stepName = "profile16.Holes2d.Add"
4386: point17 = profile16.Holes2d.Add(Coordinate(profile16, 0.005, 0.005, 0.005, 0), Coordinate(profile16, 0.005, 0.005, 0.005, 1))
4387: stepName = "profile16.End"
4388: validation18 = profile16.[End](1)
4389: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
4390: stepName = "profile16.Visible"
4391: profile16.Visible = False
4392: stepName = "doc.HoleDataCollection.Add"
4393: holedata19 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.004, 0.0, 0.0, 0.0, 0.0, 0)
4394: stepName = "helpers.BodyVolume"
4395: volume21 = BodyVolume(doc)
4396: stepName = "model.Holes.AddThroughAll"
4397: hole20 = model.Holes.AddThroughAll(profile16, 1, holedata19)
4398: stepName = "helpers.CheckFeature"
4399: CheckFeature(doc, hole20, volume21, "change", "model.Holes.AddThroughAll", False)
4400: stepName = "helpers.BasePlane"
4401: plane22 = BasePlane(doc, "XY")
4402: stepName = "helpers.BodyVolume"
4403: volume24 = BodyVolume(doc)
4404: stepName = "model.Patterns.AddByRectangular"
4405: array43 = TypedArray("Hole", New Object() {hole20})
4406: pattern23 = model.Patterns.AddByRectangular(1, array43, plane22, 4, 2, 0.01, 0.01, 0, ApiConstant("PatternOffsetTypeConstants", "sePatternFixedOffset"), 0)
4407: stepName = "helpers.CheckFeature"
4408: CheckFeature(doc, pattern23, volume24, "change", "model.Patterns.AddByRectangular", False)
            Case "P08a"
4410: stepName = "helpers.BasePlane"
4411: plane1 = BasePlane(doc, "XY")
4412: stepName = "doc.ProfileSets.Add"
4413: ps2 = doc.ProfileSets.Add()
4414: stepName = "ps2.Profiles.Add"
4415: profile3 = ps2.Profiles.Add(plane1)
4416: stepName = "profile3.Circles2d.AddByCenterRadius"
4417: circle4 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), 0.03)
4418: stepName = "profile3.Relations2d.AddFix"
4419: profile3.Relations2d.AddFix(circle4)
4420: stepName = "profile3.Dimensions.Constraint"
4421: profile3.Dimensions.Constraint = False
4422: stepName = "profile3.Dimensions.AddCircularDiameter"
4423: dimension5 = profile3.Dimensions.AddCircularDiameter(circle4)
4424: stepName = "profile3.End"
4425: validation6 = profile3.[End](12)
4426: If CInt(validation6) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation6))
4427: stepName = "profile3.Visible"
4428: profile3.Visible = False
4429: stepName = "helpers.BodyVolume"
4430: volume7 = BodyVolume(doc)
4431: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
4432: array44 = TypedArray("Profile", New Object() {profile3})
4433: model = doc.Models.AddFiniteExtrudedProtrusion(1, array44, PlaneSide(plane1, 2, 2), 0.005)
4434: stepName = "helpers.CheckFeature"
4435: CheckFeature(doc, model, volume7, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
4436: stepName = "model.ExtrudedProtrusions.Item"
4437: feature8 = model.ExtrudedProtrusions.Item(1)
4438: stepName = "helpers.FaceAt"
4439: face9 = FaceAt(model, 0.02, 0.0, 0.005, 0, 0, 1)
4440: stepName = "doc.RefPlanes.AddParallelByDistance"
4441: plane10 = doc.RefPlanes.AddParallelByDistance(face9, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
4442: stepName = "doc.ProfileSets.Add"
4443: ps11 = doc.ProfileSets.Add()
4444: stepName = "ps11.Profiles.Add"
4445: profile12 = ps11.Profiles.Add(plane10)
4446: stepName = "profile12.Holes2d.Add"
4447: point13 = profile12.Holes2d.Add(Coordinate(profile12, 0.02, 0.0, 0.005, 0), Coordinate(profile12, 0.02, 0.0, 0.005, 1))
4448: stepName = "profile12.End"
4449: validation14 = profile12.[End](1)
4450: If CInt(validation14) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation14))
4451: stepName = "profile12.Visible"
4452: profile12.Visible = False
4453: stepName = "doc.HoleDataCollection.Add"
4454: holedata15 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.006, 0.0, 0.0, 0.0, 0.0, 0)
4455: stepName = "helpers.BodyVolume"
4456: volume17 = BodyVolume(doc)
4457: stepName = "model.Holes.AddThroughAll"
4458: hole16 = model.Holes.AddThroughAll(profile12, 1, holedata15)
4459: stepName = "helpers.CheckFeature"
4460: CheckFeature(doc, hole16, volume17, "change", "model.Holes.AddThroughAll", False)
4461: stepName = "helpers.BasePlane"
4462: plane18 = BasePlane(doc, "XY")
4463: stepName = "helpers.BodyVolume"
4464: volume20 = BodyVolume(doc)
4465: stepName = "model.Patterns.AddByCircular"
4466: array45 = TypedArray("Hole", New Object() {hole16})
4467: array46 = TypedArray("Double", New Object() {0, 0, 0})
4468: pattern19 = model.Patterns.AddByCircular(1, array45, plane18, 6, 1.0471975511965976, array46, ApiConstant("PatternOffsetTypeConstants", "sePatternFixedOffset"), ApiConstant("PatternCurveAnchorSideConstants", "sePatternCurveLeftSide"), False)
4469: stepName = "helpers.CheckFeature"
4470: CheckFeature(doc, pattern19, volume20, "change", "model.Patterns.AddByCircular", False)
            Case "P08b"
4472: stepName = "helpers.BasePlane"
4473: plane1 = BasePlane(doc, "XY")
4474: stepName = "doc.ProfileSets.Add"
4475: ps2 = doc.ProfileSets.Add()
4476: stepName = "ps2.Profiles.Add"
4477: profile3 = ps2.Profiles.Add(plane1)
4478: stepName = "profile3.Circles2d.AddByCenterRadius"
4479: circle4 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), 0.03)
4480: stepName = "profile3.Relations2d.AddFix"
4481: profile3.Relations2d.AddFix(circle4)
4482: stepName = "profile3.Dimensions.Constraint"
4483: profile3.Dimensions.Constraint = False
4484: stepName = "profile3.Dimensions.AddCircularDiameter"
4485: dimension5 = profile3.Dimensions.AddCircularDiameter(circle4)
4486: stepName = "profile3.End"
4487: validation6 = profile3.[End](12)
4488: If CInt(validation6) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation6))
4489: stepName = "profile3.Visible"
4490: profile3.Visible = False
4491: stepName = "helpers.BodyVolume"
4492: volume7 = BodyVolume(doc)
4493: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
4494: array47 = TypedArray("Profile", New Object() {profile3})
4495: model = doc.Models.AddFiniteExtrudedProtrusion(1, array47, PlaneSide(plane1, 2, 2), 0.005)
4496: stepName = "helpers.CheckFeature"
4497: CheckFeature(doc, model, volume7, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
4498: stepName = "model.ExtrudedProtrusions.Item"
4499: feature8 = model.ExtrudedProtrusions.Item(1)
4500: stepName = "helpers.FaceAt"
4501: face9 = FaceAt(model, 0.02, 0.0, 0.005, 0, 0, 1)
4502: stepName = "doc.RefPlanes.AddParallelByDistance"
4503: plane10 = doc.RefPlanes.AddParallelByDistance(face9, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
4504: stepName = "doc.ProfileSets.Add"
4505: ps11 = doc.ProfileSets.Add()
4506: stepName = "ps11.Profiles.Add"
4507: profile12 = ps11.Profiles.Add(plane10)
4508: stepName = "profile12.Holes2d.Add"
4509: point13 = profile12.Holes2d.Add(Coordinate(profile12, 0.02, 0.0, 0.005, 0), Coordinate(profile12, 0.02, 0.0, 0.005, 1))
4510: stepName = "profile12.End"
4511: validation14 = profile12.[End](1)
4512: If CInt(validation14) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation14))
4513: stepName = "profile12.Visible"
4514: profile12.Visible = False
4515: stepName = "doc.HoleDataCollection.Add"
4516: holedata15 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.006, 0.0, 0.0, 0.0, 0.0, 0)
4517: stepName = "helpers.BodyVolume"
4518: volume17 = BodyVolume(doc)
4519: stepName = "model.Holes.AddThroughAll"
4520: hole16 = model.Holes.AddThroughAll(profile12, 1, holedata15)
4521: stepName = "helpers.CheckFeature"
4522: CheckFeature(doc, hole16, volume17, "change", "model.Holes.AddThroughAll", False)
4523: stepName = "helpers.BasePlane"
4524: plane18 = BasePlane(doc, "XY")
4525: stepName = "helpers.BodyVolume"
4526: volume20 = BodyVolume(doc)
4527: stepName = "model.Patterns.AddByCircular"
4528: array48 = TypedArray("Hole", New Object() {hole16})
4529: array49 = TypedArray("Double", New Object() {0, 0, 0})
4530: pattern19 = model.Patterns.AddByCircular(1, array48, plane18, 8, 0.7853981633974483, array49, ApiConstant("PatternOffsetTypeConstants", "sePatternFixedOffset"), ApiConstant("PatternCurveAnchorSideConstants", "sePatternCurveLeftSide"), False)
4531: stepName = "helpers.CheckFeature"
4532: CheckFeature(doc, pattern19, volume20, "change", "model.Patterns.AddByCircular", False)
            Case "P09a"
4534: stepName = "helpers.BasePlane"
4535: plane1 = BasePlane(doc, "XY")
4536: stepName = "doc.ProfileSets.Add"
4537: ps2 = doc.ProfileSets.Add()
4538: stepName = "ps2.Profiles.Add"
4539: profile3 = ps2.Profiles.Add(plane1)
4540: stepName = "profile3.Lines2d.AddBy2Points"
4541: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
4542: stepName = "profile3.Lines2d.AddBy2Points"
4543: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
4544: stepName = "profile3.Lines2d.AddBy2Points"
4545: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
4546: stepName = "profile3.Lines2d.AddBy2Points"
4547: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
4548: stepName = "profile3.Relations2d.AddKeypoint"
4549: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
4550: stepName = "profile3.Relations2d.AddKeypoint"
4551: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
4552: stepName = "profile3.Relations2d.AddKeypoint"
4553: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
4554: stepName = "profile3.Relations2d.AddKeypoint"
4555: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
4556: stepName = "profile3.Relations2d.AddFix"
4557: profile3.Relations2d.AddFix(line4)
4558: stepName = "profile3.Relations2d.AddFix"
4559: profile3.Relations2d.AddFix(line6)
4560: stepName = "profile3.Dimensions.Constraint"
4561: profile3.Dimensions.Constraint = False
4562: stepName = "profile3.Dimensions.AddLength"
4563: dimension8 = profile3.Dimensions.AddLength(line4)
4564: stepName = "profile3.Dimensions.AddLength"
4565: dimension9 = profile3.Dimensions.AddLength(line5)
4566: stepName = "profile3.End"
4567: validation10 = profile3.[End](12)
4568: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
4569: stepName = "profile3.Visible"
4570: profile3.Visible = False
4571: stepName = "helpers.BodyVolume"
4572: volume11 = BodyVolume(doc)
4573: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
4574: array50 = TypedArray("Profile", New Object() {profile3})
4575: model = doc.Models.AddFiniteExtrudedProtrusion(1, array50, PlaneSide(plane1, 2, 2), 0.01)
4576: stepName = "helpers.CheckFeature"
4577: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
4578: stepName = "model.ExtrudedProtrusions.Item"
4579: feature12 = model.ExtrudedProtrusions.Item(1)
4580: stepName = "helpers.FaceAt"
4581: face13 = FaceAt(model, 0.0, 0.015, 0.005, 0, 1, 0)
4582: stepName = "doc.RefPlanes.AddParallelByDistance"
4583: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
4584: stepName = "doc.ProfileSets.Add"
4585: ps15 = doc.ProfileSets.Add()
4586: stepName = "ps15.Profiles.Add"
4587: profile16 = ps15.Profiles.Add(plane14)
4588: stepName = "profile16.Lines2d.AddBy2Points"
4589: line17 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, -0.0025, 0.015, 0.0025, 0), Coordinate(profile16, -0.0025, 0.015, 0.0025, 1), Coordinate(profile16, 0.0025, 0.015, 0.0025, 0), Coordinate(profile16, 0.0025, 0.015, 0.0025, 1))
4590: stepName = "profile16.Lines2d.AddBy2Points"
4591: line18 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, 0.0025, 0.015, 0.0025, 0), Coordinate(profile16, 0.0025, 0.015, 0.0025, 1), Coordinate(profile16, 0.0025, 0.015, 0.0075, 0), Coordinate(profile16, 0.0025, 0.015, 0.0075, 1))
4592: stepName = "profile16.Lines2d.AddBy2Points"
4593: line19 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, 0.0025, 0.015, 0.0075, 0), Coordinate(profile16, 0.0025, 0.015, 0.0075, 1), Coordinate(profile16, -0.0025, 0.015, 0.0075, 0), Coordinate(profile16, -0.0025, 0.015, 0.0075, 1))
4594: stepName = "profile16.Lines2d.AddBy2Points"
4595: line20 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, -0.0025, 0.015, 0.0075, 0), Coordinate(profile16, -0.0025, 0.015, 0.0075, 1), Coordinate(profile16, -0.0025, 0.015, 0.0025, 0), Coordinate(profile16, -0.0025, 0.015, 0.0025, 1))
4596: stepName = "profile16.Relations2d.AddKeypoint"
4597: profile16.Relations2d.AddKeypoint(line17, 1, line18, 0)
4598: stepName = "profile16.Relations2d.AddKeypoint"
4599: profile16.Relations2d.AddKeypoint(line18, 1, line19, 0)
4600: stepName = "profile16.Relations2d.AddKeypoint"
4601: profile16.Relations2d.AddKeypoint(line19, 1, line20, 0)
4602: stepName = "profile16.Relations2d.AddKeypoint"
4603: profile16.Relations2d.AddKeypoint(line20, 1, line17, 0)
4604: stepName = "profile16.Relations2d.AddFix"
4605: profile16.Relations2d.AddFix(line17)
4606: stepName = "profile16.Relations2d.AddFix"
4607: profile16.Relations2d.AddFix(line19)
4608: stepName = "profile16.Dimensions.Constraint"
4609: profile16.Dimensions.Constraint = False
4610: stepName = "profile16.Dimensions.AddLength"
4611: dimension21 = profile16.Dimensions.AddLength(line17)
4612: stepName = "profile16.Dimensions.AddLength"
4613: dimension22 = profile16.Dimensions.AddLength(line18)
4614: stepName = "profile16.End"
4615: validation23 = profile16.[End](1)
4616: If CInt(validation23) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation23))
4617: stepName = "profile16.Visible"
4618: profile16.Visible = False
4619: stepName = "helpers.BodyVolume"
4620: volume25 = BodyVolume(doc)
4621: stepName = "model.ExtrudedProtrusions.AddFinite"
4622: feature24 = model.ExtrudedProtrusions.AddFinite(profile16, 1, PlaneSide(plane14, 1, 2), 0.005)
4623: stepName = "helpers.CheckFeature"
4624: CheckFeature(doc, feature24, volume25, "add", "model.ExtrudedProtrusions.AddFinite", False)
4625: stepName = "helpers.BasePlane"
4626: plane26 = BasePlane(doc, "XZ")
4627: stepName = "helpers.BodyVolume"
4628: volume28 = BodyVolume(doc)
4629: stepName = "model.MirrorCopies.Add"
4630: array51 = TypedArray("ExtrudedProtrusion", New Object() {feature24})
4631: mirror27 = model.MirrorCopies.Add(plane26, 1, array51)
4632: stepName = "helpers.CheckFeature"
4633: CheckFeature(doc, mirror27, volume28, "add", "model.MirrorCopies.Add", False)
            Case "P09b"
4635: stepName = "helpers.BasePlane"
4636: plane1 = BasePlane(doc, "XY")
4637: stepName = "doc.ProfileSets.Add"
4638: ps2 = doc.ProfileSets.Add()
4639: stepName = "ps2.Profiles.Add"
4640: profile3 = ps2.Profiles.Add(plane1)
4641: stepName = "profile3.Lines2d.AddBy2Points"
4642: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
4643: stepName = "profile3.Lines2d.AddBy2Points"
4644: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
4645: stepName = "profile3.Lines2d.AddBy2Points"
4646: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
4647: stepName = "profile3.Lines2d.AddBy2Points"
4648: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
4649: stepName = "profile3.Relations2d.AddKeypoint"
4650: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
4651: stepName = "profile3.Relations2d.AddKeypoint"
4652: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
4653: stepName = "profile3.Relations2d.AddKeypoint"
4654: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
4655: stepName = "profile3.Relations2d.AddKeypoint"
4656: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
4657: stepName = "profile3.Relations2d.AddFix"
4658: profile3.Relations2d.AddFix(line4)
4659: stepName = "profile3.Relations2d.AddFix"
4660: profile3.Relations2d.AddFix(line6)
4661: stepName = "profile3.Dimensions.Constraint"
4662: profile3.Dimensions.Constraint = False
4663: stepName = "profile3.Dimensions.AddLength"
4664: dimension8 = profile3.Dimensions.AddLength(line4)
4665: stepName = "profile3.Dimensions.AddLength"
4666: dimension9 = profile3.Dimensions.AddLength(line5)
4667: stepName = "profile3.End"
4668: validation10 = profile3.[End](12)
4669: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
4670: stepName = "profile3.Visible"
4671: profile3.Visible = False
4672: stepName = "helpers.BodyVolume"
4673: volume11 = BodyVolume(doc)
4674: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
4675: array52 = TypedArray("Profile", New Object() {profile3})
4676: model = doc.Models.AddFiniteExtrudedProtrusion(1, array52, PlaneSide(plane1, 2, 2), 0.01)
4677: stepName = "helpers.CheckFeature"
4678: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
4679: stepName = "model.ExtrudedProtrusions.Item"
4680: feature12 = model.ExtrudedProtrusions.Item(1)
4681: stepName = "helpers.FaceAt"
4682: face13 = FaceAt(model, 0.0, 0.015, 0.005, 0, 1, 0)
4683: stepName = "doc.RefPlanes.AddParallelByDistance"
4684: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
4685: stepName = "doc.ProfileSets.Add"
4686: ps15 = doc.ProfileSets.Add()
4687: stepName = "ps15.Profiles.Add"
4688: profile16 = ps15.Profiles.Add(plane14)
4689: stepName = "profile16.Lines2d.AddBy2Points"
4690: line17 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, -0.003, 0.015, 0.0025, 0), Coordinate(profile16, -0.003, 0.015, 0.0025, 1), Coordinate(profile16, 0.003, 0.015, 0.0025, 0), Coordinate(profile16, 0.003, 0.015, 0.0025, 1))
4691: stepName = "profile16.Lines2d.AddBy2Points"
4692: line18 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, 0.003, 0.015, 0.0025, 0), Coordinate(profile16, 0.003, 0.015, 0.0025, 1), Coordinate(profile16, 0.003, 0.015, 0.0075, 0), Coordinate(profile16, 0.003, 0.015, 0.0075, 1))
4693: stepName = "profile16.Lines2d.AddBy2Points"
4694: line19 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, 0.003, 0.015, 0.0075, 0), Coordinate(profile16, 0.003, 0.015, 0.0075, 1), Coordinate(profile16, -0.003, 0.015, 0.0075, 0), Coordinate(profile16, -0.003, 0.015, 0.0075, 1))
4695: stepName = "profile16.Lines2d.AddBy2Points"
4696: line20 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, -0.003, 0.015, 0.0075, 0), Coordinate(profile16, -0.003, 0.015, 0.0075, 1), Coordinate(profile16, -0.003, 0.015, 0.0025, 0), Coordinate(profile16, -0.003, 0.015, 0.0025, 1))
4697: stepName = "profile16.Relations2d.AddKeypoint"
4698: profile16.Relations2d.AddKeypoint(line17, 1, line18, 0)
4699: stepName = "profile16.Relations2d.AddKeypoint"
4700: profile16.Relations2d.AddKeypoint(line18, 1, line19, 0)
4701: stepName = "profile16.Relations2d.AddKeypoint"
4702: profile16.Relations2d.AddKeypoint(line19, 1, line20, 0)
4703: stepName = "profile16.Relations2d.AddKeypoint"
4704: profile16.Relations2d.AddKeypoint(line20, 1, line17, 0)
4705: stepName = "profile16.Relations2d.AddFix"
4706: profile16.Relations2d.AddFix(line17)
4707: stepName = "profile16.Relations2d.AddFix"
4708: profile16.Relations2d.AddFix(line19)
4709: stepName = "profile16.Dimensions.Constraint"
4710: profile16.Dimensions.Constraint = False
4711: stepName = "profile16.Dimensions.AddLength"
4712: dimension21 = profile16.Dimensions.AddLength(line17)
4713: stepName = "profile16.Dimensions.AddLength"
4714: dimension22 = profile16.Dimensions.AddLength(line18)
4715: stepName = "profile16.End"
4716: validation23 = profile16.[End](1)
4717: If CInt(validation23) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation23))
4718: stepName = "profile16.Visible"
4719: profile16.Visible = False
4720: stepName = "helpers.BodyVolume"
4721: volume25 = BodyVolume(doc)
4722: stepName = "model.ExtrudedProtrusions.AddFinite"
4723: feature24 = model.ExtrudedProtrusions.AddFinite(profile16, 1, PlaneSide(plane14, 1, 2), 0.005)
4724: stepName = "helpers.CheckFeature"
4725: CheckFeature(doc, feature24, volume25, "add", "model.ExtrudedProtrusions.AddFinite", False)
4726: stepName = "helpers.BasePlane"
4727: plane26 = BasePlane(doc, "XZ")
4728: stepName = "helpers.BodyVolume"
4729: volume28 = BodyVolume(doc)
4730: stepName = "model.MirrorCopies.Add"
4731: array53 = TypedArray("ExtrudedProtrusion", New Object() {feature24})
4732: mirror27 = model.MirrorCopies.Add(plane26, 1, array53)
4733: stepName = "helpers.CheckFeature"
4734: CheckFeature(doc, mirror27, volume28, "add", "model.MirrorCopies.Add", False)
            Case "P10a"
4736: stepName = "helpers.BasePlane"
4737: plane1 = BasePlane(doc, "XY")
4738: stepName = "doc.ProfileSets.Add"
4739: ps2 = doc.ProfileSets.Add()
4740: stepName = "ps2.Profiles.Add"
4741: profile3 = ps2.Profiles.Add(plane1)
4742: stepName = "profile3.Lines2d.AddBy2Points"
4743: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1))
4744: stepName = "profile3.Dimensions.Constraint"
4745: profile3.Dimensions.Constraint = False
4746: stepName = "profile3.Dimensions.AddLength"
4747: dimension5 = profile3.Dimensions.AddLength(line4)
4748: stepName = "profile3.Arcs2d.AddByCenterStartEnd"
4749: arc6 = profile3.Arcs2d.AddByCenterStartEnd(Coordinate(profile3, 0.03, 0.01, 0.0, 0), Coordinate(profile3, 0.03, 0.01, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1), Coordinate(profile3, 0.04, 0.01, 0.0, 0), Coordinate(profile3, 0.04, 0.01, 0.0, 1))
4750: stepName = "profile3.Dimensions.Constraint"
4751: profile3.Dimensions.Constraint = False
4752: stepName = "profile3.Dimensions.AddCircularDiameter"
4753: dimension7 = profile3.Dimensions.AddCircularDiameter(arc6)
4754: stepName = "profile3.Lines2d.AddBy2Points"
4755: line8 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.04, 0.01, 0.0, 0), Coordinate(profile3, 0.04, 0.01, 0.0, 1), Coordinate(profile3, 0.04, 0.03, 0.0, 0), Coordinate(profile3, 0.04, 0.03, 0.0, 1))
4756: stepName = "profile3.Dimensions.Constraint"
4757: profile3.Dimensions.Constraint = False
4758: stepName = "profile3.Dimensions.AddLength"
4759: dimension9 = profile3.Dimensions.AddLength(line8)
4760: stepName = "profile3.Relations2d.AddKeypoint"
4761: profile3.Relations2d.AddKeypoint(line4, 1, arc6, 1)
4762: stepName = "profile3.Relations2d.AddKeypoint"
4763: profile3.Relations2d.AddKeypoint(arc6, 2, line8, 0)
4764: stepName = "profile3.Relations2d.AddFix"
4765: profile3.Relations2d.AddFix(line4)
4766: stepName = "profile3.End"
4767: validation10 = profile3.[End](12)
4768: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
4769: stepName = "profile3.Visible"
4770: profile3.Visible = False
4771: stepName = "helpers.BasePlane"
4772: plane11 = BasePlane(doc, "YZ")
4773: stepName = "doc.ProfileSets.Add"
4774: ps12 = doc.ProfileSets.Add()
4775: stepName = "ps12.Profiles.Add"
4776: profile13 = ps12.Profiles.Add(plane11)
4777: stepName = "profile13.Circles2d.AddByCenterRadius"
4778: circle14 = profile13.Circles2d.AddByCenterRadius(Coordinate(profile13, 0.0, 0.0, 0.0, 0), Coordinate(profile13, 0.0, 0.0, 0.0, 1), 0.002)
4779: stepName = "profile13.Relations2d.AddFix"
4780: profile13.Relations2d.AddFix(circle14)
4781: stepName = "profile13.Dimensions.Constraint"
4782: profile13.Dimensions.Constraint = False
4783: stepName = "profile13.Dimensions.AddCircularDiameter"
4784: dimension15 = profile13.Dimensions.AddCircularDiameter(circle14)
4785: stepName = "profile13.End"
4786: validation16 = profile13.[End](1)
4787: If CInt(validation16) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation16))
4788: stepName = "profile13.Visible"
4789: profile13.Visible = False
4790: stepName = "helpers.BodyVolume"
4791: volume17 = BodyVolume(doc)
4792: stepName = "doc.Models.AddSweptProtrusion"
4793: array54 = TypedArray("Profile", New Object() {profile3})
4794: array55 = TypedArray("Int32", New Object() {ApiConstant("FeaturePropertyConstants", "igProfileBasedCrossSection")})
4795: array56 = TypedArray("Profile", New Object() {profile13})
4796: array57 = TypedArray("Int32", New Object() {ApiConstant("FeaturePropertyConstants", "igProfileBasedCrossSection")})
4797: array58 = TypedArray("Object", New Object() {TypedArray("Double", New Object() {0, 0})})
4798: model = TrySectionShapes(doc.Models, "AddSweptProtrusion", New Object() {1, array54, array55, 1, array56, array57, array58, Nothing, ApiConstant("FeaturePropertyConstants", "igLeft"), ApiConstant("FeaturePropertyConstants", "igNone"), 0, Nothing, ApiConstant("FeaturePropertyConstants", "igNone"), 0, Nothing})
4799: stepName = "helpers.CheckFeature"
4800: CheckFeature(doc, model, volume17, "add", "doc.Models.AddSweptProtrusion", True)
4801: stepName = "model.SweptProtrusions.Item"
4802: feature18 = model.SweptProtrusions.Item(1)
            Case "P10b"
4804: stepName = "helpers.BasePlane"
4805: plane1 = BasePlane(doc, "XY")
4806: stepName = "doc.ProfileSets.Add"
4807: ps2 = doc.ProfileSets.Add()
4808: stepName = "ps2.Profiles.Add"
4809: profile3 = ps2.Profiles.Add(plane1)
4810: stepName = "profile3.Lines2d.AddBy2Points"
4811: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1))
4812: stepName = "profile3.Dimensions.Constraint"
4813: profile3.Dimensions.Constraint = False
4814: stepName = "profile3.Dimensions.AddLength"
4815: dimension5 = profile3.Dimensions.AddLength(line4)
4816: stepName = "profile3.Arcs2d.AddByCenterStartEnd"
4817: arc6 = profile3.Arcs2d.AddByCenterStartEnd(Coordinate(profile3, 0.03, 0.01, 0.0, 0), Coordinate(profile3, 0.03, 0.01, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1), Coordinate(profile3, 0.04, 0.01, 0.0, 0), Coordinate(profile3, 0.04, 0.01, 0.0, 1))
4818: stepName = "profile3.Dimensions.Constraint"
4819: profile3.Dimensions.Constraint = False
4820: stepName = "profile3.Dimensions.AddCircularDiameter"
4821: dimension7 = profile3.Dimensions.AddCircularDiameter(arc6)
4822: stepName = "profile3.Lines2d.AddBy2Points"
4823: line8 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.04, 0.01, 0.0, 0), Coordinate(profile3, 0.04, 0.01, 0.0, 1), Coordinate(profile3, 0.04, 0.03, 0.0, 0), Coordinate(profile3, 0.04, 0.03, 0.0, 1))
4824: stepName = "profile3.Dimensions.Constraint"
4825: profile3.Dimensions.Constraint = False
4826: stepName = "profile3.Dimensions.AddLength"
4827: dimension9 = profile3.Dimensions.AddLength(line8)
4828: stepName = "profile3.Relations2d.AddKeypoint"
4829: profile3.Relations2d.AddKeypoint(line4, 1, arc6, 1)
4830: stepName = "profile3.Relations2d.AddKeypoint"
4831: profile3.Relations2d.AddKeypoint(arc6, 2, line8, 0)
4832: stepName = "profile3.Relations2d.AddFix"
4833: profile3.Relations2d.AddFix(line4)
4834: stepName = "profile3.End"
4835: validation10 = profile3.[End](12)
4836: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
4837: stepName = "profile3.Visible"
4838: profile3.Visible = False
4839: stepName = "helpers.BasePlane"
4840: plane11 = BasePlane(doc, "YZ")
4841: stepName = "doc.ProfileSets.Add"
4842: ps12 = doc.ProfileSets.Add()
4843: stepName = "ps12.Profiles.Add"
4844: profile13 = ps12.Profiles.Add(plane11)
4845: stepName = "profile13.Circles2d.AddByCenterRadius"
4846: circle14 = profile13.Circles2d.AddByCenterRadius(Coordinate(profile13, 0.0, 0.0, 0.0, 0), Coordinate(profile13, 0.0, 0.0, 0.0, 1), 0.0025)
4847: stepName = "profile13.Relations2d.AddFix"
4848: profile13.Relations2d.AddFix(circle14)
4849: stepName = "profile13.Dimensions.Constraint"
4850: profile13.Dimensions.Constraint = False
4851: stepName = "profile13.Dimensions.AddCircularDiameter"
4852: dimension15 = profile13.Dimensions.AddCircularDiameter(circle14)
4853: stepName = "profile13.End"
4854: validation16 = profile13.[End](1)
4855: If CInt(validation16) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation16))
4856: stepName = "profile13.Visible"
4857: profile13.Visible = False
4858: stepName = "helpers.BodyVolume"
4859: volume17 = BodyVolume(doc)
4860: stepName = "doc.Models.AddSweptProtrusion"
4861: array59 = TypedArray("Profile", New Object() {profile3})
4862: array60 = TypedArray("Int32", New Object() {ApiConstant("FeaturePropertyConstants", "igProfileBasedCrossSection")})
4863: array61 = TypedArray("Profile", New Object() {profile13})
4864: array62 = TypedArray("Int32", New Object() {ApiConstant("FeaturePropertyConstants", "igProfileBasedCrossSection")})
4865: array63 = TypedArray("Object", New Object() {TypedArray("Double", New Object() {0, 0})})
4866: model = TrySectionShapes(doc.Models, "AddSweptProtrusion", New Object() {1, array59, array60, 1, array61, array62, array63, Nothing, ApiConstant("FeaturePropertyConstants", "igLeft"), ApiConstant("FeaturePropertyConstants", "igNone"), 0, Nothing, ApiConstant("FeaturePropertyConstants", "igNone"), 0, Nothing})
4867: stepName = "helpers.CheckFeature"
4868: CheckFeature(doc, model, volume17, "add", "doc.Models.AddSweptProtrusion", True)
4869: stepName = "model.SweptProtrusions.Item"
4870: feature18 = model.SweptProtrusions.Item(1)
            Case "P11a"
4872: stepName = "helpers.BasePlane"
4873: plane1 = BasePlane(doc, "XY")
4874: stepName = "doc.ProfileSets.Add"
4875: ps2 = doc.ProfileSets.Add()
4876: stepName = "ps2.Profiles.Add"
4877: profile3 = ps2.Profiles.Add(plane1)
4878: stepName = "profile3.Lines2d.AddBy2Points"
4879: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.01, 0.0, 0), Coordinate(profile3, -0.01, -0.01, 0.0, 1), Coordinate(profile3, 0.01, -0.01, 0.0, 0), Coordinate(profile3, 0.01, -0.01, 0.0, 1))
4880: stepName = "profile3.Lines2d.AddBy2Points"
4881: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.01, 0.0, 0), Coordinate(profile3, 0.01, -0.01, 0.0, 1), Coordinate(profile3, 0.01, 0.01, 0.0, 0), Coordinate(profile3, 0.01, 0.01, 0.0, 1))
4882: stepName = "profile3.Lines2d.AddBy2Points"
4883: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.01, 0.0, 0), Coordinate(profile3, 0.01, 0.01, 0.0, 1), Coordinate(profile3, -0.01, 0.01, 0.0, 0), Coordinate(profile3, -0.01, 0.01, 0.0, 1))
4884: stepName = "profile3.Lines2d.AddBy2Points"
4885: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.01, 0.0, 0), Coordinate(profile3, -0.01, 0.01, 0.0, 1), Coordinate(profile3, -0.01, -0.01, 0.0, 0), Coordinate(profile3, -0.01, -0.01, 0.0, 1))
4886: stepName = "profile3.Relations2d.AddKeypoint"
4887: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
4888: stepName = "profile3.Relations2d.AddKeypoint"
4889: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
4890: stepName = "profile3.Relations2d.AddKeypoint"
4891: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
4892: stepName = "profile3.Relations2d.AddKeypoint"
4893: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
4894: stepName = "profile3.Relations2d.AddFix"
4895: profile3.Relations2d.AddFix(line4)
4896: stepName = "profile3.Relations2d.AddFix"
4897: profile3.Relations2d.AddFix(line6)
4898: stepName = "profile3.Dimensions.Constraint"
4899: profile3.Dimensions.Constraint = False
4900: stepName = "profile3.Dimensions.AddLength"
4901: dimension8 = profile3.Dimensions.AddLength(line4)
4902: stepName = "profile3.Dimensions.AddLength"
4903: dimension9 = profile3.Dimensions.AddLength(line5)
4904: stepName = "profile3.End"
4905: validation10 = profile3.[End](1)
4906: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
4907: stepName = "profile3.Visible"
4908: profile3.Visible = False
4909: stepName = "helpers.BasePlane"
4910: plane11 = BasePlane(doc, "XY")
4911: stepName = "doc.RefPlanes.AddParallelByDistance"
4912: plane12 = doc.RefPlanes.AddParallelByDistance(plane11, 0.03, PlaneSide(plane11, 2, 2))
4913: stepName = "doc.ProfileSets.Add"
4914: ps13 = doc.ProfileSets.Add()
4915: stepName = "ps13.Profiles.Add"
4916: profile14 = ps13.Profiles.Add(plane12)
4917: stepName = "profile14.Circles2d.AddByCenterRadius"
4918: circle15 = profile14.Circles2d.AddByCenterRadius(Coordinate(profile14, 0.0, 0.0, 0.03, 0), Coordinate(profile14, 0.0, 0.0, 0.03, 1), 0.005)
4919: stepName = "profile14.Relations2d.AddFix"
4920: profile14.Relations2d.AddFix(circle15)
4921: stepName = "profile14.Dimensions.Constraint"
4922: profile14.Dimensions.Constraint = False
4923: stepName = "profile14.Dimensions.AddCircularDiameter"
4924: dimension16 = profile14.Dimensions.AddCircularDiameter(circle15)
4925: stepName = "profile14.End"
4926: validation17 = profile14.[End](1)
4927: If CInt(validation17) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation17))
4928: stepName = "profile14.Visible"
4929: profile14.Visible = False
4930: stepName = "helpers.ValidateLoftSections"
4931: array64 = TypedArray("Profile", New Object() {profile3, profile14})
4932: array65 = TypedArray("Object", New Object() {plane1, plane12})
4933: ValidateLoftSections(array64, array65)
4934: stepName = "helpers.BodyVolume"
4935: volume18 = BodyVolume(doc)
4936: stepName = "doc.Models.AddLoftedProtrusion"
4937: array66 = TypedArray("Profile", New Object() {profile3, profile14})
4938: array67 = TypedArray("Int32", New Object() {ApiConstant("FeaturePropertyConstants", "igProfileBasedCrossSection"), ApiConstant("FeaturePropertyConstants", "igProfileBasedCrossSection")})
4939: array68 = TypedArray("Object", New Object() {TypedArray("Double", New Object() {Coordinate(profile3, -0.01, -0.01, 0.0, 0), Coordinate(profile3, -0.01, -0.01, 0.0, 1)}), TypedArray("Double", New Object() {0, 0})})
4940: model = TrySectionShapes(doc.Models, "AddLoftedProtrusion", New Object() {2, array66, array67, array68, Nothing, ApiConstant("FeaturePropertyConstants", "igLeft"), ApiConstant("FeaturePropertyConstants", "igNone"), 0, Nothing, ApiConstant("FeaturePropertyConstants", "igNone"), 0, Nothing, ApiConstant("FeaturePropertyConstants", "igNone"), 0, ApiConstant("FeaturePropertyConstants", "igNone"), 0})
4941: stepName = "helpers.CheckFeature"
4942: CheckFeature(doc, model, volume18, "add", "doc.Models.AddLoftedProtrusion", True)
4943: stepName = "model.LoftedProtrusions.Item"
4944: feature19 = model.LoftedProtrusions.Item(1)
            Case "P11b"
4946: stepName = "helpers.BasePlane"
4947: plane1 = BasePlane(doc, "XY")
4948: stepName = "doc.ProfileSets.Add"
4949: ps2 = doc.ProfileSets.Add()
4950: stepName = "ps2.Profiles.Add"
4951: profile3 = ps2.Profiles.Add(plane1)
4952: stepName = "profile3.Lines2d.AddBy2Points"
4953: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.01, 0.0, 0), Coordinate(profile3, -0.01, -0.01, 0.0, 1), Coordinate(profile3, 0.01, -0.01, 0.0, 0), Coordinate(profile3, 0.01, -0.01, 0.0, 1))
4954: stepName = "profile3.Lines2d.AddBy2Points"
4955: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.01, 0.0, 0), Coordinate(profile3, 0.01, -0.01, 0.0, 1), Coordinate(profile3, 0.01, 0.01, 0.0, 0), Coordinate(profile3, 0.01, 0.01, 0.0, 1))
4956: stepName = "profile3.Lines2d.AddBy2Points"
4957: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.01, 0.0, 0), Coordinate(profile3, 0.01, 0.01, 0.0, 1), Coordinate(profile3, -0.01, 0.01, 0.0, 0), Coordinate(profile3, -0.01, 0.01, 0.0, 1))
4958: stepName = "profile3.Lines2d.AddBy2Points"
4959: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.01, 0.0, 0), Coordinate(profile3, -0.01, 0.01, 0.0, 1), Coordinate(profile3, -0.01, -0.01, 0.0, 0), Coordinate(profile3, -0.01, -0.01, 0.0, 1))
4960: stepName = "profile3.Relations2d.AddKeypoint"
4961: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
4962: stepName = "profile3.Relations2d.AddKeypoint"
4963: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
4964: stepName = "profile3.Relations2d.AddKeypoint"
4965: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
4966: stepName = "profile3.Relations2d.AddKeypoint"
4967: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
4968: stepName = "profile3.Relations2d.AddFix"
4969: profile3.Relations2d.AddFix(line4)
4970: stepName = "profile3.Relations2d.AddFix"
4971: profile3.Relations2d.AddFix(line6)
4972: stepName = "profile3.Dimensions.Constraint"
4973: profile3.Dimensions.Constraint = False
4974: stepName = "profile3.Dimensions.AddLength"
4975: dimension8 = profile3.Dimensions.AddLength(line4)
4976: stepName = "profile3.Dimensions.AddLength"
4977: dimension9 = profile3.Dimensions.AddLength(line5)
4978: stepName = "profile3.End"
4979: validation10 = profile3.[End](1)
4980: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
4981: stepName = "profile3.Visible"
4982: profile3.Visible = False
4983: stepName = "helpers.BasePlane"
4984: plane11 = BasePlane(doc, "XY")
4985: stepName = "doc.RefPlanes.AddParallelByDistance"
4986: plane12 = doc.RefPlanes.AddParallelByDistance(plane11, 0.04, PlaneSide(plane11, 2, 2))
4987: stepName = "doc.ProfileSets.Add"
4988: ps13 = doc.ProfileSets.Add()
4989: stepName = "ps13.Profiles.Add"
4990: profile14 = ps13.Profiles.Add(plane12)
4991: stepName = "profile14.Circles2d.AddByCenterRadius"
4992: circle15 = profile14.Circles2d.AddByCenterRadius(Coordinate(profile14, 0.0, 0.0, 0.04, 0), Coordinate(profile14, 0.0, 0.0, 0.04, 1), 0.005)
4993: stepName = "profile14.Relations2d.AddFix"
4994: profile14.Relations2d.AddFix(circle15)
4995: stepName = "profile14.Dimensions.Constraint"
4996: profile14.Dimensions.Constraint = False
4997: stepName = "profile14.Dimensions.AddCircularDiameter"
4998: dimension16 = profile14.Dimensions.AddCircularDiameter(circle15)
4999: stepName = "profile14.End"
5000: validation17 = profile14.[End](1)
5001: If CInt(validation17) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation17))
5002: stepName = "profile14.Visible"
5003: profile14.Visible = False
5004: stepName = "helpers.ValidateLoftSections"
5005: array69 = TypedArray("Profile", New Object() {profile3, profile14})
5006: array70 = TypedArray("Object", New Object() {plane1, plane12})
5007: ValidateLoftSections(array69, array70)
5008: stepName = "helpers.BodyVolume"
5009: volume18 = BodyVolume(doc)
5010: stepName = "doc.Models.AddLoftedProtrusion"
5011: array71 = TypedArray("Profile", New Object() {profile3, profile14})
5012: array72 = TypedArray("Int32", New Object() {ApiConstant("FeaturePropertyConstants", "igProfileBasedCrossSection"), ApiConstant("FeaturePropertyConstants", "igProfileBasedCrossSection")})
5013: array73 = TypedArray("Object", New Object() {TypedArray("Double", New Object() {Coordinate(profile3, -0.01, -0.01, 0.0, 0), Coordinate(profile3, -0.01, -0.01, 0.0, 1)}), TypedArray("Double", New Object() {0, 0})})
5014: model = TrySectionShapes(doc.Models, "AddLoftedProtrusion", New Object() {2, array71, array72, array73, Nothing, ApiConstant("FeaturePropertyConstants", "igLeft"), ApiConstant("FeaturePropertyConstants", "igNone"), 0, Nothing, ApiConstant("FeaturePropertyConstants", "igNone"), 0, Nothing, ApiConstant("FeaturePropertyConstants", "igNone"), 0, ApiConstant("FeaturePropertyConstants", "igNone"), 0})
5015: stepName = "helpers.CheckFeature"
5016: CheckFeature(doc, model, volume18, "add", "doc.Models.AddLoftedProtrusion", True)
5017: stepName = "model.LoftedProtrusions.Item"
5018: feature19 = model.LoftedProtrusions.Item(1)
            Case "P12a"
5020: stepName = "helpers.ParametricPlate"
5021: model = ParametricPlate(doc, "plate_w", 20, 30, 10, "plate_w/2")
5022: stepName = "helpers.CheckFeature"
5023: CheckFeature(doc, model, 0.0, "add", "parametric plate", True)
            Case "P12b"
5025: stepName = "helpers.ParametricPlate"
5026: model = ParametricPlate(doc, "plate_w", 25, 30, 12.5, "plate_w/2")
5027: stepName = "helpers.CheckFeature"
5028: CheckFeature(doc, model, 0.0, "add", "parametric plate", True)
            Case "P13a"
5030: stepName = "helpers.BasePlane"
5031: plane1 = BasePlane(doc, "XY")
5032: stepName = "doc.RefPlanes.AddParallelByDistance"
5033: plane2 = doc.RefPlanes.AddParallelByDistance(plane1, 0.015, PlaneSide(plane1, 2, 2))
5034: stepName = "doc.ProfileSets.Add"
5035: ps3 = doc.ProfileSets.Add()
5036: stepName = "ps3.Profiles.Add"
5037: profile4 = ps3.Profiles.Add(plane2)
5038: stepName = "profile4.Circles2d.AddByCenterRadius"
5039: circle5 = profile4.Circles2d.AddByCenterRadius(Coordinate(profile4, 0.0, 0.0, 0.015, 0), Coordinate(profile4, 0.0, 0.0, 0.015, 1), 0.005)
5040: stepName = "profile4.Relations2d.AddFix"
5041: profile4.Relations2d.AddFix(circle5)
5042: stepName = "profile4.Dimensions.Constraint"
5043: profile4.Dimensions.Constraint = False
5044: stepName = "profile4.Dimensions.AddCircularDiameter"
5045: dimension6 = profile4.Dimensions.AddCircularDiameter(circle5)
5046: stepName = "profile4.End"
5047: validation7 = profile4.[End](12)
5048: If CInt(validation7) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation7))
5049: stepName = "profile4.Visible"
5050: profile4.Visible = False
5051: stepName = "helpers.BodyVolume"
5052: volume8 = BodyVolume(doc)
5053: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
5054: array74 = TypedArray("Profile", New Object() {profile4})
5055: model = doc.Models.AddFiniteExtrudedProtrusion(1, array74, PlaneSide(plane2, 2, 2), 0.005)
5056: stepName = "helpers.CheckFeature"
5057: CheckFeature(doc, model, volume8, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
5058: stepName = "model.ExtrudedProtrusions.Item"
5059: feature9 = model.ExtrudedProtrusions.Item(1)
            Case "P13b"
5061: stepName = "helpers.BasePlane"
5062: plane1 = BasePlane(doc, "XY")
5063: stepName = "doc.RefPlanes.AddParallelByDistance"
5064: plane2 = doc.RefPlanes.AddParallelByDistance(plane1, 0.02, PlaneSide(plane1, 2, 2))
5065: stepName = "doc.ProfileSets.Add"
5066: ps3 = doc.ProfileSets.Add()
5067: stepName = "ps3.Profiles.Add"
5068: profile4 = ps3.Profiles.Add(plane2)
5069: stepName = "profile4.Circles2d.AddByCenterRadius"
5070: circle5 = profile4.Circles2d.AddByCenterRadius(Coordinate(profile4, 0.0, 0.0, 0.02, 0), Coordinate(profile4, 0.0, 0.0, 0.02, 1), 0.005)
5071: stepName = "profile4.Relations2d.AddFix"
5072: profile4.Relations2d.AddFix(circle5)
5073: stepName = "profile4.Dimensions.Constraint"
5074: profile4.Dimensions.Constraint = False
5075: stepName = "profile4.Dimensions.AddCircularDiameter"
5076: dimension6 = profile4.Dimensions.AddCircularDiameter(circle5)
5077: stepName = "profile4.End"
5078: validation7 = profile4.[End](12)
5079: If CInt(validation7) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation7))
5080: stepName = "profile4.Visible"
5081: profile4.Visible = False
5082: stepName = "helpers.BodyVolume"
5083: volume8 = BodyVolume(doc)
5084: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
5085: array75 = TypedArray("Profile", New Object() {profile4})
5086: model = doc.Models.AddFiniteExtrudedProtrusion(1, array75, PlaneSide(plane2, 2, 2), 0.005)
5087: stepName = "helpers.CheckFeature"
5088: CheckFeature(doc, model, volume8, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
5089: stepName = "model.ExtrudedProtrusions.Item"
5090: feature9 = model.ExtrudedProtrusions.Item(1)
            Case "P14a"
5092: stepName = "helpers.Path3D"
5093: array76 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 0.02, 0.0, 0.0, 0.02, 0.02, 0.01})
5094: path1 = Path3D(doc, array76)
5095: stepName = "helpers.BasePlane"
5096: plane2 = BasePlane(doc, "YZ")
5097: stepName = "doc.ProfileSets.Add"
5098: ps3 = doc.ProfileSets.Add()
5099: stepName = "ps3.Profiles.Add"
5100: profile4 = ps3.Profiles.Add(plane2)
5101: stepName = "profile4.Circles2d.AddByCenterRadius"
5102: circle5 = profile4.Circles2d.AddByCenterRadius(Coordinate(profile4, 0.0, 0.0, 0.0, 0), Coordinate(profile4, 0.0, 0.0, 0.0, 1), 0.0015)
5103: stepName = "profile4.Relations2d.AddFix"
5104: profile4.Relations2d.AddFix(circle5)
5105: stepName = "profile4.Dimensions.Constraint"
5106: profile4.Dimensions.Constraint = False
5107: stepName = "profile4.Dimensions.AddCircularDiameter"
5108: dimension6 = profile4.Dimensions.AddCircularDiameter(circle5)
5109: stepName = "profile4.End"
5110: validation7 = profile4.[End](1)
5111: If CInt(validation7) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation7))
5112: stepName = "profile4.Visible"
5113: profile4.Visible = False
5114: stepName = "helpers.BodyVolume"
5115: volume8 = BodyVolume(doc)
5116: stepName = "helpers.Sweep3D"
5117: model = Sweep3D(doc, path1, profile4)
5118: stepName = "helpers.CheckFeature"
5119: CheckFeature(doc, model, volume8, "add", "doc.Models.AddSweptProtrusion", True)
5120: stepName = "model.SweptProtrusions.Item"
5121: feature9 = model.SweptProtrusions.Item(1)
            Case "P14b"
5123: stepName = "helpers.Path3D"
5124: array77 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 0.02, 0.0, 0.0, 0.02, 0.02, 0.015})
5125: path1 = Path3D(doc, array77)
5126: stepName = "helpers.BasePlane"
5127: plane2 = BasePlane(doc, "YZ")
5128: stepName = "doc.ProfileSets.Add"
5129: ps3 = doc.ProfileSets.Add()
5130: stepName = "ps3.Profiles.Add"
5131: profile4 = ps3.Profiles.Add(plane2)
5132: stepName = "profile4.Circles2d.AddByCenterRadius"
5133: circle5 = profile4.Circles2d.AddByCenterRadius(Coordinate(profile4, 0.0, 0.0, 0.0, 0), Coordinate(profile4, 0.0, 0.0, 0.0, 1), 0.0015)
5134: stepName = "profile4.Relations2d.AddFix"
5135: profile4.Relations2d.AddFix(circle5)
5136: stepName = "profile4.Dimensions.Constraint"
5137: profile4.Dimensions.Constraint = False
5138: stepName = "profile4.Dimensions.AddCircularDiameter"
5139: dimension6 = profile4.Dimensions.AddCircularDiameter(circle5)
5140: stepName = "profile4.End"
5141: validation7 = profile4.[End](1)
5142: If CInt(validation7) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation7))
5143: stepName = "profile4.Visible"
5144: profile4.Visible = False
5145: stepName = "helpers.BodyVolume"
5146: volume8 = BodyVolume(doc)
5147: stepName = "helpers.Sweep3D"
5148: model = Sweep3D(doc, path1, profile4)
5149: stepName = "helpers.CheckFeature"
5150: CheckFeature(doc, model, volume8, "add", "doc.Models.AddSweptProtrusion", True)
5151: stepName = "model.SweptProtrusions.Item"
5152: feature9 = model.SweptProtrusions.Item(1)
            Case "P15a"
5154: stepName = "helpers.BasePlane"
5155: plane1 = BasePlane(doc, "XY")
5156: stepName = "doc.ProfileSets.Add"
5157: ps2 = doc.ProfileSets.Add()
5158: stepName = "ps2.Profiles.Add"
5159: profile3 = ps2.Profiles.Add(plane1)
5160: stepName = "profile3.Lines2d.AddBy2Points"
5161: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
5162: stepName = "profile3.Lines2d.AddBy2Points"
5163: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
5164: stepName = "profile3.Lines2d.AddBy2Points"
5165: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
5166: stepName = "profile3.Lines2d.AddBy2Points"
5167: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
5168: stepName = "profile3.Relations2d.AddKeypoint"
5169: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
5170: stepName = "profile3.Relations2d.AddKeypoint"
5171: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
5172: stepName = "profile3.Relations2d.AddKeypoint"
5173: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
5174: stepName = "profile3.Relations2d.AddKeypoint"
5175: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
5176: stepName = "profile3.Relations2d.AddFix"
5177: profile3.Relations2d.AddFix(line4)
5178: stepName = "profile3.Relations2d.AddFix"
5179: profile3.Relations2d.AddFix(line6)
5180: stepName = "profile3.Dimensions.Constraint"
5181: profile3.Dimensions.Constraint = False
5182: stepName = "profile3.Dimensions.AddLength"
5183: dimension8 = profile3.Dimensions.AddLength(line4)
5184: stepName = "profile3.Dimensions.AddLength"
5185: dimension9 = profile3.Dimensions.AddLength(line5)
5186: stepName = "profile3.End"
5187: validation10 = profile3.[End](12)
5188: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
5189: stepName = "profile3.Visible"
5190: profile3.Visible = False
5191: stepName = "helpers.BodyVolume"
5192: volume11 = BodyVolume(doc)
5193: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
5194: array78 = TypedArray("Profile", New Object() {profile3})
5195: model = doc.Models.AddFiniteExtrudedProtrusion(1, array78, PlaneSide(plane1, 2, 2), 0.01)
5196: stepName = "helpers.CheckFeature"
5197: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
5198: stepName = "model.ExtrudedProtrusions.Item"
5199: feature12 = model.ExtrudedProtrusions.Item(1)
5200: stepName = "helpers.ApplyAppearance"
5201: ApplyAppearance(doc, model, "red", "model")
            Case "P15b"
5203: stepName = "helpers.BasePlane"
5204: plane1 = BasePlane(doc, "XY")
5205: stepName = "doc.ProfileSets.Add"
5206: ps2 = doc.ProfileSets.Add()
5207: stepName = "ps2.Profiles.Add"
5208: profile3 = ps2.Profiles.Add(plane1)
5209: stepName = "profile3.Lines2d.AddBy2Points"
5210: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
5211: stepName = "profile3.Lines2d.AddBy2Points"
5212: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
5213: stepName = "profile3.Lines2d.AddBy2Points"
5214: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
5215: stepName = "profile3.Lines2d.AddBy2Points"
5216: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
5217: stepName = "profile3.Relations2d.AddKeypoint"
5218: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
5219: stepName = "profile3.Relations2d.AddKeypoint"
5220: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
5221: stepName = "profile3.Relations2d.AddKeypoint"
5222: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
5223: stepName = "profile3.Relations2d.AddKeypoint"
5224: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
5225: stepName = "profile3.Relations2d.AddFix"
5226: profile3.Relations2d.AddFix(line4)
5227: stepName = "profile3.Relations2d.AddFix"
5228: profile3.Relations2d.AddFix(line6)
5229: stepName = "profile3.Dimensions.Constraint"
5230: profile3.Dimensions.Constraint = False
5231: stepName = "profile3.Dimensions.AddLength"
5232: dimension8 = profile3.Dimensions.AddLength(line4)
5233: stepName = "profile3.Dimensions.AddLength"
5234: dimension9 = profile3.Dimensions.AddLength(line5)
5235: stepName = "profile3.End"
5236: validation10 = profile3.[End](12)
5237: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
5238: stepName = "profile3.Visible"
5239: profile3.Visible = False
5240: stepName = "helpers.BodyVolume"
5241: volume11 = BodyVolume(doc)
5242: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
5243: array79 = TypedArray("Profile", New Object() {profile3})
5244: model = doc.Models.AddFiniteExtrudedProtrusion(1, array79, PlaneSide(plane1, 2, 2), 0.01)
5245: stepName = "helpers.CheckFeature"
5246: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
5247: stepName = "model.ExtrudedProtrusions.Item"
5248: feature12 = model.ExtrudedProtrusions.Item(1)
5249: stepName = "helpers.ApplyAppearance"
5250: ApplyAppearance(doc, model, "red", "model")
5251: stepName = "helpers.ApplyAppearance"
5252: ApplyAppearance(doc, model, "red", "model")
5253: stepName = "helpers.FaceAt"
5254: face13 = FaceAt(model, 0.0, 0.0, 0.01, 0, 0, 1)
5255: stepName = "helpers.ApplyAppearance"
5256: ApplyAppearance(doc, face13, "blue", "face")
            Case "P16a"
5258: stepName = "helpers.BasePlane"
5259: plane1 = BasePlane(doc, "XY")
5260: stepName = "doc.ProfileSets.Add"
5261: ps2 = doc.ProfileSets.Add()
5262: stepName = "ps2.Profiles.Add"
5263: profile3 = ps2.Profiles.Add(plane1)
5264: stepName = "profile3.Circles2d.AddByCenterRadius"
5265: circle4 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), 0.0025)
5266: stepName = "profile3.Relations2d.AddFix"
5267: profile3.Relations2d.AddFix(circle4)
5268: stepName = "profile3.Dimensions.Constraint"
5269: profile3.Dimensions.Constraint = False
5270: stepName = "profile3.Dimensions.AddCircularDiameter"
5271: dimension5 = profile3.Dimensions.AddCircularDiameter(circle4)
5272: stepName = "profile3.End"
5273: validation6 = profile3.[End](12)
5274: If CInt(validation6) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation6))
5275: stepName = "profile3.Visible"
5276: profile3.Visible = False
5277: stepName = "helpers.BodyVolume"
5278: volume7 = BodyVolume(doc)
5279: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
5280: array80 = TypedArray("Profile", New Object() {profile3})
5281: model = doc.Models.AddFiniteExtrudedProtrusion(1, array80, PlaneSide(plane1, 2, 2), 0.02)
5282: stepName = "helpers.CheckFeature"
5283: CheckFeature(doc, model, volume7, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
5284: stepName = "model.ExtrudedProtrusions.Item"
5285: feature8 = model.ExtrudedProtrusions.Item(1)
            Case "S01a"
5287: stepName = "helpers.BasePlane"
5288: plane1 = BasePlane(doc, "XY")
5289: stepName = "doc.ProfileSets.Add"
5290: ps2 = doc.ProfileSets.Add()
5291: stepName = "ps2.Profiles.Add"
5292: profile3 = ps2.Profiles.Add(plane1)
5293: stepName = "profile3.Lines2d.AddBy2Points"
5294: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
5295: stepName = "profile3.Lines2d.AddBy2Points"
5296: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
5297: stepName = "profile3.Lines2d.AddBy2Points"
5298: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
5299: stepName = "profile3.Lines2d.AddBy2Points"
5300: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
5301: stepName = "profile3.Relations2d.AddKeypoint"
5302: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
5303: stepName = "profile3.Relations2d.AddKeypoint"
5304: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
5305: stepName = "profile3.Relations2d.AddKeypoint"
5306: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
5307: stepName = "profile3.Relations2d.AddKeypoint"
5308: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
5309: stepName = "profile3.Relations2d.AddFix"
5310: profile3.Relations2d.AddFix(line4)
5311: stepName = "profile3.Relations2d.AddFix"
5312: profile3.Relations2d.AddFix(line6)
5313: stepName = "profile3.Dimensions.Constraint"
5314: profile3.Dimensions.Constraint = False
5315: stepName = "profile3.Dimensions.AddLength"
5316: dimension8 = profile3.Dimensions.AddLength(line4)
5317: stepName = "profile3.Dimensions.AddLength"
5318: dimension9 = profile3.Dimensions.AddLength(line5)
5319: stepName = "profile3.End"
5320: validation10 = profile3.[End](12)
5321: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
5322: stepName = "profile3.Visible"
5323: profile3.Visible = False
5324: stepName = "doc.SetGlobalParameter"
5325: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
5326: stepName = "doc.SetGlobalParameter"
5327: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
5328: stepName = "doc.SetGlobalParameter"
5329: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
5330: stepName = "helpers.BodyVolume"
5331: volume11 = BodyVolume(doc)
5332: stepName = "doc.Models.AddBaseTab"
5333: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
5334: stepName = "helpers.CheckFeature"
5335: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
            Case "S01b"
5337: stepName = "helpers.BasePlane"
5338: plane1 = BasePlane(doc, "XY")
5339: stepName = "doc.ProfileSets.Add"
5340: ps2 = doc.ProfileSets.Add()
5341: stepName = "ps2.Profiles.Add"
5342: profile3 = ps2.Profiles.Add(plane1)
5343: stepName = "profile3.Lines2d.AddBy2Points"
5344: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
5345: stepName = "profile3.Lines2d.AddBy2Points"
5346: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
5347: stepName = "profile3.Lines2d.AddBy2Points"
5348: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
5349: stepName = "profile3.Lines2d.AddBy2Points"
5350: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
5351: stepName = "profile3.Relations2d.AddKeypoint"
5352: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
5353: stepName = "profile3.Relations2d.AddKeypoint"
5354: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
5355: stepName = "profile3.Relations2d.AddKeypoint"
5356: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
5357: stepName = "profile3.Relations2d.AddKeypoint"
5358: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
5359: stepName = "profile3.Relations2d.AddFix"
5360: profile3.Relations2d.AddFix(line4)
5361: stepName = "profile3.Relations2d.AddFix"
5362: profile3.Relations2d.AddFix(line6)
5363: stepName = "profile3.Dimensions.Constraint"
5364: profile3.Dimensions.Constraint = False
5365: stepName = "profile3.Dimensions.AddLength"
5366: dimension8 = profile3.Dimensions.AddLength(line4)
5367: stepName = "profile3.Dimensions.AddLength"
5368: dimension9 = profile3.Dimensions.AddLength(line5)
5369: stepName = "profile3.End"
5370: validation10 = profile3.[End](12)
5371: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
5372: stepName = "profile3.Visible"
5373: profile3.Visible = False
5374: stepName = "doc.SetGlobalParameter"
5375: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.0025)
5376: stepName = "doc.SetGlobalParameter"
5377: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
5378: stepName = "doc.SetGlobalParameter"
5379: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
5380: stepName = "helpers.BodyVolume"
5381: volume11 = BodyVolume(doc)
5382: stepName = "doc.Models.AddBaseTab"
5383: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
5384: stepName = "helpers.CheckFeature"
5385: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
            Case "S02a"
5387: stepName = "helpers.BasePlane"
5388: plane1 = BasePlane(doc, "XY")
5389: stepName = "doc.ProfileSets.Add"
5390: ps2 = doc.ProfileSets.Add()
5391: stepName = "ps2.Profiles.Add"
5392: profile3 = ps2.Profiles.Add(plane1)
5393: stepName = "profile3.Lines2d.AddBy2Points"
5394: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
5395: stepName = "profile3.Lines2d.AddBy2Points"
5396: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
5397: stepName = "profile3.Lines2d.AddBy2Points"
5398: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
5399: stepName = "profile3.Lines2d.AddBy2Points"
5400: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
5401: stepName = "profile3.Relations2d.AddKeypoint"
5402: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
5403: stepName = "profile3.Relations2d.AddKeypoint"
5404: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
5405: stepName = "profile3.Relations2d.AddKeypoint"
5406: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
5407: stepName = "profile3.Relations2d.AddKeypoint"
5408: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
5409: stepName = "profile3.Relations2d.AddFix"
5410: profile3.Relations2d.AddFix(line4)
5411: stepName = "profile3.Relations2d.AddFix"
5412: profile3.Relations2d.AddFix(line6)
5413: stepName = "profile3.Dimensions.Constraint"
5414: profile3.Dimensions.Constraint = False
5415: stepName = "profile3.Dimensions.AddLength"
5416: dimension8 = profile3.Dimensions.AddLength(line4)
5417: stepName = "profile3.Dimensions.AddLength"
5418: dimension9 = profile3.Dimensions.AddLength(line5)
5419: stepName = "profile3.End"
5420: validation10 = profile3.[End](12)
5421: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
5422: stepName = "profile3.Visible"
5423: profile3.Visible = False
5424: stepName = "doc.SetGlobalParameter"
5425: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
5426: stepName = "doc.SetGlobalParameter"
5427: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
5428: stepName = "doc.SetGlobalParameter"
5429: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
5430: stepName = "helpers.BodyVolume"
5431: volume11 = BodyVolume(doc)
5432: stepName = "doc.Models.AddBaseTab"
5433: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
5434: stepName = "helpers.CheckFeature"
5435: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
5436: stepName = "helpers.EdgeAt"
5437: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
5438: stepName = "helpers.FlangeDiagnostic"
5439: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
5440: stepName = "helpers.BodyVolume"
5441: volume15 = BodyVolume(doc)
5442: stepName = "model.MultiEdgeFlanges.Add"
5443: array81 = TypedArray("Object", New Object() {edge12})
5444: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array81, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
5445: stepName = "helpers.CheckFeature"
5446: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
            Case "S02b"
5448: stepName = "helpers.BasePlane"
5449: plane1 = BasePlane(doc, "XY")
5450: stepName = "doc.ProfileSets.Add"
5451: ps2 = doc.ProfileSets.Add()
5452: stepName = "ps2.Profiles.Add"
5453: profile3 = ps2.Profiles.Add(plane1)
5454: stepName = "profile3.Lines2d.AddBy2Points"
5455: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
5456: stepName = "profile3.Lines2d.AddBy2Points"
5457: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
5458: stepName = "profile3.Lines2d.AddBy2Points"
5459: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
5460: stepName = "profile3.Lines2d.AddBy2Points"
5461: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
5462: stepName = "profile3.Relations2d.AddKeypoint"
5463: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
5464: stepName = "profile3.Relations2d.AddKeypoint"
5465: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
5466: stepName = "profile3.Relations2d.AddKeypoint"
5467: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
5468: stepName = "profile3.Relations2d.AddKeypoint"
5469: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
5470: stepName = "profile3.Relations2d.AddFix"
5471: profile3.Relations2d.AddFix(line4)
5472: stepName = "profile3.Relations2d.AddFix"
5473: profile3.Relations2d.AddFix(line6)
5474: stepName = "profile3.Dimensions.Constraint"
5475: profile3.Dimensions.Constraint = False
5476: stepName = "profile3.Dimensions.AddLength"
5477: dimension8 = profile3.Dimensions.AddLength(line4)
5478: stepName = "profile3.Dimensions.AddLength"
5479: dimension9 = profile3.Dimensions.AddLength(line5)
5480: stepName = "profile3.End"
5481: validation10 = profile3.[End](12)
5482: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
5483: stepName = "profile3.Visible"
5484: profile3.Visible = False
5485: stepName = "doc.SetGlobalParameter"
5486: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
5487: stepName = "doc.SetGlobalParameter"
5488: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
5489: stepName = "doc.SetGlobalParameter"
5490: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
5491: stepName = "helpers.BodyVolume"
5492: volume11 = BodyVolume(doc)
5493: stepName = "doc.Models.AddBaseTab"
5494: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
5495: stepName = "helpers.CheckFeature"
5496: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
5497: stepName = "helpers.EdgeAt"
5498: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
5499: stepName = "helpers.FlangeDiagnostic"
5500: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.025, 0.001, 0.44, 1.5707963267948966)
5501: stepName = "helpers.BodyVolume"
5502: volume15 = BodyVolume(doc)
5503: stepName = "model.MultiEdgeFlanges.Add"
5504: array82 = TypedArray("Object", New Object() {edge12})
5505: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array82, 2, 0.025, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
5506: stepName = "helpers.CheckFeature"
5507: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
            Case "S02c"
5509: stepName = "helpers.BasePlane"
5510: plane1 = BasePlane(doc, "XY")
5511: stepName = "doc.ProfileSets.Add"
5512: ps2 = doc.ProfileSets.Add()
5513: stepName = "ps2.Profiles.Add"
5514: profile3 = ps2.Profiles.Add(plane1)
5515: stepName = "profile3.Lines2d.AddBy2Points"
5516: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
5517: stepName = "profile3.Lines2d.AddBy2Points"
5518: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
5519: stepName = "profile3.Lines2d.AddBy2Points"
5520: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
5521: stepName = "profile3.Lines2d.AddBy2Points"
5522: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
5523: stepName = "profile3.Relations2d.AddKeypoint"
5524: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
5525: stepName = "profile3.Relations2d.AddKeypoint"
5526: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
5527: stepName = "profile3.Relations2d.AddKeypoint"
5528: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
5529: stepName = "profile3.Relations2d.AddKeypoint"
5530: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
5531: stepName = "profile3.Relations2d.AddFix"
5532: profile3.Relations2d.AddFix(line4)
5533: stepName = "profile3.Relations2d.AddFix"
5534: profile3.Relations2d.AddFix(line6)
5535: stepName = "profile3.Dimensions.Constraint"
5536: profile3.Dimensions.Constraint = False
5537: stepName = "profile3.Dimensions.AddLength"
5538: dimension8 = profile3.Dimensions.AddLength(line4)
5539: stepName = "profile3.Dimensions.AddLength"
5540: dimension9 = profile3.Dimensions.AddLength(line5)
5541: stepName = "profile3.End"
5542: validation10 = profile3.[End](12)
5543: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
5544: stepName = "profile3.Visible"
5545: profile3.Visible = False
5546: stepName = "doc.SetGlobalParameter"
5547: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
5548: stepName = "doc.SetGlobalParameter"
5549: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
5550: stepName = "doc.SetGlobalParameter"
5551: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
5552: stepName = "helpers.BodyVolume"
5553: volume11 = BodyVolume(doc)
5554: stepName = "doc.Models.AddBaseTab"
5555: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
5556: stepName = "helpers.CheckFeature"
5557: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
5558: stepName = "helpers.EdgeAt"
5559: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
5560: stepName = "helpers.FlangeDiagnostic"
5561: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.0471975511965976)
5562: stepName = "helpers.BodyVolume"
5563: volume15 = BodyVolume(doc)
5564: stepName = "model.MultiEdgeFlanges.Add"
5565: array83 = TypedArray("Object", New Object() {edge12})
5566: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array83, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.0471975511965976, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
5567: stepName = "helpers.CheckFeature"
5568: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
            Case "S02d"
5570: stepName = "helpers.BasePlane"
5571: plane1 = BasePlane(doc, "XY")
5572: stepName = "doc.ProfileSets.Add"
5573: ps2 = doc.ProfileSets.Add()
5574: stepName = "ps2.Profiles.Add"
5575: profile3 = ps2.Profiles.Add(plane1)
5576: stepName = "profile3.Lines2d.AddBy2Points"
5577: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
5578: stepName = "profile3.Lines2d.AddBy2Points"
5579: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
5580: stepName = "profile3.Lines2d.AddBy2Points"
5581: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
5582: stepName = "profile3.Lines2d.AddBy2Points"
5583: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
5584: stepName = "profile3.Relations2d.AddKeypoint"
5585: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
5586: stepName = "profile3.Relations2d.AddKeypoint"
5587: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
5588: stepName = "profile3.Relations2d.AddKeypoint"
5589: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
5590: stepName = "profile3.Relations2d.AddKeypoint"
5591: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
5592: stepName = "profile3.Relations2d.AddFix"
5593: profile3.Relations2d.AddFix(line4)
5594: stepName = "profile3.Relations2d.AddFix"
5595: profile3.Relations2d.AddFix(line6)
5596: stepName = "profile3.Dimensions.Constraint"
5597: profile3.Dimensions.Constraint = False
5598: stepName = "profile3.Dimensions.AddLength"
5599: dimension8 = profile3.Dimensions.AddLength(line4)
5600: stepName = "profile3.Dimensions.AddLength"
5601: dimension9 = profile3.Dimensions.AddLength(line5)
5602: stepName = "profile3.End"
5603: validation10 = profile3.[End](12)
5604: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
5605: stepName = "profile3.Visible"
5606: profile3.Visible = False
5607: stepName = "doc.SetGlobalParameter"
5608: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
5609: stepName = "doc.SetGlobalParameter"
5610: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
5611: stepName = "doc.SetGlobalParameter"
5612: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
5613: stepName = "helpers.BodyVolume"
5614: volume11 = BodyVolume(doc)
5615: stepName = "doc.Models.AddBaseTab"
5616: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
5617: stepName = "helpers.CheckFeature"
5618: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
5619: stepName = "helpers.EdgeAt"
5620: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
5621: stepName = "helpers.FlangeDiagnostic"
5622: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
5623: stepName = "helpers.BodyVolume"
5624: volume15 = BodyVolume(doc)
5625: stepName = "model.MultiEdgeFlanges.Add"
5626: array84 = TypedArray("Object", New Object() {edge12})
5627: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array84, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igInsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
5628: stepName = "helpers.CheckFeature"
5629: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
            Case "S02e"
5631: stepName = "helpers.BasePlane"
5632: plane1 = BasePlane(doc, "XY")
5633: stepName = "doc.ProfileSets.Add"
5634: ps2 = doc.ProfileSets.Add()
5635: stepName = "ps2.Profiles.Add"
5636: profile3 = ps2.Profiles.Add(plane1)
5637: stepName = "profile3.Lines2d.AddBy2Points"
5638: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
5639: stepName = "profile3.Lines2d.AddBy2Points"
5640: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
5641: stepName = "profile3.Lines2d.AddBy2Points"
5642: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
5643: stepName = "profile3.Lines2d.AddBy2Points"
5644: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
5645: stepName = "profile3.Relations2d.AddKeypoint"
5646: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
5647: stepName = "profile3.Relations2d.AddKeypoint"
5648: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
5649: stepName = "profile3.Relations2d.AddKeypoint"
5650: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
5651: stepName = "profile3.Relations2d.AddKeypoint"
5652: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
5653: stepName = "profile3.Relations2d.AddFix"
5654: profile3.Relations2d.AddFix(line4)
5655: stepName = "profile3.Relations2d.AddFix"
5656: profile3.Relations2d.AddFix(line6)
5657: stepName = "profile3.Dimensions.Constraint"
5658: profile3.Dimensions.Constraint = False
5659: stepName = "profile3.Dimensions.AddLength"
5660: dimension8 = profile3.Dimensions.AddLength(line4)
5661: stepName = "profile3.Dimensions.AddLength"
5662: dimension9 = profile3.Dimensions.AddLength(line5)
5663: stepName = "profile3.End"
5664: validation10 = profile3.[End](12)
5665: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
5666: stepName = "profile3.Visible"
5667: profile3.Visible = False
5668: stepName = "doc.SetGlobalParameter"
5669: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
5670: stepName = "doc.SetGlobalParameter"
5671: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
5672: stepName = "doc.SetGlobalParameter"
5673: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
5674: stepName = "helpers.BodyVolume"
5675: volume11 = BodyVolume(doc)
5676: stepName = "doc.Models.AddBaseTab"
5677: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
5678: stepName = "helpers.CheckFeature"
5679: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
5680: stepName = "helpers.EdgeAt"
5681: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
5682: stepName = "helpers.FlangeDiagnostic"
5683: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
5684: stepName = "helpers.BodyVolume"
5685: volume15 = BodyVolume(doc)
5686: stepName = "model.MultiEdgeFlanges.Add"
5687: array85 = TypedArray("Object", New Object() {edge12})
5688: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array85, 2, 0.02, ApiConstant("FeaturePropertyConstants", "igOutside"), System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
5689: stepName = "helpers.CheckFeature"
5690: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
            Case "S02f"
5692: stepName = "helpers.BasePlane"
5693: plane1 = BasePlane(doc, "XY")
5694: stepName = "doc.ProfileSets.Add"
5695: ps2 = doc.ProfileSets.Add()
5696: stepName = "ps2.Profiles.Add"
5697: profile3 = ps2.Profiles.Add(plane1)
5698: stepName = "profile3.Lines2d.AddBy2Points"
5699: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
5700: stepName = "profile3.Lines2d.AddBy2Points"
5701: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
5702: stepName = "profile3.Lines2d.AddBy2Points"
5703: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
5704: stepName = "profile3.Lines2d.AddBy2Points"
5705: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
5706: stepName = "profile3.Relations2d.AddKeypoint"
5707: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
5708: stepName = "profile3.Relations2d.AddKeypoint"
5709: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
5710: stepName = "profile3.Relations2d.AddKeypoint"
5711: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
5712: stepName = "profile3.Relations2d.AddKeypoint"
5713: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
5714: stepName = "profile3.Relations2d.AddFix"
5715: profile3.Relations2d.AddFix(line4)
5716: stepName = "profile3.Relations2d.AddFix"
5717: profile3.Relations2d.AddFix(line6)
5718: stepName = "profile3.Dimensions.Constraint"
5719: profile3.Dimensions.Constraint = False
5720: stepName = "profile3.Dimensions.AddLength"
5721: dimension8 = profile3.Dimensions.AddLength(line4)
5722: stepName = "profile3.Dimensions.AddLength"
5723: dimension9 = profile3.Dimensions.AddLength(line5)
5724: stepName = "profile3.End"
5725: validation10 = profile3.[End](12)
5726: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
5727: stepName = "profile3.Visible"
5728: profile3.Visible = False
5729: stepName = "doc.SetGlobalParameter"
5730: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
5731: stepName = "doc.SetGlobalParameter"
5732: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
5733: stepName = "doc.SetGlobalParameter"
5734: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
5735: stepName = "helpers.BodyVolume"
5736: volume11 = BodyVolume(doc)
5737: stepName = "doc.Models.AddBaseTab"
5738: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
5739: stepName = "helpers.CheckFeature"
5740: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
5741: stepName = "helpers.EdgeAt"
5742: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
5743: stepName = "helpers.FlangeExtent"
5744: extent13 = FlangeExtent(edge12, "width")
5745: stepName = "helpers.FlangeWidth1"
5746: width114 = FlangeWidth1(edge12, "width", 0.02, 0.05)
5747: stepName = "helpers.FlangeWidth2"
5748: width215 = FlangeWidth2(edge12, "width", 0.02, 0.05)
5749: stepName = "helpers.FlangeDiagnostic"
5750: diagnostic16 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
5751: stepName = "helpers.BodyVolume"
5752: volume18 = BodyVolume(doc)
5753: stepName = "model.MultiEdgeFlanges.Add"
5754: array86 = TypedArray("Object", New Object() {edge12})
5755: flange17 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array86, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, extent13, width114, width215, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
5756: stepName = "helpers.CheckFeature"
5757: CheckFeature(doc, flange17, volume18, "add", "model.MultiEdgeFlanges.Add", False)
5758: stepName = "helpers.PartialFlange"
5759: PartialFlange(doc, model, 0.02, 0.05, -1.0)
            Case "S02g"
5761: stepName = "helpers.BasePlane"
5762: plane1 = BasePlane(doc, "XY")
5763: stepName = "doc.ProfileSets.Add"
5764: ps2 = doc.ProfileSets.Add()
5765: stepName = "ps2.Profiles.Add"
5766: profile3 = ps2.Profiles.Add(plane1)
5767: stepName = "profile3.Lines2d.AddBy2Points"
5768: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
5769: stepName = "profile3.Lines2d.AddBy2Points"
5770: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
5771: stepName = "profile3.Lines2d.AddBy2Points"
5772: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
5773: stepName = "profile3.Lines2d.AddBy2Points"
5774: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
5775: stepName = "profile3.Relations2d.AddKeypoint"
5776: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
5777: stepName = "profile3.Relations2d.AddKeypoint"
5778: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
5779: stepName = "profile3.Relations2d.AddKeypoint"
5780: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
5781: stepName = "profile3.Relations2d.AddKeypoint"
5782: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
5783: stepName = "profile3.Relations2d.AddFix"
5784: profile3.Relations2d.AddFix(line4)
5785: stepName = "profile3.Relations2d.AddFix"
5786: profile3.Relations2d.AddFix(line6)
5787: stepName = "profile3.Dimensions.Constraint"
5788: profile3.Dimensions.Constraint = False
5789: stepName = "profile3.Dimensions.AddLength"
5790: dimension8 = profile3.Dimensions.AddLength(line4)
5791: stepName = "profile3.Dimensions.AddLength"
5792: dimension9 = profile3.Dimensions.AddLength(line5)
5793: stepName = "profile3.End"
5794: validation10 = profile3.[End](12)
5795: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
5796: stepName = "profile3.Visible"
5797: profile3.Visible = False
5798: stepName = "doc.SetGlobalParameter"
5799: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
5800: stepName = "doc.SetGlobalParameter"
5801: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
5802: stepName = "doc.SetGlobalParameter"
5803: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
5804: stepName = "helpers.BodyVolume"
5805: volume11 = BodyVolume(doc)
5806: stepName = "doc.Models.AddBaseTab"
5807: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
5808: stepName = "helpers.CheckFeature"
5809: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
5810: stepName = "helpers.EdgeAt"
5811: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
5812: stepName = "helpers.FlangeExtent"
5813: extent13 = FlangeExtent(edge12, "offset")
5814: stepName = "helpers.FlangeWidth1"
5815: width114 = FlangeWidth1(edge12, "offset", 0.01, 0.03)
5816: stepName = "helpers.FlangeWidth2"
5817: width215 = FlangeWidth2(edge12, "offset", 0.01, 0.03)
5818: stepName = "helpers.FlangeDiagnostic"
5819: diagnostic16 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
5820: stepName = "helpers.BodyVolume"
5821: volume18 = BodyVolume(doc)
5822: stepName = "model.MultiEdgeFlanges.Add"
5823: array87 = TypedArray("Object", New Object() {edge12})
5824: flange17 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array87, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, extent13, width114, width215, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
5825: stepName = "helpers.CheckFeature"
5826: CheckFeature(doc, flange17, volume18, "add", "model.MultiEdgeFlanges.Add", False)
5827: stepName = "helpers.PartialFlange"
5828: PartialFlange(doc, model, 0.01, -1.0, 0.03)
            Case "S02h"
5830: stepName = "helpers.BasePlane"
5831: plane1 = BasePlane(doc, "XY")
5832: stepName = "doc.ProfileSets.Add"
5833: ps2 = doc.ProfileSets.Add()
5834: stepName = "ps2.Profiles.Add"
5835: profile3 = ps2.Profiles.Add(plane1)
5836: stepName = "profile3.Lines2d.AddBy2Points"
5837: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
5838: stepName = "profile3.Lines2d.AddBy2Points"
5839: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
5840: stepName = "profile3.Lines2d.AddBy2Points"
5841: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
5842: stepName = "profile3.Lines2d.AddBy2Points"
5843: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
5844: stepName = "profile3.Relations2d.AddKeypoint"
5845: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
5846: stepName = "profile3.Relations2d.AddKeypoint"
5847: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
5848: stepName = "profile3.Relations2d.AddKeypoint"
5849: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
5850: stepName = "profile3.Relations2d.AddKeypoint"
5851: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
5852: stepName = "profile3.Relations2d.AddFix"
5853: profile3.Relations2d.AddFix(line4)
5854: stepName = "profile3.Relations2d.AddFix"
5855: profile3.Relations2d.AddFix(line6)
5856: stepName = "profile3.Dimensions.Constraint"
5857: profile3.Dimensions.Constraint = False
5858: stepName = "profile3.Dimensions.AddLength"
5859: dimension8 = profile3.Dimensions.AddLength(line4)
5860: stepName = "profile3.Dimensions.AddLength"
5861: dimension9 = profile3.Dimensions.AddLength(line5)
5862: stepName = "profile3.End"
5863: validation10 = profile3.[End](12)
5864: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
5865: stepName = "profile3.Visible"
5866: profile3.Visible = False
5867: stepName = "doc.SetGlobalParameter"
5868: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
5869: stepName = "doc.SetGlobalParameter"
5870: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
5871: stepName = "doc.SetGlobalParameter"
5872: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
5873: stepName = "helpers.BodyVolume"
5874: volume11 = BodyVolume(doc)
5875: stepName = "doc.Models.AddBaseTab"
5876: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
5877: stepName = "helpers.CheckFeature"
5878: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
5879: stepName = "helpers.EdgeAt"
5880: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
5881: stepName = "helpers.FlangeDiagnostic"
5882: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
5883: stepName = "helpers.BodyVolume"
5884: volume15 = BodyVolume(doc)
5885: stepName = "model.MultiEdgeFlanges.Add"
5886: array88 = TypedArray("Object", New Object() {edge12})
5887: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array88, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
5888: stepName = "helpers.CheckFeature"
5889: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
5890: stepName = "helpers.FlangeRelief"
5891: FlangeRelief(flange14, "default", -1.0, 0.001)
            Case "S03a"
5893: stepName = "helpers.BasePlane"
5894: plane1 = BasePlane(doc, "XY")
5895: stepName = "doc.ProfileSets.Add"
5896: ps2 = doc.ProfileSets.Add()
5897: stepName = "ps2.Profiles.Add"
5898: profile3 = ps2.Profiles.Add(plane1)
5899: stepName = "profile3.Lines2d.AddBy2Points"
5900: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
5901: stepName = "profile3.Lines2d.AddBy2Points"
5902: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
5903: stepName = "profile3.Lines2d.AddBy2Points"
5904: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
5905: stepName = "profile3.Lines2d.AddBy2Points"
5906: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
5907: stepName = "profile3.Relations2d.AddKeypoint"
5908: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
5909: stepName = "profile3.Relations2d.AddKeypoint"
5910: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
5911: stepName = "profile3.Relations2d.AddKeypoint"
5912: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
5913: stepName = "profile3.Relations2d.AddKeypoint"
5914: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
5915: stepName = "profile3.Relations2d.AddFix"
5916: profile3.Relations2d.AddFix(line4)
5917: stepName = "profile3.Relations2d.AddFix"
5918: profile3.Relations2d.AddFix(line6)
5919: stepName = "profile3.Dimensions.Constraint"
5920: profile3.Dimensions.Constraint = False
5921: stepName = "profile3.Dimensions.AddLength"
5922: dimension8 = profile3.Dimensions.AddLength(line4)
5923: stepName = "profile3.Dimensions.AddLength"
5924: dimension9 = profile3.Dimensions.AddLength(line5)
5925: stepName = "profile3.End"
5926: validation10 = profile3.[End](12)
5927: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
5928: stepName = "profile3.Visible"
5929: profile3.Visible = False
5930: stepName = "doc.SetGlobalParameter"
5931: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
5932: stepName = "doc.SetGlobalParameter"
5933: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
5934: stepName = "doc.SetGlobalParameter"
5935: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
5936: stepName = "helpers.BodyVolume"
5937: volume11 = BodyVolume(doc)
5938: stepName = "doc.Models.AddBaseTab"
5939: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
5940: stepName = "helpers.CheckFeature"
5941: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
5942: stepName = "helpers.BodyVolume"
5943: volume12 = BodyVolume(doc)
5944: stepName = "helpers.MultiFlange"
5945: corner13 = MultiFlange(doc, model, "{""edges"":[{""edge"":{""through"":[50,60,2],""dir"":""X""}},{""edge"":{""through"":[100,30,2],""dir"":""Y""}}],""height"":20,""angle"":90,""direction"":""+Z"",""height_datum"":""default"",""bend_position"":""default"",""bend_radius"":1,""corner_relief"":""round"",""corner_relief_size"":4,""corner_gap"":0.5}", 0.002, 0.001, 0.44)
5946: stepName = "helpers.CheckFeature"
5947: CheckFeature(doc, corner13, volume12, "add", "multi-edge flange", False)
            Case "S03b"
5949: stepName = "helpers.BasePlane"
5950: plane1 = BasePlane(doc, "XY")
5951: stepName = "doc.ProfileSets.Add"
5952: ps2 = doc.ProfileSets.Add()
5953: stepName = "ps2.Profiles.Add"
5954: profile3 = ps2.Profiles.Add(plane1)
5955: stepName = "profile3.Lines2d.AddBy2Points"
5956: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
5957: stepName = "profile3.Lines2d.AddBy2Points"
5958: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
5959: stepName = "profile3.Lines2d.AddBy2Points"
5960: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
5961: stepName = "profile3.Lines2d.AddBy2Points"
5962: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
5963: stepName = "profile3.Relations2d.AddKeypoint"
5964: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
5965: stepName = "profile3.Relations2d.AddKeypoint"
5966: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
5967: stepName = "profile3.Relations2d.AddKeypoint"
5968: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
5969: stepName = "profile3.Relations2d.AddKeypoint"
5970: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
5971: stepName = "profile3.Relations2d.AddFix"
5972: profile3.Relations2d.AddFix(line4)
5973: stepName = "profile3.Relations2d.AddFix"
5974: profile3.Relations2d.AddFix(line6)
5975: stepName = "profile3.Dimensions.Constraint"
5976: profile3.Dimensions.Constraint = False
5977: stepName = "profile3.Dimensions.AddLength"
5978: dimension8 = profile3.Dimensions.AddLength(line4)
5979: stepName = "profile3.Dimensions.AddLength"
5980: dimension9 = profile3.Dimensions.AddLength(line5)
5981: stepName = "profile3.End"
5982: validation10 = profile3.[End](12)
5983: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
5984: stepName = "profile3.Visible"
5985: profile3.Visible = False
5986: stepName = "doc.SetGlobalParameter"
5987: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
5988: stepName = "doc.SetGlobalParameter"
5989: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
5990: stepName = "doc.SetGlobalParameter"
5991: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
5992: stepName = "helpers.BodyVolume"
5993: volume11 = BodyVolume(doc)
5994: stepName = "doc.Models.AddBaseTab"
5995: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
5996: stepName = "helpers.CheckFeature"
5997: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
5998: stepName = "helpers.BodyVolume"
5999: volume12 = BodyVolume(doc)
6000: stepName = "helpers.MultiFlange"
6001: corner13 = MultiFlange(doc, model, "{""edges"":[{""edge"":{""through"":[50,60,2],""dir"":""X""}},{""edge"":{""through"":[100,30,2],""dir"":""Y""}}],""height"":20,""angle"":90,""direction"":""+Z"",""height_datum"":""default"",""bend_position"":""default"",""bend_radius"":1,""corner_relief"":""square"",""corner_relief_size"":4,""corner_gap"":0.5}", 0.002, 0.001, 0.44)
6002: stepName = "helpers.CheckFeature"
6003: CheckFeature(doc, corner13, volume12, "add", "multi-edge flange", False)
            Case "S03c"
6005: stepName = "helpers.BasePlane"
6006: plane1 = BasePlane(doc, "XY")
6007: stepName = "doc.ProfileSets.Add"
6008: ps2 = doc.ProfileSets.Add()
6009: stepName = "ps2.Profiles.Add"
6010: profile3 = ps2.Profiles.Add(plane1)
6011: stepName = "profile3.Lines2d.AddBy2Points"
6012: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
6013: stepName = "profile3.Lines2d.AddBy2Points"
6014: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
6015: stepName = "profile3.Lines2d.AddBy2Points"
6016: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
6017: stepName = "profile3.Lines2d.AddBy2Points"
6018: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
6019: stepName = "profile3.Relations2d.AddKeypoint"
6020: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
6021: stepName = "profile3.Relations2d.AddKeypoint"
6022: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
6023: stepName = "profile3.Relations2d.AddKeypoint"
6024: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
6025: stepName = "profile3.Relations2d.AddKeypoint"
6026: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
6027: stepName = "profile3.Relations2d.AddFix"
6028: profile3.Relations2d.AddFix(line4)
6029: stepName = "profile3.Relations2d.AddFix"
6030: profile3.Relations2d.AddFix(line6)
6031: stepName = "profile3.Dimensions.Constraint"
6032: profile3.Dimensions.Constraint = False
6033: stepName = "profile3.Dimensions.AddLength"
6034: dimension8 = profile3.Dimensions.AddLength(line4)
6035: stepName = "profile3.Dimensions.AddLength"
6036: dimension9 = profile3.Dimensions.AddLength(line5)
6037: stepName = "profile3.End"
6038: validation10 = profile3.[End](12)
6039: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
6040: stepName = "profile3.Visible"
6041: profile3.Visible = False
6042: stepName = "doc.SetGlobalParameter"
6043: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
6044: stepName = "doc.SetGlobalParameter"
6045: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
6046: stepName = "doc.SetGlobalParameter"
6047: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
6048: stepName = "helpers.BodyVolume"
6049: volume11 = BodyVolume(doc)
6050: stepName = "doc.Models.AddBaseTab"
6051: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
6052: stepName = "helpers.CheckFeature"
6053: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
6054: stepName = "helpers.BodyVolume"
6055: volume12 = BodyVolume(doc)
6056: stepName = "helpers.MultiFlange"
6057: corner13 = MultiFlange(doc, model, "{""edges"":[{""edge"":{""through"":[50,60,2],""dir"":""X""}},{""edge"":{""through"":[100,30,2],""dir"":""Y""}}],""height"":20,""angle"":90,""direction"":""+Z"",""height_datum"":""default"",""bend_position"":""default"",""bend_radius"":1,""corner_relief"":""tear"",""corner_relief_size"":4,""corner_gap"":0.5}", 0.002, 0.001, 0.44)
6058: stepName = "helpers.CheckFeature"
6059: CheckFeature(doc, corner13, volume12, "add", "multi-edge flange", False)
            Case "S03d"
6061: stepName = "helpers.BasePlane"
6062: plane1 = BasePlane(doc, "XY")
6063: stepName = "doc.ProfileSets.Add"
6064: ps2 = doc.ProfileSets.Add()
6065: stepName = "ps2.Profiles.Add"
6066: profile3 = ps2.Profiles.Add(plane1)
6067: stepName = "profile3.Lines2d.AddBy2Points"
6068: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
6069: stepName = "profile3.Lines2d.AddBy2Points"
6070: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
6071: stepName = "profile3.Lines2d.AddBy2Points"
6072: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
6073: stepName = "profile3.Lines2d.AddBy2Points"
6074: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
6075: stepName = "profile3.Relations2d.AddKeypoint"
6076: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
6077: stepName = "profile3.Relations2d.AddKeypoint"
6078: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
6079: stepName = "profile3.Relations2d.AddKeypoint"
6080: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
6081: stepName = "profile3.Relations2d.AddKeypoint"
6082: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
6083: stepName = "profile3.Relations2d.AddFix"
6084: profile3.Relations2d.AddFix(line4)
6085: stepName = "profile3.Relations2d.AddFix"
6086: profile3.Relations2d.AddFix(line6)
6087: stepName = "profile3.Dimensions.Constraint"
6088: profile3.Dimensions.Constraint = False
6089: stepName = "profile3.Dimensions.AddLength"
6090: dimension8 = profile3.Dimensions.AddLength(line4)
6091: stepName = "profile3.Dimensions.AddLength"
6092: dimension9 = profile3.Dimensions.AddLength(line5)
6093: stepName = "profile3.End"
6094: validation10 = profile3.[End](12)
6095: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
6096: stepName = "profile3.Visible"
6097: profile3.Visible = False
6098: stepName = "doc.SetGlobalParameter"
6099: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
6100: stepName = "doc.SetGlobalParameter"
6101: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
6102: stepName = "doc.SetGlobalParameter"
6103: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
6104: stepName = "helpers.BodyVolume"
6105: volume11 = BodyVolume(doc)
6106: stepName = "doc.Models.AddBaseTab"
6107: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
6108: stepName = "helpers.CheckFeature"
6109: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
6110: stepName = "helpers.BodyVolume"
6111: volume12 = BodyVolume(doc)
6112: stepName = "helpers.MultiFlange"
6113: corner13 = MultiFlange(doc, model, "{""edges"":[{""edge"":{""through"":[50,60,2],""dir"":""X""}},{""edge"":{""through"":[100,30,2],""dir"":""Y""}}],""height"":20,""angle"":90,""direction"":""+Z"",""height_datum"":""default"",""bend_position"":""default"",""bend_radius"":1,""corner_relief"":""round"",""corner_relief_size"":5,""corner_gap"":0.5}", 0.002, 0.001, 0.44)
6114: stepName = "helpers.CheckFeature"
6115: CheckFeature(doc, corner13, volume12, "add", "multi-edge flange", False)
            Case "S03e"
6117: stepName = "helpers.BasePlane"
6118: plane1 = BasePlane(doc, "XY")
6119: stepName = "doc.ProfileSets.Add"
6120: ps2 = doc.ProfileSets.Add()
6121: stepName = "ps2.Profiles.Add"
6122: profile3 = ps2.Profiles.Add(plane1)
6123: stepName = "profile3.Lines2d.AddBy2Points"
6124: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
6125: stepName = "profile3.Lines2d.AddBy2Points"
6126: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
6127: stepName = "profile3.Lines2d.AddBy2Points"
6128: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
6129: stepName = "profile3.Lines2d.AddBy2Points"
6130: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
6131: stepName = "profile3.Relations2d.AddKeypoint"
6132: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
6133: stepName = "profile3.Relations2d.AddKeypoint"
6134: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
6135: stepName = "profile3.Relations2d.AddKeypoint"
6136: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
6137: stepName = "profile3.Relations2d.AddKeypoint"
6138: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
6139: stepName = "profile3.Relations2d.AddFix"
6140: profile3.Relations2d.AddFix(line4)
6141: stepName = "profile3.Relations2d.AddFix"
6142: profile3.Relations2d.AddFix(line6)
6143: stepName = "profile3.Dimensions.Constraint"
6144: profile3.Dimensions.Constraint = False
6145: stepName = "profile3.Dimensions.AddLength"
6146: dimension8 = profile3.Dimensions.AddLength(line4)
6147: stepName = "profile3.Dimensions.AddLength"
6148: dimension9 = profile3.Dimensions.AddLength(line5)
6149: stepName = "profile3.End"
6150: validation10 = profile3.[End](12)
6151: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
6152: stepName = "profile3.Visible"
6153: profile3.Visible = False
6154: stepName = "doc.SetGlobalParameter"
6155: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
6156: stepName = "doc.SetGlobalParameter"
6157: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
6158: stepName = "doc.SetGlobalParameter"
6159: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
6160: stepName = "helpers.BodyVolume"
6161: volume11 = BodyVolume(doc)
6162: stepName = "doc.Models.AddBaseTab"
6163: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
6164: stepName = "helpers.CheckFeature"
6165: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
6166: stepName = "helpers.BodyVolume"
6167: volume12 = BodyVolume(doc)
6168: stepName = "helpers.MultiFlange"
6169: corner13 = MultiFlange(doc, model, "{""edges"":[{""edge"":{""through"":[50,60,2],""dir"":""X""}},{""edge"":{""through"":[100,30,2],""dir"":""Y""}}],""height"":20,""angle"":90,""direction"":""+Z"",""height_datum"":""default"",""bend_position"":""default"",""bend_radius"":1,""corner_relief"":""round"",""corner_relief_size"":4,""corner_gap"":0.8}", 0.002, 0.001, 0.44)
6170: stepName = "helpers.CheckFeature"
6171: CheckFeature(doc, corner13, volume12, "add", "multi-edge flange", False)
            Case "S04a"
6173: stepName = "helpers.BasePlane"
6174: plane1 = BasePlane(doc, "XY")
6175: stepName = "doc.ProfileSets.Add"
6176: ps2 = doc.ProfileSets.Add()
6177: stepName = "ps2.Profiles.Add"
6178: profile3 = ps2.Profiles.Add(plane1)
6179: stepName = "profile3.Lines2d.AddBy2Points"
6180: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
6181: stepName = "profile3.Lines2d.AddBy2Points"
6182: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
6183: stepName = "profile3.Lines2d.AddBy2Points"
6184: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
6185: stepName = "profile3.Lines2d.AddBy2Points"
6186: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
6187: stepName = "profile3.Relations2d.AddKeypoint"
6188: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
6189: stepName = "profile3.Relations2d.AddKeypoint"
6190: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
6191: stepName = "profile3.Relations2d.AddKeypoint"
6192: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
6193: stepName = "profile3.Relations2d.AddKeypoint"
6194: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
6195: stepName = "profile3.Relations2d.AddFix"
6196: profile3.Relations2d.AddFix(line4)
6197: stepName = "profile3.Relations2d.AddFix"
6198: profile3.Relations2d.AddFix(line6)
6199: stepName = "profile3.Dimensions.Constraint"
6200: profile3.Dimensions.Constraint = False
6201: stepName = "profile3.Dimensions.AddLength"
6202: dimension8 = profile3.Dimensions.AddLength(line4)
6203: stepName = "profile3.Dimensions.AddLength"
6204: dimension9 = profile3.Dimensions.AddLength(line5)
6205: stepName = "profile3.End"
6206: validation10 = profile3.[End](12)
6207: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
6208: stepName = "profile3.Visible"
6209: profile3.Visible = False
6210: stepName = "doc.SetGlobalParameter"
6211: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
6212: stepName = "doc.SetGlobalParameter"
6213: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
6214: stepName = "doc.SetGlobalParameter"
6215: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
6216: stepName = "helpers.BodyVolume"
6217: volume11 = BodyVolume(doc)
6218: stepName = "doc.Models.AddBaseTab"
6219: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
6220: stepName = "helpers.CheckFeature"
6221: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
6222: stepName = "helpers.EdgeAt"
6223: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
6224: stepName = "helpers.FlangeDiagnostic"
6225: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
6226: stepName = "helpers.BodyVolume"
6227: volume15 = BodyVolume(doc)
6228: stepName = "model.MultiEdgeFlanges.Add"
6229: array89 = TypedArray("Object", New Object() {edge12})
6230: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array89, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
6231: stepName = "helpers.CheckFeature"
6232: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
6233: stepName = "helpers.BodyVolume"
6234: volume16 = BodyVolume(doc)
6235: stepName = "helpers.MakeHem"
6236: hem17 = MakeHem(doc, model, "single", "-Y", 0.001, 0.008, 0.002, 0.44)
6237: stepName = "helpers.CheckFeature"
6238: CheckFeature(doc, hem17, volume16, "add", "hem", False)
            Case "S04b"
6240: stepName = "helpers.BasePlane"
6241: plane1 = BasePlane(doc, "XY")
6242: stepName = "doc.ProfileSets.Add"
6243: ps2 = doc.ProfileSets.Add()
6244: stepName = "ps2.Profiles.Add"
6245: profile3 = ps2.Profiles.Add(plane1)
6246: stepName = "profile3.Lines2d.AddBy2Points"
6247: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
6248: stepName = "profile3.Lines2d.AddBy2Points"
6249: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
6250: stepName = "profile3.Lines2d.AddBy2Points"
6251: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
6252: stepName = "profile3.Lines2d.AddBy2Points"
6253: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
6254: stepName = "profile3.Relations2d.AddKeypoint"
6255: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
6256: stepName = "profile3.Relations2d.AddKeypoint"
6257: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
6258: stepName = "profile3.Relations2d.AddKeypoint"
6259: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
6260: stepName = "profile3.Relations2d.AddKeypoint"
6261: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
6262: stepName = "profile3.Relations2d.AddFix"
6263: profile3.Relations2d.AddFix(line4)
6264: stepName = "profile3.Relations2d.AddFix"
6265: profile3.Relations2d.AddFix(line6)
6266: stepName = "profile3.Dimensions.Constraint"
6267: profile3.Dimensions.Constraint = False
6268: stepName = "profile3.Dimensions.AddLength"
6269: dimension8 = profile3.Dimensions.AddLength(line4)
6270: stepName = "profile3.Dimensions.AddLength"
6271: dimension9 = profile3.Dimensions.AddLength(line5)
6272: stepName = "profile3.End"
6273: validation10 = profile3.[End](12)
6274: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
6275: stepName = "profile3.Visible"
6276: profile3.Visible = False
6277: stepName = "doc.SetGlobalParameter"
6278: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
6279: stepName = "doc.SetGlobalParameter"
6280: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
6281: stepName = "doc.SetGlobalParameter"
6282: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
6283: stepName = "helpers.BodyVolume"
6284: volume11 = BodyVolume(doc)
6285: stepName = "doc.Models.AddBaseTab"
6286: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
6287: stepName = "helpers.CheckFeature"
6288: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
6289: stepName = "helpers.EdgeAt"
6290: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
6291: stepName = "helpers.FlangeDiagnostic"
6292: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
6293: stepName = "helpers.BodyVolume"
6294: volume15 = BodyVolume(doc)
6295: stepName = "model.MultiEdgeFlanges.Add"
6296: array90 = TypedArray("Object", New Object() {edge12})
6297: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array90, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
6298: stepName = "helpers.CheckFeature"
6299: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
6300: stepName = "helpers.BodyVolume"
6301: volume16 = BodyVolume(doc)
6302: stepName = "helpers.MakeHem"
6303: hem17 = MakeHem(doc, model, "single", "-Y", 0.0015, 0.008, 0.002, 0.44)
6304: stepName = "helpers.CheckFeature"
6305: CheckFeature(doc, hem17, volume16, "add", "hem", False)
            Case "S04c"
6307: stepName = "helpers.BasePlane"
6308: plane1 = BasePlane(doc, "XY")
6309: stepName = "doc.ProfileSets.Add"
6310: ps2 = doc.ProfileSets.Add()
6311: stepName = "ps2.Profiles.Add"
6312: profile3 = ps2.Profiles.Add(plane1)
6313: stepName = "profile3.Lines2d.AddBy2Points"
6314: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
6315: stepName = "profile3.Lines2d.AddBy2Points"
6316: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
6317: stepName = "profile3.Lines2d.AddBy2Points"
6318: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
6319: stepName = "profile3.Lines2d.AddBy2Points"
6320: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
6321: stepName = "profile3.Relations2d.AddKeypoint"
6322: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
6323: stepName = "profile3.Relations2d.AddKeypoint"
6324: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
6325: stepName = "profile3.Relations2d.AddKeypoint"
6326: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
6327: stepName = "profile3.Relations2d.AddKeypoint"
6328: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
6329: stepName = "profile3.Relations2d.AddFix"
6330: profile3.Relations2d.AddFix(line4)
6331: stepName = "profile3.Relations2d.AddFix"
6332: profile3.Relations2d.AddFix(line6)
6333: stepName = "profile3.Dimensions.Constraint"
6334: profile3.Dimensions.Constraint = False
6335: stepName = "profile3.Dimensions.AddLength"
6336: dimension8 = profile3.Dimensions.AddLength(line4)
6337: stepName = "profile3.Dimensions.AddLength"
6338: dimension9 = profile3.Dimensions.AddLength(line5)
6339: stepName = "profile3.End"
6340: validation10 = profile3.[End](12)
6341: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
6342: stepName = "profile3.Visible"
6343: profile3.Visible = False
6344: stepName = "doc.SetGlobalParameter"
6345: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
6346: stepName = "doc.SetGlobalParameter"
6347: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
6348: stepName = "doc.SetGlobalParameter"
6349: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
6350: stepName = "helpers.BodyVolume"
6351: volume11 = BodyVolume(doc)
6352: stepName = "doc.Models.AddBaseTab"
6353: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
6354: stepName = "helpers.CheckFeature"
6355: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
6356: stepName = "helpers.EdgeAt"
6357: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
6358: stepName = "helpers.FlangeDiagnostic"
6359: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
6360: stepName = "helpers.BodyVolume"
6361: volume15 = BodyVolume(doc)
6362: stepName = "model.MultiEdgeFlanges.Add"
6363: array91 = TypedArray("Object", New Object() {edge12})
6364: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array91, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
6365: stepName = "helpers.CheckFeature"
6366: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
6367: stepName = "helpers.BodyVolume"
6368: volume16 = BodyVolume(doc)
6369: stepName = "helpers.MakeHem"
6370: hem17 = MakeHem(doc, model, "double", "-Y", -1.0, -1.0, 0.002, 0.44)
6371: stepName = "helpers.CheckFeature"
6372: CheckFeature(doc, hem17, volume16, "add", "hem", False)
            Case "S04d"
6374: stepName = "helpers.BasePlane"
6375: plane1 = BasePlane(doc, "XY")
6376: stepName = "doc.ProfileSets.Add"
6377: ps2 = doc.ProfileSets.Add()
6378: stepName = "ps2.Profiles.Add"
6379: profile3 = ps2.Profiles.Add(plane1)
6380: stepName = "profile3.Lines2d.AddBy2Points"
6381: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
6382: stepName = "profile3.Lines2d.AddBy2Points"
6383: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
6384: stepName = "profile3.Lines2d.AddBy2Points"
6385: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
6386: stepName = "profile3.Lines2d.AddBy2Points"
6387: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
6388: stepName = "profile3.Relations2d.AddKeypoint"
6389: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
6390: stepName = "profile3.Relations2d.AddKeypoint"
6391: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
6392: stepName = "profile3.Relations2d.AddKeypoint"
6393: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
6394: stepName = "profile3.Relations2d.AddKeypoint"
6395: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
6396: stepName = "profile3.Relations2d.AddFix"
6397: profile3.Relations2d.AddFix(line4)
6398: stepName = "profile3.Relations2d.AddFix"
6399: profile3.Relations2d.AddFix(line6)
6400: stepName = "profile3.Dimensions.Constraint"
6401: profile3.Dimensions.Constraint = False
6402: stepName = "profile3.Dimensions.AddLength"
6403: dimension8 = profile3.Dimensions.AddLength(line4)
6404: stepName = "profile3.Dimensions.AddLength"
6405: dimension9 = profile3.Dimensions.AddLength(line5)
6406: stepName = "profile3.End"
6407: validation10 = profile3.[End](12)
6408: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
6409: stepName = "profile3.Visible"
6410: profile3.Visible = False
6411: stepName = "doc.SetGlobalParameter"
6412: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
6413: stepName = "doc.SetGlobalParameter"
6414: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
6415: stepName = "doc.SetGlobalParameter"
6416: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
6417: stepName = "helpers.BodyVolume"
6418: volume11 = BodyVolume(doc)
6419: stepName = "doc.Models.AddBaseTab"
6420: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
6421: stepName = "helpers.CheckFeature"
6422: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
6423: stepName = "helpers.EdgeAt"
6424: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
6425: stepName = "helpers.FlangeDiagnostic"
6426: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
6427: stepName = "helpers.BodyVolume"
6428: volume15 = BodyVolume(doc)
6429: stepName = "model.MultiEdgeFlanges.Add"
6430: array92 = TypedArray("Object", New Object() {edge12})
6431: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array92, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
6432: stepName = "helpers.CheckFeature"
6433: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
6434: stepName = "helpers.BodyVolume"
6435: volume16 = BodyVolume(doc)
6436: stepName = "helpers.MakeHem"
6437: hem17 = MakeHem(doc, model, "teardrop", "-Y", -1.0, -1.0, 0.002, 0.44)
6438: stepName = "helpers.CheckFeature"
6439: CheckFeature(doc, hem17, volume16, "add", "hem", False)
            Case "S04e"
6441: stepName = "helpers.BasePlane"
6442: plane1 = BasePlane(doc, "XY")
6443: stepName = "doc.ProfileSets.Add"
6444: ps2 = doc.ProfileSets.Add()
6445: stepName = "ps2.Profiles.Add"
6446: profile3 = ps2.Profiles.Add(plane1)
6447: stepName = "profile3.Lines2d.AddBy2Points"
6448: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
6449: stepName = "profile3.Lines2d.AddBy2Points"
6450: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
6451: stepName = "profile3.Lines2d.AddBy2Points"
6452: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
6453: stepName = "profile3.Lines2d.AddBy2Points"
6454: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
6455: stepName = "profile3.Relations2d.AddKeypoint"
6456: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
6457: stepName = "profile3.Relations2d.AddKeypoint"
6458: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
6459: stepName = "profile3.Relations2d.AddKeypoint"
6460: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
6461: stepName = "profile3.Relations2d.AddKeypoint"
6462: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
6463: stepName = "profile3.Relations2d.AddFix"
6464: profile3.Relations2d.AddFix(line4)
6465: stepName = "profile3.Relations2d.AddFix"
6466: profile3.Relations2d.AddFix(line6)
6467: stepName = "profile3.Dimensions.Constraint"
6468: profile3.Dimensions.Constraint = False
6469: stepName = "profile3.Dimensions.AddLength"
6470: dimension8 = profile3.Dimensions.AddLength(line4)
6471: stepName = "profile3.Dimensions.AddLength"
6472: dimension9 = profile3.Dimensions.AddLength(line5)
6473: stepName = "profile3.End"
6474: validation10 = profile3.[End](12)
6475: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
6476: stepName = "profile3.Visible"
6477: profile3.Visible = False
6478: stepName = "doc.SetGlobalParameter"
6479: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
6480: stepName = "doc.SetGlobalParameter"
6481: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
6482: stepName = "doc.SetGlobalParameter"
6483: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
6484: stepName = "helpers.BodyVolume"
6485: volume11 = BodyVolume(doc)
6486: stepName = "doc.Models.AddBaseTab"
6487: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
6488: stepName = "helpers.CheckFeature"
6489: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
6490: stepName = "helpers.EdgeAt"
6491: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
6492: stepName = "helpers.FlangeDiagnostic"
6493: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
6494: stepName = "helpers.BodyVolume"
6495: volume15 = BodyVolume(doc)
6496: stepName = "model.MultiEdgeFlanges.Add"
6497: array93 = TypedArray("Object", New Object() {edge12})
6498: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array93, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
6499: stepName = "helpers.CheckFeature"
6500: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
6501: stepName = "helpers.BodyVolume"
6502: volume16 = BodyVolume(doc)
6503: stepName = "helpers.MakeHem"
6504: hem17 = MakeHem(doc, model, "rolled", "-Y", -1.0, -1.0, 0.002, 0.44)
6505: stepName = "helpers.CheckFeature"
6506: CheckFeature(doc, hem17, volume16, "add", "hem", False)
            Case "S04f"
6508: stepName = "helpers.BasePlane"
6509: plane1 = BasePlane(doc, "XY")
6510: stepName = "doc.ProfileSets.Add"
6511: ps2 = doc.ProfileSets.Add()
6512: stepName = "ps2.Profiles.Add"
6513: profile3 = ps2.Profiles.Add(plane1)
6514: stepName = "profile3.Lines2d.AddBy2Points"
6515: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
6516: stepName = "profile3.Lines2d.AddBy2Points"
6517: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
6518: stepName = "profile3.Lines2d.AddBy2Points"
6519: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
6520: stepName = "profile3.Lines2d.AddBy2Points"
6521: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
6522: stepName = "profile3.Relations2d.AddKeypoint"
6523: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
6524: stepName = "profile3.Relations2d.AddKeypoint"
6525: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
6526: stepName = "profile3.Relations2d.AddKeypoint"
6527: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
6528: stepName = "profile3.Relations2d.AddKeypoint"
6529: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
6530: stepName = "profile3.Relations2d.AddFix"
6531: profile3.Relations2d.AddFix(line4)
6532: stepName = "profile3.Relations2d.AddFix"
6533: profile3.Relations2d.AddFix(line6)
6534: stepName = "profile3.Dimensions.Constraint"
6535: profile3.Dimensions.Constraint = False
6536: stepName = "profile3.Dimensions.AddLength"
6537: dimension8 = profile3.Dimensions.AddLength(line4)
6538: stepName = "profile3.Dimensions.AddLength"
6539: dimension9 = profile3.Dimensions.AddLength(line5)
6540: stepName = "profile3.End"
6541: validation10 = profile3.[End](12)
6542: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
6543: stepName = "profile3.Visible"
6544: profile3.Visible = False
6545: stepName = "doc.SetGlobalParameter"
6546: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
6547: stepName = "doc.SetGlobalParameter"
6548: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
6549: stepName = "doc.SetGlobalParameter"
6550: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
6551: stepName = "helpers.BodyVolume"
6552: volume11 = BodyVolume(doc)
6553: stepName = "doc.Models.AddBaseTab"
6554: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
6555: stepName = "helpers.CheckFeature"
6556: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
6557: stepName = "helpers.EdgeAt"
6558: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
6559: stepName = "helpers.FlangeDiagnostic"
6560: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
6561: stepName = "helpers.BodyVolume"
6562: volume15 = BodyVolume(doc)
6563: stepName = "model.MultiEdgeFlanges.Add"
6564: array94 = TypedArray("Object", New Object() {edge12})
6565: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array94, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
6566: stepName = "helpers.CheckFeature"
6567: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
6568: stepName = "helpers.BodyVolume"
6569: volume16 = BodyVolume(doc)
6570: stepName = "helpers.MakeHem"
6571: hem17 = MakeHem(doc, model, "single", "+Y", 0.001, 0.008, 0.002, 0.44)
6572: stepName = "helpers.CheckFeature"
6573: CheckFeature(doc, hem17, volume16, "add", "hem", False)
            Case "S04g"
6575: stepName = "helpers.BasePlane"
6576: plane1 = BasePlane(doc, "XY")
6577: stepName = "doc.ProfileSets.Add"
6578: ps2 = doc.ProfileSets.Add()
6579: stepName = "ps2.Profiles.Add"
6580: profile3 = ps2.Profiles.Add(plane1)
6581: stepName = "profile3.Lines2d.AddBy2Points"
6582: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
6583: stepName = "profile3.Lines2d.AddBy2Points"
6584: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
6585: stepName = "profile3.Lines2d.AddBy2Points"
6586: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
6587: stepName = "profile3.Lines2d.AddBy2Points"
6588: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
6589: stepName = "profile3.Relations2d.AddKeypoint"
6590: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
6591: stepName = "profile3.Relations2d.AddKeypoint"
6592: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
6593: stepName = "profile3.Relations2d.AddKeypoint"
6594: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
6595: stepName = "profile3.Relations2d.AddKeypoint"
6596: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
6597: stepName = "profile3.Relations2d.AddFix"
6598: profile3.Relations2d.AddFix(line4)
6599: stepName = "profile3.Relations2d.AddFix"
6600: profile3.Relations2d.AddFix(line6)
6601: stepName = "profile3.Dimensions.Constraint"
6602: profile3.Dimensions.Constraint = False
6603: stepName = "profile3.Dimensions.AddLength"
6604: dimension8 = profile3.Dimensions.AddLength(line4)
6605: stepName = "profile3.Dimensions.AddLength"
6606: dimension9 = profile3.Dimensions.AddLength(line5)
6607: stepName = "profile3.End"
6608: validation10 = profile3.[End](12)
6609: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
6610: stepName = "profile3.Visible"
6611: profile3.Visible = False
6612: stepName = "doc.SetGlobalParameter"
6613: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
6614: stepName = "doc.SetGlobalParameter"
6615: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
6616: stepName = "doc.SetGlobalParameter"
6617: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
6618: stepName = "helpers.BodyVolume"
6619: volume11 = BodyVolume(doc)
6620: stepName = "doc.Models.AddBaseTab"
6621: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
6622: stepName = "helpers.CheckFeature"
6623: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
6624: stepName = "helpers.EdgeAt"
6625: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
6626: stepName = "helpers.FlangeDiagnostic"
6627: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
6628: stepName = "helpers.BodyVolume"
6629: volume15 = BodyVolume(doc)
6630: stepName = "model.MultiEdgeFlanges.Add"
6631: array95 = TypedArray("Object", New Object() {edge12})
6632: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array95, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
6633: stepName = "helpers.CheckFeature"
6634: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
6635: stepName = "helpers.BodyVolume"
6636: volume16 = BodyVolume(doc)
6637: stepName = "helpers.MakeHem"
6638: hem17 = MakeHem(doc, model, "single", "-Y", 0.001, 0.012, 0.002, 0.44)
6639: stepName = "helpers.CheckFeature"
6640: CheckFeature(doc, hem17, volume16, "add", "hem", False)
            Case "S05a"
6642: stepName = "helpers.BasePlane"
6643: plane1 = BasePlane(doc, "XY")
6644: stepName = "doc.ProfileSets.Add"
6645: ps2 = doc.ProfileSets.Add()
6646: stepName = "ps2.Profiles.Add"
6647: profile3 = ps2.Profiles.Add(plane1)
6648: stepName = "profile3.Lines2d.AddBy2Points"
6649: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
6650: stepName = "profile3.Lines2d.AddBy2Points"
6651: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
6652: stepName = "profile3.Lines2d.AddBy2Points"
6653: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
6654: stepName = "profile3.Lines2d.AddBy2Points"
6655: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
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
6674: stepName = "profile3.End"
6675: validation10 = profile3.[End](12)
6676: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
6677: stepName = "profile3.Visible"
6678: profile3.Visible = False
6679: stepName = "doc.SetGlobalParameter"
6680: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
6681: stepName = "doc.SetGlobalParameter"
6682: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
6683: stepName = "doc.SetGlobalParameter"
6684: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
6685: stepName = "helpers.BodyVolume"
6686: volume11 = BodyVolume(doc)
6687: stepName = "doc.Models.AddBaseTab"
6688: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
6689: stepName = "helpers.CheckFeature"
6690: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
6691: stepName = "helpers.BodyVolume"
6692: volume12 = BodyVolume(doc)
6693: stepName = "helpers.MultiFlange"
6694: corner13 = MultiFlange(doc, model, "{""edges"":[{""edge"":{""through"":[50,60,2],""dir"":""X""}},{""edge"":{""through"":[100,30,2],""dir"":""Y""}}],""height"":20,""angle"":90,""direction"":""+Z"",""height_datum"":""default"",""bend_position"":""default"",""bend_radius"":1,""corner_relief"":""round"",""corner_relief_size"":4,""corner_gap"":0.5}", 0.002, 0.001, 0.44)
6695: stepName = "helpers.CheckFeature"
6696: CheckFeature(doc, corner13, volume12, "add", "multi-edge flange", False)
6697: stepName = "helpers.MakeFlatPattern"
6698: MakeFlatPattern(doc, model)
            Case "S06a"
6700: stepName = "helpers.BasePlane"
6701: plane1 = BasePlane(doc, "XY")
6702: stepName = "doc.ProfileSets.Add"
6703: ps2 = doc.ProfileSets.Add()
6704: stepName = "ps2.Profiles.Add"
6705: profile3 = ps2.Profiles.Add(plane1)
6706: stepName = "profile3.Lines2d.AddBy2Points"
6707: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
6708: stepName = "profile3.Lines2d.AddBy2Points"
6709: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
6710: stepName = "profile3.Lines2d.AddBy2Points"
6711: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
6712: stepName = "profile3.Lines2d.AddBy2Points"
6713: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
6714: stepName = "profile3.Relations2d.AddKeypoint"
6715: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
6716: stepName = "profile3.Relations2d.AddKeypoint"
6717: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
6718: stepName = "profile3.Relations2d.AddKeypoint"
6719: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
6720: stepName = "profile3.Relations2d.AddKeypoint"
6721: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
6722: stepName = "profile3.Relations2d.AddFix"
6723: profile3.Relations2d.AddFix(line4)
6724: stepName = "profile3.Relations2d.AddFix"
6725: profile3.Relations2d.AddFix(line6)
6726: stepName = "profile3.Dimensions.Constraint"
6727: profile3.Dimensions.Constraint = False
6728: stepName = "profile3.Dimensions.AddLength"
6729: dimension8 = profile3.Dimensions.AddLength(line4)
6730: stepName = "profile3.Dimensions.AddLength"
6731: dimension9 = profile3.Dimensions.AddLength(line5)
6732: stepName = "profile3.End"
6733: validation10 = profile3.[End](12)
6734: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
6735: stepName = "profile3.Visible"
6736: profile3.Visible = False
6737: stepName = "doc.SetGlobalParameter"
6738: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
6739: stepName = "doc.SetGlobalParameter"
6740: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
6741: stepName = "doc.SetGlobalParameter"
6742: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
6743: stepName = "helpers.BodyVolume"
6744: volume11 = BodyVolume(doc)
6745: stepName = "doc.Models.AddBaseTab"
6746: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
6747: stepName = "helpers.CheckFeature"
6748: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
6749: stepName = "helpers.EdgeAt"
6750: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
6751: stepName = "helpers.FlangeDiagnostic"
6752: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
6753: stepName = "helpers.BodyVolume"
6754: volume15 = BodyVolume(doc)
6755: stepName = "model.MultiEdgeFlanges.Add"
6756: array96 = TypedArray("Object", New Object() {edge12})
6757: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array96, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), ApiConstant("FlangeFeatureConstants", "seFlangeBendReliefRound"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
6758: stepName = "helpers.CheckFeature"
6759: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
6760: stepName = "helpers.FlangeRelief"
6761: FlangeRelief(flange14, "round", 0.003, -1.0)
            Case "S06b"
6763: stepName = "helpers.BasePlane"
6764: plane1 = BasePlane(doc, "XY")
6765: stepName = "doc.ProfileSets.Add"
6766: ps2 = doc.ProfileSets.Add()
6767: stepName = "ps2.Profiles.Add"
6768: profile3 = ps2.Profiles.Add(plane1)
6769: stepName = "profile3.Lines2d.AddBy2Points"
6770: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
6771: stepName = "profile3.Lines2d.AddBy2Points"
6772: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
6773: stepName = "profile3.Lines2d.AddBy2Points"
6774: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
6775: stepName = "profile3.Lines2d.AddBy2Points"
6776: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
6777: stepName = "profile3.Relations2d.AddKeypoint"
6778: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
6779: stepName = "profile3.Relations2d.AddKeypoint"
6780: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
6781: stepName = "profile3.Relations2d.AddKeypoint"
6782: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
6783: stepName = "profile3.Relations2d.AddKeypoint"
6784: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
6785: stepName = "profile3.Relations2d.AddFix"
6786: profile3.Relations2d.AddFix(line4)
6787: stepName = "profile3.Relations2d.AddFix"
6788: profile3.Relations2d.AddFix(line6)
6789: stepName = "profile3.Dimensions.Constraint"
6790: profile3.Dimensions.Constraint = False
6791: stepName = "profile3.Dimensions.AddLength"
6792: dimension8 = profile3.Dimensions.AddLength(line4)
6793: stepName = "profile3.Dimensions.AddLength"
6794: dimension9 = profile3.Dimensions.AddLength(line5)
6795: stepName = "profile3.End"
6796: validation10 = profile3.[End](12)
6797: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
6798: stepName = "profile3.Visible"
6799: profile3.Visible = False
6800: stepName = "doc.SetGlobalParameter"
6801: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
6802: stepName = "doc.SetGlobalParameter"
6803: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
6804: stepName = "doc.SetGlobalParameter"
6805: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
6806: stepName = "helpers.BodyVolume"
6807: volume11 = BodyVolume(doc)
6808: stepName = "doc.Models.AddBaseTab"
6809: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
6810: stepName = "helpers.CheckFeature"
6811: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
6812: stepName = "helpers.EdgeAt"
6813: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
6814: stepName = "helpers.FlangeDiagnostic"
6815: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
6816: stepName = "helpers.BodyVolume"
6817: volume15 = BodyVolume(doc)
6818: stepName = "model.MultiEdgeFlanges.Add"
6819: array97 = TypedArray("Object", New Object() {edge12})
6820: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array97, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
6821: stepName = "helpers.CheckFeature"
6822: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
6823: stepName = "helpers.FlangeRelief"
6824: FlangeRelief(flange14, "straight", 0.003, -1.0)
            Case "S06c"
6826: stepName = "helpers.BasePlane"
6827: plane1 = BasePlane(doc, "XY")
6828: stepName = "doc.ProfileSets.Add"
6829: ps2 = doc.ProfileSets.Add()
6830: stepName = "ps2.Profiles.Add"
6831: profile3 = ps2.Profiles.Add(plane1)
6832: stepName = "profile3.Lines2d.AddBy2Points"
6833: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
6834: stepName = "profile3.Lines2d.AddBy2Points"
6835: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
6836: stepName = "profile3.Lines2d.AddBy2Points"
6837: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
6838: stepName = "profile3.Lines2d.AddBy2Points"
6839: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
6840: stepName = "profile3.Relations2d.AddKeypoint"
6841: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
6842: stepName = "profile3.Relations2d.AddKeypoint"
6843: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
6844: stepName = "profile3.Relations2d.AddKeypoint"
6845: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
6846: stepName = "profile3.Relations2d.AddKeypoint"
6847: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
6848: stepName = "profile3.Relations2d.AddFix"
6849: profile3.Relations2d.AddFix(line4)
6850: stepName = "profile3.Relations2d.AddFix"
6851: profile3.Relations2d.AddFix(line6)
6852: stepName = "profile3.Dimensions.Constraint"
6853: profile3.Dimensions.Constraint = False
6854: stepName = "profile3.Dimensions.AddLength"
6855: dimension8 = profile3.Dimensions.AddLength(line4)
6856: stepName = "profile3.Dimensions.AddLength"
6857: dimension9 = profile3.Dimensions.AddLength(line5)
6858: stepName = "profile3.End"
6859: validation10 = profile3.[End](12)
6860: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
6861: stepName = "profile3.Visible"
6862: profile3.Visible = False
6863: stepName = "doc.SetGlobalParameter"
6864: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
6865: stepName = "doc.SetGlobalParameter"
6866: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
6867: stepName = "doc.SetGlobalParameter"
6868: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
6869: stepName = "helpers.BodyVolume"
6870: volume11 = BodyVolume(doc)
6871: stepName = "doc.Models.AddBaseTab"
6872: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
6873: stepName = "helpers.CheckFeature"
6874: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
6875: stepName = "helpers.EdgeAt"
6876: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
6877: stepName = "helpers.FlangeDiagnostic"
6878: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
6879: stepName = "helpers.BodyVolume"
6880: volume15 = BodyVolume(doc)
6881: stepName = "model.MultiEdgeFlanges.Add"
6882: array98 = TypedArray("Object", New Object() {edge12})
6883: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array98, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
6884: stepName = "helpers.CheckFeature"
6885: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
6886: stepName = "helpers.FlangeRelief"
6887: FlangeRelief(flange14, "default", 0.003, -1.0)
            Case "S06d"
6889: stepName = "helpers.BasePlane"
6890: plane1 = BasePlane(doc, "XY")
6891: stepName = "doc.ProfileSets.Add"
6892: ps2 = doc.ProfileSets.Add()
6893: stepName = "ps2.Profiles.Add"
6894: profile3 = ps2.Profiles.Add(plane1)
6895: stepName = "profile3.Lines2d.AddBy2Points"
6896: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
6897: stepName = "profile3.Lines2d.AddBy2Points"
6898: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
6899: stepName = "profile3.Lines2d.AddBy2Points"
6900: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
6901: stepName = "profile3.Lines2d.AddBy2Points"
6902: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
6903: stepName = "profile3.Relations2d.AddKeypoint"
6904: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
6905: stepName = "profile3.Relations2d.AddKeypoint"
6906: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
6907: stepName = "profile3.Relations2d.AddKeypoint"
6908: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
6909: stepName = "profile3.Relations2d.AddKeypoint"
6910: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
6911: stepName = "profile3.Relations2d.AddFix"
6912: profile3.Relations2d.AddFix(line4)
6913: stepName = "profile3.Relations2d.AddFix"
6914: profile3.Relations2d.AddFix(line6)
6915: stepName = "profile3.Dimensions.Constraint"
6916: profile3.Dimensions.Constraint = False
6917: stepName = "profile3.Dimensions.AddLength"
6918: dimension8 = profile3.Dimensions.AddLength(line4)
6919: stepName = "profile3.Dimensions.AddLength"
6920: dimension9 = profile3.Dimensions.AddLength(line5)
6921: stepName = "profile3.End"
6922: validation10 = profile3.[End](12)
6923: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
6924: stepName = "profile3.Visible"
6925: profile3.Visible = False
6926: stepName = "doc.SetGlobalParameter"
6927: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
6928: stepName = "doc.SetGlobalParameter"
6929: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
6930: stepName = "doc.SetGlobalParameter"
6931: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
6932: stepName = "helpers.BodyVolume"
6933: volume11 = BodyVolume(doc)
6934: stepName = "doc.Models.AddBaseTab"
6935: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
6936: stepName = "helpers.CheckFeature"
6937: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
6938: stepName = "helpers.EdgeAt"
6939: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
6940: stepName = "helpers.FlangeDiagnostic"
6941: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
6942: stepName = "helpers.BodyVolume"
6943: volume15 = BodyVolume(doc)
6944: stepName = "model.MultiEdgeFlanges.Add"
6945: array99 = TypedArray("Object", New Object() {edge12})
6946: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array99, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), ApiConstant("FlangeFeatureConstants", "seFlangeBendReliefRound"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
6947: stepName = "helpers.CheckFeature"
6948: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
6949: stepName = "helpers.FlangeRelief"
6950: FlangeRelief(flange14, "round", -1.0, -1.0)
            Case "S07a"
6952: stepName = "helpers.BasePlane"
6953: plane1 = BasePlane(doc, "XY")
6954: stepName = "doc.ProfileSets.Add"
6955: ps2 = doc.ProfileSets.Add()
6956: stepName = "ps2.Profiles.Add"
6957: profile3 = ps2.Profiles.Add(plane1)
6958: stepName = "profile3.Lines2d.AddBy2Points"
6959: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
6960: stepName = "profile3.Lines2d.AddBy2Points"
6961: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
6962: stepName = "profile3.Lines2d.AddBy2Points"
6963: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
6964: stepName = "profile3.Lines2d.AddBy2Points"
6965: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
6966: stepName = "profile3.Relations2d.AddKeypoint"
6967: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
6968: stepName = "profile3.Relations2d.AddKeypoint"
6969: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
6970: stepName = "profile3.Relations2d.AddKeypoint"
6971: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
6972: stepName = "profile3.Relations2d.AddKeypoint"
6973: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
6974: stepName = "profile3.Relations2d.AddFix"
6975: profile3.Relations2d.AddFix(line4)
6976: stepName = "profile3.Relations2d.AddFix"
6977: profile3.Relations2d.AddFix(line6)
6978: stepName = "profile3.Dimensions.Constraint"
6979: profile3.Dimensions.Constraint = False
6980: stepName = "profile3.Dimensions.AddLength"
6981: dimension8 = profile3.Dimensions.AddLength(line4)
6982: stepName = "profile3.Dimensions.AddLength"
6983: dimension9 = profile3.Dimensions.AddLength(line5)
6984: stepName = "profile3.End"
6985: validation10 = profile3.[End](12)
6986: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
6987: stepName = "profile3.Visible"
6988: profile3.Visible = False
6989: stepName = "doc.SetGlobalParameter"
6990: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
6991: stepName = "doc.SetGlobalParameter"
6992: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
6993: stepName = "doc.SetGlobalParameter"
6994: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
6995: stepName = "helpers.BodyVolume"
6996: volume11 = BodyVolume(doc)
6997: stepName = "doc.Models.AddBaseTab"
6998: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
6999: stepName = "helpers.CheckFeature"
7000: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
7001: stepName = "helpers.EdgeAt"
7002: edge12 = EdgeAt(model, 0.1, 0.06, 0.001, 2)
7003: stepName = "helpers.BodyVolume"
7004: volume14 = BodyVolume(doc)
7005: stepName = "model.Rounds.Add"
7006: array100 = TypedArray("Edge", New Object() {edge12})
7007: array101 = TypedArray("Double", New Object() {0.003})
7008: round13 = model.Rounds.Add(1, array100, array101)
7009: stepName = "helpers.CheckFeature"
7010: CheckFeature(doc, round13, volume14, "change", "model.Rounds.Add", False)
            Case "S07b"
7012: stepName = "helpers.BasePlane"
7013: plane1 = BasePlane(doc, "XY")
7014: stepName = "doc.ProfileSets.Add"
7015: ps2 = doc.ProfileSets.Add()
7016: stepName = "ps2.Profiles.Add"
7017: profile3 = ps2.Profiles.Add(plane1)
7018: stepName = "profile3.Lines2d.AddBy2Points"
7019: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
7020: stepName = "profile3.Lines2d.AddBy2Points"
7021: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
7022: stepName = "profile3.Lines2d.AddBy2Points"
7023: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
7024: stepName = "profile3.Lines2d.AddBy2Points"
7025: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
7026: stepName = "profile3.Relations2d.AddKeypoint"
7027: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
7028: stepName = "profile3.Relations2d.AddKeypoint"
7029: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
7030: stepName = "profile3.Relations2d.AddKeypoint"
7031: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
7032: stepName = "profile3.Relations2d.AddKeypoint"
7033: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
7034: stepName = "profile3.Relations2d.AddFix"
7035: profile3.Relations2d.AddFix(line4)
7036: stepName = "profile3.Relations2d.AddFix"
7037: profile3.Relations2d.AddFix(line6)
7038: stepName = "profile3.Dimensions.Constraint"
7039: profile3.Dimensions.Constraint = False
7040: stepName = "profile3.Dimensions.AddLength"
7041: dimension8 = profile3.Dimensions.AddLength(line4)
7042: stepName = "profile3.Dimensions.AddLength"
7043: dimension9 = profile3.Dimensions.AddLength(line5)
7044: stepName = "profile3.End"
7045: validation10 = profile3.[End](12)
7046: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
7047: stepName = "profile3.Visible"
7048: profile3.Visible = False
7049: stepName = "doc.SetGlobalParameter"
7050: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
7051: stepName = "doc.SetGlobalParameter"
7052: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
7053: stepName = "doc.SetGlobalParameter"
7054: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
7055: stepName = "helpers.BodyVolume"
7056: volume11 = BodyVolume(doc)
7057: stepName = "doc.Models.AddBaseTab"
7058: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
7059: stepName = "helpers.CheckFeature"
7060: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
7061: stepName = "helpers.EdgeAt"
7062: edge12 = EdgeAt(model, 0.1, 0.06, 0.001, 2)
7063: stepName = "helpers.BodyVolume"
7064: volume14 = BodyVolume(doc)
7065: stepName = "model.Rounds.Add"
7066: array102 = TypedArray("Edge", New Object() {edge12})
7067: array103 = TypedArray("Double", New Object() {0.005})
7068: round13 = model.Rounds.Add(1, array102, array103)
7069: stepName = "helpers.CheckFeature"
7070: CheckFeature(doc, round13, volume14, "change", "model.Rounds.Add", False)
            Case "S07c"
7072: stepName = "helpers.BasePlane"
7073: plane1 = BasePlane(doc, "XY")
7074: stepName = "doc.ProfileSets.Add"
7075: ps2 = doc.ProfileSets.Add()
7076: stepName = "ps2.Profiles.Add"
7077: profile3 = ps2.Profiles.Add(plane1)
7078: stepName = "profile3.Lines2d.AddBy2Points"
7079: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
7080: stepName = "profile3.Lines2d.AddBy2Points"
7081: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
7082: stepName = "profile3.Lines2d.AddBy2Points"
7083: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
7084: stepName = "profile3.Lines2d.AddBy2Points"
7085: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
7086: stepName = "profile3.Relations2d.AddKeypoint"
7087: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
7088: stepName = "profile3.Relations2d.AddKeypoint"
7089: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
7090: stepName = "profile3.Relations2d.AddKeypoint"
7091: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
7092: stepName = "profile3.Relations2d.AddKeypoint"
7093: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
7094: stepName = "profile3.Relations2d.AddFix"
7095: profile3.Relations2d.AddFix(line4)
7096: stepName = "profile3.Relations2d.AddFix"
7097: profile3.Relations2d.AddFix(line6)
7098: stepName = "profile3.Dimensions.Constraint"
7099: profile3.Dimensions.Constraint = False
7100: stepName = "profile3.Dimensions.AddLength"
7101: dimension8 = profile3.Dimensions.AddLength(line4)
7102: stepName = "profile3.Dimensions.AddLength"
7103: dimension9 = profile3.Dimensions.AddLength(line5)
7104: stepName = "profile3.End"
7105: validation10 = profile3.[End](12)
7106: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
7107: stepName = "profile3.Visible"
7108: profile3.Visible = False
7109: stepName = "doc.SetGlobalParameter"
7110: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
7111: stepName = "doc.SetGlobalParameter"
7112: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
7113: stepName = "doc.SetGlobalParameter"
7114: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
7115: stepName = "helpers.BodyVolume"
7116: volume11 = BodyVolume(doc)
7117: stepName = "doc.Models.AddBaseTab"
7118: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
7119: stepName = "helpers.CheckFeature"
7120: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
7121: stepName = "helpers.EdgeAt"
7122: edge12 = EdgeAt(model, 0.0, 0.0, 0.001, 2)
7123: stepName = "helpers.EdgeAt"
7124: edge13 = EdgeAt(model, 0.1, 0.0, 0.001, 2)
7125: stepName = "helpers.EdgeAt"
7126: edge14 = EdgeAt(model, 0.1, 0.06, 0.001, 2)
7127: stepName = "helpers.EdgeAt"
7128: edge15 = EdgeAt(model, 0.0, 0.06, 0.001, 2)
7129: stepName = "helpers.BodyVolume"
7130: volume17 = BodyVolume(doc)
7131: stepName = "model.Rounds.Add"
7132: array104 = TypedArray("Edge", New Object() {edge12, edge13, edge14, edge15})
7133: array105 = TypedArray("Double", New Object() {0.003, 0.003, 0.003, 0.003})
7134: round16 = model.Rounds.Add(4, array104, array105)
7135: stepName = "helpers.CheckFeature"
7136: CheckFeature(doc, round16, volume17, "change", "model.Rounds.Add", False)
            Case "S13a"
7138: stepName = "helpers.BasePlane"
7139: plane1 = BasePlane(doc, "XY")
7140: stepName = "doc.ProfileSets.Add"
7141: ps2 = doc.ProfileSets.Add()
7142: stepName = "ps2.Profiles.Add"
7143: profile3 = ps2.Profiles.Add(plane1)
7144: stepName = "profile3.Lines2d.AddBy2Points"
7145: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
7146: stepName = "profile3.Lines2d.AddBy2Points"
7147: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
7148: stepName = "profile3.Lines2d.AddBy2Points"
7149: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
7150: stepName = "profile3.Lines2d.AddBy2Points"
7151: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
7152: stepName = "profile3.Relations2d.AddKeypoint"
7153: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
7154: stepName = "profile3.Relations2d.AddKeypoint"
7155: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
7156: stepName = "profile3.Relations2d.AddKeypoint"
7157: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
7158: stepName = "profile3.Relations2d.AddKeypoint"
7159: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
7160: stepName = "profile3.Relations2d.AddFix"
7161: profile3.Relations2d.AddFix(line4)
7162: stepName = "profile3.Relations2d.AddFix"
7163: profile3.Relations2d.AddFix(line6)
7164: stepName = "profile3.Dimensions.Constraint"
7165: profile3.Dimensions.Constraint = False
7166: stepName = "profile3.Dimensions.AddLength"
7167: dimension8 = profile3.Dimensions.AddLength(line4)
7168: stepName = "profile3.Dimensions.AddLength"
7169: dimension9 = profile3.Dimensions.AddLength(line5)
7170: stepName = "profile3.End"
7171: validation10 = profile3.[End](12)
7172: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
7173: stepName = "profile3.Visible"
7174: profile3.Visible = False
7175: stepName = "doc.SetGlobalParameter"
7176: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
7177: stepName = "doc.SetGlobalParameter"
7178: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
7179: stepName = "doc.SetGlobalParameter"
7180: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
7181: stepName = "helpers.BodyVolume"
7182: volume11 = BodyVolume(doc)
7183: stepName = "doc.Models.AddBaseTab"
7184: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
7185: stepName = "helpers.CheckFeature"
7186: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
7187: stepName = "helpers.FaceAt"
7188: face12 = FaceAt(model, 0.01, 0.01, 0.002, 0, 0, 1)
7189: stepName = "doc.RefPlanes.AddParallelByDistance"
7190: plane13 = doc.RefPlanes.AddParallelByDistance(face12, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
7191: stepName = "doc.ProfileSets.Add"
7192: ps14 = doc.ProfileSets.Add()
7193: stepName = "ps14.Profiles.Add"
7194: profile15 = ps14.Profiles.Add(plane13)
7195: stepName = "profile15.Holes2d.Add"
7196: point16 = profile15.Holes2d.Add(Coordinate(profile15, 0.01, 0.01, 0.002, 0), Coordinate(profile15, 0.01, 0.01, 0.002, 1))
7197: stepName = "profile15.End"
7198: validation17 = profile15.[End](1)
7199: If CInt(validation17) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation17))
7200: stepName = "profile15.Visible"
7201: profile15.Visible = False
7202: stepName = "doc.HoleDataCollection.Add"
7203: holedata18 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.006, 0.0, 0.0, 0.0, 0.0, 0)
7204: stepName = "helpers.BodyVolume"
7205: volume20 = BodyVolume(doc)
7206: stepName = "model.Holes.AddThroughAll"
7207: hole19 = model.Holes.AddThroughAll(profile15, 1, holedata18)
7208: stepName = "helpers.CheckFeature"
7209: CheckFeature(doc, hole19, volume20, "change", "model.Holes.AddThroughAll", False)
            Case "S13b"
7211: stepName = "helpers.BasePlane"
7212: plane1 = BasePlane(doc, "XY")
7213: stepName = "doc.ProfileSets.Add"
7214: ps2 = doc.ProfileSets.Add()
7215: stepName = "ps2.Profiles.Add"
7216: profile3 = ps2.Profiles.Add(plane1)
7217: stepName = "profile3.Lines2d.AddBy2Points"
7218: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
7219: stepName = "profile3.Lines2d.AddBy2Points"
7220: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
7221: stepName = "profile3.Lines2d.AddBy2Points"
7222: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
7223: stepName = "profile3.Lines2d.AddBy2Points"
7224: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
7225: stepName = "profile3.Relations2d.AddKeypoint"
7226: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
7227: stepName = "profile3.Relations2d.AddKeypoint"
7228: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
7229: stepName = "profile3.Relations2d.AddKeypoint"
7230: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
7231: stepName = "profile3.Relations2d.AddKeypoint"
7232: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
7233: stepName = "profile3.Relations2d.AddFix"
7234: profile3.Relations2d.AddFix(line4)
7235: stepName = "profile3.Relations2d.AddFix"
7236: profile3.Relations2d.AddFix(line6)
7237: stepName = "profile3.Dimensions.Constraint"
7238: profile3.Dimensions.Constraint = False
7239: stepName = "profile3.Dimensions.AddLength"
7240: dimension8 = profile3.Dimensions.AddLength(line4)
7241: stepName = "profile3.Dimensions.AddLength"
7242: dimension9 = profile3.Dimensions.AddLength(line5)
7243: stepName = "profile3.End"
7244: validation10 = profile3.[End](12)
7245: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
7246: stepName = "profile3.Visible"
7247: profile3.Visible = False
7248: stepName = "doc.SetGlobalParameter"
7249: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
7250: stepName = "doc.SetGlobalParameter"
7251: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
7252: stepName = "doc.SetGlobalParameter"
7253: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
7254: stepName = "helpers.BodyVolume"
7255: volume11 = BodyVolume(doc)
7256: stepName = "doc.Models.AddBaseTab"
7257: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
7258: stepName = "helpers.CheckFeature"
7259: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
7260: stepName = "helpers.FaceAt"
7261: face12 = FaceAt(model, 0.01, 0.01, 0.002, 0, 0, 1)
7262: stepName = "doc.RefPlanes.AddParallelByDistance"
7263: plane13 = doc.RefPlanes.AddParallelByDistance(face12, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
7264: stepName = "doc.ProfileSets.Add"
7265: ps14 = doc.ProfileSets.Add()
7266: stepName = "ps14.Profiles.Add"
7267: profile15 = ps14.Profiles.Add(plane13)
7268: stepName = "profile15.Holes2d.Add"
7269: point16 = profile15.Holes2d.Add(Coordinate(profile15, 0.01, 0.01, 0.002, 0), Coordinate(profile15, 0.01, 0.01, 0.002, 1))
7270: stepName = "profile15.End"
7271: validation17 = profile15.[End](1)
7272: If CInt(validation17) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation17))
7273: stepName = "profile15.Visible"
7274: profile15.Visible = False
7275: stepName = "doc.HoleDataCollection.Add"
7276: holedata18 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.006, 0.0, 0.0, 0.0, 0.0, 0)
7277: stepName = "helpers.BodyVolume"
7278: volume20 = BodyVolume(doc)
7279: stepName = "model.Holes.AddThroughAll"
7280: hole19 = model.Holes.AddThroughAll(profile15, 1, holedata18)
7281: stepName = "helpers.CheckFeature"
7282: CheckFeature(doc, hole19, volume20, "change", "model.Holes.AddThroughAll", False)
7283: stepName = "helpers.BasePlane"
7284: plane21 = BasePlane(doc, "XY")
7285: stepName = "helpers.BodyVolume"
7286: volume23 = BodyVolume(doc)
7287: stepName = "model.Patterns.AddByRectangular"
7288: array106 = TypedArray("Hole", New Object() {hole19})
7289: pattern22 = model.Patterns.AddByRectangular(1, array106, plane21, 3, 1, 0.015, 0.015, 0, ApiConstant("PatternOffsetTypeConstants", "sePatternFixedOffset"), 0)
7290: stepName = "helpers.CheckFeature"
7291: CheckFeature(doc, pattern22, volume23, "change", "model.Patterns.AddByRectangular", False)
            Case "S13c"
7293: stepName = "helpers.BasePlane"
7294: plane1 = BasePlane(doc, "XY")
7295: stepName = "doc.ProfileSets.Add"
7296: ps2 = doc.ProfileSets.Add()
7297: stepName = "ps2.Profiles.Add"
7298: profile3 = ps2.Profiles.Add(plane1)
7299: stepName = "profile3.Lines2d.AddBy2Points"
7300: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
7301: stepName = "profile3.Lines2d.AddBy2Points"
7302: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
7303: stepName = "profile3.Lines2d.AddBy2Points"
7304: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
7305: stepName = "profile3.Lines2d.AddBy2Points"
7306: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
7307: stepName = "profile3.Relations2d.AddKeypoint"
7308: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
7309: stepName = "profile3.Relations2d.AddKeypoint"
7310: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
7311: stepName = "profile3.Relations2d.AddKeypoint"
7312: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
7313: stepName = "profile3.Relations2d.AddKeypoint"
7314: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
7315: stepName = "profile3.Relations2d.AddFix"
7316: profile3.Relations2d.AddFix(line4)
7317: stepName = "profile3.Relations2d.AddFix"
7318: profile3.Relations2d.AddFix(line6)
7319: stepName = "profile3.Dimensions.Constraint"
7320: profile3.Dimensions.Constraint = False
7321: stepName = "profile3.Dimensions.AddLength"
7322: dimension8 = profile3.Dimensions.AddLength(line4)
7323: stepName = "profile3.Dimensions.AddLength"
7324: dimension9 = profile3.Dimensions.AddLength(line5)
7325: stepName = "profile3.End"
7326: validation10 = profile3.[End](12)
7327: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
7328: stepName = "profile3.Visible"
7329: profile3.Visible = False
7330: stepName = "doc.SetGlobalParameter"
7331: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
7332: stepName = "doc.SetGlobalParameter"
7333: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
7334: stepName = "doc.SetGlobalParameter"
7335: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
7336: stepName = "helpers.BodyVolume"
7337: volume11 = BodyVolume(doc)
7338: stepName = "doc.Models.AddBaseTab"
7339: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
7340: stepName = "helpers.CheckFeature"
7341: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
7342: stepName = "helpers.FaceAt"
7343: face12 = FaceAt(model, 0.01, 0.01, 0.002, 0, 0, 1)
7344: stepName = "doc.RefPlanes.AddParallelByDistance"
7345: plane13 = doc.RefPlanes.AddParallelByDistance(face12, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
7346: stepName = "doc.ProfileSets.Add"
7347: ps14 = doc.ProfileSets.Add()
7348: stepName = "ps14.Profiles.Add"
7349: profile15 = ps14.Profiles.Add(plane13)
7350: stepName = "profile15.Holes2d.Add"
7351: point16 = profile15.Holes2d.Add(Coordinate(profile15, 0.01, 0.01, 0.002, 0), Coordinate(profile15, 0.01, 0.01, 0.002, 1))
7352: stepName = "profile15.End"
7353: validation17 = profile15.[End](1)
7354: If CInt(validation17) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation17))
7355: stepName = "profile15.Visible"
7356: profile15.Visible = False
7357: stepName = "doc.HoleDataCollection.Add"
7358: holedata18 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.006, 0.0, 0.0, 0.0, 0.0, 0)
7359: stepName = "helpers.BodyVolume"
7360: volume20 = BodyVolume(doc)
7361: stepName = "model.Holes.AddThroughAll"
7362: hole19 = model.Holes.AddThroughAll(profile15, 1, holedata18)
7363: stepName = "helpers.CheckFeature"
7364: CheckFeature(doc, hole19, volume20, "change", "model.Holes.AddThroughAll", False)
7365: stepName = "helpers.BasePlane"
7366: plane21 = BasePlane(doc, "XY")
7367: stepName = "helpers.BodyVolume"
7368: volume23 = BodyVolume(doc)
7369: stepName = "model.Patterns.AddByRectangular"
7370: array107 = TypedArray("Hole", New Object() {hole19})
7371: pattern22 = model.Patterns.AddByRectangular(1, array107, plane21, 3, 1, 0.015, 0.015, 0, ApiConstant("PatternOffsetTypeConstants", "sePatternFixedOffset"), 0)
7372: stepName = "helpers.CheckFeature"
7373: CheckFeature(doc, pattern22, volume23, "change", "model.Patterns.AddByRectangular", False)
7374: stepName = "helpers.BasePlane"
7375: plane24 = BasePlane(doc, "YZ")
7376: stepName = "doc.RefPlanes.AddParallelByDistance"
7377: plane25 = doc.RefPlanes.AddParallelByDistance(plane24, 0.05, PlaneSide(plane24, 0, 2))
7378: stepName = "helpers.BasePlane"
7379: plane26 = BasePlane(doc, "YZ")
7380: stepName = "doc.RefPlanes.AddParallelByDistance"
7381: plane27 = doc.RefPlanes.AddParallelByDistance(plane26, 0.05, PlaneSide(plane26, 0, 2))
7382: stepName = "helpers.BodyVolume"
7383: volume29 = BodyVolume(doc)
7384: stepName = "model.MirrorCopies.Add"
7385: array108 = TypedArray("Object", New Object() {hole19, pattern22})
7386: mirror28 = model.MirrorCopies.Add(plane27, 2, array108)
7387: stepName = "helpers.CheckFeature"
7388: CheckFeature(doc, mirror28, volume29, "change", "model.MirrorCopies.Add", False)
            Case "S13d"
7390: stepName = "helpers.BasePlane"
7391: plane1 = BasePlane(doc, "XY")
7392: stepName = "doc.ProfileSets.Add"
7393: ps2 = doc.ProfileSets.Add()
7394: stepName = "ps2.Profiles.Add"
7395: profile3 = ps2.Profiles.Add(plane1)
7396: stepName = "profile3.Lines2d.AddBy2Points"
7397: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
7398: stepName = "profile3.Lines2d.AddBy2Points"
7399: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
7400: stepName = "profile3.Lines2d.AddBy2Points"
7401: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
7402: stepName = "profile3.Lines2d.AddBy2Points"
7403: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
7404: stepName = "profile3.Relations2d.AddKeypoint"
7405: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
7406: stepName = "profile3.Relations2d.AddKeypoint"
7407: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
7408: stepName = "profile3.Relations2d.AddKeypoint"
7409: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
7410: stepName = "profile3.Relations2d.AddKeypoint"
7411: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
7412: stepName = "profile3.Relations2d.AddFix"
7413: profile3.Relations2d.AddFix(line4)
7414: stepName = "profile3.Relations2d.AddFix"
7415: profile3.Relations2d.AddFix(line6)
7416: stepName = "profile3.Dimensions.Constraint"
7417: profile3.Dimensions.Constraint = False
7418: stepName = "profile3.Dimensions.AddLength"
7419: dimension8 = profile3.Dimensions.AddLength(line4)
7420: stepName = "profile3.Dimensions.AddLength"
7421: dimension9 = profile3.Dimensions.AddLength(line5)
7422: stepName = "profile3.End"
7423: validation10 = profile3.[End](12)
7424: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
7425: stepName = "profile3.Visible"
7426: profile3.Visible = False
7427: stepName = "doc.SetGlobalParameter"
7428: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
7429: stepName = "doc.SetGlobalParameter"
7430: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
7431: stepName = "doc.SetGlobalParameter"
7432: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
7433: stepName = "helpers.BodyVolume"
7434: volume11 = BodyVolume(doc)
7435: stepName = "doc.Models.AddBaseTab"
7436: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
7437: stepName = "helpers.CheckFeature"
7438: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
7439: stepName = "helpers.FaceAt"
7440: face12 = FaceAt(model, 0.01, 0.01, 0.002, 0, 0, 1)
7441: stepName = "doc.RefPlanes.AddParallelByDistance"
7442: plane13 = doc.RefPlanes.AddParallelByDistance(face12, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
7443: stepName = "doc.ProfileSets.Add"
7444: ps14 = doc.ProfileSets.Add()
7445: stepName = "ps14.Profiles.Add"
7446: profile15 = ps14.Profiles.Add(plane13)
7447: stepName = "profile15.Holes2d.Add"
7448: point16 = profile15.Holes2d.Add(Coordinate(profile15, 0.01, 0.01, 0.002, 0), Coordinate(profile15, 0.01, 0.01, 0.002, 1))
7449: stepName = "profile15.End"
7450: validation17 = profile15.[End](1)
7451: If CInt(validation17) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation17))
7452: stepName = "profile15.Visible"
7453: profile15.Visible = False
7454: stepName = "doc.HoleDataCollection.Add"
7455: holedata18 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.006, 0.0, 0.0, 0.0, 0.0, 0)
7456: stepName = "helpers.BodyVolume"
7457: volume20 = BodyVolume(doc)
7458: stepName = "model.Holes.AddThroughAll"
7459: hole19 = model.Holes.AddThroughAll(profile15, 1, holedata18)
7460: stepName = "helpers.CheckFeature"
7461: CheckFeature(doc, hole19, volume20, "change", "model.Holes.AddThroughAll", False)
7462: stepName = "helpers.BasePlane"
7463: plane21 = BasePlane(doc, "XY")
7464: stepName = "helpers.BodyVolume"
7465: volume23 = BodyVolume(doc)
7466: stepName = "model.Patterns.AddByRectangular"
7467: array109 = TypedArray("Hole", New Object() {hole19})
7468: pattern22 = model.Patterns.AddByRectangular(1, array109, plane21, 3, 1, 0.015, 0.015, 0, ApiConstant("PatternOffsetTypeConstants", "sePatternFixedOffset"), 0)
7469: stepName = "helpers.CheckFeature"
7470: CheckFeature(doc, pattern22, volume23, "change", "model.Patterns.AddByRectangular", False)
7471: stepName = "helpers.BasePlane"
7472: plane24 = BasePlane(doc, "YZ")
7473: stepName = "doc.RefPlanes.AddParallelByDistance"
7474: plane25 = doc.RefPlanes.AddParallelByDistance(plane24, 0.05, PlaneSide(plane24, 0, 2))
7475: stepName = "helpers.BasePlane"
7476: plane26 = BasePlane(doc, "YZ")
7477: stepName = "doc.RefPlanes.AddParallelByDistance"
7478: plane27 = doc.RefPlanes.AddParallelByDistance(plane26, 0.05, PlaneSide(plane26, 0, 2))
7479: stepName = "helpers.BodyVolume"
7480: volume29 = BodyVolume(doc)
7481: stepName = "model.MirrorCopies.Add"
7482: array110 = TypedArray("Object", New Object() {hole19, pattern22})
7483: mirror28 = model.MirrorCopies.Add(plane27, 2, array110)
7484: stepName = "helpers.CheckFeature"
7485: CheckFeature(doc, mirror28, volume29, "change", "model.MirrorCopies.Add", False)
7486: stepName = "helpers.MakeFlatPattern"
7487: MakeFlatPattern(doc, model)
            Case "A01a"
7489: stepName = "helpers.Dependency"
7490: filename1 = Dependency("P01a")
7491: stepName = "doc.Occurrences.AddByFilename"
7492: occurrence2 = doc.Occurrences.AddByFilename(filename1)
7493: stepName = "helpers.ClearInitialRelations"
7494: ClearInitialRelations(occurrence2)
7495: stepName = "occurrence2.PutTransform"
7496: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
7497: stepName = "doc.Relations3d.AddGround"
7498: ground3 = doc.Relations3d.AddGround(occurrence2)
7499: stepName = "helpers.Dependency"
7500: filename4 = Dependency("P02a")
7501: stepName = "doc.Occurrences.AddByFilename"
7502: occurrence5 = doc.Occurrences.AddByFilename(filename4)
7503: stepName = "helpers.ClearInitialRelations"
7504: ClearInitialRelations(occurrence5)
7505: stepName = "occurrence5.PutTransform"
7506: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
7507: stepName = "helpers.CheckAssembly"
7508: CheckAssembly(doc, 2, 1, 0)
            Case "A01b"
7510: stepName = "helpers.Dependency"
7511: filename1 = Dependency("P01a")
7512: stepName = "doc.Occurrences.AddByFilename"
7513: occurrence2 = doc.Occurrences.AddByFilename(filename1)
7514: stepName = "helpers.ClearInitialRelations"
7515: ClearInitialRelations(occurrence2)
7516: stepName = "occurrence2.PutTransform"
7517: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
7518: stepName = "doc.Relations3d.AddGround"
7519: ground3 = doc.Relations3d.AddGround(occurrence2)
7520: stepName = "helpers.Dependency"
7521: filename4 = Dependency("P02a")
7522: stepName = "doc.Occurrences.AddByFilename"
7523: occurrence5 = doc.Occurrences.AddByFilename(filename4)
7524: stepName = "helpers.ClearInitialRelations"
7525: ClearInitialRelations(occurrence5)
7526: stepName = "occurrence5.PutTransform"
7527: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
7528: stepName = "ground3.Delete"
7529: ground3.Delete()
7530: stepName = "helpers.CheckAssembly"
7531: CheckAssembly(doc, 2, 0, 0)
            Case "A01c"
7533: stepName = "helpers.Dependency"
7534: filename1 = Dependency("P01a")
7535: stepName = "doc.Occurrences.AddByFilename"
7536: occurrence2 = doc.Occurrences.AddByFilename(filename1)
7537: stepName = "helpers.ClearInitialRelations"
7538: ClearInitialRelations(occurrence2)
7539: stepName = "occurrence2.PutTransform"
7540: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
7541: stepName = "doc.Relations3d.AddGround"
7542: ground3 = doc.Relations3d.AddGround(occurrence2)
7543: stepName = "helpers.Dependency"
7544: filename4 = Dependency("P02a")
7545: stepName = "doc.Occurrences.AddByFilename"
7546: occurrence5 = doc.Occurrences.AddByFilename(filename4)
7547: stepName = "helpers.ClearInitialRelations"
7548: ClearInitialRelations(occurrence5)
7549: stepName = "occurrence5.PutTransform"
7550: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
7551: stepName = "doc.Relations3d.AddGround"
7552: ground6 = doc.Relations3d.AddGround(occurrence5)
7553: stepName = "helpers.CheckAssembly"
7554: CheckAssembly(doc, 2, 2, 0)
            Case "A01d"
7556: stepName = "helpers.Dependency"
7557: filename1 = Dependency("P01a")
7558: stepName = "doc.Occurrences.AddByFilename"
7559: occurrence2 = doc.Occurrences.AddByFilename(filename1)
7560: stepName = "helpers.ClearInitialRelations"
7561: ClearInitialRelations(occurrence2)
7562: stepName = "occurrence2.PutTransform"
7563: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
7564: stepName = "doc.Relations3d.AddGround"
7565: ground3 = doc.Relations3d.AddGround(occurrence2)
7566: stepName = "helpers.Dependency"
7567: filename4 = Dependency("P02a")
7568: stepName = "doc.Occurrences.AddByFilename"
7569: occurrence5 = doc.Occurrences.AddByFilename(filename4)
7570: stepName = "helpers.ClearInitialRelations"
7571: ClearInitialRelations(occurrence5)
7572: stepName = "occurrence5.PutTransform"
7573: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
7574: stepName = "occurrence5.Visible"
7575: occurrence5.Visible = False
7576: stepName = "helpers.CheckAssembly"
7577: CheckAssembly(doc, 2, 1, 0)
            Case "A01e"
7579: stepName = "helpers.Dependency"
7580: filename1 = Dependency("P01a")
7581: stepName = "doc.Occurrences.AddByFilename"
7582: occurrence2 = doc.Occurrences.AddByFilename(filename1)
7583: stepName = "helpers.ClearInitialRelations"
7584: ClearInitialRelations(occurrence2)
7585: stepName = "occurrence2.PutTransform"
7586: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
7587: stepName = "doc.Relations3d.AddGround"
7588: ground3 = doc.Relations3d.AddGround(occurrence2)
7589: stepName = "helpers.Dependency"
7590: filename4 = Dependency("P02a")
7591: stepName = "doc.Occurrences.AddByFilename"
7592: occurrence5 = doc.Occurrences.AddByFilename(filename4)
7593: stepName = "helpers.ClearInitialRelations"
7594: ClearInitialRelations(occurrence5)
7595: stepName = "occurrence5.PutTransform"
7596: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
7597: stepName = "helpers.SuppressOccurrence"
7598: SuppressOccurrence(occurrence5, True)
7599: stepName = "helpers.CheckAssembly"
7600: CheckAssembly(doc, 1, 1, 0)
            Case "A02a"
7602: stepName = "helpers.Dependency"
7603: filename1 = Dependency("P01a")
7604: stepName = "doc.Occurrences.AddByFilename"
7605: occurrence2 = doc.Occurrences.AddByFilename(filename1)
7606: stepName = "helpers.ClearInitialRelations"
7607: ClearInitialRelations(occurrence2)
7608: stepName = "occurrence2.PutTransform"
7609: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
7610: stepName = "doc.Relations3d.AddGround"
7611: ground3 = doc.Relations3d.AddGround(occurrence2)
7612: stepName = "helpers.Dependency"
7613: filename4 = Dependency("P02a")
7614: stepName = "doc.Occurrences.AddByFilename"
7615: occurrence5 = doc.Occurrences.AddByFilename(filename4)
7616: stepName = "helpers.ClearInitialRelations"
7617: ClearInitialRelations(occurrence5)
7618: stepName = "occurrence5.PutTransform"
7619: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
7620: stepName = "occurrence5.OccurrenceDocument.Models.Item"
7621: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
7622: stepName = "helpers.FaceAt"
7623: face7 = FaceAt(componentmodel6, 0.025, 0.0, 0.0, 0, 0, -1)
7624: stepName = "doc.CreateReference"
7625: reference8 = doc.CreateReference(occurrence5, face7)
7626: stepName = "occurrence2.OccurrenceDocument.Models.Item"
7627: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
7628: stepName = "helpers.FaceAt"
7629: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.01, 0, 0, 1)
7630: stepName = "doc.CreateReference"
7631: reference11 = doc.CreateReference(occurrence2, face10)
7632: stepName = "doc.Relations3d.AddPlanar"
7633: array111 = TypedArray("Double", New Object() {0.025, 0.0, 0.0})
7634: array112 = TypedArray("Double", New Object() {0.0, 0.0, 0.01})
7635: relation12 = doc.Relations3d.AddPlanar(reference8, reference11, False, array111, array112)
7636: stepName = "relation12.FixedOffset"
7637: relation12.FixedOffset = True
7638: stepName = "relation12.Offset"
7639: relation12.Offset = 0.0
7640: stepName = "relation12.NormalsAligned"
7641: relation12.NormalsAligned = False
7642: stepName = "helpers.CheckJoint"
7643: CheckJoint(relation12, "planar", 0.0, 0.0, False)
7644: stepName = "helpers.CheckAssembly"
7645: CheckAssembly(doc, 2, 2, 1)
            Case "A02b"
7647: stepName = "helpers.Dependency"
7648: filename1 = Dependency("P01a")
7649: stepName = "doc.Occurrences.AddByFilename"
7650: occurrence2 = doc.Occurrences.AddByFilename(filename1)
7651: stepName = "helpers.ClearInitialRelations"
7652: ClearInitialRelations(occurrence2)
7653: stepName = "occurrence2.PutTransform"
7654: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
7655: stepName = "doc.Relations3d.AddGround"
7656: ground3 = doc.Relations3d.AddGround(occurrence2)
7657: stepName = "helpers.Dependency"
7658: filename4 = Dependency("P02a")
7659: stepName = "doc.Occurrences.AddByFilename"
7660: occurrence5 = doc.Occurrences.AddByFilename(filename4)
7661: stepName = "helpers.ClearInitialRelations"
7662: ClearInitialRelations(occurrence5)
7663: stepName = "occurrence5.PutTransform"
7664: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
7665: stepName = "occurrence5.OccurrenceDocument.Models.Item"
7666: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
7667: stepName = "helpers.FaceAt"
7668: face7 = FaceAt(componentmodel6, 0.025, 0.0, 0.0, 0, 0, -1)
7669: stepName = "doc.CreateReference"
7670: reference8 = doc.CreateReference(occurrence5, face7)
7671: stepName = "occurrence2.OccurrenceDocument.Models.Item"
7672: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
7673: stepName = "helpers.FaceAt"
7674: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.01, 0, 0, 1)
7675: stepName = "doc.CreateReference"
7676: reference11 = doc.CreateReference(occurrence2, face10)
7677: stepName = "doc.Relations3d.AddPlanar"
7678: array113 = TypedArray("Double", New Object() {0.025, 0.0, 0.0})
7679: array114 = TypedArray("Double", New Object() {0.0, 0.0, 0.01})
7680: relation12 = doc.Relations3d.AddPlanar(reference8, reference11, False, array113, array114)
7681: stepName = "relation12.FixedOffset"
7682: relation12.FixedOffset = True
7683: stepName = "relation12.Offset"
7684: relation12.Offset = 0.005
7685: stepName = "relation12.NormalsAligned"
7686: relation12.NormalsAligned = False
7687: stepName = "helpers.CheckJoint"
7688: CheckJoint(relation12, "planar", 0.005, 0.0, False)
7689: stepName = "helpers.CheckAssembly"
7690: CheckAssembly(doc, 2, 2, 1)
            Case "A03a"
7692: stepName = "helpers.Dependency"
7693: filename1 = Dependency("P01a")
7694: stepName = "doc.Occurrences.AddByFilename"
7695: occurrence2 = doc.Occurrences.AddByFilename(filename1)
7696: stepName = "helpers.ClearInitialRelations"
7697: ClearInitialRelations(occurrence2)
7698: stepName = "occurrence2.PutTransform"
7699: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
7700: stepName = "doc.Relations3d.AddGround"
7701: ground3 = doc.Relations3d.AddGround(occurrence2)
7702: stepName = "helpers.Dependency"
7703: filename4 = Dependency("P02a")
7704: stepName = "doc.Occurrences.AddByFilename"
7705: occurrence5 = doc.Occurrences.AddByFilename(filename4)
7706: stepName = "helpers.ClearInitialRelations"
7707: ClearInitialRelations(occurrence5)
7708: stepName = "occurrence5.PutTransform"
7709: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
7710: stepName = "occurrence5.OccurrenceDocument.Models.Item"
7711: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
7712: stepName = "helpers.FaceAt"
7713: face7 = FaceAt(componentmodel6, 0.025, 0.0, 0.0, 0, 0, -1)
7714: stepName = "doc.CreateReference"
7715: reference8 = doc.CreateReference(occurrence5, face7)
7716: stepName = "occurrence2.OccurrenceDocument.Models.Item"
7717: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
7718: stepName = "helpers.FaceAt"
7719: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.0, 0, 0, -1)
7720: stepName = "doc.CreateReference"
7721: reference11 = doc.CreateReference(occurrence2, face10)
7722: stepName = "doc.Relations3d.AddPlanar"
7723: array115 = TypedArray("Double", New Object() {0.025, 0.0, 0.0})
7724: array116 = TypedArray("Double", New Object() {0.0, 0.0, 0.0})
7725: relation12 = doc.Relations3d.AddPlanar(reference8, reference11, True, array115, array116)
7726: stepName = "relation12.FixedOffset"
7727: relation12.FixedOffset = True
7728: stepName = "relation12.Offset"
7729: relation12.Offset = 0.0
7730: stepName = "relation12.NormalsAligned"
7731: relation12.NormalsAligned = True
7732: stepName = "helpers.CheckJoint"
7733: CheckJoint(relation12, "planar", 0.0, 0.0, True)
7734: stepName = "helpers.CheckAssembly"
7735: CheckAssembly(doc, 2, 2, 1)
            Case "A03b"
7737: stepName = "helpers.Dependency"
7738: filename1 = Dependency("P01a")
7739: stepName = "doc.Occurrences.AddByFilename"
7740: occurrence2 = doc.Occurrences.AddByFilename(filename1)
7741: stepName = "helpers.ClearInitialRelations"
7742: ClearInitialRelations(occurrence2)
7743: stepName = "occurrence2.PutTransform"
7744: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
7745: stepName = "doc.Relations3d.AddGround"
7746: ground3 = doc.Relations3d.AddGround(occurrence2)
7747: stepName = "helpers.Dependency"
7748: filename4 = Dependency("P02a")
7749: stepName = "doc.Occurrences.AddByFilename"
7750: occurrence5 = doc.Occurrences.AddByFilename(filename4)
7751: stepName = "helpers.ClearInitialRelations"
7752: ClearInitialRelations(occurrence5)
7753: stepName = "occurrence5.PutTransform"
7754: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
7755: stepName = "occurrence5.OccurrenceDocument.Models.Item"
7756: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
7757: stepName = "helpers.FaceAt"
7758: face7 = FaceAt(componentmodel6, 0.025, 0.0, 0.0, 0, 0, -1)
7759: stepName = "doc.CreateReference"
7760: reference8 = doc.CreateReference(occurrence5, face7)
7761: stepName = "occurrence2.OccurrenceDocument.Models.Item"
7762: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
7763: stepName = "helpers.FaceAt"
7764: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.0, 0, 0, -1)
7765: stepName = "doc.CreateReference"
7766: reference11 = doc.CreateReference(occurrence2, face10)
7767: stepName = "doc.Relations3d.AddPlanar"
7768: array117 = TypedArray("Double", New Object() {0.025, 0.0, 0.0})
7769: array118 = TypedArray("Double", New Object() {0.0, 0.0, 0.0})
7770: relation12 = doc.Relations3d.AddPlanar(reference8, reference11, True, array117, array118)
7771: stepName = "relation12.FixedOffset"
7772: relation12.FixedOffset = True
7773: stepName = "relation12.Offset"
7774: relation12.Offset = 0.005
7775: stepName = "relation12.NormalsAligned"
7776: relation12.NormalsAligned = True
7777: stepName = "helpers.CheckJoint"
7778: CheckJoint(relation12, "planar", 0.005, 0.0, True)
7779: stepName = "helpers.CheckAssembly"
7780: CheckAssembly(doc, 2, 2, 1)
            Case "A04a"
7782: stepName = "helpers.Dependency"
7783: filename1 = Dependency("P01a")
7784: stepName = "doc.Occurrences.AddByFilename"
7785: occurrence2 = doc.Occurrences.AddByFilename(filename1)
7786: stepName = "helpers.ClearInitialRelations"
7787: ClearInitialRelations(occurrence2)
7788: stepName = "occurrence2.PutTransform"
7789: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
7790: stepName = "doc.Relations3d.AddGround"
7791: ground3 = doc.Relations3d.AddGround(occurrence2)
7792: stepName = "helpers.Dependency"
7793: filename4 = Dependency("P02a")
7794: stepName = "doc.Occurrences.AddByFilename"
7795: occurrence5 = doc.Occurrences.AddByFilename(filename4)
7796: stepName = "helpers.ClearInitialRelations"
7797: ClearInitialRelations(occurrence5)
7798: stepName = "occurrence5.PutTransform"
7799: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
7800: stepName = "occurrence2.OccurrenceDocument.Models.Item"
7801: componentmodel6 = occurrence2.OccurrenceDocument.Models.Item(1)
7802: stepName = "helpers.FaceAt"
7803: face7 = FaceAt(componentmodel6, 0.0, 0.0, 0.01, 0, 0, 1)
7804: stepName = "doc.CreateReference"
7805: reference8 = doc.CreateReference(occurrence2, face7)
7806: stepName = "occurrence5.OccurrenceDocument.Models.Item"
7807: componentmodel9 = occurrence5.OccurrenceDocument.Models.Item(1)
7808: stepName = "helpers.FaceAt"
7809: face10 = FaceAt(componentmodel9, 0.025, 0.0, 0.04, 0, 0, 1)
7810: stepName = "doc.CreateReference"
7811: reference11 = doc.CreateReference(occurrence5, face10)
7812: stepName = "doc.Relations3d.AddAngular"
7813: relation12 = doc.Relations3d.AddAngular(reference8, reference11, False, False, occurrence2, occurrence5, 0.5235987755982988, True, True, True)
7814: stepName = "helpers.CheckJoint"
7815: CheckJoint(relation12, "angular", 0.0, 0.5235987755982988, False)
7816: stepName = "helpers.CheckAssembly"
7817: CheckAssembly(doc, 2, 2, 1)
            Case "A04b"
7819: stepName = "helpers.Dependency"
7820: filename1 = Dependency("P01a")
7821: stepName = "doc.Occurrences.AddByFilename"
7822: occurrence2 = doc.Occurrences.AddByFilename(filename1)
7823: stepName = "helpers.ClearInitialRelations"
7824: ClearInitialRelations(occurrence2)
7825: stepName = "occurrence2.PutTransform"
7826: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
7827: stepName = "doc.Relations3d.AddGround"
7828: ground3 = doc.Relations3d.AddGround(occurrence2)
7829: stepName = "helpers.Dependency"
7830: filename4 = Dependency("P02a")
7831: stepName = "doc.Occurrences.AddByFilename"
7832: occurrence5 = doc.Occurrences.AddByFilename(filename4)
7833: stepName = "helpers.ClearInitialRelations"
7834: ClearInitialRelations(occurrence5)
7835: stepName = "occurrence5.PutTransform"
7836: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
7837: stepName = "occurrence2.OccurrenceDocument.Models.Item"
7838: componentmodel6 = occurrence2.OccurrenceDocument.Models.Item(1)
7839: stepName = "helpers.FaceAt"
7840: face7 = FaceAt(componentmodel6, 0.0, 0.0, 0.01, 0, 0, 1)
7841: stepName = "doc.CreateReference"
7842: reference8 = doc.CreateReference(occurrence2, face7)
7843: stepName = "occurrence5.OccurrenceDocument.Models.Item"
7844: componentmodel9 = occurrence5.OccurrenceDocument.Models.Item(1)
7845: stepName = "helpers.FaceAt"
7846: face10 = FaceAt(componentmodel9, 0.025, 0.0, 0.04, 0, 0, 1)
7847: stepName = "doc.CreateReference"
7848: reference11 = doc.CreateReference(occurrence5, face10)
7849: stepName = "doc.Relations3d.AddAngular"
7850: relation12 = doc.Relations3d.AddAngular(reference8, reference11, False, False, occurrence2, occurrence5, 0.7853981633974483, True, True, True)
7851: stepName = "helpers.CheckJoint"
7852: CheckJoint(relation12, "angular", 0.0, 0.7853981633974483, False)
7853: stepName = "helpers.CheckAssembly"
7854: CheckAssembly(doc, 2, 2, 1)
            Case "A05a"
7856: stepName = "helpers.Dependency"
7857: filename1 = Dependency("P03a")
7858: stepName = "doc.Occurrences.AddByFilename"
7859: occurrence2 = doc.Occurrences.AddByFilename(filename1)
7860: stepName = "helpers.ClearInitialRelations"
7861: ClearInitialRelations(occurrence2)
7862: stepName = "occurrence2.PutTransform"
7863: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
7864: stepName = "doc.Relations3d.AddGround"
7865: ground3 = doc.Relations3d.AddGround(occurrence2)
7866: stepName = "helpers.Dependency"
7867: filename4 = Dependency("P16a")
7868: stepName = "doc.Occurrences.AddByFilename"
7869: occurrence5 = doc.Occurrences.AddByFilename(filename4)
7870: stepName = "helpers.ClearInitialRelations"
7871: ClearInitialRelations(occurrence5)
7872: stepName = "occurrence5.PutTransform"
7873: occurrence5.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
7874: stepName = "occurrence5.OccurrenceDocument.Models.Item"
7875: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
7876: stepName = "helpers.CurvedEdgeAt"
7877: edge7 = CurvedEdgeAt(componentmodel6, 0.0025, 0.0, 0.0, 0, 1, 0)
7878: stepName = "doc.CreateReference"
7879: reference8 = doc.CreateReference(occurrence5, edge7)
7880: stepName = "occurrence2.OccurrenceDocument.Models.Item"
7881: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
7882: stepName = "helpers.CurvedEdgeAt"
7883: edge10 = CurvedEdgeAt(componentmodel9, 0.0025, 0.0, 0.01, 0, 1, 0)
7884: stepName = "doc.CreateReference"
7885: reference11 = doc.CreateReference(occurrence2, edge10)
7886: stepName = "occurrence5.OccurrenceDocument.Models.Item"
7887: componentmodel12 = occurrence5.OccurrenceDocument.Models.Item(1)
7888: stepName = "helpers.FaceAt"
7889: face13 = FaceAt(componentmodel12, 0.0025, 0.0, 0.0, 1, 0, 0)
7890: stepName = "doc.CreateReference"
7891: reference14 = doc.CreateReference(occurrence5, face13)
7892: stepName = "occurrence2.OccurrenceDocument.Models.Item"
7893: componentmodel15 = occurrence2.OccurrenceDocument.Models.Item(1)
7894: stepName = "helpers.FaceAt"
7895: face16 = FaceAt(componentmodel15, 0.0025, 0.0, 0.01, -1, 0, 0)
7896: stepName = "doc.CreateReference"
7897: reference17 = doc.CreateReference(occurrence2, face16)
7898: stepName = "doc.Relations3d.AddAxial"
7899: axial18 = doc.Relations3d.AddAxial(reference14, reference17, False)
7900: stepName = "occurrence5.OccurrenceDocument.Models.Item"
7901: componentmodel19 = occurrence5.OccurrenceDocument.Models.Item(1)
7902: stepName = "helpers.FaceAt"
7903: face20 = FaceAt(componentmodel19, 0.0025, 0.0, 0.0, 0, 0, -1)
7904: stepName = "doc.CreateReference"
7905: reference21 = doc.CreateReference(occurrence5, face20)
7906: stepName = "occurrence2.OccurrenceDocument.Models.Item"
7907: componentmodel22 = occurrence2.OccurrenceDocument.Models.Item(1)
7908: stepName = "helpers.FaceAt"
7909: face23 = FaceAt(componentmodel22, 0.0025, 0.0, 0.01, 0, 0, 1)
7910: stepName = "doc.CreateReference"
7911: reference24 = doc.CreateReference(occurrence2, face23)
7912: stepName = "doc.Relations3d.AddPlanar"
7913: array119 = TypedArray("Double", New Object() {0.0025, 0.0, 0.0})
7914: array120 = TypedArray("Double", New Object() {0.0025, 0.0, 0.01})
7915: relation25 = doc.Relations3d.AddPlanar(reference21, reference24, False, array119, array120)
7916: stepName = "relation25.FixedOffset"
7917: relation25.FixedOffset = True
7918: stepName = "relation25.Offset"
7919: relation25.Offset = 0.0
7920: stepName = "relation25.NormalsAligned"
7921: relation25.NormalsAligned = False
7922: stepName = "helpers.CheckJoint"
7923: CheckJoint(axial18, "axial", 0.0, 0.0, False)
7924: stepName = "helpers.CheckJoint"
7925: CheckJoint(relation25, "planar", 0.0, 0.0, False)
7926: stepName = "helpers.CheckAssembly"
7927: CheckAssembly(doc, 2, 3, 2)
            Case "A05b"
7929: stepName = "helpers.Dependency"
7930: filename1 = Dependency("P03a")
7931: stepName = "doc.Occurrences.AddByFilename"
7932: occurrence2 = doc.Occurrences.AddByFilename(filename1)
7933: stepName = "helpers.ClearInitialRelations"
7934: ClearInitialRelations(occurrence2)
7935: stepName = "occurrence2.PutTransform"
7936: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
7937: stepName = "doc.Relations3d.AddGround"
7938: ground3 = doc.Relations3d.AddGround(occurrence2)
7939: stepName = "helpers.Dependency"
7940: filename4 = Dependency("P16a")
7941: stepName = "doc.Occurrences.AddByFilename"
7942: occurrence5 = doc.Occurrences.AddByFilename(filename4)
7943: stepName = "helpers.ClearInitialRelations"
7944: ClearInitialRelations(occurrence5)
7945: stepName = "occurrence5.PutTransform"
7946: occurrence5.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
7947: stepName = "occurrence5.OccurrenceDocument.Models.Item"
7948: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
7949: stepName = "helpers.CurvedEdgeAt"
7950: edge7 = CurvedEdgeAt(componentmodel6, 0.0025, 0.0, 0.0, 0, 1, 0)
7951: stepName = "doc.CreateReference"
7952: reference8 = doc.CreateReference(occurrence5, edge7)
7953: stepName = "occurrence2.OccurrenceDocument.Models.Item"
7954: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
7955: stepName = "helpers.CurvedEdgeAt"
7956: edge10 = CurvedEdgeAt(componentmodel9, 0.0025, 0.0, 0.01, 0, 1, 0)
7957: stepName = "doc.CreateReference"
7958: reference11 = doc.CreateReference(occurrence2, edge10)
7959: stepName = "occurrence5.OccurrenceDocument.Models.Item"
7960: componentmodel12 = occurrence5.OccurrenceDocument.Models.Item(1)
7961: stepName = "helpers.FaceAt"
7962: face13 = FaceAt(componentmodel12, 0.0025, 0.0, 0.0, 1, 0, 0)
7963: stepName = "doc.CreateReference"
7964: reference14 = doc.CreateReference(occurrence5, face13)
7965: stepName = "occurrence2.OccurrenceDocument.Models.Item"
7966: componentmodel15 = occurrence2.OccurrenceDocument.Models.Item(1)
7967: stepName = "helpers.FaceAt"
7968: face16 = FaceAt(componentmodel15, 0.0025, 0.0, 0.01, -1, 0, 0)
7969: stepName = "doc.CreateReference"
7970: reference17 = doc.CreateReference(occurrence2, face16)
7971: stepName = "doc.Relations3d.AddAxial"
7972: axial18 = doc.Relations3d.AddAxial(reference14, reference17, False)
7973: stepName = "occurrence5.OccurrenceDocument.Models.Item"
7974: componentmodel19 = occurrence5.OccurrenceDocument.Models.Item(1)
7975: stepName = "helpers.FaceAt"
7976: face20 = FaceAt(componentmodel19, 0.0025, 0.0, 0.0, 0, 0, -1)
7977: stepName = "doc.CreateReference"
7978: reference21 = doc.CreateReference(occurrence5, face20)
7979: stepName = "occurrence2.OccurrenceDocument.Models.Item"
7980: componentmodel22 = occurrence2.OccurrenceDocument.Models.Item(1)
7981: stepName = "helpers.FaceAt"
7982: face23 = FaceAt(componentmodel22, 0.0025, 0.0, 0.01, 0, 0, 1)
7983: stepName = "doc.CreateReference"
7984: reference24 = doc.CreateReference(occurrence2, face23)
7985: stepName = "doc.Relations3d.AddPlanar"
7986: array121 = TypedArray("Double", New Object() {0.0025, 0.0, 0.0})
7987: array122 = TypedArray("Double", New Object() {0.0025, 0.0, 0.01})
7988: relation25 = doc.Relations3d.AddPlanar(reference21, reference24, False, array121, array122)
7989: stepName = "relation25.FixedOffset"
7990: relation25.FixedOffset = True
7991: stepName = "relation25.Offset"
7992: relation25.Offset = 0.002
7993: stepName = "relation25.NormalsAligned"
7994: relation25.NormalsAligned = False
7995: stepName = "helpers.CheckJoint"
7996: CheckJoint(axial18, "axial", 0.0, 0.0, False)
7997: stepName = "helpers.CheckJoint"
7998: CheckJoint(relation25, "planar", 0.002, 0.0, False)
7999: stepName = "helpers.CheckAssembly"
8000: CheckAssembly(doc, 2, 3, 2)
            Case "A06a"
8002: stepName = "helpers.Dependency"
8003: filename1 = Dependency("P01a")
8004: stepName = "doc.Occurrences.AddByFilename"
8005: occurrence2 = doc.Occurrences.AddByFilename(filename1)
8006: stepName = "helpers.ClearInitialRelations"
8007: ClearInitialRelations(occurrence2)
8008: stepName = "occurrence2.PutTransform"
8009: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
8010: stepName = "doc.Relations3d.AddGround"
8011: ground3 = doc.Relations3d.AddGround(occurrence2)
8012: stepName = "helpers.Dependency"
8013: filename4 = Dependency("P16a")
8014: stepName = "doc.Occurrences.AddByFilename"
8015: occurrence5 = doc.Occurrences.AddByFilename(filename4)
8016: stepName = "helpers.ClearInitialRelations"
8017: ClearInitialRelations(occurrence5)
8018: stepName = "occurrence5.PutTransform"
8019: occurrence5.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
8020: stepName = "occurrence5.OccurrenceDocument.Models.Item"
8021: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
8022: stepName = "helpers.FaceAt"
8023: face7 = FaceAt(componentmodel6, 0.0025, 0.0, 0.01, 1, 0, 0)
8024: stepName = "doc.CreateReference"
8025: reference8 = doc.CreateReference(occurrence5, face7)
8026: stepName = "occurrence2.OccurrenceDocument.Models.Item"
8027: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
8028: stepName = "helpers.FaceAt"
8029: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.01, 0, 0, 1)
8030: stepName = "doc.CreateReference"
8031: reference11 = doc.CreateReference(occurrence2, face10)
8032: stepName = "doc.Relations3d.AddTangent"
8033: array123 = TypedArray("Double", New Object() {0.0025, 0.0, 0.01})
8034: array124 = TypedArray("Double", New Object() {0.0, 0.0, 0.01})
8035: relation12 = doc.Relations3d.AddTangent(reference8, reference11, array123, array124, 0.0, True)
8036: stepName = "helpers.CheckJoint"
8037: CheckJoint(relation12, "tangent", 0.0, 0.0, False)
8038: stepName = "helpers.CheckAssembly"
8039: CheckAssembly(doc, 2, 2, 1)
            Case "A06b"
8041: stepName = "helpers.Dependency"
8042: filename1 = Dependency("P01a")
8043: stepName = "doc.Occurrences.AddByFilename"
8044: occurrence2 = doc.Occurrences.AddByFilename(filename1)
8045: stepName = "helpers.ClearInitialRelations"
8046: ClearInitialRelations(occurrence2)
8047: stepName = "occurrence2.PutTransform"
8048: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
8049: stepName = "doc.Relations3d.AddGround"
8050: ground3 = doc.Relations3d.AddGround(occurrence2)
8051: stepName = "helpers.Dependency"
8052: filename4 = Dependency("P16a")
8053: stepName = "doc.Occurrences.AddByFilename"
8054: occurrence5 = doc.Occurrences.AddByFilename(filename4)
8055: stepName = "helpers.ClearInitialRelations"
8056: ClearInitialRelations(occurrence5)
8057: stepName = "occurrence5.PutTransform"
8058: occurrence5.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
8059: stepName = "occurrence5.OccurrenceDocument.Models.Item"
8060: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
8061: stepName = "helpers.FaceAt"
8062: face7 = FaceAt(componentmodel6, 0.0025, 0.0, 0.01, 1, 0, 0)
8063: stepName = "doc.CreateReference"
8064: reference8 = doc.CreateReference(occurrence5, face7)
8065: stepName = "occurrence2.OccurrenceDocument.Models.Item"
8066: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
8067: stepName = "helpers.FaceAt"
8068: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.01, 0, 0, 1)
8069: stepName = "doc.CreateReference"
8070: reference11 = doc.CreateReference(occurrence2, face10)
8071: stepName = "doc.Relations3d.AddTangent"
8072: array125 = TypedArray("Double", New Object() {0.0025, 0.0, 0.01})
8073: array126 = TypedArray("Double", New Object() {0.0, 0.0, 0.01})
8074: relation12 = doc.Relations3d.AddTangent(reference8, reference11, array125, array126, 0.0, False)
8075: stepName = "helpers.CheckJoint"
8076: CheckJoint(relation12, "tangent", 0.0, 0.0, False)
8077: stepName = "helpers.CheckAssembly"
8078: CheckAssembly(doc, 2, 2, 1)
            Case "A07a"
8080: stepName = "helpers.Dependency"
8081: filename1 = Dependency("P01a")
8082: stepName = "doc.Occurrences.AddByFilename"
8083: occurrence2 = doc.Occurrences.AddByFilename(filename1)
8084: stepName = "helpers.ClearInitialRelations"
8085: ClearInitialRelations(occurrence2)
8086: stepName = "occurrence2.PutTransform"
8087: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
8088: stepName = "doc.Relations3d.AddGround"
8089: ground3 = doc.Relations3d.AddGround(occurrence2)
8090: stepName = "helpers.Dependency"
8091: filename4 = Dependency("P02a")
8092: stepName = "doc.Occurrences.AddByFilename"
8093: occurrence5 = doc.Occurrences.AddByFilename(filename4)
8094: stepName = "helpers.ClearInitialRelations"
8095: ClearInitialRelations(occurrence5)
8096: stepName = "occurrence5.PutTransform"
8097: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
8098: stepName = "helpers.PatternOccurrence"
8099: PatternOccurrence(doc, occurrence5, "linear", 3, 0.07, "X")
8100: stepName = "helpers.CheckPlacements"
8101: array127 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 70.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 140.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 210.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0})
8102: CheckPlacements(doc, array127)
8103: stepName = "helpers.CheckAssembly"
8104: CheckAssembly(doc, -1, 1, 0)
            Case "A07b"
8106: stepName = "helpers.Dependency"
8107: filename1 = Dependency("P01a")
8108: stepName = "doc.Occurrences.AddByFilename"
8109: occurrence2 = doc.Occurrences.AddByFilename(filename1)
8110: stepName = "helpers.ClearInitialRelations"
8111: ClearInitialRelations(occurrence2)
8112: stepName = "occurrence2.PutTransform"
8113: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
8114: stepName = "doc.Relations3d.AddGround"
8115: ground3 = doc.Relations3d.AddGround(occurrence2)
8116: stepName = "helpers.Dependency"
8117: filename4 = Dependency("P02a")
8118: stepName = "doc.Occurrences.AddByFilename"
8119: occurrence5 = doc.Occurrences.AddByFilename(filename4)
8120: stepName = "helpers.ClearInitialRelations"
8121: ClearInitialRelations(occurrence5)
8122: stepName = "occurrence5.PutTransform"
8123: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
8124: stepName = "helpers.PatternOccurrence"
8125: PatternOccurrence(doc, occurrence5, "linear", 4, 0.07, "X")
8126: stepName = "helpers.CheckPlacements"
8127: array128 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 70.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 140.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 210.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 280.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0})
8128: CheckPlacements(doc, array128)
8129: stepName = "helpers.CheckAssembly"
8130: CheckAssembly(doc, -1, 1, 0)
            Case "A08a"
8132: stepName = "helpers.Dependency"
8133: filename1 = Dependency("P01a")
8134: stepName = "doc.Occurrences.AddByFilename"
8135: occurrence2 = doc.Occurrences.AddByFilename(filename1)
8136: stepName = "helpers.ClearInitialRelations"
8137: ClearInitialRelations(occurrence2)
8138: stepName = "occurrence2.PutTransform"
8139: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
8140: stepName = "doc.Relations3d.AddGround"
8141: ground3 = doc.Relations3d.AddGround(occurrence2)
8142: stepName = "helpers.Dependency"
8143: filename4 = Dependency("P02a")
8144: stepName = "doc.Occurrences.AddByFilename"
8145: occurrence5 = doc.Occurrences.AddByFilename(filename4)
8146: stepName = "helpers.ClearInitialRelations"
8147: ClearInitialRelations(occurrence5)
8148: stepName = "occurrence5.PutTransform"
8149: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
8150: stepName = "helpers.AssemblyState"
8151: array129 = TypedArray("Occurrence", New Object() {occurrence5})
8152: AssemblyState(doc, array129, "second", "master", True)
8153: stepName = "helpers.CheckAssembly"
8154: CheckAssembly(doc, 2, 1, 0)
            Case "A08b"
8156: stepName = "helpers.Dependency"
8157: filename1 = Dependency("P01a")
8158: stepName = "doc.Occurrences.AddByFilename"
8159: occurrence2 = doc.Occurrences.AddByFilename(filename1)
8160: stepName = "helpers.ClearInitialRelations"
8161: ClearInitialRelations(occurrence2)
8162: stepName = "occurrence2.PutTransform"
8163: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
8164: stepName = "doc.Relations3d.AddGround"
8165: ground3 = doc.Relations3d.AddGround(occurrence2)
8166: stepName = "helpers.Dependency"
8167: filename4 = Dependency("P02a")
8168: stepName = "doc.Occurrences.AddByFilename"
8169: occurrence5 = doc.Occurrences.AddByFilename(filename4)
8170: stepName = "helpers.ClearInitialRelations"
8171: ClearInitialRelations(occurrence5)
8172: stepName = "occurrence5.PutTransform"
8173: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
8174: stepName = "helpers.AssemblyState"
8175: array130 = TypedArray("Occurrence", New Object() {occurrence5})
8176: AssemblyState(doc, array130, "second", "second", True)
8177: stepName = "helpers.CheckAssembly"
8178: CheckAssembly(doc, 1, 1, 0)
            Case "A09a"
8180: stepName = "helpers.Dependency"
8181: filename1 = Dependency("P01a")
8182: stepName = "doc.Occurrences.AddByFilename"
8183: occurrence2 = doc.Occurrences.AddByFilename(filename1)
8184: stepName = "helpers.ClearInitialRelations"
8185: ClearInitialRelations(occurrence2)
8186: stepName = "occurrence2.PutTransform"
8187: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
8188: stepName = "doc.Relations3d.AddGround"
8189: ground3 = doc.Relations3d.AddGround(occurrence2)
8190: stepName = "helpers.Dependency"
8191: filename4 = Dependency("P02a")
8192: stepName = "doc.Occurrences.AddByFilename"
8193: occurrence5 = doc.Occurrences.AddByFilename(filename4)
8194: stepName = "helpers.ClearInitialRelations"
8195: ClearInitialRelations(occurrence5)
8196: stepName = "occurrence5.PutTransform"
8197: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
8198: stepName = "helpers.AssemblyState"
8199: array131 = TypedArray("Occurrence", New Object() {occurrence5})
8200: AssemblyState(doc, array131, "View1", "Default", False)
8201: stepName = "helpers.CheckAssembly"
8202: CheckAssembly(doc, 2, 1, 0)
            Case "A09b"
8204: stepName = "helpers.Dependency"
8205: filename1 = Dependency("P01a")
8206: stepName = "doc.Occurrences.AddByFilename"
8207: occurrence2 = doc.Occurrences.AddByFilename(filename1)
8208: stepName = "helpers.ClearInitialRelations"
8209: ClearInitialRelations(occurrence2)
8210: stepName = "occurrence2.PutTransform"
8211: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
8212: stepName = "doc.Relations3d.AddGround"
8213: ground3 = doc.Relations3d.AddGround(occurrence2)
8214: stepName = "helpers.Dependency"
8215: filename4 = Dependency("P02a")
8216: stepName = "doc.Occurrences.AddByFilename"
8217: occurrence5 = doc.Occurrences.AddByFilename(filename4)
8218: stepName = "helpers.ClearInitialRelations"
8219: ClearInitialRelations(occurrence5)
8220: stepName = "occurrence5.PutTransform"
8221: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
8222: stepName = "helpers.AssemblyState"
8223: array132 = TypedArray("Occurrence", New Object() {occurrence5})
8224: AssemblyState(doc, array132, "View1", "View1", False)
8225: stepName = "helpers.CheckAssembly"
8226: CheckAssembly(doc, 2, 1, 0)
            Case "A10a"
8228: stepName = "helpers.Dependency"
8229: filename1 = Dependency("P01a")
8230: stepName = "doc.Occurrences.AddByFilename"
8231: occurrence2 = doc.Occurrences.AddByFilename(filename1)
8232: stepName = "helpers.ClearInitialRelations"
8233: ClearInitialRelations(occurrence2)
8234: stepName = "occurrence2.PutTransform"
8235: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
8236: stepName = "doc.Relations3d.AddGround"
8237: ground3 = doc.Relations3d.AddGround(occurrence2)
8238: stepName = "helpers.Dependency"
8239: filename4 = Dependency("P02a")
8240: stepName = "doc.Occurrences.AddByFilename"
8241: occurrence5 = doc.Occurrences.AddByFilename(filename4)
8242: stepName = "helpers.ClearInitialRelations"
8243: ClearInitialRelations(occurrence5)
8244: stepName = "occurrence5.PutTransform"
8245: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
8246: stepName = "helpers.ApplyAppearance"
8247: ApplyAppearance(doc, occurrence2, "blue", "occurrence")
8248: stepName = "helpers.CheckAssembly"
8249: CheckAssembly(doc, 2, 1, 0)
            Case "A10b"
8251: stepName = "helpers.Dependency"
8252: filename1 = Dependency("P01a")
8253: stepName = "doc.Occurrences.AddByFilename"
8254: occurrence2 = doc.Occurrences.AddByFilename(filename1)
8255: stepName = "helpers.ClearInitialRelations"
8256: ClearInitialRelations(occurrence2)
8257: stepName = "occurrence2.PutTransform"
8258: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
8259: stepName = "doc.Relations3d.AddGround"
8260: ground3 = doc.Relations3d.AddGround(occurrence2)
8261: stepName = "helpers.Dependency"
8262: filename4 = Dependency("P02a")
8263: stepName = "doc.Occurrences.AddByFilename"
8264: occurrence5 = doc.Occurrences.AddByFilename(filename4)
8265: stepName = "helpers.ClearInitialRelations"
8266: ClearInitialRelations(occurrence5)
8267: stepName = "occurrence5.PutTransform"
8268: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
8269: stepName = "helpers.ApplyAppearance"
8270: ApplyAppearance(doc, occurrence2, "green", "occurrence")
8271: stepName = "helpers.CheckAssembly"
8272: CheckAssembly(doc, 2, 1, 0)
            Case "A11a"
8274: stepName = "helpers.Dependency"
8275: filename1 = Dependency("P01a")
8276: stepName = "doc.Occurrences.AddByFilename"
8277: occurrence2 = doc.Occurrences.AddByFilename(filename1)
8278: stepName = "helpers.ClearInitialRelations"
8279: ClearInitialRelations(occurrence2)
8280: stepName = "occurrence2.PutTransform"
8281: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
8282: stepName = "doc.Relations3d.AddGround"
8283: ground3 = doc.Relations3d.AddGround(occurrence2)
8284: stepName = "helpers.Dependency"
8285: filename4 = Dependency("P01a")
8286: stepName = "doc.Occurrences.AddByFilename"
8287: occurrence5 = doc.Occurrences.AddByFilename(filename4)
8288: stepName = "helpers.ClearInitialRelations"
8289: ClearInitialRelations(occurrence5)
8290: stepName = "occurrence5.PutTransform"
8291: occurrence5.PutTransform(0.04, 0.0, 0.0, 0, 0, 1.5707963267948966)
8292: stepName = "helpers.CheckFree"
8293: CheckFree(occurrence5, "block2", "XYZ", "XYZ")
8294: stepName = "helpers.CheckPlacements"
8295: array133 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 40.0, 0.0, 0.0, 0.0, -1.0, 0.0, 1.0, 0.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0})
8296: CheckPlacements(doc, array133)
8297: stepName = "helpers.CheckAssembly"
8298: CheckAssembly(doc, 2, 1, 0)
            Case "A11b"
8300: stepName = "helpers.Dependency"
8301: filename1 = Dependency("P01a")
8302: stepName = "doc.Occurrences.AddByFilename"
8303: occurrence2 = doc.Occurrences.AddByFilename(filename1)
8304: stepName = "helpers.ClearInitialRelations"
8305: ClearInitialRelations(occurrence2)
8306: stepName = "occurrence2.PutTransform"
8307: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
8308: stepName = "doc.Relations3d.AddGround"
8309: ground3 = doc.Relations3d.AddGround(occurrence2)
8310: stepName = "helpers.Dependency"
8311: filename4 = Dependency("P01a")
8312: stepName = "doc.Occurrences.AddByFilename"
8313: occurrence5 = doc.Occurrences.AddByFilename(filename4)
8314: stepName = "helpers.ClearInitialRelations"
8315: ClearInitialRelations(occurrence5)
8316: stepName = "occurrence5.PutTransform"
8317: occurrence5.PutTransform(0.04, 0.0, 0.02, 3.141592653589793, 0, 0)
8318: stepName = "helpers.CheckFree"
8319: CheckFree(occurrence5, "block2", "XYZ", "XYZ")
8320: stepName = "helpers.CheckPlacements"
8321: array134 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 40.0, 0.0, 20.0, 1.0, 0.0, 0.0, 0.0, -1.0, 0.0, 0.0, 0.0, -1.0, 1.0, 1.0})
8322: CheckPlacements(doc, array134)
8323: stepName = "helpers.CheckAssembly"
8324: CheckAssembly(doc, 2, 1, 0)
            Case "A11c"
8326: stepName = "helpers.Dependency"
8327: filename1 = Dependency("P01a")
8328: stepName = "doc.Occurrences.AddByFilename"
8329: occurrence2 = doc.Occurrences.AddByFilename(filename1)
8330: stepName = "helpers.ClearInitialRelations"
8331: ClearInitialRelations(occurrence2)
8332: stepName = "occurrence2.PutTransform"
8333: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
8334: stepName = "doc.Relations3d.AddGround"
8335: ground3 = doc.Relations3d.AddGround(occurrence2)
8336: stepName = "helpers.Dependency"
8337: filename4 = Dependency("P01a")
8338: stepName = "doc.Occurrences.AddByFilename"
8339: occurrence5 = doc.Occurrences.AddByFilename(filename4)
8340: stepName = "helpers.ClearInitialRelations"
8341: ClearInitialRelations(occurrence5)
8342: stepName = "occurrence5.PutTransform"
8343: occurrence5.PutTransform(0.04, 0.0, 0.0, 0, 1.5707963267948966, 0)
8344: stepName = "helpers.CheckFree"
8345: CheckFree(occurrence5, "block2", "XYZ", "XYZ")
8346: stepName = "helpers.CheckPlacements"
8347: array135 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 40.0, 0.0, 0.0, 0.0, 0.0, 1.0, 0.0, 1.0, 0.0, -1.0, 0.0, 0.0, 1.0, 1.0})
8348: CheckPlacements(doc, array135)
8349: stepName = "helpers.CheckAssembly"
8350: CheckAssembly(doc, 2, 1, 0)
            Case "A12a"
8352: stepName = "helpers.SubAssemblyFile"
8353: filename1 = SubAssemblyFile(doc, "A12a/A12-sub", "A12-sub")
8354: stepName = "helpers.Dependency"
8355: filename2 = Dependency("P02a")
8356: stepName = "doc.Occurrences.AddByFilename"
8357: occurrence3 = doc.Occurrences.AddByFilename(filename2)
8358: stepName = "helpers.ClearInitialRelations"
8359: ClearInitialRelations(occurrence3)
8360: stepName = "occurrence3.PutTransform"
8361: occurrence3.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
8362: stepName = "doc.Relations3d.AddGround"
8363: ground4 = doc.Relations3d.AddGround(occurrence3)
8364: stepName = "doc.Occurrences.AddByFilename"
8365: occurrence5 = doc.Occurrences.AddByFilename(filename1)
8366: stepName = "helpers.ClearInitialRelations"
8367: ClearInitialRelations(occurrence5)
8368: stepName = "occurrence5.PutTransform"
8369: occurrence5.PutTransform(0.06, 0.0, 0.0, 0, 0, 0)
8370: stepName = "helpers.CheckFree"
8371: CheckFree(occurrence5, "sub", "XYZ", "XYZ")
8372: stepName = "helpers.CheckPlacements"
8373: array136 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0, 60.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 60.0, 0.0, 10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0})
8374: CheckPlacements(doc, array136)
8375: stepName = "helpers.CheckAssembly"
8376: CheckAssembly(doc, 2, 1, 0)
            Case "A12b"
8378: stepName = "helpers.SubAssemblyFile"
8379: filename1 = SubAssemblyFile(doc, "A12b/A12-sub", "A12-sub")
8380: stepName = "helpers.Dependency"
8381: filename2 = Dependency("P02a")
8382: stepName = "doc.Occurrences.AddByFilename"
8383: occurrence3 = doc.Occurrences.AddByFilename(filename2)
8384: stepName = "helpers.ClearInitialRelations"
8385: ClearInitialRelations(occurrence3)
8386: stepName = "occurrence3.PutTransform"
8387: occurrence3.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
8388: stepName = "doc.Relations3d.AddGround"
8389: ground4 = doc.Relations3d.AddGround(occurrence3)
8390: stepName = "doc.Occurrences.AddByFilename"
8391: occurrence5 = doc.Occurrences.AddByFilename(filename1)
8392: stepName = "helpers.ClearInitialRelations"
8393: ClearInitialRelations(occurrence5)
8394: stepName = "occurrence5.PutTransform"
8395: occurrence5.PutTransform(0.06, 0.0, 0.0, 0, 0, 0)
8396: stepName = "doc.Relations3d.AddGround"
8397: ground6 = doc.Relations3d.AddGround(occurrence5)
8398: stepName = "helpers.CheckPlacements"
8399: array137 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0, 60.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 60.0, 0.0, 10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0})
8400: CheckPlacements(doc, array137)
8401: stepName = "helpers.CheckAssembly"
8402: CheckAssembly(doc, 2, 2, 0)
            Case "A12c"
8404: stepName = "helpers.SubAssemblyFile"
8405: filename1 = SubAssemblyFile(doc, "A12c/A12-sub", "A12-sub")
8406: stepName = "helpers.Dependency"
8407: filename2 = Dependency("P02a")
8408: stepName = "doc.Occurrences.AddByFilename"
8409: occurrence3 = doc.Occurrences.AddByFilename(filename2)
8410: stepName = "helpers.ClearInitialRelations"
8411: ClearInitialRelations(occurrence3)
8412: stepName = "occurrence3.PutTransform"
8413: occurrence3.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
8414: stepName = "doc.Relations3d.AddGround"
8415: ground4 = doc.Relations3d.AddGround(occurrence3)
8416: stepName = "doc.Occurrences.AddByFilename"
8417: occurrence5 = doc.Occurrences.AddByFilename(filename1)
8418: stepName = "helpers.ClearInitialRelations"
8419: ClearInitialRelations(occurrence5)
8420: stepName = "occurrence5.PutTransform"
8421: occurrence5.PutTransform(0.06, 0.0, 0.0, 0, 0, 1.5707963267948966)
8422: stepName = "helpers.CheckFree"
8423: CheckFree(occurrence5, "sub", "XYZ", "XYZ")
8424: stepName = "helpers.CheckPlacements"
8425: array138 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0, 60.0, 0.0, 0.0, 0.0, -1.0, 0.0, 1.0, 0.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 60.0, 0.0, 10.0, 0.0, -1.0, 0.0, 1.0, 0.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0})
8426: CheckPlacements(doc, array138)
8427: stepName = "helpers.CheckAssembly"
8428: CheckAssembly(doc, 2, 1, 0)
            Case "A13a"
8430: stepName = "helpers.SubAssemblyFile"
8431: filename1 = SubAssemblyFile(doc, "A13a/A13-pair", "A13-pair")
8432: stepName = "helpers.SubAssemblyFile"
8433: filename2 = SubAssemblyFile(doc, "A13a/A13-mid", "A13-mid")
8434: stepName = "doc.Occurrences.AddByFilename"
8435: occurrence3 = doc.Occurrences.AddByFilename(filename2)
8436: stepName = "helpers.ClearInitialRelations"
8437: ClearInitialRelations(occurrence3)
8438: stepName = "occurrence3.PutTransform"
8439: occurrence3.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
8440: stepName = "doc.Relations3d.AddGround"
8441: ground4 = doc.Relations3d.AddGround(occurrence3)
8442: stepName = "helpers.CheckPlacements"
8443: array139 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 0.0, 0.0, 10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0})
8444: CheckPlacements(doc, array139)
8445: stepName = "helpers.CheckAssembly"
8446: CheckAssembly(doc, 1, 1, 0)
            Case "A13b"
8448: stepName = "helpers.SubAssemblyFile"
8449: filename1 = SubAssemblyFile(doc, "A13b/A13-pair", "A13-pair")
8450: stepName = "helpers.SubAssemblyFile"
8451: filename2 = SubAssemblyFile(doc, "A13b/A13-mid", "A13-mid")
8452: stepName = "doc.Occurrences.AddByFilename"
8453: occurrence3 = doc.Occurrences.AddByFilename(filename2)
8454: stepName = "helpers.ClearInitialRelations"
8455: ClearInitialRelations(occurrence3)
8456: stepName = "occurrence3.PutTransform"
8457: occurrence3.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
8458: stepName = "doc.Relations3d.AddGround"
8459: ground4 = doc.Relations3d.AddGround(occurrence3)
8460: stepName = "doc.Occurrences.AddByFilename"
8461: occurrence5 = doc.Occurrences.AddByFilename(filename2)
8462: stepName = "helpers.ClearInitialRelations"
8463: ClearInitialRelations(occurrence5)
8464: stepName = "occurrence5.PutTransform"
8465: occurrence5.PutTransform(0.08, 0.0, 0.0, 0, 0, 1.5707963267948966)
8466: stepName = "helpers.CheckFree"
8467: CheckFree(occurrence5, "mid2", "XYZ", "XYZ")
8468: stepName = "helpers.CheckPlacements"
8469: array140 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 0.0, 0.0, 10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0, 80.0, 0.0, 0.0, 0.0, -1.0, 0.0, 1.0, 0.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0, 80.0, 0.0, 0.0, 0.0, -1.0, 0.0, 1.0, 0.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 80.0, 0.0, 10.0, 0.0, -1.0, 0.0, 1.0, 0.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0})
8470: CheckPlacements(doc, array140)
8471: stepName = "helpers.CheckAssembly"
8472: CheckAssembly(doc, 2, 1, 0)
            Case "A14a"
8474: stepName = "helpers.Dependency"
8475: filename1 = Dependency("P01a")
8476: stepName = "doc.Occurrences.AddByFilename"
8477: occurrence2 = doc.Occurrences.AddByFilename(filename1)
8478: stepName = "helpers.ClearInitialRelations"
8479: ClearInitialRelations(occurrence2)
8480: stepName = "occurrence2.PutTransform"
8481: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
8482: stepName = "doc.Relations3d.AddGround"
8483: ground3 = doc.Relations3d.AddGround(occurrence2)
8484: stepName = "helpers.Dependency"
8485: filename4 = Dependency("P01a")
8486: stepName = "doc.Occurrences.AddByFilename"
8487: occurrence5 = doc.Occurrences.AddByFilename(filename4)
8488: stepName = "helpers.ClearInitialRelations"
8489: ClearInitialRelations(occurrence5)
8490: stepName = "occurrence5.PutTransform"
8491: occurrence5.PutTransform(0.0, 0.0, 0.01, 0, 0, 0)
8492: stepName = "occurrence5.OccurrenceDocument.Models.Item"
8493: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
8494: stepName = "helpers.FaceAt"
8495: face7 = FaceAt(componentmodel6, 0.0, 0.0, 0.0, 0, 0, -1)
8496: stepName = "doc.CreateReference"
8497: reference8 = doc.CreateReference(occurrence5, face7)
8498: stepName = "occurrence2.OccurrenceDocument.Models.Item"
8499: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
8500: stepName = "helpers.FaceAt"
8501: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.01, 0, 0, 1)
8502: stepName = "doc.CreateReference"
8503: reference11 = doc.CreateReference(occurrence2, face10)
8504: stepName = "doc.Relations3d.AddPlanar"
8505: array141 = TypedArray("Double", New Object() {0.0, 0.0, 0.0})
8506: array142 = TypedArray("Double", New Object() {0.0, 0.0, 0.01})
8507: relation12 = doc.Relations3d.AddPlanar(reference8, reference11, False, array141, array142)
8508: stepName = "relation12.FixedOffset"
8509: relation12.FixedOffset = True
8510: stepName = "relation12.Offset"
8511: relation12.Offset = 0.0
8512: stepName = "relation12.NormalsAligned"
8513: relation12.NormalsAligned = False
8514: stepName = "occurrence5.OccurrenceDocument.Models.Item"
8515: componentmodel13 = occurrence5.OccurrenceDocument.Models.Item(1)
8516: stepName = "helpers.FaceAt"
8517: face14 = FaceAt(componentmodel13, 0.01, 0.0, 0.005, 1, 0, 0)
8518: stepName = "doc.CreateReference"
8519: reference15 = doc.CreateReference(occurrence5, face14)
8520: stepName = "occurrence2.OccurrenceDocument.Models.Item"
8521: componentmodel16 = occurrence2.OccurrenceDocument.Models.Item(1)
8522: stepName = "helpers.FaceAt"
8523: face17 = FaceAt(componentmodel16, 0.01, 0.0, 0.005, 1, 0, 0)
8524: stepName = "doc.CreateReference"
8525: reference18 = doc.CreateReference(occurrence2, face17)
8526: stepName = "doc.Relations3d.AddPlanar"
8527: array143 = TypedArray("Double", New Object() {0.01, 0.0, 0.005})
8528: array144 = TypedArray("Double", New Object() {0.01, 0.0, 0.005})
8529: relation19 = doc.Relations3d.AddPlanar(reference15, reference18, True, array143, array144)
8530: stepName = "relation19.FixedOffset"
8531: relation19.FixedOffset = True
8532: stepName = "relation19.Offset"
8533: relation19.Offset = 0.0
8534: stepName = "relation19.NormalsAligned"
8535: relation19.NormalsAligned = True
8536: stepName = "occurrence5.OccurrenceDocument.Models.Item"
8537: componentmodel20 = occurrence5.OccurrenceDocument.Models.Item(1)
8538: stepName = "helpers.FaceAt"
8539: face21 = FaceAt(componentmodel20, 0.0, 0.015, 0.005, 0, 1, 0)
8540: stepName = "doc.CreateReference"
8541: reference22 = doc.CreateReference(occurrence5, face21)
8542: stepName = "occurrence2.OccurrenceDocument.Models.Item"
8543: componentmodel23 = occurrence2.OccurrenceDocument.Models.Item(1)
8544: stepName = "helpers.FaceAt"
8545: face24 = FaceAt(componentmodel23, 0.0, 0.015, 0.005, 0, 1, 0)
8546: stepName = "doc.CreateReference"
8547: reference25 = doc.CreateReference(occurrence2, face24)
8548: stepName = "doc.Relations3d.AddPlanar"
8549: array145 = TypedArray("Double", New Object() {0.0, 0.015, 0.005})
8550: array146 = TypedArray("Double", New Object() {0.0, 0.015, 0.005})
8551: relation26 = doc.Relations3d.AddPlanar(reference22, reference25, True, array145, array146)
8552: stepName = "relation26.FixedOffset"
8553: relation26.FixedOffset = True
8554: stepName = "relation26.Offset"
8555: relation26.Offset = 0.0
8556: stepName = "relation26.NormalsAligned"
8557: relation26.NormalsAligned = True
8558: stepName = "helpers.CheckJoint"
8559: CheckJoint(relation12, "planar", 0.0, 0.0, False)
8560: stepName = "helpers.CheckJoint"
8561: CheckJoint(relation19, "planar", 0.0, 0.0, True)
8562: stepName = "helpers.CheckJoint"
8563: CheckJoint(relation26, "planar", 0.0, 0.0, True)
8564: stepName = "helpers.CheckFree"
8565: CheckFree(occurrence5, "block2", "", "")
8566: stepName = "helpers.CheckPlacements"
8567: array147 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 0.0, 0.0, 10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0})
8568: CheckPlacements(doc, array147)
8569: stepName = "helpers.CheckAssembly"
8570: CheckAssembly(doc, 2, 4, 3)
            Case "A14b"
8572: stepName = "helpers.Dependency"
8573: filename1 = Dependency("P01a")
8574: stepName = "doc.Occurrences.AddByFilename"
8575: occurrence2 = doc.Occurrences.AddByFilename(filename1)
8576: stepName = "helpers.ClearInitialRelations"
8577: ClearInitialRelations(occurrence2)
8578: stepName = "occurrence2.PutTransform"
8579: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
8580: stepName = "doc.Relations3d.AddGround"
8581: ground3 = doc.Relations3d.AddGround(occurrence2)
8582: stepName = "helpers.Dependency"
8583: filename4 = Dependency("P01a")
8584: stepName = "doc.Occurrences.AddByFilename"
8585: occurrence5 = doc.Occurrences.AddByFilename(filename4)
8586: stepName = "helpers.ClearInitialRelations"
8587: ClearInitialRelations(occurrence5)
8588: stepName = "occurrence5.PutTransform"
8589: occurrence5.PutTransform(0.005, 0.0, 0.01, 0, 0, 0)
8590: stepName = "occurrence5.OccurrenceDocument.Models.Item"
8591: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
8592: stepName = "helpers.FaceAt"
8593: face7 = FaceAt(componentmodel6, 0.0, 0.0, 0.0, 0, 0, -1)
8594: stepName = "doc.CreateReference"
8595: reference8 = doc.CreateReference(occurrence5, face7)
8596: stepName = "occurrence2.OccurrenceDocument.Models.Item"
8597: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
8598: stepName = "helpers.FaceAt"
8599: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.01, 0, 0, 1)
8600: stepName = "doc.CreateReference"
8601: reference11 = doc.CreateReference(occurrence2, face10)
8602: stepName = "doc.Relations3d.AddPlanar"
8603: array148 = TypedArray("Double", New Object() {0.0, 0.0, 0.0})
8604: array149 = TypedArray("Double", New Object() {0.0, 0.0, 0.01})
8605: relation12 = doc.Relations3d.AddPlanar(reference8, reference11, False, array148, array149)
8606: stepName = "relation12.FixedOffset"
8607: relation12.FixedOffset = True
8608: stepName = "relation12.Offset"
8609: relation12.Offset = 0.0
8610: stepName = "relation12.NormalsAligned"
8611: relation12.NormalsAligned = False
8612: stepName = "occurrence5.OccurrenceDocument.Models.Item"
8613: componentmodel13 = occurrence5.OccurrenceDocument.Models.Item(1)
8614: stepName = "helpers.FaceAt"
8615: face14 = FaceAt(componentmodel13, 0.01, 0.0, 0.005, 1, 0, 0)
8616: stepName = "doc.CreateReference"
8617: reference15 = doc.CreateReference(occurrence5, face14)
8618: stepName = "occurrence2.OccurrenceDocument.Models.Item"
8619: componentmodel16 = occurrence2.OccurrenceDocument.Models.Item(1)
8620: stepName = "helpers.FaceAt"
8621: face17 = FaceAt(componentmodel16, 0.01, 0.0, 0.005, 1, 0, 0)
8622: stepName = "doc.CreateReference"
8623: reference18 = doc.CreateReference(occurrence2, face17)
8624: stepName = "doc.Relations3d.AddPlanar"
8625: array150 = TypedArray("Double", New Object() {0.01, 0.0, 0.005})
8626: array151 = TypedArray("Double", New Object() {0.01, 0.0, 0.005})
8627: relation19 = doc.Relations3d.AddPlanar(reference15, reference18, True, array150, array151)
8628: stepName = "relation19.FixedOffset"
8629: relation19.FixedOffset = True
8630: stepName = "relation19.Offset"
8631: relation19.Offset = -0.005
8632: stepName = "relation19.NormalsAligned"
8633: relation19.NormalsAligned = True
8634: stepName = "occurrence5.OccurrenceDocument.Models.Item"
8635: componentmodel20 = occurrence5.OccurrenceDocument.Models.Item(1)
8636: stepName = "helpers.FaceAt"
8637: face21 = FaceAt(componentmodel20, 0.0, 0.015, 0.005, 0, 1, 0)
8638: stepName = "doc.CreateReference"
8639: reference22 = doc.CreateReference(occurrence5, face21)
8640: stepName = "occurrence2.OccurrenceDocument.Models.Item"
8641: componentmodel23 = occurrence2.OccurrenceDocument.Models.Item(1)
8642: stepName = "helpers.FaceAt"
8643: face24 = FaceAt(componentmodel23, 0.0, 0.015, 0.005, 0, 1, 0)
8644: stepName = "doc.CreateReference"
8645: reference25 = doc.CreateReference(occurrence2, face24)
8646: stepName = "doc.Relations3d.AddPlanar"
8647: array152 = TypedArray("Double", New Object() {0.0, 0.015, 0.005})
8648: array153 = TypedArray("Double", New Object() {0.0, 0.015, 0.005})
8649: relation26 = doc.Relations3d.AddPlanar(reference22, reference25, True, array152, array153)
8650: stepName = "relation26.FixedOffset"
8651: relation26.FixedOffset = True
8652: stepName = "relation26.Offset"
8653: relation26.Offset = 0.0
8654: stepName = "relation26.NormalsAligned"
8655: relation26.NormalsAligned = True
8656: stepName = "helpers.CheckJoint"
8657: CheckJoint(relation12, "planar", 0.0, 0.0, False)
8658: stepName = "helpers.CheckJoint"
8659: CheckJoint(relation19, "planar", -0.005, 0.0, True)
8660: stepName = "helpers.CheckJoint"
8661: CheckJoint(relation26, "planar", 0.0, 0.0, True)
8662: stepName = "helpers.CheckFree"
8663: CheckFree(occurrence5, "block2", "", "")
8664: stepName = "helpers.CheckPlacements"
8665: array154 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 5.0, 0.0, 10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0})
8666: CheckPlacements(doc, array154)
8667: stepName = "helpers.CheckAssembly"
8668: CheckAssembly(doc, 2, 4, 3)
            Case "A14c"
8670: stepName = "helpers.Dependency"
8671: filename1 = Dependency("P01a")
8672: stepName = "doc.Occurrences.AddByFilename"
8673: occurrence2 = doc.Occurrences.AddByFilename(filename1)
8674: stepName = "helpers.ClearInitialRelations"
8675: ClearInitialRelations(occurrence2)
8676: stepName = "occurrence2.PutTransform"
8677: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
8678: stepName = "doc.Relations3d.AddGround"
8679: ground3 = doc.Relations3d.AddGround(occurrence2)
8680: stepName = "helpers.Dependency"
8681: filename4 = Dependency("P01a")
8682: stepName = "doc.Occurrences.AddByFilename"
8683: occurrence5 = doc.Occurrences.AddByFilename(filename4)
8684: stepName = "helpers.ClearInitialRelations"
8685: ClearInitialRelations(occurrence5)
8686: stepName = "occurrence5.PutTransform"
8687: occurrence5.PutTransform(0.0, 0.0, 0.01, 0, 0, 3.141592653589793)
8688: stepName = "occurrence5.OccurrenceDocument.Models.Item"
8689: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
8690: stepName = "helpers.FaceAt"
8691: face7 = FaceAt(componentmodel6, 0.0, 0.0, 0.0, 0, 0, -1)
8692: stepName = "doc.CreateReference"
8693: reference8 = doc.CreateReference(occurrence5, face7)
8694: stepName = "occurrence2.OccurrenceDocument.Models.Item"
8695: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
8696: stepName = "helpers.FaceAt"
8697: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.01, 0, 0, 1)
8698: stepName = "doc.CreateReference"
8699: reference11 = doc.CreateReference(occurrence2, face10)
8700: stepName = "doc.Relations3d.AddPlanar"
8701: array155 = TypedArray("Double", New Object() {0.0, 0.0, 0.0})
8702: array156 = TypedArray("Double", New Object() {0.0, 0.0, 0.01})
8703: relation12 = doc.Relations3d.AddPlanar(reference8, reference11, False, array155, array156)
8704: stepName = "relation12.FixedOffset"
8705: relation12.FixedOffset = True
8706: stepName = "relation12.Offset"
8707: relation12.Offset = 0.0
8708: stepName = "relation12.NormalsAligned"
8709: relation12.NormalsAligned = False
8710: stepName = "occurrence5.OccurrenceDocument.Models.Item"
8711: componentmodel13 = occurrence5.OccurrenceDocument.Models.Item(1)
8712: stepName = "helpers.FaceAt"
8713: face14 = FaceAt(componentmodel13, -0.01, 0.0, 0.005, -1, 0, 0)
8714: stepName = "doc.CreateReference"
8715: reference15 = doc.CreateReference(occurrence5, face14)
8716: stepName = "occurrence2.OccurrenceDocument.Models.Item"
8717: componentmodel16 = occurrence2.OccurrenceDocument.Models.Item(1)
8718: stepName = "helpers.FaceAt"
8719: face17 = FaceAt(componentmodel16, 0.01, 0.0, 0.005, 1, 0, 0)
8720: stepName = "doc.CreateReference"
8721: reference18 = doc.CreateReference(occurrence2, face17)
8722: stepName = "doc.Relations3d.AddPlanar"
8723: array157 = TypedArray("Double", New Object() {-0.01, 0.0, 0.005})
8724: array158 = TypedArray("Double", New Object() {0.01, 0.0, 0.005})
8725: relation19 = doc.Relations3d.AddPlanar(reference15, reference18, True, array157, array158)
8726: stepName = "relation19.FixedOffset"
8727: relation19.FixedOffset = True
8728: stepName = "relation19.Offset"
8729: relation19.Offset = 0.0
8730: stepName = "relation19.NormalsAligned"
8731: relation19.NormalsAligned = True
8732: stepName = "occurrence5.OccurrenceDocument.Models.Item"
8733: componentmodel20 = occurrence5.OccurrenceDocument.Models.Item(1)
8734: stepName = "helpers.FaceAt"
8735: face21 = FaceAt(componentmodel20, 0.0, -0.015, 0.005, 0, -1, 0)
8736: stepName = "doc.CreateReference"
8737: reference22 = doc.CreateReference(occurrence5, face21)
8738: stepName = "occurrence2.OccurrenceDocument.Models.Item"
8739: componentmodel23 = occurrence2.OccurrenceDocument.Models.Item(1)
8740: stepName = "helpers.FaceAt"
8741: face24 = FaceAt(componentmodel23, 0.0, 0.015, 0.005, 0, 1, 0)
8742: stepName = "doc.CreateReference"
8743: reference25 = doc.CreateReference(occurrence2, face24)
8744: stepName = "doc.Relations3d.AddPlanar"
8745: array159 = TypedArray("Double", New Object() {0.0, -0.015, 0.005})
8746: array160 = TypedArray("Double", New Object() {0.0, 0.015, 0.005})
8747: relation26 = doc.Relations3d.AddPlanar(reference22, reference25, True, array159, array160)
8748: stepName = "relation26.FixedOffset"
8749: relation26.FixedOffset = True
8750: stepName = "relation26.Offset"
8751: relation26.Offset = 0.0
8752: stepName = "relation26.NormalsAligned"
8753: relation26.NormalsAligned = True
8754: stepName = "helpers.CheckJoint"
8755: CheckJoint(relation12, "planar", 0.0, 0.0, False)
8756: stepName = "helpers.CheckJoint"
8757: CheckJoint(relation19, "planar", 0.0, 0.0, True)
8758: stepName = "helpers.CheckJoint"
8759: CheckJoint(relation26, "planar", 0.0, 0.0, True)
8760: stepName = "helpers.CheckFree"
8761: CheckFree(occurrence5, "block2", "", "")
8762: stepName = "helpers.CheckPlacements"
8763: array161 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 0.0, 0.0, 10.0, -1.0, 0.0, 0.0, 0.0, -1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0})
8764: CheckPlacements(doc, array161)
8765: stepName = "helpers.CheckAssembly"
8766: CheckAssembly(doc, 2, 4, 3)
            Case "A15a"
8768: stepName = "helpers.Dependency"
8769: filename1 = Dependency("P02a")
8770: stepName = "doc.Occurrences.AddByFilename"
8771: occurrence2 = doc.Occurrences.AddByFilename(filename1)
8772: stepName = "helpers.ClearInitialRelations"
8773: ClearInitialRelations(occurrence2)
8774: stepName = "occurrence2.PutTransform"
8775: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
8776: stepName = "doc.Relations3d.AddGround"
8777: ground3 = doc.Relations3d.AddGround(occurrence2)
8778: stepName = "helpers.Dependency"
8779: filename4 = Dependency("P01a")
8780: stepName = "doc.Occurrences.AddByFilename"
8781: occurrence5 = doc.Occurrences.AddByFilename(filename4)
8782: stepName = "helpers.ClearInitialRelations"
8783: ClearInitialRelations(occurrence5)
8784: stepName = "occurrence5.PutTransform"
8785: occurrence5.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
8786: stepName = "helpers.AxialZ"
8787: axial6 = AxialZ(doc, occurrence5, occurrence2, True)
8788: stepName = "occurrence5.OccurrenceDocument.Models.Item"
8789: componentmodel7 = occurrence5.OccurrenceDocument.Models.Item(1)
8790: stepName = "helpers.FaceAt"
8791: face8 = FaceAt(componentmodel7, 0.0, 0.0, 0.0, 0, 0, -1)
8792: stepName = "doc.CreateReference"
8793: reference9 = doc.CreateReference(occurrence5, face8)
8794: stepName = "occurrence2.OccurrenceDocument.Models.Item"
8795: componentmodel10 = occurrence2.OccurrenceDocument.Models.Item(1)
8796: stepName = "helpers.FaceAt"
8797: face11 = FaceAt(componentmodel10, 0.025, 0.0, 0.0, 0, 0, -1)
8798: stepName = "doc.CreateReference"
8799: reference12 = doc.CreateReference(occurrence2, face11)
8800: stepName = "doc.Relations3d.AddPlanar"
8801: array162 = TypedArray("Double", New Object() {0.0, 0.0, 0.0})
8802: array163 = TypedArray("Double", New Object() {0.025, 0.0, 0.0})
8803: relation13 = doc.Relations3d.AddPlanar(reference9, reference12, True, array162, array163)
8804: stepName = "relation13.FixedOffset"
8805: relation13.FixedOffset = True
8806: stepName = "relation13.Offset"
8807: relation13.Offset = 0.0
8808: stepName = "relation13.NormalsAligned"
8809: relation13.NormalsAligned = True
8810: stepName = "helpers.CardNote"
8811: CardNote("no limit stored: Solid Edge stores no rotation, cone or in-plane limit through its API")
8812: stepName = "occurrence5.PutTransform"
8813: occurrence5.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
8814: stepName = "helpers.CheckJoint"
8815: CheckJoint(axial6, "axial", 0.0, 0.0, False)
8816: stepName = "helpers.CheckJoint"
8817: CheckJoint(relation13, "planar", 0.0, 0.0, True)
8818: stepName = "helpers.CheckFree"
8819: CheckFree(occurrence5, "block", "Z", "")
8820: stepName = "helpers.CheckPlacements"
8821: array164 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0})
8822: CheckPlacements(doc, array164)
8823: stepName = "helpers.CheckAssembly"
8824: CheckAssembly(doc, 2, 3, 2)
            Case "A15b"
8826: stepName = "helpers.Dependency"
8827: filename1 = Dependency("P02a")
8828: stepName = "doc.Occurrences.AddByFilename"
8829: occurrence2 = doc.Occurrences.AddByFilename(filename1)
8830: stepName = "helpers.ClearInitialRelations"
8831: ClearInitialRelations(occurrence2)
8832: stepName = "occurrence2.PutTransform"
8833: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
8834: stepName = "doc.Relations3d.AddGround"
8835: ground3 = doc.Relations3d.AddGround(occurrence2)
8836: stepName = "helpers.Dependency"
8837: filename4 = Dependency("P01a")
8838: stepName = "doc.Occurrences.AddByFilename"
8839: occurrence5 = doc.Occurrences.AddByFilename(filename4)
8840: stepName = "helpers.ClearInitialRelations"
8841: ClearInitialRelations(occurrence5)
8842: stepName = "occurrence5.PutTransform"
8843: occurrence5.PutTransform(0.0, 0.0, 0.0, 0, 0, 0.5235987755982988)
8844: stepName = "helpers.AxialZ"
8845: axial6 = AxialZ(doc, occurrence5, occurrence2, True)
8846: stepName = "occurrence5.OccurrenceDocument.Models.Item"
8847: componentmodel7 = occurrence5.OccurrenceDocument.Models.Item(1)
8848: stepName = "helpers.FaceAt"
8849: face8 = FaceAt(componentmodel7, 0.0, 0.0, 0.0, 0, 0, -1)
8850: stepName = "doc.CreateReference"
8851: reference9 = doc.CreateReference(occurrence5, face8)
8852: stepName = "occurrence2.OccurrenceDocument.Models.Item"
8853: componentmodel10 = occurrence2.OccurrenceDocument.Models.Item(1)
8854: stepName = "helpers.FaceAt"
8855: face11 = FaceAt(componentmodel10, 0.025, 0.0, 0.0, 0, 0, -1)
8856: stepName = "doc.CreateReference"
8857: reference12 = doc.CreateReference(occurrence2, face11)
8858: stepName = "doc.Relations3d.AddPlanar"
8859: array165 = TypedArray("Double", New Object() {0.0, 0.0, 0.0})
8860: array166 = TypedArray("Double", New Object() {0.025, 0.0, 0.0})
8861: relation13 = doc.Relations3d.AddPlanar(reference9, reference12, True, array165, array166)
8862: stepName = "relation13.FixedOffset"
8863: relation13.FixedOffset = True
8864: stepName = "relation13.Offset"
8865: relation13.Offset = 0.0
8866: stepName = "relation13.NormalsAligned"
8867: relation13.NormalsAligned = True
8868: stepName = "helpers.CardNote"
8869: CardNote("no limit stored: Solid Edge stores no rotation, cone or in-plane limit through its API")
8870: stepName = "occurrence5.PutTransform"
8871: occurrence5.PutTransform(0.0, 0.0, 0.0, 0, 0, 0.5235987755982988)
8872: stepName = "helpers.CheckJoint"
8873: CheckJoint(axial6, "axial", 0.0, 0.0, False)
8874: stepName = "helpers.CheckJoint"
8875: CheckJoint(relation13, "planar", 0.0, 0.0, True)
8876: stepName = "helpers.CheckFree"
8877: CheckFree(occurrence5, "block", "Z", "")
8878: stepName = "helpers.CheckPlacements"
8879: array167 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0, 0.0, 0.0, 0.0, 0.866025, -0.5, 0.0, 0.5, 0.866025, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0})
8880: CheckPlacements(doc, array167)
8881: stepName = "helpers.CheckAssembly"
8882: CheckAssembly(doc, 2, 3, 2)
            Case "A15c"
8884: stepName = "helpers.Dependency"
8885: filename1 = Dependency("P02a")
8886: stepName = "doc.Occurrences.AddByFilename"
8887: occurrence2 = doc.Occurrences.AddByFilename(filename1)
8888: stepName = "helpers.ClearInitialRelations"
8889: ClearInitialRelations(occurrence2)
8890: stepName = "occurrence2.PutTransform"
8891: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
8892: stepName = "doc.Relations3d.AddGround"
8893: ground3 = doc.Relations3d.AddGround(occurrence2)
8894: stepName = "helpers.Dependency"
8895: filename4 = Dependency("P01a")
8896: stepName = "doc.Occurrences.AddByFilename"
8897: occurrence5 = doc.Occurrences.AddByFilename(filename4)
8898: stepName = "helpers.ClearInitialRelations"
8899: ClearInitialRelations(occurrence5)
8900: stepName = "occurrence5.PutTransform"
8901: occurrence5.PutTransform(0.0, 0.0, 0.0, 0, 0, 1.5707963267948966)
8902: stepName = "helpers.AxialZ"
8903: axial6 = AxialZ(doc, occurrence5, occurrence2, True)
8904: stepName = "occurrence5.OccurrenceDocument.Models.Item"
8905: componentmodel7 = occurrence5.OccurrenceDocument.Models.Item(1)
8906: stepName = "helpers.FaceAt"
8907: face8 = FaceAt(componentmodel7, 0.0, 0.0, 0.0, 0, 0, -1)
8908: stepName = "doc.CreateReference"
8909: reference9 = doc.CreateReference(occurrence5, face8)
8910: stepName = "occurrence2.OccurrenceDocument.Models.Item"
8911: componentmodel10 = occurrence2.OccurrenceDocument.Models.Item(1)
8912: stepName = "helpers.FaceAt"
8913: face11 = FaceAt(componentmodel10, 0.025, 0.0, 0.0, 0, 0, -1)
8914: stepName = "doc.CreateReference"
8915: reference12 = doc.CreateReference(occurrence2, face11)
8916: stepName = "doc.Relations3d.AddPlanar"
8917: array168 = TypedArray("Double", New Object() {0.0, 0.0, 0.0})
8918: array169 = TypedArray("Double", New Object() {0.025, 0.0, 0.0})
8919: relation13 = doc.Relations3d.AddPlanar(reference9, reference12, True, array168, array169)
8920: stepName = "relation13.FixedOffset"
8921: relation13.FixedOffset = True
8922: stepName = "relation13.Offset"
8923: relation13.Offset = 0.0
8924: stepName = "relation13.NormalsAligned"
8925: relation13.NormalsAligned = True
8926: stepName = "helpers.CardNote"
8927: CardNote("no limit stored: Solid Edge stores no rotation, cone or in-plane limit through its API")
8928: stepName = "occurrence5.PutTransform"
8929: occurrence5.PutTransform(0.0, 0.0, 0.0, 0, 0, 1.5707963267948966)
8930: stepName = "helpers.CheckJoint"
8931: CheckJoint(axial6, "axial", 0.0, 0.0, False)
8932: stepName = "helpers.CheckJoint"
8933: CheckJoint(relation13, "planar", 0.0, 0.0, True)
8934: stepName = "helpers.CheckFree"
8935: CheckFree(occurrence5, "block", "Z", "")
8936: stepName = "helpers.CheckPlacements"
8937: array170 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0, 0.0, 0.0, 0.0, 0.0, -1.0, 0.0, 1.0, 0.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0})
8938: CheckPlacements(doc, array170)
8939: stepName = "helpers.CheckAssembly"
8940: CheckAssembly(doc, 2, 3, 2)
            Case "A16a"
8942: stepName = "helpers.Dependency"
8943: filename1 = Dependency("P01a")
8944: stepName = "doc.Occurrences.AddByFilename"
8945: occurrence2 = doc.Occurrences.AddByFilename(filename1)
8946: stepName = "helpers.ClearInitialRelations"
8947: ClearInitialRelations(occurrence2)
8948: stepName = "occurrence2.PutTransform"
8949: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
8950: stepName = "doc.Relations3d.AddGround"
8951: ground3 = doc.Relations3d.AddGround(occurrence2)
8952: stepName = "helpers.Dependency"
8953: filename4 = Dependency("P01a")
8954: stepName = "doc.Occurrences.AddByFilename"
8955: occurrence5 = doc.Occurrences.AddByFilename(filename4)
8956: stepName = "helpers.ClearInitialRelations"
8957: ClearInitialRelations(occurrence5)
8958: stepName = "occurrence5.PutTransform"
8959: occurrence5.PutTransform(0.0, 0.0, 0.01, 0, 0, 0)
8960: stepName = "occurrence5.OccurrenceDocument.Models.Item"
8961: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
8962: stepName = "helpers.FaceAt"
8963: face7 = FaceAt(componentmodel6, 0.0, 0.0, 0.0, 0, 0, -1)
8964: stepName = "doc.CreateReference"
8965: reference8 = doc.CreateReference(occurrence5, face7)
8966: stepName = "occurrence2.OccurrenceDocument.Models.Item"
8967: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
8968: stepName = "helpers.FaceAt"
8969: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.01, 0, 0, 1)
8970: stepName = "doc.CreateReference"
8971: reference11 = doc.CreateReference(occurrence2, face10)
8972: stepName = "doc.Relations3d.AddPlanar"
8973: array171 = TypedArray("Double", New Object() {0.0, 0.0, 0.0})
8974: array172 = TypedArray("Double", New Object() {0.0, 0.0, 0.01})
8975: relation12 = doc.Relations3d.AddPlanar(reference8, reference11, False, array171, array172)
8976: stepName = "relation12.FixedOffset"
8977: relation12.FixedOffset = True
8978: stepName = "relation12.Offset"
8979: relation12.Offset = 0.0
8980: stepName = "relation12.NormalsAligned"
8981: relation12.NormalsAligned = False
8982: stepName = "helpers.PlaneAlign"
8983: relation13 = PlaneAlign(doc, occurrence5, "XZ", occurrence2, "XZ", True, 0.0, 0.0, 0.0, False)
8984: stepName = "helpers.PlaneAlign"
8985: relation14 = PlaneAlign(doc, occurrence5, "YZ", occurrence2, "YZ", True, 0.0, -0.02, 0.02, True)
8986: stepName = "occurrence5.PutTransform"
8987: occurrence5.PutTransform(0.0, 0.0, 0.01, 0, 0, 0)
8988: stepName = "helpers.CheckJoint"
8989: CheckJoint(relation12, "planar", 0.0, 0.0, False)
8990: stepName = "helpers.CheckJoint"
8991: CheckJoint(relation13, "planar", 0.0, 0.0, True)
8992: stepName = "helpers.CheckJoint"
8993: CheckJoint(relation14, "ranged", 0.0, 0.0, True)
8994: stepName = "helpers.CheckFree"
8995: CheckFree(occurrence5, "block2", "", "X")
8996: stepName = "helpers.CheckPlacements"
8997: array173 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 0.0, 0.0, 10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0})
8998: CheckPlacements(doc, array173)
8999: stepName = "helpers.CheckAssembly"
9000: CheckAssembly(doc, 2, 4, 3)
            Case "A16b"
9002: stepName = "helpers.Dependency"
9003: filename1 = Dependency("P01a")
9004: stepName = "doc.Occurrences.AddByFilename"
9005: occurrence2 = doc.Occurrences.AddByFilename(filename1)
9006: stepName = "helpers.ClearInitialRelations"
9007: ClearInitialRelations(occurrence2)
9008: stepName = "occurrence2.PutTransform"
9009: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
9010: stepName = "doc.Relations3d.AddGround"
9011: ground3 = doc.Relations3d.AddGround(occurrence2)
9012: stepName = "helpers.Dependency"
9013: filename4 = Dependency("P01a")
9014: stepName = "doc.Occurrences.AddByFilename"
9015: occurrence5 = doc.Occurrences.AddByFilename(filename4)
9016: stepName = "helpers.ClearInitialRelations"
9017: ClearInitialRelations(occurrence5)
9018: stepName = "occurrence5.PutTransform"
9019: occurrence5.PutTransform(0.02, 0.0, 0.01, 0, 0, 0)
9020: stepName = "occurrence5.OccurrenceDocument.Models.Item"
9021: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
9022: stepName = "helpers.FaceAt"
9023: face7 = FaceAt(componentmodel6, 0.0, 0.0, 0.0, 0, 0, -1)
9024: stepName = "doc.CreateReference"
9025: reference8 = doc.CreateReference(occurrence5, face7)
9026: stepName = "occurrence2.OccurrenceDocument.Models.Item"
9027: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
9028: stepName = "helpers.FaceAt"
9029: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.01, 0, 0, 1)
9030: stepName = "doc.CreateReference"
9031: reference11 = doc.CreateReference(occurrence2, face10)
9032: stepName = "doc.Relations3d.AddPlanar"
9033: array174 = TypedArray("Double", New Object() {0.0, 0.0, 0.0})
9034: array175 = TypedArray("Double", New Object() {0.0, 0.0, 0.01})
9035: relation12 = doc.Relations3d.AddPlanar(reference8, reference11, False, array174, array175)
9036: stepName = "relation12.FixedOffset"
9037: relation12.FixedOffset = True
9038: stepName = "relation12.Offset"
9039: relation12.Offset = 0.0
9040: stepName = "relation12.NormalsAligned"
9041: relation12.NormalsAligned = False
9042: stepName = "helpers.PlaneAlign"
9043: relation13 = PlaneAlign(doc, occurrence5, "XZ", occurrence2, "XZ", True, 0.0, 0.0, 0.0, False)
9044: stepName = "helpers.PlaneAlign"
9045: relation14 = PlaneAlign(doc, occurrence5, "YZ", occurrence2, "YZ", True, 0.02, -0.02, 0.02, True)
9046: stepName = "occurrence5.PutTransform"
9047: occurrence5.PutTransform(0.02, 0.0, 0.01, 0, 0, 0)
9048: stepName = "helpers.CheckJoint"
9049: CheckJoint(relation12, "planar", 0.0, 0.0, False)
9050: stepName = "helpers.CheckJoint"
9051: CheckJoint(relation13, "planar", 0.0, 0.0, True)
9052: stepName = "helpers.CheckJoint"
9053: CheckJoint(relation14, "ranged", 0.02, 0.0, True)
9054: stepName = "helpers.CheckFree"
9055: CheckFree(occurrence5, "block2", "", "X")
9056: stepName = "helpers.CheckPlacements"
9057: array176 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 20.0, 0.0, 10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0})
9058: CheckPlacements(doc, array176)
9059: stepName = "helpers.CheckAssembly"
9060: CheckAssembly(doc, 2, 4, 3)
            Case "A16c"
9062: stepName = "helpers.Dependency"
9063: filename1 = Dependency("P01a")
9064: stepName = "doc.Occurrences.AddByFilename"
9065: occurrence2 = doc.Occurrences.AddByFilename(filename1)
9066: stepName = "helpers.ClearInitialRelations"
9067: ClearInitialRelations(occurrence2)
9068: stepName = "occurrence2.PutTransform"
9069: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
9070: stepName = "doc.Relations3d.AddGround"
9071: ground3 = doc.Relations3d.AddGround(occurrence2)
9072: stepName = "helpers.Dependency"
9073: filename4 = Dependency("P01a")
9074: stepName = "doc.Occurrences.AddByFilename"
9075: occurrence5 = doc.Occurrences.AddByFilename(filename4)
9076: stepName = "helpers.ClearInitialRelations"
9077: ClearInitialRelations(occurrence5)
9078: stepName = "occurrence5.PutTransform"
9079: occurrence5.PutTransform(0.04, 0.0, 0.01, 0, 0, 0)
9080: stepName = "occurrence5.OccurrenceDocument.Models.Item"
9081: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
9082: stepName = "helpers.FaceAt"
9083: face7 = FaceAt(componentmodel6, 0.0, 0.0, 0.0, 0, 0, -1)
9084: stepName = "doc.CreateReference"
9085: reference8 = doc.CreateReference(occurrence5, face7)
9086: stepName = "occurrence2.OccurrenceDocument.Models.Item"
9087: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
9088: stepName = "helpers.FaceAt"
9089: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.01, 0, 0, 1)
9090: stepName = "doc.CreateReference"
9091: reference11 = doc.CreateReference(occurrence2, face10)
9092: stepName = "doc.Relations3d.AddPlanar"
9093: array177 = TypedArray("Double", New Object() {0.0, 0.0, 0.0})
9094: array178 = TypedArray("Double", New Object() {0.0, 0.0, 0.01})
9095: relation12 = doc.Relations3d.AddPlanar(reference8, reference11, False, array177, array178)
9096: stepName = "relation12.FixedOffset"
9097: relation12.FixedOffset = True
9098: stepName = "relation12.Offset"
9099: relation12.Offset = 0.0
9100: stepName = "relation12.NormalsAligned"
9101: relation12.NormalsAligned = False
9102: stepName = "helpers.PlaneAlign"
9103: relation13 = PlaneAlign(doc, occurrence5, "XZ", occurrence2, "XZ", True, 0.0, 0.0, 0.0, False)
9104: stepName = "helpers.PlaneAlign"
9105: relation14 = PlaneAlign(doc, occurrence5, "YZ", occurrence2, "YZ", True, 0.04, -0.04, 0.0, True)
9106: stepName = "occurrence5.PutTransform"
9107: occurrence5.PutTransform(0.04, 0.0, 0.01, 0, 0, 0)
9108: stepName = "helpers.CheckJoint"
9109: CheckJoint(relation12, "planar", 0.0, 0.0, False)
9110: stepName = "helpers.CheckJoint"
9111: CheckJoint(relation13, "planar", 0.0, 0.0, True)
9112: stepName = "helpers.CheckJoint"
9113: CheckJoint(relation14, "ranged", 0.04, 0.0, True)
9114: stepName = "helpers.CheckFree"
9115: CheckFree(occurrence5, "block2", "", "X")
9116: stepName = "helpers.CheckPlacements"
9117: array179 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 40.0, 0.0, 10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0})
9118: CheckPlacements(doc, array179)
9119: stepName = "helpers.CheckAssembly"
9120: CheckAssembly(doc, 2, 4, 3)
            Case "A17a"
9122: stepName = "helpers.Dependency"
9123: filename1 = Dependency("P02a")
9124: stepName = "doc.Occurrences.AddByFilename"
9125: occurrence2 = doc.Occurrences.AddByFilename(filename1)
9126: stepName = "helpers.ClearInitialRelations"
9127: ClearInitialRelations(occurrence2)
9128: stepName = "occurrence2.PutTransform"
9129: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
9130: stepName = "doc.Relations3d.AddGround"
9131: ground3 = doc.Relations3d.AddGround(occurrence2)
9132: stepName = "helpers.Dependency"
9133: filename4 = Dependency("P01a")
9134: stepName = "doc.Occurrences.AddByFilename"
9135: occurrence5 = doc.Occurrences.AddByFilename(filename4)
9136: stepName = "helpers.ClearInitialRelations"
9137: ClearInitialRelations(occurrence5)
9138: stepName = "occurrence5.PutTransform"
9139: occurrence5.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
9140: stepName = "helpers.AxialZ"
9141: axial6 = AxialZ(doc, occurrence5, occurrence2, True)
9142: stepName = "helpers.PlaneAlign"
9143: relation7 = PlaneAlign(doc, occurrence5, "XY", occurrence2, "XY", True, 0.0, -0.04, 0.0, True)
9144: stepName = "occurrence5.PutTransform"
9145: occurrence5.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
9146: stepName = "helpers.CheckJoint"
9147: CheckJoint(axial6, "axial", 0.0, 0.0, False)
9148: stepName = "helpers.CheckJoint"
9149: CheckJoint(relation7, "ranged", 0.0, 0.0, True)
9150: stepName = "helpers.CheckFree"
9151: CheckFree(occurrence5, "block", "Z", "Z")
9152: stepName = "helpers.CheckPlacements"
9153: array180 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0})
9154: CheckPlacements(doc, array180)
9155: stepName = "helpers.CheckAssembly"
9156: CheckAssembly(doc, 2, 3, 2)
            Case "A17b"
9158: stepName = "helpers.Dependency"
9159: filename1 = Dependency("P02a")
9160: stepName = "doc.Occurrences.AddByFilename"
9161: occurrence2 = doc.Occurrences.AddByFilename(filename1)
9162: stepName = "helpers.ClearInitialRelations"
9163: ClearInitialRelations(occurrence2)
9164: stepName = "occurrence2.PutTransform"
9165: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
9166: stepName = "doc.Relations3d.AddGround"
9167: ground3 = doc.Relations3d.AddGround(occurrence2)
9168: stepName = "helpers.Dependency"
9169: filename4 = Dependency("P01a")
9170: stepName = "doc.Occurrences.AddByFilename"
9171: occurrence5 = doc.Occurrences.AddByFilename(filename4)
9172: stepName = "helpers.ClearInitialRelations"
9173: ClearInitialRelations(occurrence5)
9174: stepName = "occurrence5.PutTransform"
9175: occurrence5.PutTransform(0.0, 0.0, 0.035, 0, 0, 0.7853981633974483)
9176: stepName = "helpers.AxialZ"
9177: axial6 = AxialZ(doc, occurrence5, occurrence2, True)
9178: stepName = "helpers.PlaneAlign"
9179: relation7 = PlaneAlign(doc, occurrence5, "XY", occurrence2, "XY", True, 0.035, -0.04, 0.0, True)
9180: stepName = "occurrence5.PutTransform"
9181: occurrence5.PutTransform(0.0, 0.0, 0.035, 0, 0, 0.7853981633974483)
9182: stepName = "helpers.CheckJoint"
9183: CheckJoint(axial6, "axial", 0.0, 0.0, False)
9184: stepName = "helpers.CheckJoint"
9185: CheckJoint(relation7, "ranged", 0.035, 0.0, True)
9186: stepName = "helpers.CheckFree"
9187: CheckFree(occurrence5, "block", "Z", "Z")
9188: stepName = "helpers.CheckPlacements"
9189: array181 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0, 0.0, 0.0, 35.0, 0.707107, -0.707107, 0.0, 0.707107, 0.707107, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0})
9190: CheckPlacements(doc, array181)
9191: stepName = "helpers.CheckAssembly"
9192: CheckAssembly(doc, 2, 3, 2)
            Case "A18a"
9194: stepName = "helpers.Dependency"
9195: filename1 = Dependency("P01a")
9196: stepName = "doc.Occurrences.AddByFilename"
9197: occurrence2 = doc.Occurrences.AddByFilename(filename1)
9198: stepName = "helpers.ClearInitialRelations"
9199: ClearInitialRelations(occurrence2)
9200: stepName = "occurrence2.PutTransform"
9201: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
9202: stepName = "doc.Relations3d.AddGround"
9203: ground3 = doc.Relations3d.AddGround(occurrence2)
9204: stepName = "helpers.Dependency"
9205: filename4 = Dependency("P01a")
9206: stepName = "doc.Occurrences.AddByFilename"
9207: occurrence5 = doc.Occurrences.AddByFilename(filename4)
9208: stepName = "helpers.ClearInitialRelations"
9209: ClearInitialRelations(occurrence5)
9210: stepName = "occurrence5.PutTransform"
9211: occurrence5.PutTransform(0.0, 0.0, 0.01, 0, 0, 0)
9212: stepName = "occurrence5.OccurrenceDocument.Models.Item"
9213: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
9214: stepName = "helpers.FaceAt"
9215: face7 = FaceAt(componentmodel6, 0.0, 0.0, 0.0, 0, 0, -1)
9216: stepName = "doc.CreateReference"
9217: reference8 = doc.CreateReference(occurrence5, face7)
9218: stepName = "occurrence2.OccurrenceDocument.Models.Item"
9219: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
9220: stepName = "helpers.FaceAt"
9221: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.01, 0, 0, 1)
9222: stepName = "doc.CreateReference"
9223: reference11 = doc.CreateReference(occurrence2, face10)
9224: stepName = "doc.Relations3d.AddPlanar"
9225: array182 = TypedArray("Double", New Object() {0.0, 0.0, 0.0})
9226: array183 = TypedArray("Double", New Object() {0.0, 0.0, 0.01})
9227: relation12 = doc.Relations3d.AddPlanar(reference8, reference11, False, array182, array183)
9228: stepName = "relation12.FixedOffset"
9229: relation12.FixedOffset = True
9230: stepName = "relation12.Offset"
9231: relation12.Offset = 0.0
9232: stepName = "relation12.NormalsAligned"
9233: relation12.NormalsAligned = False
9234: stepName = "helpers.CardNote"
9235: CardNote("no limit stored: Solid Edge stores no rotation, cone or in-plane limit through its API")
9236: stepName = "occurrence5.PutTransform"
9237: occurrence5.PutTransform(0.0, 0.0, 0.01, 0, 0, 0)
9238: stepName = "helpers.CheckJoint"
9239: CheckJoint(relation12, "planar", 0.0, 0.0, False)
9240: stepName = "helpers.CheckFree"
9241: CheckFree(occurrence5, "block2", "Z", "XY")
9242: stepName = "helpers.CheckPlacements"
9243: array184 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 0.0, 0.0, 10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0})
9244: CheckPlacements(doc, array184)
9245: stepName = "helpers.CheckAssembly"
9246: CheckAssembly(doc, 2, 2, 1)
            Case "A18b"
9248: stepName = "helpers.Dependency"
9249: filename1 = Dependency("P01a")
9250: stepName = "doc.Occurrences.AddByFilename"
9251: occurrence2 = doc.Occurrences.AddByFilename(filename1)
9252: stepName = "helpers.ClearInitialRelations"
9253: ClearInitialRelations(occurrence2)
9254: stepName = "occurrence2.PutTransform"
9255: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
9256: stepName = "doc.Relations3d.AddGround"
9257: ground3 = doc.Relations3d.AddGround(occurrence2)
9258: stepName = "helpers.Dependency"
9259: filename4 = Dependency("P01a")
9260: stepName = "doc.Occurrences.AddByFilename"
9261: occurrence5 = doc.Occurrences.AddByFilename(filename4)
9262: stepName = "helpers.ClearInitialRelations"
9263: ClearInitialRelations(occurrence5)
9264: stepName = "occurrence5.PutTransform"
9265: occurrence5.PutTransform(0.015, 0.005, 0.01, 0, 0, 0.5235987755982988)
9266: stepName = "occurrence5.OccurrenceDocument.Models.Item"
9267: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
9268: stepName = "helpers.FaceAt"
9269: face7 = FaceAt(componentmodel6, 0.0, 0.0, 0.0, 0, 0, -1)
9270: stepName = "doc.CreateReference"
9271: reference8 = doc.CreateReference(occurrence5, face7)
9272: stepName = "occurrence2.OccurrenceDocument.Models.Item"
9273: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
9274: stepName = "helpers.FaceAt"
9275: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.01, 0, 0, 1)
9276: stepName = "doc.CreateReference"
9277: reference11 = doc.CreateReference(occurrence2, face10)
9278: stepName = "doc.Relations3d.AddPlanar"
9279: array185 = TypedArray("Double", New Object() {0.0, 0.0, 0.0})
9280: array186 = TypedArray("Double", New Object() {0.0, 0.0, 0.01})
9281: relation12 = doc.Relations3d.AddPlanar(reference8, reference11, False, array185, array186)
9282: stepName = "relation12.FixedOffset"
9283: relation12.FixedOffset = True
9284: stepName = "relation12.Offset"
9285: relation12.Offset = 0.0
9286: stepName = "relation12.NormalsAligned"
9287: relation12.NormalsAligned = False
9288: stepName = "helpers.CardNote"
9289: CardNote("no limit stored: Solid Edge stores no rotation, cone or in-plane limit through its API")
9290: stepName = "occurrence5.PutTransform"
9291: occurrence5.PutTransform(0.015, 0.005, 0.01, 0, 0, 0.5235987755982988)
9292: stepName = "helpers.CheckJoint"
9293: CheckJoint(relation12, "planar", 0.0, 0.0, False)
9294: stepName = "helpers.CheckFree"
9295: CheckFree(occurrence5, "block2", "Z", "XY")
9296: stepName = "helpers.CheckPlacements"
9297: array187 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 15.0, 5.0, 10.0, 0.866025, -0.5, 0.0, 0.5, 0.866025, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0})
9298: CheckPlacements(doc, array187)
9299: stepName = "helpers.CheckAssembly"
9300: CheckAssembly(doc, 2, 2, 1)
            Case "A18c"
9302: stepName = "helpers.Dependency"
9303: filename1 = Dependency("P01a")
9304: stepName = "doc.Occurrences.AddByFilename"
9305: occurrence2 = doc.Occurrences.AddByFilename(filename1)
9306: stepName = "helpers.ClearInitialRelations"
9307: ClearInitialRelations(occurrence2)
9308: stepName = "occurrence2.PutTransform"
9309: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
9310: stepName = "doc.Relations3d.AddGround"
9311: ground3 = doc.Relations3d.AddGround(occurrence2)
9312: stepName = "helpers.Dependency"
9313: filename4 = Dependency("P01a")
9314: stepName = "doc.Occurrences.AddByFilename"
9315: occurrence5 = doc.Occurrences.AddByFilename(filename4)
9316: stepName = "helpers.ClearInitialRelations"
9317: ClearInitialRelations(occurrence5)
9318: stepName = "occurrence5.PutTransform"
9319: occurrence5.PutTransform(0.02, -0.02, 0.01, 0, 0, 1.5707963267948966)
9320: stepName = "occurrence5.OccurrenceDocument.Models.Item"
9321: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
9322: stepName = "helpers.FaceAt"
9323: face7 = FaceAt(componentmodel6, 0.0, 0.0, 0.0, 0, 0, -1)
9324: stepName = "doc.CreateReference"
9325: reference8 = doc.CreateReference(occurrence5, face7)
9326: stepName = "occurrence2.OccurrenceDocument.Models.Item"
9327: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
9328: stepName = "helpers.FaceAt"
9329: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.01, 0, 0, 1)
9330: stepName = "doc.CreateReference"
9331: reference11 = doc.CreateReference(occurrence2, face10)
9332: stepName = "doc.Relations3d.AddPlanar"
9333: array188 = TypedArray("Double", New Object() {0.0, 0.0, 0.0})
9334: array189 = TypedArray("Double", New Object() {0.0, 0.0, 0.01})
9335: relation12 = doc.Relations3d.AddPlanar(reference8, reference11, False, array188, array189)
9336: stepName = "relation12.FixedOffset"
9337: relation12.FixedOffset = True
9338: stepName = "relation12.Offset"
9339: relation12.Offset = 0.0
9340: stepName = "relation12.NormalsAligned"
9341: relation12.NormalsAligned = False
9342: stepName = "helpers.CardNote"
9343: CardNote("no limit stored: Solid Edge stores no rotation, cone or in-plane limit through its API")
9344: stepName = "occurrence5.PutTransform"
9345: occurrence5.PutTransform(0.02, -0.02, 0.01, 0, 0, 1.5707963267948966)
9346: stepName = "helpers.CheckJoint"
9347: CheckJoint(relation12, "planar", 0.0, 0.0, False)
9348: stepName = "helpers.CheckFree"
9349: CheckFree(occurrence5, "block2", "Z", "XY")
9350: stepName = "helpers.CheckPlacements"
9351: array190 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 20.0, -20.0, 10.0, 0.0, -1.0, 0.0, 1.0, 0.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0})
9352: CheckPlacements(doc, array190)
9353: stepName = "helpers.CheckAssembly"
9354: CheckAssembly(doc, 2, 2, 1)
            Case "A19a"
9356: stepName = "helpers.Dependency"
9357: filename1 = Dependency("P01a")
9358: stepName = "doc.Occurrences.AddByFilename"
9359: occurrence2 = doc.Occurrences.AddByFilename(filename1)
9360: stepName = "helpers.ClearInitialRelations"
9361: ClearInitialRelations(occurrence2)
9362: stepName = "occurrence2.PutTransform"
9363: occurrence2.PutTransform(0.0, 0.0, -0.01, 0, 0, 0)
9364: stepName = "doc.Relations3d.AddGround"
9365: ground3 = doc.Relations3d.AddGround(occurrence2)
9366: stepName = "helpers.Dependency"
9367: filename4 = Dependency("P16a")
9368: stepName = "doc.Occurrences.AddByFilename"
9369: occurrence5 = doc.Occurrences.AddByFilename(filename4)
9370: stepName = "helpers.ClearInitialRelations"
9371: ClearInitialRelations(occurrence5)
9372: stepName = "occurrence5.PutTransform"
9373: occurrence5.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
9374: stepName = "helpers.BallJoint"
9375: BallJoint(doc, occurrence5, occurrence2, 0.0025, 0.0, 0.0, 0.0, 0.0, 0.01)
9376: stepName = "occurrence5.PutTransform"
9377: occurrence5.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
9378: stepName = "helpers.CheckFree"
9379: CheckFree(occurrence5, "pin", "XYZ", "")
9380: stepName = "helpers.CheckPlacements"
9381: array191 = TypedArray("Double", New Object() {0.0, 0.0, -10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0})
9382: CheckPlacements(doc, array191)
9383: stepName = "helpers.CheckAssembly"
9384: CheckAssembly(doc, 2, 4, 3)
            Case "A19b"
9386: stepName = "helpers.Dependency"
9387: filename1 = Dependency("P01a")
9388: stepName = "doc.Occurrences.AddByFilename"
9389: occurrence2 = doc.Occurrences.AddByFilename(filename1)
9390: stepName = "helpers.ClearInitialRelations"
9391: ClearInitialRelations(occurrence2)
9392: stepName = "occurrence2.PutTransform"
9393: occurrence2.PutTransform(0.0, 0.0, -0.01, 0, 0, 0)
9394: stepName = "doc.Relations3d.AddGround"
9395: ground3 = doc.Relations3d.AddGround(occurrence2)
9396: stepName = "helpers.Dependency"
9397: filename4 = Dependency("P16a")
9398: stepName = "doc.Occurrences.AddByFilename"
9399: occurrence5 = doc.Occurrences.AddByFilename(filename4)
9400: stepName = "helpers.ClearInitialRelations"
9401: ClearInitialRelations(occurrence5)
9402: stepName = "occurrence5.PutTransform"
9403: occurrence5.PutTransform(0.0, 0.0, 0.0, 0.5235987755982988, 0, 0)
9404: stepName = "helpers.BallJoint"
9405: BallJoint(doc, occurrence5, occurrence2, 0.0025, 0.0, 0.0, 0.0, 0.0, 0.01)
9406: stepName = "occurrence5.PutTransform"
9407: occurrence5.PutTransform(0.0, 0.0, 0.0, 0.5235987755982988, 0, 0)
9408: stepName = "helpers.CheckFree"
9409: CheckFree(occurrence5, "pin", "XYZ", "")
9410: stepName = "helpers.CheckPlacements"
9411: array192 = TypedArray("Double", New Object() {0.0, 0.0, -10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 0.866025, -0.5, 0.0, 0.5, 0.866025, 1.0, 0.0})
9412: CheckPlacements(doc, array192)
9413: stepName = "helpers.CheckAssembly"
9414: CheckAssembly(doc, 2, 4, 3)
            Case "A19c"
9416: stepName = "helpers.Dependency"
9417: filename1 = Dependency("P01a")
9418: stepName = "doc.Occurrences.AddByFilename"
9419: occurrence2 = doc.Occurrences.AddByFilename(filename1)
9420: stepName = "helpers.ClearInitialRelations"
9421: ClearInitialRelations(occurrence2)
9422: stepName = "occurrence2.PutTransform"
9423: occurrence2.PutTransform(0.0, 0.0, -0.01, 0, 0, 0)
9424: stepName = "doc.Relations3d.AddGround"
9425: ground3 = doc.Relations3d.AddGround(occurrence2)
9426: stepName = "helpers.Dependency"
9427: filename4 = Dependency("P16a")
9428: stepName = "doc.Occurrences.AddByFilename"
9429: occurrence5 = doc.Occurrences.AddByFilename(filename4)
9430: stepName = "helpers.ClearInitialRelations"
9431: ClearInitialRelations(occurrence5)
9432: stepName = "occurrence5.PutTransform"
9433: occurrence5.PutTransform(0.0, 0.0, 0.0, 0, 0.7853981633974483, 0)
9434: stepName = "helpers.BallJoint"
9435: BallJoint(doc, occurrence5, occurrence2, 0.0025, 0.0, 0.0, 0.0, 0.0, 0.01)
9436: stepName = "helpers.CardNote"
9437: CardNote("no limit stored: Solid Edge stores no rotation, cone or in-plane limit through its API")
9438: stepName = "occurrence5.PutTransform"
9439: occurrence5.PutTransform(0.0, 0.0, 0.0, 0, 0.7853981633974483, 0)
9440: stepName = "helpers.CheckFree"
9441: CheckFree(occurrence5, "pin", "XYZ", "")
9442: stepName = "helpers.CheckPlacements"
9443: array193 = TypedArray("Double", New Object() {0.0, 0.0, -10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 0.0, 0.0, 0.0, 0.707107, 0.0, 0.707107, 0.0, 1.0, 0.0, -0.707107, 0.0, 0.707107, 1.0, 0.0})
9444: CheckPlacements(doc, array193)
9445: stepName = "helpers.CheckAssembly"
9446: CheckAssembly(doc, 2, 4, 3)
            Case "A20a"
9448: stepName = "helpers.Dependency"
9449: filename1 = Dependency("P04a")
9450: stepName = "doc.Occurrences.AddByFilename"
9451: occurrence2 = doc.Occurrences.AddByFilename(filename1)
9452: stepName = "helpers.ClearInitialRelations"
9453: ClearInitialRelations(occurrence2)
9454: stepName = "occurrence2.PutTransform"
9455: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
9456: stepName = "doc.Relations3d.AddGround"
9457: ground3 = doc.Relations3d.AddGround(occurrence2)
9458: stepName = "helpers.MirrorOccurrence"
9459: occurrence4 = MirrorOccurrence(doc, occurrence2, "X", 0.02)
9460: stepName = "helpers.CheckPlacements"
9461: array194 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 40.0, 0.0, 0.0, -1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0})
9462: CheckPlacements(doc, array194)
9463: stepName = "helpers.CheckAssembly"
9464: CheckAssembly(doc, 2, 1, 0)
            Case "A20b"
9466: stepName = "helpers.Dependency"
9467: filename1 = Dependency("P04a")
9468: stepName = "doc.Occurrences.AddByFilename"
9469: occurrence2 = doc.Occurrences.AddByFilename(filename1)
9470: stepName = "helpers.ClearInitialRelations"
9471: ClearInitialRelations(occurrence2)
9472: stepName = "occurrence2.PutTransform"
9473: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
9474: stepName = "doc.Relations3d.AddGround"
9475: ground3 = doc.Relations3d.AddGround(occurrence2)
9476: stepName = "helpers.MirrorOccurrence"
9477: occurrence4 = MirrorOccurrence(doc, occurrence2, "Y", 0.04)
9478: stepName = "helpers.CheckPlacements"
9479: array195 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 80.0, 0.0, 1.0, 0.0, 0.0, 0.0, -1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0})
9480: CheckPlacements(doc, array195)
9481: stepName = "helpers.CheckAssembly"
9482: CheckAssembly(doc, 2, 1, 0)
            Case "A20c"
9484: stepName = "helpers.Dependency"
9485: filename1 = Dependency("P04a")
9486: stepName = "doc.Occurrences.AddByFilename"
9487: occurrence2 = doc.Occurrences.AddByFilename(filename1)
9488: stepName = "helpers.ClearInitialRelations"
9489: ClearInitialRelations(occurrence2)
9490: stepName = "occurrence2.PutTransform"
9491: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
9492: stepName = "doc.Relations3d.AddGround"
9493: ground3 = doc.Relations3d.AddGround(occurrence2)
9494: stepName = "helpers.MirroredPartFile"
9495: filename4 = MirroredPartFile(doc, "P04a", "P04a-mirrored", "YZ")
9496: stepName = "doc.Occurrences.AddByFilename"
9497: occurrence5 = doc.Occurrences.AddByFilename(filename4)
9498: stepName = "helpers.ClearInitialRelations"
9499: ClearInitialRelations(occurrence5)
9500: stepName = "occurrence5.PutTransform"
9501: occurrence5.PutTransform(0.04, 0.0, 0.0, 0, 0, 0)
9502: stepName = "helpers.CheckPlacements"
9503: array196 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 40.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0})
9504: CheckPlacements(doc, array196)
9505: stepName = "helpers.CheckAssembly"
9506: CheckAssembly(doc, 2, 1, 0)
            Case "A21a"
9508: stepName = "helpers.SubAssemblyFile"
9509: filename1 = SubAssemblyFile(doc, "A21a/A21-pair", "A21-pair")
9510: stepName = "doc.Occurrences.AddByFilename"
9511: occurrence2 = doc.Occurrences.AddByFilename(filename1)
9512: stepName = "helpers.ClearInitialRelations"
9513: ClearInitialRelations(occurrence2)
9514: stepName = "occurrence2.PutTransform"
9515: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
9516: stepName = "doc.Relations3d.AddGround"
9517: ground3 = doc.Relations3d.AddGround(occurrence2)
9518: stepName = "helpers.PatternOccurrence"
9519: PatternOccurrence(doc, occurrence2, "linear", 3, 0.04, "X")
9520: stepName = "helpers.CheckPlacements"
9521: array197 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 0.0, 0.0, 10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0, 40.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 40.0, 0.0, 10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0, 80.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 80.0, 0.0, 10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0})
9522: CheckPlacements(doc, array197)
9523: stepName = "helpers.CheckAssembly"
9524: CheckAssembly(doc, -1, 1, 0)
            Case "A21b"
9526: stepName = "helpers.SubAssemblyFile"
9527: filename1 = SubAssemblyFile(doc, "A21b/A21-pair", "A21-pair")
9528: stepName = "doc.Occurrences.AddByFilename"
9529: occurrence2 = doc.Occurrences.AddByFilename(filename1)
9530: stepName = "helpers.ClearInitialRelations"
9531: ClearInitialRelations(occurrence2)
9532: stepName = "occurrence2.PutTransform"
9533: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
9534: stepName = "doc.Relations3d.AddGround"
9535: ground3 = doc.Relations3d.AddGround(occurrence2)
9536: stepName = "helpers.PatternOccurrence"
9537: PatternOccurrence(doc, occurrence2, "linear", 2, 0.025, "X")
9538: stepName = "helpers.CheckPlacements"
9539: array198 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 0.0, 0.0, 10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0, 25.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 25.0, 0.0, 10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0})
9540: CheckPlacements(doc, array198)
9541: stepName = "helpers.CheckAssembly"
9542: CheckAssembly(doc, -1, 1, 0)
            Case "A21c"
9544: stepName = "helpers.SubAssemblyFile"
9545: filename1 = SubAssemblyFile(doc, "A21c/A21-pair", "A21-pair")
9546: stepName = "doc.Occurrences.AddByFilename"
9547: occurrence2 = doc.Occurrences.AddByFilename(filename1)
9548: stepName = "helpers.ClearInitialRelations"
9549: ClearInitialRelations(occurrence2)
9550: stepName = "occurrence2.PutTransform"
9551: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
9552: stepName = "doc.Relations3d.AddGround"
9553: ground3 = doc.Relations3d.AddGround(occurrence2)
9554: stepName = "helpers.PatternOccurrence"
9555: PatternOccurrence(doc, occurrence2, "linear", 3, 0.04, "Y")
9556: stepName = "helpers.CheckPlacements"
9557: array199 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 0.0, 0.0, 10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0, 0.0, 40.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 0.0, 40.0, 10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0, 0.0, 80.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 0.0, 80.0, 10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0})
9558: CheckPlacements(doc, array199)
9559: stepName = "helpers.CheckAssembly"
9560: CheckAssembly(doc, -1, 1, 0)
            Case "A22a"
9562: stepName = "helpers.SubAssemblyFile"
9563: filename1 = SubAssemblyFile(doc, "A22a/A21-pair", "A21-pair")
9564: stepName = "doc.Occurrences.AddByFilename"
9565: occurrence2 = doc.Occurrences.AddByFilename(filename1)
9566: stepName = "helpers.ClearInitialRelations"
9567: ClearInitialRelations(occurrence2)
9568: stepName = "occurrence2.PutTransform"
9569: occurrence2.PutTransform(0.04, 0.0, 0.0, 0, 0, 0)
9570: stepName = "doc.Relations3d.AddGround"
9571: ground3 = doc.Relations3d.AddGround(occurrence2)
9572: stepName = "helpers.PatternOccurrence"
9573: PatternOccurrence(doc, occurrence2, "circular", 3, 2.0943951023931953, "Z")
9574: stepName = "helpers.CheckPlacements"
9575: array200 = TypedArray("Double", New Object() {40.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 40.0, 0.0, 10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0, -20.0, 34.641016, 0.0, -0.5, -0.866025, 0.0, 0.866025, -0.5, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, -20.0, 34.641016, 10.0, -0.5, -0.866025, 0.0, 0.866025, -0.5, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0, -20.0, -34.641016, 0.0, -0.5, 0.866025, 0.0, -0.866025, -0.5, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, -20.0, -34.641016, 10.0, -0.5, 0.866025, 0.0, -0.866025, -0.5, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0})
9576: CheckPlacements(doc, array200)
9577: stepName = "helpers.CheckAssembly"
9578: CheckAssembly(doc, -1, 1, 0)
            Case "A22b"
9580: stepName = "helpers.SubAssemblyFile"
9581: filename1 = SubAssemblyFile(doc, "A22b/A21-pair", "A21-pair")
9582: stepName = "doc.Occurrences.AddByFilename"
9583: occurrence2 = doc.Occurrences.AddByFilename(filename1)
9584: stepName = "helpers.ClearInitialRelations"
9585: ClearInitialRelations(occurrence2)
9586: stepName = "occurrence2.PutTransform"
9587: occurrence2.PutTransform(0.04, 0.0, 0.0, 0, 0, 0)
9588: stepName = "doc.Relations3d.AddGround"
9589: ground3 = doc.Relations3d.AddGround(occurrence2)
9590: stepName = "helpers.PatternOccurrence"
9591: PatternOccurrence(doc, occurrence2, "circular", 2, 3.141592653589793, "Z")
9592: stepName = "helpers.CheckPlacements"
9593: array201 = TypedArray("Double", New Object() {40.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 40.0, 0.0, 10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0, -40.0, 0.0, 0.0, -1.0, 0.0, 0.0, 0.0, -1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, -40.0, 0.0, 10.0, -1.0, 0.0, 0.0, 0.0, -1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0})
9594: CheckPlacements(doc, array201)
9595: stepName = "helpers.CheckAssembly"
9596: CheckAssembly(doc, -1, 1, 0)
            Case "A23a"
9598: stepName = "helpers.Dependency"
9599: filename1 = Dependency("P01a")
9600: stepName = "doc.Occurrences.AddByFilename"
9601: occurrence2 = doc.Occurrences.AddByFilename(filename1)
9602: stepName = "helpers.ClearInitialRelations"
9603: ClearInitialRelations(occurrence2)
9604: stepName = "occurrence2.PutTransform"
9605: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
9606: stepName = "doc.Relations3d.AddGround"
9607: ground3 = doc.Relations3d.AddGround(occurrence2)
9608: stepName = "helpers.Dependency"
9609: filename4 = Dependency("P16a")
9610: stepName = "doc.Occurrences.AddByFilename"
9611: occurrence5 = doc.Occurrences.AddByFilename(filename4)
9612: stepName = "helpers.ClearInitialRelations"
9613: ClearInitialRelations(occurrence5)
9614: stepName = "occurrence5.PutTransform"
9615: occurrence5.PutTransform(0.04, 0.0, 0.0, 0, 0, 0)
9616: stepName = "helpers.CardNote"
9617: CardNote("every part is already its own file link: placed from P01a.par and P16a.par")
9618: stepName = "helpers.CheckFree"
9619: CheckFree(occurrence5, "pin", "XYZ", "XYZ")
9620: stepName = "helpers.CheckPlacements"
9621: array202 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 40.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0})
9622: CheckPlacements(doc, array202)
9623: stepName = "helpers.CheckAssembly"
9624: CheckAssembly(doc, 2, 1, 0)
            Case "A23c"
9626: stepName = "helpers.Dependency"
9627: filename2 = Dependency("P01a")
9628: stepName = "helpers.CopyPartFile"
9629: filename1 = CopyPartFile(filename2, "A23c-P01a")
9630: stepName = "doc.Occurrences.AddByFilename"
9631: occurrence3 = doc.Occurrences.AddByFilename(filename1)
9632: stepName = "helpers.ClearInitialRelations"
9633: ClearInitialRelations(occurrence3)
9634: stepName = "occurrence3.PutTransform"
9635: occurrence3.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
9636: stepName = "doc.Relations3d.AddGround"
9637: ground4 = doc.Relations3d.AddGround(occurrence3)
9638: stepName = "helpers.Dependency"
9639: filename5 = Dependency("P16a")
9640: stepName = "doc.Occurrences.AddByFilename"
9641: occurrence6 = doc.Occurrences.AddByFilename(filename5)
9642: stepName = "helpers.ClearInitialRelations"
9643: ClearInitialRelations(occurrence6)
9644: stepName = "occurrence6.PutTransform"
9645: occurrence6.PutTransform(0.04, 0.0, 0.0, 0, 0, 0)
9646: stepName = "helpers.EditPartHeight"
9647: EditPartHeight(doc, occurrence3, 0.012)
9648: stepName = "helpers.CardNote"
9649: CardNote("every part is already its own file link: placed from P01a.par and P16a.par")
9650: stepName = "helpers.CheckFree"
9651: CheckFree(occurrence6, "pin", "XYZ", "XYZ")
9652: stepName = "helpers.CheckPlacements"
9653: array203 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 40.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0})
9654: CheckPlacements(doc, array203)
9655: stepName = "helpers.CheckAssembly"
9656: CheckAssembly(doc, 2, 1, 0)
            Case "A24a"
9658: stepName = "helpers.SubAssemblyFile"
9659: filename1 = SubAssemblyFile(doc, "A24a/A24-pair", "A24-pair")
9660: stepName = "doc.Occurrences.AddByFilename"
9661: occurrence2 = doc.Occurrences.AddByFilename(filename1)
9662: stepName = "helpers.ClearInitialRelations"
9663: ClearInitialRelations(occurrence2)
9664: stepName = "occurrence2.PutTransform"
9665: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
9666: stepName = "doc.Relations3d.AddGround"
9667: ground3 = doc.Relations3d.AddGround(occurrence2)
9668: stepName = "doc.Occurrences.AddByFilename"
9669: occurrence4 = doc.Occurrences.AddByFilename(filename1)
9670: stepName = "helpers.ClearInitialRelations"
9671: ClearInitialRelations(occurrence4)
9672: stepName = "occurrence4.PutTransform"
9673: occurrence4.PutTransform(0.05, 0.0, 0.0, 0, 0, 0)
9674: stepName = "doc.Relations3d.AddGround"
9675: ground5 = doc.Relations3d.AddGround(occurrence4)
9676: stepName = "helpers.SetFlexible"
9677: SetFlexible(doc, occurrence4)
9678: stepName = "helpers.MoveSubOccurrence"
9679: MoveSubOccurrence(occurrence4, 2, 0.006, 0.0, 0.0)
9680: stepName = "helpers.CheckPlacements"
9681: array204 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 0.0, 0.0, 10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0, 50.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 56.0, 0.0, 10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0})
9682: CheckPlacements(doc, array204)
9683: stepName = "helpers.CheckAssembly"
9684: CheckAssembly(doc, 2, 2, 0)
            Case "A24b"
9686: stepName = "helpers.SubAssemblyFile"
9687: filename1 = SubAssemblyFile(doc, "A24b/A24-pair", "A24-pair")
9688: stepName = "doc.Occurrences.AddByFilename"
9689: occurrence2 = doc.Occurrences.AddByFilename(filename1)
9690: stepName = "helpers.ClearInitialRelations"
9691: ClearInitialRelations(occurrence2)
9692: stepName = "occurrence2.PutTransform"
9693: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
9694: stepName = "doc.Relations3d.AddGround"
9695: ground3 = doc.Relations3d.AddGround(occurrence2)
9696: stepName = "doc.Occurrences.AddByFilename"
9697: occurrence4 = doc.Occurrences.AddByFilename(filename1)
9698: stepName = "helpers.ClearInitialRelations"
9699: ClearInitialRelations(occurrence4)
9700: stepName = "occurrence4.PutTransform"
9701: occurrence4.PutTransform(0.05, 0.0, 0.0, 0, 0, 0)
9702: stepName = "doc.Relations3d.AddGround"
9703: ground5 = doc.Relations3d.AddGround(occurrence4)
9704: stepName = "helpers.SetFlexible"
9705: SetFlexible(doc, occurrence2)
9706: stepName = "helpers.MoveSubOccurrence"
9707: MoveSubOccurrence(occurrence2, 2, -0.006, 0.0, 0.0)
9708: stepName = "helpers.SetFlexible"
9709: SetFlexible(doc, occurrence4)
9710: stepName = "helpers.MoveSubOccurrence"
9711: MoveSubOccurrence(occurrence4, 2, 0.006, 0.0, 0.0)
9712: stepName = "helpers.CheckPlacements"
9713: array205 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, -6.0, 0.0, 10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0, 50.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 56.0, 0.0, 10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0})
9714: CheckPlacements(doc, array205)
9715: stepName = "helpers.CheckAssembly"
9716: CheckAssembly(doc, 2, 2, 0)
            Case "A25a"
9718: stepName = "helpers.Dependency"
9719: filename1 = Dependency("P01a")
9720: stepName = "doc.Occurrences.AddByFilename"
9721: occurrence2 = doc.Occurrences.AddByFilename(filename1)
9722: stepName = "helpers.ClearInitialRelations"
9723: ClearInitialRelations(occurrence2)
9724: stepName = "occurrence2.PutTransform"
9725: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
9726: stepName = "doc.Relations3d.AddGround"
9727: ground3 = doc.Relations3d.AddGround(occurrence2)
9728: stepName = "helpers.Dependency"
9729: filename4 = Dependency("P16a")
9730: stepName = "doc.Occurrences.AddByFilename"
9731: occurrence5 = doc.Occurrences.AddByFilename(filename4)
9732: stepName = "helpers.ClearInitialRelations"
9733: ClearInitialRelations(occurrence5)
9734: stepName = "occurrence5.PutTransform"
9735: occurrence5.PutTransform(0.0, 0.0, 0.01, 0, 0, 0)
9736: stepName = "occurrence5.OccurrenceDocument.Models.Item"
9737: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
9738: stepName = "helpers.FaceAt"
9739: face7 = FaceAt(componentmodel6, 0.0, 0.0, 0.0, 0, 0, -1)
9740: stepName = "doc.CreateReference"
9741: reference8 = doc.CreateReference(occurrence5, face7)
9742: stepName = "occurrence2.OccurrenceDocument.Models.Item"
9743: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
9744: stepName = "helpers.FaceAt"
9745: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.01, 0, 0, 1)
9746: stepName = "doc.CreateReference"
9747: reference11 = doc.CreateReference(occurrence2, face10)
9748: stepName = "doc.Relations3d.AddPlanar"
9749: array206 = TypedArray("Double", New Object() {0.0, 0.0, 0.0})
9750: array207 = TypedArray("Double", New Object() {0.0, 0.0, 0.01})
9751: relation12 = doc.Relations3d.AddPlanar(reference8, reference11, False, array206, array207)
9752: stepName = "relation12.FixedOffset"
9753: relation12.FixedOffset = True
9754: stepName = "relation12.Offset"
9755: relation12.Offset = 0.0
9756: stepName = "relation12.NormalsAligned"
9757: relation12.NormalsAligned = False
9758: stepName = "helpers.Dependency"
9759: filename13 = Dependency("P02a")
9760: stepName = "doc.Occurrences.AddByFilename"
9761: occurrence14 = doc.Occurrences.AddByFilename(filename13)
9762: stepName = "helpers.ClearInitialRelations"
9763: ClearInitialRelations(occurrence14)
9764: stepName = "occurrence14.PutTransform"
9765: occurrence14.PutTransform(0.06, 0.0, 0.0, 0, 0, 0)
9766: stepName = "doc.Relations3d.AddGround"
9767: ground15 = doc.Relations3d.AddGround(occurrence14)
9768: stepName = "helpers.CheckJoint"
9769: CheckJoint(relation12, "planar", 0.0, 0.0, False)
9770: stepName = "helpers.CheckFree"
9771: CheckFree(occurrence5, "pin", "Z", "XY")
9772: stepName = "helpers.CheckPlacements"
9773: array208 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 0.0, 0.0, 10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0, 60.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0})
9774: CheckPlacements(doc, array208)
9775: stepName = "helpers.CheckAssembly"
9776: CheckAssembly(doc, 3, 3, 1)
            Case "A25b"
9778: stepName = "helpers.Dependency"
9779: filename1 = Dependency("P01a")
9780: stepName = "doc.Occurrences.AddByFilename"
9781: occurrence2 = doc.Occurrences.AddByFilename(filename1)
9782: stepName = "helpers.ClearInitialRelations"
9783: ClearInitialRelations(occurrence2)
9784: stepName = "occurrence2.PutTransform"
9785: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
9786: stepName = "doc.Relations3d.AddGround"
9787: ground3 = doc.Relations3d.AddGround(occurrence2)
9788: stepName = "helpers.Dependency"
9789: filename4 = Dependency("P16a")
9790: stepName = "doc.Occurrences.AddByFilename"
9791: occurrence5 = doc.Occurrences.AddByFilename(filename4)
9792: stepName = "helpers.ClearInitialRelations"
9793: ClearInitialRelations(occurrence5)
9794: stepName = "occurrence5.PutTransform"
9795: occurrence5.PutTransform(0.0, 0.0, 0.01, 0, 0, 0)
9796: stepName = "occurrence5.OccurrenceDocument.Models.Item"
9797: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
9798: stepName = "helpers.FaceAt"
9799: face7 = FaceAt(componentmodel6, 0.0, 0.0, 0.0, 0, 0, -1)
9800: stepName = "doc.CreateReference"
9801: reference8 = doc.CreateReference(occurrence5, face7)
9802: stepName = "occurrence2.OccurrenceDocument.Models.Item"
9803: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
9804: stepName = "helpers.FaceAt"
9805: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.01, 0, 0, 1)
9806: stepName = "doc.CreateReference"
9807: reference11 = doc.CreateReference(occurrence2, face10)
9808: stepName = "doc.Relations3d.AddPlanar"
9809: array209 = TypedArray("Double", New Object() {0.0, 0.0, 0.0})
9810: array210 = TypedArray("Double", New Object() {0.0, 0.0, 0.01})
9811: relation12 = doc.Relations3d.AddPlanar(reference8, reference11, False, array209, array210)
9812: stepName = "relation12.FixedOffset"
9813: relation12.FixedOffset = True
9814: stepName = "relation12.Offset"
9815: relation12.Offset = 0.0
9816: stepName = "relation12.NormalsAligned"
9817: relation12.NormalsAligned = False
9818: stepName = "helpers.Dependency"
9819: filename13 = Dependency("P02a")
9820: stepName = "doc.Occurrences.AddByFilename"
9821: occurrence14 = doc.Occurrences.AddByFilename(filename13)
9822: stepName = "helpers.ClearInitialRelations"
9823: ClearInitialRelations(occurrence14)
9824: stepName = "occurrence14.PutTransform"
9825: occurrence14.PutTransform(0.06, 0.0, 0.0, 0, 0, 0)
9826: stepName = "doc.Relations3d.AddGround"
9827: ground15 = doc.Relations3d.AddGround(occurrence14)
9828: stepName = "helpers.SuppressOccurrence"
9829: SuppressOccurrence(occurrence5, True)
9830: stepName = "helpers.CheckPlacements"
9831: array211 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 60.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0})
9832: CheckPlacements(doc, array211)
9833: stepName = "helpers.CheckAssembly"
9834: CheckAssembly(doc, 2, 3, 0)
            Case "A25c"
9836: stepName = "helpers.Dependency"
9837: filename1 = Dependency("P01a")
9838: stepName = "doc.Occurrences.AddByFilename"
9839: occurrence2 = doc.Occurrences.AddByFilename(filename1)
9840: stepName = "helpers.ClearInitialRelations"
9841: ClearInitialRelations(occurrence2)
9842: stepName = "occurrence2.PutTransform"
9843: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
9844: stepName = "doc.Relations3d.AddGround"
9845: ground3 = doc.Relations3d.AddGround(occurrence2)
9846: stepName = "helpers.Dependency"
9847: filename4 = Dependency("P16a")
9848: stepName = "doc.Occurrences.AddByFilename"
9849: occurrence5 = doc.Occurrences.AddByFilename(filename4)
9850: stepName = "helpers.ClearInitialRelations"
9851: ClearInitialRelations(occurrence5)
9852: stepName = "occurrence5.PutTransform"
9853: occurrence5.PutTransform(0.0, 0.0, 0.01, 0, 0, 0)
9854: stepName = "occurrence5.OccurrenceDocument.Models.Item"
9855: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
9856: stepName = "helpers.FaceAt"
9857: face7 = FaceAt(componentmodel6, 0.0, 0.0, 0.0, 0, 0, -1)
9858: stepName = "doc.CreateReference"
9859: reference8 = doc.CreateReference(occurrence5, face7)
9860: stepName = "occurrence2.OccurrenceDocument.Models.Item"
9861: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
9862: stepName = "helpers.FaceAt"
9863: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.01, 0, 0, 1)
9864: stepName = "doc.CreateReference"
9865: reference11 = doc.CreateReference(occurrence2, face10)
9866: stepName = "doc.Relations3d.AddPlanar"
9867: array212 = TypedArray("Double", New Object() {0.0, 0.0, 0.0})
9868: array213 = TypedArray("Double", New Object() {0.0, 0.0, 0.01})
9869: relation12 = doc.Relations3d.AddPlanar(reference8, reference11, False, array212, array213)
9870: stepName = "relation12.FixedOffset"
9871: relation12.FixedOffset = True
9872: stepName = "relation12.Offset"
9873: relation12.Offset = 0.0
9874: stepName = "relation12.NormalsAligned"
9875: relation12.NormalsAligned = False
9876: stepName = "helpers.Dependency"
9877: filename13 = Dependency("P02a")
9878: stepName = "doc.Occurrences.AddByFilename"
9879: occurrence14 = doc.Occurrences.AddByFilename(filename13)
9880: stepName = "helpers.ClearInitialRelations"
9881: ClearInitialRelations(occurrence14)
9882: stepName = "occurrence14.PutTransform"
9883: occurrence14.PutTransform(0.06, 0.0, 0.0, 0, 0, 0)
9884: stepName = "doc.Relations3d.AddGround"
9885: ground15 = doc.Relations3d.AddGround(occurrence14)
9886: stepName = "helpers.SuppressOccurrence"
9887: SuppressOccurrence(occurrence14, True)
9888: stepName = "helpers.CheckJoint"
9889: CheckJoint(relation12, "planar", 0.0, 0.0, False)
9890: stepName = "helpers.CheckFree"
9891: CheckFree(occurrence5, "pin", "Z", "XY")
9892: stepName = "helpers.CheckPlacements"
9893: array214 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 0.0, 0.0, 10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0})
9894: CheckPlacements(doc, array214)
9895: stepName = "helpers.CheckAssembly"
9896: CheckAssembly(doc, 2, 3, 1)
            Case "A25d"
9898: stepName = "helpers.Dependency"
9899: filename1 = Dependency("P01a")
9900: stepName = "doc.Occurrences.AddByFilename"
9901: occurrence2 = doc.Occurrences.AddByFilename(filename1)
9902: stepName = "helpers.ClearInitialRelations"
9903: ClearInitialRelations(occurrence2)
9904: stepName = "occurrence2.PutTransform"
9905: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
9906: stepName = "doc.Relations3d.AddGround"
9907: ground3 = doc.Relations3d.AddGround(occurrence2)
9908: stepName = "helpers.Dependency"
9909: filename4 = Dependency("P16a")
9910: stepName = "doc.Occurrences.AddByFilename"
9911: occurrence5 = doc.Occurrences.AddByFilename(filename4)
9912: stepName = "helpers.ClearInitialRelations"
9913: ClearInitialRelations(occurrence5)
9914: stepName = "occurrence5.PutTransform"
9915: occurrence5.PutTransform(0.0, 0.0, 0.01, 0, 0, 0)
9916: stepName = "occurrence5.OccurrenceDocument.Models.Item"
9917: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
9918: stepName = "helpers.FaceAt"
9919: face7 = FaceAt(componentmodel6, 0.0, 0.0, 0.0, 0, 0, -1)
9920: stepName = "doc.CreateReference"
9921: reference8 = doc.CreateReference(occurrence5, face7)
9922: stepName = "occurrence2.OccurrenceDocument.Models.Item"
9923: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
9924: stepName = "helpers.FaceAt"
9925: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.01, 0, 0, 1)
9926: stepName = "doc.CreateReference"
9927: reference11 = doc.CreateReference(occurrence2, face10)
9928: stepName = "doc.Relations3d.AddPlanar"
9929: array215 = TypedArray("Double", New Object() {0.0, 0.0, 0.0})
9930: array216 = TypedArray("Double", New Object() {0.0, 0.0, 0.01})
9931: relation12 = doc.Relations3d.AddPlanar(reference8, reference11, False, array215, array216)
9932: stepName = "relation12.FixedOffset"
9933: relation12.FixedOffset = True
9934: stepName = "relation12.Offset"
9935: relation12.Offset = 0.0
9936: stepName = "relation12.NormalsAligned"
9937: relation12.NormalsAligned = False
9938: stepName = "helpers.Dependency"
9939: filename13 = Dependency("P02a")
9940: stepName = "doc.Occurrences.AddByFilename"
9941: occurrence14 = doc.Occurrences.AddByFilename(filename13)
9942: stepName = "helpers.ClearInitialRelations"
9943: ClearInitialRelations(occurrence14)
9944: stepName = "occurrence14.PutTransform"
9945: occurrence14.PutTransform(0.06, 0.0, 0.0, 0, 0, 0)
9946: stepName = "doc.Relations3d.AddGround"
9947: ground15 = doc.Relations3d.AddGround(occurrence14)
9948: stepName = "helpers.SuppressRelation"
9949: SuppressRelation(relation12)
9950: stepName = "helpers.CheckFree"
9951: CheckFree(occurrence5, "pin", "XYZ", "XYZ")
9952: stepName = "helpers.CheckPlacements"
9953: array217 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 0.0, 0.0, 10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0, 60.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0})
9954: CheckPlacements(doc, array217)
9955: stepName = "helpers.CheckAssembly"
9956: CheckAssembly(doc, 3, 3, 0)
            Case "A26a"
9958: stepName = "helpers.FamilyPartFile"
9959: filename1 = FamilyPartFile(doc, "A26-block", 0.02, 0.03, 0.01, 0.002)
9960: stepName = "helpers.PlaceFamilyMember"
9961: occurrence2 = PlaceFamilyMember(doc, filename1, "Tall")
9962: stepName = "helpers.ClearInitialRelations"
9963: ClearInitialRelations(occurrence2)
9964: stepName = "occurrence2.PutTransform"
9965: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
9966: stepName = "doc.Relations3d.AddGround"
9967: ground3 = doc.Relations3d.AddGround(occurrence2)
9968: stepName = "helpers.Dependency"
9969: filename4 = Dependency("P16a")
9970: stepName = "doc.Occurrences.AddByFilename"
9971: occurrence5 = doc.Occurrences.AddByFilename(filename4)
9972: stepName = "helpers.ClearInitialRelations"
9973: ClearInitialRelations(occurrence5)
9974: stepName = "occurrence5.PutTransform"
9975: occurrence5.PutTransform(0.0, 0.0, 0.012, 0, 0, 0)
9976: stepName = "occurrence5.OccurrenceDocument.Models.Item"
9977: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
9978: stepName = "helpers.FaceAt"
9979: face7 = FaceAt(componentmodel6, 0.0, 0.0, 0.0, 0, 0, -1)
9980: stepName = "doc.CreateReference"
9981: reference8 = doc.CreateReference(occurrence5, face7)
9982: stepName = "occurrence2.OccurrenceDocument.Models.Item"
9983: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
9984: stepName = "helpers.FaceAt"
9985: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.012, 0, 0, 1)
9986: stepName = "doc.CreateReference"
9987: reference11 = doc.CreateReference(occurrence2, face10)
9988: stepName = "doc.Relations3d.AddPlanar"
9989: array218 = TypedArray("Double", New Object() {0.0, 0.0, 0.0})
9990: array219 = TypedArray("Double", New Object() {0.0, 0.0, 0.012})
9991: relation12 = doc.Relations3d.AddPlanar(reference8, reference11, False, array218, array219)
9992: stepName = "relation12.FixedOffset"
9993: relation12.FixedOffset = True
9994: stepName = "relation12.Offset"
9995: relation12.Offset = 0.0
9996: stepName = "relation12.NormalsAligned"
9997: relation12.NormalsAligned = False
9998: stepName = "helpers.CheckJoint"
9999: CheckJoint(relation12, "planar", 0.0, 0.0, False)
10000: stepName = "helpers.CheckFree"
10001: CheckFree(occurrence5, "pin", "Z", "XY")
10002: stepName = "helpers.CheckPlacements"
10003: array220 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 0.0, 0.0, 12.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0})
10004: CheckPlacements(doc, array220)
10005: stepName = "helpers.CheckAssembly"
10006: CheckAssembly(doc, 2, 2, 1)
            Case "A26b"
10008: stepName = "helpers.FamilyPartFile"
10009: filename1 = FamilyPartFile(doc, "A26-block", 0.02, 0.03, 0.01, 0.002)
10010: stepName = "helpers.PlaceFamilyMember"
10011: occurrence2 = PlaceFamilyMember(doc, filename1, "Default")
10012: stepName = "helpers.ClearInitialRelations"
10013: ClearInitialRelations(occurrence2)
10014: stepName = "occurrence2.PutTransform"
10015: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
10016: stepName = "doc.Relations3d.AddGround"
10017: ground3 = doc.Relations3d.AddGround(occurrence2)
10018: stepName = "helpers.Dependency"
10019: filename4 = Dependency("P16a")
10020: stepName = "doc.Occurrences.AddByFilename"
10021: occurrence5 = doc.Occurrences.AddByFilename(filename4)
10022: stepName = "helpers.ClearInitialRelations"
10023: ClearInitialRelations(occurrence5)
10024: stepName = "occurrence5.PutTransform"
10025: occurrence5.PutTransform(0.0, 0.0, 0.01, 0, 0, 0)
10026: stepName = "occurrence5.OccurrenceDocument.Models.Item"
10027: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
10028: stepName = "helpers.FaceAt"
10029: face7 = FaceAt(componentmodel6, 0.0, 0.0, 0.0, 0, 0, -1)
10030: stepName = "doc.CreateReference"
10031: reference8 = doc.CreateReference(occurrence5, face7)
10032: stepName = "occurrence2.OccurrenceDocument.Models.Item"
10033: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
10034: stepName = "helpers.FaceAt"
10035: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.01, 0, 0, 1)
10036: stepName = "doc.CreateReference"
10037: reference11 = doc.CreateReference(occurrence2, face10)
10038: stepName = "doc.Relations3d.AddPlanar"
10039: array221 = TypedArray("Double", New Object() {0.0, 0.0, 0.0})
10040: array222 = TypedArray("Double", New Object() {0.0, 0.0, 0.01})
10041: relation12 = doc.Relations3d.AddPlanar(reference8, reference11, False, array221, array222)
10042: stepName = "relation12.FixedOffset"
10043: relation12.FixedOffset = True
10044: stepName = "relation12.Offset"
10045: relation12.Offset = 0.0
10046: stepName = "relation12.NormalsAligned"
10047: relation12.NormalsAligned = False
10048: stepName = "helpers.CheckJoint"
10049: CheckJoint(relation12, "planar", 0.0, 0.0, False)
10050: stepName = "helpers.CheckFree"
10051: CheckFree(occurrence5, "pin", "Z", "XY")
10052: stepName = "helpers.CheckPlacements"
10053: array223 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 0.0, 0.0, 10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0})
10054: CheckPlacements(doc, array223)
10055: stepName = "helpers.CheckAssembly"
10056: CheckAssembly(doc, 2, 2, 1)
            Case "S08a"
10058: stepName = "helpers.BasePlane"
10059: plane1 = BasePlane(doc, "XZ")
10060: stepName = "doc.ProfileSets.Add"
10061: ps2 = doc.ProfileSets.Add()
10062: stepName = "ps2.Profiles.Add"
10063: profile3 = ps2.Profiles.Add(plane1)
10064: stepName = "profile3.Lines2d.AddBy2Points"
10065: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.05, 0.0, 0.0, 0), Coordinate(profile3, 0.05, 0.0, 0.0, 1))
10066: stepName = "profile3.Dimensions.Constraint"
10067: profile3.Dimensions.Constraint = False
10068: stepName = "profile3.Dimensions.AddLength"
10069: dimension5 = profile3.Dimensions.AddLength(line4)
10070: stepName = "profile3.Lines2d.AddBy2Points"
10071: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.05, 0.0, 0.0, 0), Coordinate(profile3, 0.05, 0.0, 0.0, 1), Coordinate(profile3, 0.05, 0.0, 0.03, 0), Coordinate(profile3, 0.05, 0.0, 0.03, 1))
10072: stepName = "profile3.Dimensions.Constraint"
10073: profile3.Dimensions.Constraint = False
10074: stepName = "profile3.Dimensions.AddLength"
10075: dimension7 = profile3.Dimensions.AddLength(line6)
10076: stepName = "profile3.Relations2d.AddKeypoint"
10077: profile3.Relations2d.AddKeypoint(line4, 1, line6, 0)
10078: stepName = "profile3.Relations2d.AddFix"
10079: profile3.Relations2d.AddFix(line4)
10080: stepName = "profile3.End"
10081: validation8 = profile3.[End](12)
10082: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
10083: stepName = "profile3.Visible"
10084: profile3.Visible = False
10085: stepName = "doc.SetGlobalParameter"
10086: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
10087: stepName = "doc.SetGlobalParameter"
10088: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
10089: stepName = "doc.SetGlobalParameter"
10090: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
10091: stepName = "helpers.BodyVolume"
10092: volume9 = BodyVolume(doc)
10093: stepName = "doc.Models.AddBaseContourFlange"
10094: model = InvokeTyped(doc.Models, "Models", "AddBaseContourFlange", New Object() {profile3, ApiConstant("FeaturePropertyConstants", "igLeft"), ApiConstant("FeaturePropertyConstants", "igFinite"), ApiConstant("FeaturePropertyConstants", "igLeft"), 0.04, 0.001, 0.44, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
10095: stepName = "helpers.CheckFeature"
10096: CheckFeature(doc, model, volume9, "add", "doc.Models.AddBaseContourFlange", True)
10097: stepName = "doc.Models.Item"
10098: model = doc.Models.Item(1)
10099: stepName = "helpers.CheckContourBase"
10100: CheckContourBase(doc, model, 0.05, 0.03, 0.04, 0.002, 0.001)
            Case "S08b"
10102: stepName = "helpers.BasePlane"
10103: plane1 = BasePlane(doc, "XZ")
10104: stepName = "doc.ProfileSets.Add"
10105: ps2 = doc.ProfileSets.Add()
10106: stepName = "ps2.Profiles.Add"
10107: profile3 = ps2.Profiles.Add(plane1)
10108: stepName = "profile3.Lines2d.AddBy2Points"
10109: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.05, 0.0, 0.0, 0), Coordinate(profile3, 0.05, 0.0, 0.0, 1))
10110: stepName = "profile3.Dimensions.Constraint"
10111: profile3.Dimensions.Constraint = False
10112: stepName = "profile3.Dimensions.AddLength"
10113: dimension5 = profile3.Dimensions.AddLength(line4)
10114: stepName = "profile3.Lines2d.AddBy2Points"
10115: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.05, 0.0, 0.0, 0), Coordinate(profile3, 0.05, 0.0, 0.0, 1), Coordinate(profile3, 0.05, 0.0, 0.03, 0), Coordinate(profile3, 0.05, 0.0, 0.03, 1))
10116: stepName = "profile3.Dimensions.Constraint"
10117: profile3.Dimensions.Constraint = False
10118: stepName = "profile3.Dimensions.AddLength"
10119: dimension7 = profile3.Dimensions.AddLength(line6)
10120: stepName = "profile3.Relations2d.AddKeypoint"
10121: profile3.Relations2d.AddKeypoint(line4, 1, line6, 0)
10122: stepName = "profile3.Relations2d.AddFix"
10123: profile3.Relations2d.AddFix(line4)
10124: stepName = "profile3.End"
10125: validation8 = profile3.[End](12)
10126: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
10127: stepName = "profile3.Visible"
10128: profile3.Visible = False
10129: stepName = "doc.SetGlobalParameter"
10130: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
10131: stepName = "doc.SetGlobalParameter"
10132: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
10133: stepName = "doc.SetGlobalParameter"
10134: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
10135: stepName = "helpers.BodyVolume"
10136: volume9 = BodyVolume(doc)
10137: stepName = "doc.Models.AddBaseContourFlange"
10138: model = InvokeTyped(doc.Models, "Models", "AddBaseContourFlange", New Object() {profile3, ApiConstant("FeaturePropertyConstants", "igLeft"), ApiConstant("FeaturePropertyConstants", "igFinite"), ApiConstant("FeaturePropertyConstants", "igLeft"), 0.05, 0.001, 0.44, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
10139: stepName = "helpers.CheckFeature"
10140: CheckFeature(doc, model, volume9, "add", "doc.Models.AddBaseContourFlange", True)
10141: stepName = "doc.Models.Item"
10142: model = doc.Models.Item(1)
10143: stepName = "helpers.CheckContourBase"
10144: CheckContourBase(doc, model, 0.05, 0.03, 0.05, 0.002, 0.001)
            Case "S11a"
10146: stepName = "helpers.BasePlane"
10147: plane1 = BasePlane(doc, "XY")
10148: stepName = "doc.ProfileSets.Add"
10149: ps2 = doc.ProfileSets.Add()
10150: stepName = "ps2.Profiles.Add"
10151: profile3 = ps2.Profiles.Add(plane1)
10152: stepName = "profile3.Lines2d.AddBy2Points"
10153: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
10154: stepName = "profile3.Lines2d.AddBy2Points"
10155: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
10156: stepName = "profile3.Lines2d.AddBy2Points"
10157: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
10158: stepName = "profile3.Lines2d.AddBy2Points"
10159: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
10160: stepName = "profile3.Relations2d.AddKeypoint"
10161: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
10162: stepName = "profile3.Relations2d.AddKeypoint"
10163: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
10164: stepName = "profile3.Relations2d.AddKeypoint"
10165: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
10166: stepName = "profile3.Relations2d.AddKeypoint"
10167: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
10168: stepName = "profile3.Relations2d.AddFix"
10169: profile3.Relations2d.AddFix(line4)
10170: stepName = "profile3.Relations2d.AddFix"
10171: profile3.Relations2d.AddFix(line6)
10172: stepName = "profile3.Dimensions.Constraint"
10173: profile3.Dimensions.Constraint = False
10174: stepName = "profile3.Dimensions.AddLength"
10175: dimension8 = profile3.Dimensions.AddLength(line4)
10176: stepName = "profile3.Dimensions.AddLength"
10177: dimension9 = profile3.Dimensions.AddLength(line5)
10178: stepName = "profile3.End"
10179: validation10 = profile3.[End](12)
10180: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
10181: stepName = "profile3.Visible"
10182: profile3.Visible = False
10183: stepName = "doc.SetGlobalParameter"
10184: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
10185: stepName = "doc.SetGlobalParameter"
10186: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
10187: stepName = "doc.SetGlobalParameter"
10188: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
10189: stepName = "helpers.BodyVolume"
10190: volume11 = BodyVolume(doc)
10191: stepName = "doc.Models.AddBaseTab"
10192: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
10193: stepName = "helpers.CheckFeature"
10194: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
10195: stepName = "helpers.EdgeAt"
10196: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
10197: stepName = "helpers.FlangeDiagnostic"
10198: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
10199: stepName = "helpers.BodyVolume"
10200: volume15 = BodyVolume(doc)
10201: stepName = "model.MultiEdgeFlanges.Add"
10202: array224 = TypedArray("Object", New Object() {edge12})
10203: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array224, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
10204: stepName = "helpers.CheckFeature"
10205: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
10206: stepName = "helpers.FaceAt"
10207: face17 = FaceAt(model, 0.05, 0.03, 0.002, 0, 0, 1)
10208: stepName = "helpers.BendFace"
10209: bend18 = BendFace(model)
10210: stepName = "helpers.BodyVolume"
10211: volume19 = BodyVolume(doc)
10212: stepName = "model.Unbends.Add"
10213: unbend16 = InvokeTyped(model.Unbends, "Unbends", "Add", New Object() {face17, bend18})
10214: stepName = "helpers.CheckFeature"
10215: CheckFeature(doc, unbend16, volume19, "change", "model.Unbends.Add", False)
            Case "S11b"
10217: stepName = "helpers.BasePlane"
10218: plane1 = BasePlane(doc, "XY")
10219: stepName = "doc.ProfileSets.Add"
10220: ps2 = doc.ProfileSets.Add()
10221: stepName = "ps2.Profiles.Add"
10222: profile3 = ps2.Profiles.Add(plane1)
10223: stepName = "profile3.Lines2d.AddBy2Points"
10224: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
10225: stepName = "profile3.Lines2d.AddBy2Points"
10226: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
10227: stepName = "profile3.Lines2d.AddBy2Points"
10228: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
10229: stepName = "profile3.Lines2d.AddBy2Points"
10230: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
10231: stepName = "profile3.Relations2d.AddKeypoint"
10232: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
10233: stepName = "profile3.Relations2d.AddKeypoint"
10234: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
10235: stepName = "profile3.Relations2d.AddKeypoint"
10236: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
10237: stepName = "profile3.Relations2d.AddKeypoint"
10238: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
10239: stepName = "profile3.Relations2d.AddFix"
10240: profile3.Relations2d.AddFix(line4)
10241: stepName = "profile3.Relations2d.AddFix"
10242: profile3.Relations2d.AddFix(line6)
10243: stepName = "profile3.Dimensions.Constraint"
10244: profile3.Dimensions.Constraint = False
10245: stepName = "profile3.Dimensions.AddLength"
10246: dimension8 = profile3.Dimensions.AddLength(line4)
10247: stepName = "profile3.Dimensions.AddLength"
10248: dimension9 = profile3.Dimensions.AddLength(line5)
10249: stepName = "profile3.End"
10250: validation10 = profile3.[End](12)
10251: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
10252: stepName = "profile3.Visible"
10253: profile3.Visible = False
10254: stepName = "doc.SetGlobalParameter"
10255: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
10256: stepName = "doc.SetGlobalParameter"
10257: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
10258: stepName = "doc.SetGlobalParameter"
10259: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
10260: stepName = "helpers.BodyVolume"
10261: volume11 = BodyVolume(doc)
10262: stepName = "doc.Models.AddBaseTab"
10263: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
10264: stepName = "helpers.CheckFeature"
10265: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
10266: stepName = "helpers.EdgeAt"
10267: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
10268: stepName = "helpers.FlangeDiagnostic"
10269: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
10270: stepName = "helpers.BodyVolume"
10271: volume15 = BodyVolume(doc)
10272: stepName = "model.MultiEdgeFlanges.Add"
10273: array225 = TypedArray("Object", New Object() {edge12})
10274: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array225, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
10275: stepName = "helpers.CheckFeature"
10276: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
10277: stepName = "helpers.FaceAt"
10278: face17 = FaceAt(model, 0.05, 0.03, 0.002, 0, 0, 1)
10279: stepName = "helpers.BendFace"
10280: bend18 = BendFace(model)
10281: stepName = "helpers.BodyVolume"
10282: volume19 = BodyVolume(doc)
10283: stepName = "model.Unbends.Add"
10284: unbend16 = InvokeTyped(model.Unbends, "Unbends", "Add", New Object() {face17, bend18})
10285: stepName = "helpers.CheckFeature"
10286: CheckFeature(doc, unbend16, volume19, "change", "model.Unbends.Add", False)
10287: stepName = "helpers.FlatBendFace"
10288: bend21 = FlatBendFace(model, 0.002)
10289: stepName = "helpers.BodyVolume"
10290: volume22 = BodyVolume(doc)
10291: stepName = "model.Rebends.Add"
10292: rebend20 = InvokeTyped(model.Rebends, "Rebends", "Add", New Object() {bend21})
10293: stepName = "helpers.CheckFeature"
10294: CheckFeature(doc, rebend20, volume22, "change", "model.Rebends.Add", False)
            Case "S12a"
10296: stepName = "helpers.BasePlane"
10297: plane1 = BasePlane(doc, "XY")
10298: stepName = "doc.ProfileSets.Add"
10299: ps2 = doc.ProfileSets.Add()
10300: stepName = "ps2.Profiles.Add"
10301: profile3 = ps2.Profiles.Add(plane1)
10302: stepName = "profile3.Lines2d.AddBy2Points"
10303: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
10304: stepName = "profile3.Lines2d.AddBy2Points"
10305: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
10306: stepName = "profile3.Lines2d.AddBy2Points"
10307: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
10308: stepName = "profile3.Lines2d.AddBy2Points"
10309: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
10310: stepName = "profile3.Relations2d.AddKeypoint"
10311: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
10312: stepName = "profile3.Relations2d.AddKeypoint"
10313: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
10314: stepName = "profile3.Relations2d.AddKeypoint"
10315: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
10316: stepName = "profile3.Relations2d.AddKeypoint"
10317: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
10318: stepName = "profile3.Relations2d.AddFix"
10319: profile3.Relations2d.AddFix(line4)
10320: stepName = "profile3.Relations2d.AddFix"
10321: profile3.Relations2d.AddFix(line6)
10322: stepName = "profile3.Dimensions.Constraint"
10323: profile3.Dimensions.Constraint = False
10324: stepName = "profile3.Dimensions.AddLength"
10325: dimension8 = profile3.Dimensions.AddLength(line4)
10326: stepName = "profile3.Dimensions.AddLength"
10327: dimension9 = profile3.Dimensions.AddLength(line5)
10328: stepName = "profile3.End"
10329: validation10 = profile3.[End](12)
10330: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
10331: stepName = "profile3.Visible"
10332: profile3.Visible = False
10333: stepName = "doc.SetGlobalParameter"
10334: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
10335: stepName = "doc.SetGlobalParameter"
10336: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
10337: stepName = "doc.SetGlobalParameter"
10338: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
10339: stepName = "helpers.BodyVolume"
10340: volume11 = BodyVolume(doc)
10341: stepName = "doc.Models.AddBaseTab"
10342: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
10343: stepName = "helpers.CheckFeature"
10344: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
10345: stepName = "helpers.EdgeAt"
10346: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
10347: stepName = "helpers.FlangeDiagnostic"
10348: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
10349: stepName = "helpers.BodyVolume"
10350: volume15 = BodyVolume(doc)
10351: stepName = "model.MultiEdgeFlanges.Add"
10352: array226 = TypedArray("Object", New Object() {edge12})
10353: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array226, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
10354: stepName = "helpers.CheckFeature"
10355: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
10356: stepName = "helpers.FaceAt"
10357: face17 = FaceAt(model, 0.05, 0.03, 0.002, 0, 0, 1)
10358: stepName = "helpers.BendFace"
10359: bend18 = BendFace(model)
10360: stepName = "helpers.BodyVolume"
10361: volume19 = BodyVolume(doc)
10362: stepName = "model.Unbends.Add"
10363: unbend16 = InvokeTyped(model.Unbends, "Unbends", "Add", New Object() {face17, bend18})
10364: stepName = "helpers.CheckFeature"
10365: CheckFeature(doc, unbend16, volume19, "change", "model.Unbends.Add", False)
10366: stepName = "helpers.FaceAt"
10367: face20 = FaceAt(model, 0.05, 0.055, 0.002, 0, 0, 1)
10368: stepName = "doc.RefPlanes.AddParallelByDistance"
10369: plane21 = doc.RefPlanes.AddParallelByDistance(face20, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
10370: stepName = "doc.ProfileSets.Add"
10371: ps22 = doc.ProfileSets.Add()
10372: stepName = "ps22.Profiles.Add"
10373: profile23 = ps22.Profiles.Add(plane21)
10374: stepName = "profile23.Lines2d.AddBy2Points"
10375: line24 = profile23.Lines2d.AddBy2Points(Coordinate(profile23, 0.04, 0.05, 0.002, 0), Coordinate(profile23, 0.04, 0.05, 0.002, 1), Coordinate(profile23, 0.06, 0.05, 0.002, 0), Coordinate(profile23, 0.06, 0.05, 0.002, 1))
10376: stepName = "profile23.Lines2d.AddBy2Points"
10377: line25 = profile23.Lines2d.AddBy2Points(Coordinate(profile23, 0.06, 0.05, 0.002, 0), Coordinate(profile23, 0.06, 0.05, 0.002, 1), Coordinate(profile23, 0.06, 0.066, 0.002, 0), Coordinate(profile23, 0.06, 0.066, 0.002, 1))
10378: stepName = "profile23.Lines2d.AddBy2Points"
10379: line26 = profile23.Lines2d.AddBy2Points(Coordinate(profile23, 0.06, 0.066, 0.002, 0), Coordinate(profile23, 0.06, 0.066, 0.002, 1), Coordinate(profile23, 0.04, 0.066, 0.002, 0), Coordinate(profile23, 0.04, 0.066, 0.002, 1))
10380: stepName = "profile23.Lines2d.AddBy2Points"
10381: line27 = profile23.Lines2d.AddBy2Points(Coordinate(profile23, 0.04, 0.066, 0.002, 0), Coordinate(profile23, 0.04, 0.066, 0.002, 1), Coordinate(profile23, 0.04, 0.05, 0.002, 0), Coordinate(profile23, 0.04, 0.05, 0.002, 1))
10382: stepName = "profile23.Relations2d.AddKeypoint"
10383: profile23.Relations2d.AddKeypoint(line24, 1, line25, 0)
10384: stepName = "profile23.Relations2d.AddKeypoint"
10385: profile23.Relations2d.AddKeypoint(line25, 1, line26, 0)
10386: stepName = "profile23.Relations2d.AddKeypoint"
10387: profile23.Relations2d.AddKeypoint(line26, 1, line27, 0)
10388: stepName = "profile23.Relations2d.AddKeypoint"
10389: profile23.Relations2d.AddKeypoint(line27, 1, line24, 0)
10390: stepName = "profile23.Relations2d.AddFix"
10391: profile23.Relations2d.AddFix(line24)
10392: stepName = "profile23.Relations2d.AddFix"
10393: profile23.Relations2d.AddFix(line26)
10394: stepName = "profile23.Dimensions.Constraint"
10395: profile23.Dimensions.Constraint = False
10396: stepName = "profile23.Dimensions.AddLength"
10397: dimension28 = profile23.Dimensions.AddLength(line24)
10398: stepName = "profile23.Dimensions.AddLength"
10399: dimension29 = profile23.Dimensions.AddLength(line25)
10400: stepName = "profile23.End"
10401: validation30 = profile23.[End](12)
10402: If CInt(validation30) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation30))
10403: stepName = "profile23.Visible"
10404: profile23.Visible = False
10405: stepName = "helpers.BodyVolume"
10406: volume32 = BodyVolume(doc)
10407: stepName = "model.ExtrudedCutouts.AddThroughAll"
10408: feature31 = model.ExtrudedCutouts.AddThroughAll(profile23, 1, PlaneSide(plane21, 2, 1))
10409: stepName = "helpers.CheckFeature"
10410: CheckFeature(doc, feature31, volume32, "change", "model.ExtrudedCutouts.AddThroughAll", False)
10411: stepName = "helpers.FlatBendFace"
10412: bend34 = FlatBendFace(model, 0.002)
10413: stepName = "helpers.BodyVolume"
10414: volume35 = BodyVolume(doc)
10415: stepName = "model.Rebends.Add"
10416: rebend33 = InvokeTyped(model.Rebends, "Rebends", "Add", New Object() {bend34})
10417: stepName = "helpers.CheckFeature"
10418: CheckFeature(doc, rebend33, volume35, "change", "model.Rebends.Add", False)
            Case "S14a"
10420: stepName = "helpers.BasePlane"
10421: plane1 = BasePlane(doc, "XY")
10422: stepName = "doc.ProfileSets.Add"
10423: ps2 = doc.ProfileSets.Add()
10424: stepName = "ps2.Profiles.Add"
10425: profile3 = ps2.Profiles.Add(plane1)
10426: stepName = "profile3.Lines2d.AddBy2Points"
10427: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
10428: stepName = "profile3.Lines2d.AddBy2Points"
10429: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
10430: stepName = "profile3.Lines2d.AddBy2Points"
10431: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
10432: stepName = "profile3.Lines2d.AddBy2Points"
10433: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
10434: stepName = "profile3.Relations2d.AddKeypoint"
10435: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
10436: stepName = "profile3.Relations2d.AddKeypoint"
10437: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
10438: stepName = "profile3.Relations2d.AddKeypoint"
10439: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
10440: stepName = "profile3.Relations2d.AddKeypoint"
10441: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
10442: stepName = "profile3.Relations2d.AddFix"
10443: profile3.Relations2d.AddFix(line4)
10444: stepName = "profile3.Relations2d.AddFix"
10445: profile3.Relations2d.AddFix(line6)
10446: stepName = "profile3.Dimensions.Constraint"
10447: profile3.Dimensions.Constraint = False
10448: stepName = "profile3.Dimensions.AddLength"
10449: dimension8 = profile3.Dimensions.AddLength(line4)
10450: stepName = "profile3.Dimensions.AddLength"
10451: dimension9 = profile3.Dimensions.AddLength(line5)
10452: stepName = "profile3.End"
10453: validation10 = profile3.[End](12)
10454: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
10455: stepName = "profile3.Visible"
10456: profile3.Visible = False
10457: stepName = "doc.SetGlobalParameter"
10458: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
10459: stepName = "doc.SetGlobalParameter"
10460: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
10461: stepName = "doc.SetGlobalParameter"
10462: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
10463: stepName = "helpers.BodyVolume"
10464: volume11 = BodyVolume(doc)
10465: stepName = "doc.Models.AddBaseTab"
10466: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
10467: stepName = "helpers.CheckFeature"
10468: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
10469: stepName = "helpers.EdgeAt"
10470: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
10471: stepName = "helpers.FlangeDiagnostic"
10472: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
10473: stepName = "helpers.BodyVolume"
10474: volume15 = BodyVolume(doc)
10475: stepName = "model.MultiEdgeFlanges.Add"
10476: array227 = TypedArray("Object", New Object() {edge12})
10477: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array227, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
10478: stepName = "helpers.CheckFeature"
10479: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
10480: stepName = "helpers.BasePlane"
10481: plane16 = BasePlane(doc, "XZ")
10482: stepName = "doc.RefPlanes.AddParallelByDistance"
10483: plane17 = doc.RefPlanes.AddParallelByDistance(plane16, 0.03, PlaneSide(plane16, 1, 2))
10484: stepName = "helpers.BasePlane"
10485: plane18 = BasePlane(doc, "XZ")
10486: stepName = "doc.RefPlanes.AddParallelByDistance"
10487: plane19 = doc.RefPlanes.AddParallelByDistance(plane18, 0.03, PlaneSide(plane18, 1, 2))
10488: stepName = "helpers.BodyVolume"
10489: volume21 = BodyVolume(doc)
10490: stepName = "model.MirrorCopies.Add"
10491: array228 = TypedArray("MultiEdgeFlange", New Object() {flange14})
10492: mirror20 = model.MirrorCopies.Add(plane19, 1, array228)
10493: stepName = "helpers.CheckFeature"
10494: CheckFeature(doc, mirror20, volume21, "change", "model.MirrorCopies.Add", False)
            Case "S15a"
10496: stepName = "helpers.BasePlane"
10497: plane1 = BasePlane(doc, "XY")
10498: stepName = "doc.ProfileSets.Add"
10499: ps2 = doc.ProfileSets.Add()
10500: stepName = "ps2.Profiles.Add"
10501: profile3 = ps2.Profiles.Add(plane1)
10502: stepName = "profile3.Lines2d.AddBy2Points"
10503: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
10504: stepName = "profile3.Lines2d.AddBy2Points"
10505: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
10506: stepName = "profile3.Lines2d.AddBy2Points"
10507: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
10508: stepName = "profile3.Lines2d.AddBy2Points"
10509: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
10510: stepName = "profile3.Relations2d.AddKeypoint"
10511: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
10512: stepName = "profile3.Relations2d.AddKeypoint"
10513: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
10514: stepName = "profile3.Relations2d.AddKeypoint"
10515: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
10516: stepName = "profile3.Relations2d.AddKeypoint"
10517: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
10518: stepName = "profile3.Relations2d.AddFix"
10519: profile3.Relations2d.AddFix(line4)
10520: stepName = "profile3.Relations2d.AddFix"
10521: profile3.Relations2d.AddFix(line6)
10522: stepName = "profile3.Dimensions.Constraint"
10523: profile3.Dimensions.Constraint = False
10524: stepName = "profile3.Dimensions.AddLength"
10525: dimension8 = profile3.Dimensions.AddLength(line4)
10526: stepName = "profile3.Dimensions.AddLength"
10527: dimension9 = profile3.Dimensions.AddLength(line5)
10528: stepName = "profile3.End"
10529: validation10 = profile3.[End](12)
10530: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
10531: stepName = "profile3.Visible"
10532: profile3.Visible = False
10533: stepName = "doc.SetGlobalParameter"
10534: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
10535: stepName = "doc.SetGlobalParameter"
10536: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
10537: stepName = "doc.SetGlobalParameter"
10538: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
10539: stepName = "helpers.BodyVolume"
10540: volume11 = BodyVolume(doc)
10541: stepName = "doc.Models.AddBaseTab"
10542: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
10543: stepName = "helpers.CheckFeature"
10544: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
10545: stepName = "helpers.EdgeAt"
10546: edge12 = EdgeAt(model, 0.1, 0.06, 0.001, 2)
10547: stepName = "helpers.EdgeAt"
10548: edge13 = EdgeAt(model, 0.0, 0.06, 0.001, 2)
10549: stepName = "helpers.BodyVolume"
10550: volume15 = BodyVolume(doc)
10551: stepName = "model.Rounds.Add"
10552: array229 = TypedArray("Edge", New Object() {edge12, edge13})
10553: array230 = TypedArray("Double", New Object() {0.003, 0.003})
10554: round14 = model.Rounds.Add(2, array229, array230)
10555: stepName = "helpers.CheckFeature"
10556: CheckFeature(doc, round14, volume15, "change", "model.Rounds.Add", False)
            Case "S15b"
10558: stepName = "helpers.BasePlane"
10559: plane1 = BasePlane(doc, "XY")
10560: stepName = "doc.ProfileSets.Add"
10561: ps2 = doc.ProfileSets.Add()
10562: stepName = "ps2.Profiles.Add"
10563: profile3 = ps2.Profiles.Add(plane1)
10564: stepName = "profile3.Lines2d.AddBy2Points"
10565: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
10566: stepName = "profile3.Lines2d.AddBy2Points"
10567: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
10568: stepName = "profile3.Lines2d.AddBy2Points"
10569: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
10570: stepName = "profile3.Lines2d.AddBy2Points"
10571: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
10572: stepName = "profile3.Relations2d.AddKeypoint"
10573: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
10574: stepName = "profile3.Relations2d.AddKeypoint"
10575: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
10576: stepName = "profile3.Relations2d.AddKeypoint"
10577: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
10578: stepName = "profile3.Relations2d.AddKeypoint"
10579: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
10580: stepName = "profile3.Relations2d.AddFix"
10581: profile3.Relations2d.AddFix(line4)
10582: stepName = "profile3.Relations2d.AddFix"
10583: profile3.Relations2d.AddFix(line6)
10584: stepName = "profile3.Dimensions.Constraint"
10585: profile3.Dimensions.Constraint = False
10586: stepName = "profile3.Dimensions.AddLength"
10587: dimension8 = profile3.Dimensions.AddLength(line4)
10588: stepName = "profile3.Dimensions.AddLength"
10589: dimension9 = profile3.Dimensions.AddLength(line5)
10590: stepName = "profile3.End"
10591: validation10 = profile3.[End](12)
10592: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
10593: stepName = "profile3.Visible"
10594: profile3.Visible = False
10595: stepName = "doc.SetGlobalParameter"
10596: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
10597: stepName = "doc.SetGlobalParameter"
10598: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
10599: stepName = "doc.SetGlobalParameter"
10600: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
10601: stepName = "helpers.BodyVolume"
10602: volume11 = BodyVolume(doc)
10603: stepName = "doc.Models.AddBaseTab"
10604: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
10605: stepName = "helpers.CheckFeature"
10606: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
10607: stepName = "helpers.EdgeAt"
10608: edge12 = EdgeAt(model, 0.1, 0.06, 0.001, 2)
10609: stepName = "helpers.EdgeAt"
10610: edge13 = EdgeAt(model, 0.0, 0.06, 0.001, 2)
10611: stepName = "helpers.BodyVolume"
10612: volume15 = BodyVolume(doc)
10613: stepName = "model.Rounds.Add"
10614: array231 = TypedArray("Edge", New Object() {edge12, edge13})
10615: array232 = TypedArray("Double", New Object() {0.003, 0.003})
10616: round14 = model.Rounds.Add(2, array231, array232)
10617: stepName = "helpers.CheckFeature"
10618: CheckFeature(doc, round14, volume15, "change", "model.Rounds.Add", False)
10619: stepName = "helpers.FaceAt"
10620: face16 = FaceAt(model, 0.05, 0.03, 0.002, 0, 0, 1)
10621: stepName = "doc.RefPlanes.AddParallelByDistance"
10622: plane17 = doc.RefPlanes.AddParallelByDistance(face16, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
10623: stepName = "doc.ProfileSets.Add"
10624: ps18 = doc.ProfileSets.Add()
10625: stepName = "ps18.Profiles.Add"
10626: profile19 = ps18.Profiles.Add(plane17)
10627: stepName = "profile19.Lines2d.AddBy2Points"
10628: line20 = profile19.Lines2d.AddBy2Points(Coordinate(profile19, -0.005, 0.05, 0.002, 0), Coordinate(profile19, -0.005, 0.05, 0.002, 1), Coordinate(profile19, 0.01, 0.05, 0.002, 0), Coordinate(profile19, 0.01, 0.05, 0.002, 1))
10629: stepName = "profile19.Lines2d.AddBy2Points"
10630: line21 = profile19.Lines2d.AddBy2Points(Coordinate(profile19, 0.01, 0.05, 0.002, 0), Coordinate(profile19, 0.01, 0.05, 0.002, 1), Coordinate(profile19, 0.01, 0.065, 0.002, 0), Coordinate(profile19, 0.01, 0.065, 0.002, 1))
10631: stepName = "profile19.Lines2d.AddBy2Points"
10632: line22 = profile19.Lines2d.AddBy2Points(Coordinate(profile19, 0.01, 0.065, 0.002, 0), Coordinate(profile19, 0.01, 0.065, 0.002, 1), Coordinate(profile19, -0.005, 0.065, 0.002, 0), Coordinate(profile19, -0.005, 0.065, 0.002, 1))
10633: stepName = "profile19.Lines2d.AddBy2Points"
10634: line23 = profile19.Lines2d.AddBy2Points(Coordinate(profile19, -0.005, 0.065, 0.002, 0), Coordinate(profile19, -0.005, 0.065, 0.002, 1), Coordinate(profile19, -0.005, 0.05, 0.002, 0), Coordinate(profile19, -0.005, 0.05, 0.002, 1))
10635: stepName = "profile19.Relations2d.AddKeypoint"
10636: profile19.Relations2d.AddKeypoint(line20, 1, line21, 0)
10637: stepName = "profile19.Relations2d.AddKeypoint"
10638: profile19.Relations2d.AddKeypoint(line21, 1, line22, 0)
10639: stepName = "profile19.Relations2d.AddKeypoint"
10640: profile19.Relations2d.AddKeypoint(line22, 1, line23, 0)
10641: stepName = "profile19.Relations2d.AddKeypoint"
10642: profile19.Relations2d.AddKeypoint(line23, 1, line20, 0)
10643: stepName = "profile19.Relations2d.AddFix"
10644: profile19.Relations2d.AddFix(line20)
10645: stepName = "profile19.Relations2d.AddFix"
10646: profile19.Relations2d.AddFix(line22)
10647: stepName = "profile19.Dimensions.Constraint"
10648: profile19.Dimensions.Constraint = False
10649: stepName = "profile19.Dimensions.AddLength"
10650: dimension24 = profile19.Dimensions.AddLength(line20)
10651: stepName = "profile19.Dimensions.AddLength"
10652: dimension25 = profile19.Dimensions.AddLength(line21)
10653: stepName = "profile19.End"
10654: validation26 = profile19.[End](12)
10655: If CInt(validation26) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation26))
10656: stepName = "profile19.Visible"
10657: profile19.Visible = False
10658: stepName = "helpers.BodyVolume"
10659: volume28 = BodyVolume(doc)
10660: stepName = "model.ExtrudedCutouts.AddThroughAll"
10661: feature27 = model.ExtrudedCutouts.AddThroughAll(profile19, 1, PlaneSide(plane17, 2, 1))
10662: stepName = "helpers.CheckFeature"
10663: CheckFeature(doc, feature27, volume28, "change", "model.ExtrudedCutouts.AddThroughAll", False)
            Case "X01a"
10665: stepName = "helpers.BasePlane"
10666: plane1 = BasePlane(doc, "XY")
10667: stepName = "doc.ProfileSets.Add"
10668: ps2 = doc.ProfileSets.Add()
10669: stepName = "ps2.Profiles.Add"
10670: profile3 = ps2.Profiles.Add(plane1)
10671: stepName = "profile3.Lines2d.AddBy2Points"
10672: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1))
10673: stepName = "profile3.Lines2d.AddBy2Points"
10674: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1), Coordinate(profile3, 0.02, 0.01, 0.0, 0), Coordinate(profile3, 0.02, 0.01, 0.0, 1))
10675: stepName = "profile3.Lines2d.AddBy2Points"
10676: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.01, 0.0, 0), Coordinate(profile3, 0.02, 0.01, 0.0, 1), Coordinate(profile3, 0.0, 0.01, 0.0, 0), Coordinate(profile3, 0.0, 0.01, 0.0, 1))
10677: stepName = "profile3.Lines2d.AddBy2Points"
10678: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.01, 0.0, 0), Coordinate(profile3, 0.0, 0.01, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
10679: stepName = "profile3.Relations2d.AddKeypoint"
10680: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
10681: stepName = "profile3.Relations2d.AddKeypoint"
10682: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
10683: stepName = "profile3.Relations2d.AddKeypoint"
10684: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
10685: stepName = "profile3.Relations2d.AddKeypoint"
10686: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
10687: stepName = "profile3.Relations2d.AddFix"
10688: profile3.Relations2d.AddFix(line4)
10689: stepName = "profile3.Relations2d.AddFix"
10690: profile3.Relations2d.AddFix(line6)
10691: stepName = "profile3.Dimensions.Constraint"
10692: profile3.Dimensions.Constraint = False
10693: stepName = "profile3.Dimensions.AddLength"
10694: dimension8 = profile3.Dimensions.AddLength(line4)
10695: stepName = "profile3.Dimensions.AddLength"
10696: dimension9 = profile3.Dimensions.AddLength(line5)
10697: stepName = "profile3.Lines2d.AddBy2Points"
10698: line10 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1), Coordinate(profile3, 0.05, 0.0, 0.0, 0), Coordinate(profile3, 0.05, 0.0, 0.0, 1))
10699: stepName = "profile3.Lines2d.AddBy2Points"
10700: line11 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.05, 0.0, 0.0, 0), Coordinate(profile3, 0.05, 0.0, 0.0, 1), Coordinate(profile3, 0.05, 0.01, 0.0, 0), Coordinate(profile3, 0.05, 0.01, 0.0, 1))
10701: stepName = "profile3.Lines2d.AddBy2Points"
10702: line12 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.05, 0.01, 0.0, 0), Coordinate(profile3, 0.05, 0.01, 0.0, 1), Coordinate(profile3, 0.03, 0.01, 0.0, 0), Coordinate(profile3, 0.03, 0.01, 0.0, 1))
10703: stepName = "profile3.Lines2d.AddBy2Points"
10704: line13 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.01, 0.0, 0), Coordinate(profile3, 0.03, 0.01, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1))
10705: stepName = "profile3.Relations2d.AddKeypoint"
10706: profile3.Relations2d.AddKeypoint(line10, 1, line11, 0)
10707: stepName = "profile3.Relations2d.AddKeypoint"
10708: profile3.Relations2d.AddKeypoint(line11, 1, line12, 0)
10709: stepName = "profile3.Relations2d.AddKeypoint"
10710: profile3.Relations2d.AddKeypoint(line12, 1, line13, 0)
10711: stepName = "profile3.Relations2d.AddKeypoint"
10712: profile3.Relations2d.AddKeypoint(line13, 1, line10, 0)
10713: stepName = "profile3.Relations2d.AddFix"
10714: profile3.Relations2d.AddFix(line10)
10715: stepName = "profile3.Relations2d.AddFix"
10716: profile3.Relations2d.AddFix(line12)
10717: stepName = "profile3.Dimensions.Constraint"
10718: profile3.Dimensions.Constraint = False
10719: stepName = "profile3.Dimensions.AddLength"
10720: dimension14 = profile3.Dimensions.AddLength(line10)
10721: stepName = "profile3.Dimensions.AddLength"
10722: dimension15 = profile3.Dimensions.AddLength(line11)
10723: stepName = "profile3.End"
10724: validation16 = profile3.[End](1)
10725: If CInt(validation16) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation16))
10726: stepName = "profile3.Visible"
10727: profile3.Visible = False
10728: stepName = "helpers.BodyVolume"
10729: volume17 = BodyVolume(doc)
10730: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
10731: array233 = TypedArray("Profile", New Object() {profile3})
10732: model = doc.Models.AddFiniteExtrudedProtrusion(1, array233, PlaneSide(plane1, 2, 2), 0.005)
10733: stepName = "helpers.CheckFeature"
10734: CheckFeature(doc, model, volume17, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
10735: stepName = "model.ExtrudedProtrusions.Item"
10736: feature18 = model.ExtrudedProtrusions.Item(1)
            Case "X01b"
10738: stepName = "helpers.BasePlane"
10739: plane1 = BasePlane(doc, "XY")
10740: stepName = "doc.ProfileSets.Add"
10741: ps2 = doc.ProfileSets.Add()
10742: stepName = "ps2.Profiles.Add"
10743: profile3 = ps2.Profiles.Add(plane1)
10744: stepName = "profile3.Lines2d.AddBy2Points"
10745: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1))
10746: stepName = "profile3.Lines2d.AddBy2Points"
10747: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1), Coordinate(profile3, 0.02, 0.01, 0.0, 0), Coordinate(profile3, 0.02, 0.01, 0.0, 1))
10748: stepName = "profile3.Lines2d.AddBy2Points"
10749: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.01, 0.0, 0), Coordinate(profile3, 0.02, 0.01, 0.0, 1), Coordinate(profile3, 0.0, 0.01, 0.0, 0), Coordinate(profile3, 0.0, 0.01, 0.0, 1))
10750: stepName = "profile3.Lines2d.AddBy2Points"
10751: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.01, 0.0, 0), Coordinate(profile3, 0.0, 0.01, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
10752: stepName = "profile3.Relations2d.AddKeypoint"
10753: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
10754: stepName = "profile3.Relations2d.AddKeypoint"
10755: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
10756: stepName = "profile3.Relations2d.AddKeypoint"
10757: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
10758: stepName = "profile3.Relations2d.AddKeypoint"
10759: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
10760: stepName = "profile3.Relations2d.AddFix"
10761: profile3.Relations2d.AddFix(line4)
10762: stepName = "profile3.Relations2d.AddFix"
10763: profile3.Relations2d.AddFix(line6)
10764: stepName = "profile3.Dimensions.Constraint"
10765: profile3.Dimensions.Constraint = False
10766: stepName = "profile3.Dimensions.AddLength"
10767: dimension8 = profile3.Dimensions.AddLength(line4)
10768: stepName = "profile3.Dimensions.AddLength"
10769: dimension9 = profile3.Dimensions.AddLength(line5)
10770: stepName = "profile3.Lines2d.AddBy2Points"
10771: line10 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1), Coordinate(profile3, 0.05, 0.0, 0.0, 0), Coordinate(profile3, 0.05, 0.0, 0.0, 1))
10772: stepName = "profile3.Lines2d.AddBy2Points"
10773: line11 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.05, 0.0, 0.0, 0), Coordinate(profile3, 0.05, 0.0, 0.0, 1), Coordinate(profile3, 0.05, 0.01, 0.0, 0), Coordinate(profile3, 0.05, 0.01, 0.0, 1))
10774: stepName = "profile3.Lines2d.AddBy2Points"
10775: line12 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.05, 0.01, 0.0, 0), Coordinate(profile3, 0.05, 0.01, 0.0, 1), Coordinate(profile3, 0.03, 0.01, 0.0, 0), Coordinate(profile3, 0.03, 0.01, 0.0, 1))
10776: stepName = "profile3.Lines2d.AddBy2Points"
10777: line13 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.01, 0.0, 0), Coordinate(profile3, 0.03, 0.01, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1))
10778: stepName = "profile3.Relations2d.AddKeypoint"
10779: profile3.Relations2d.AddKeypoint(line10, 1, line11, 0)
10780: stepName = "profile3.Relations2d.AddKeypoint"
10781: profile3.Relations2d.AddKeypoint(line11, 1, line12, 0)
10782: stepName = "profile3.Relations2d.AddKeypoint"
10783: profile3.Relations2d.AddKeypoint(line12, 1, line13, 0)
10784: stepName = "profile3.Relations2d.AddKeypoint"
10785: profile3.Relations2d.AddKeypoint(line13, 1, line10, 0)
10786: stepName = "profile3.Relations2d.AddFix"
10787: profile3.Relations2d.AddFix(line10)
10788: stepName = "profile3.Relations2d.AddFix"
10789: profile3.Relations2d.AddFix(line12)
10790: stepName = "profile3.Dimensions.Constraint"
10791: profile3.Dimensions.Constraint = False
10792: stepName = "profile3.Dimensions.AddLength"
10793: dimension14 = profile3.Dimensions.AddLength(line10)
10794: stepName = "profile3.Dimensions.AddLength"
10795: dimension15 = profile3.Dimensions.AddLength(line11)
10796: stepName = "profile3.End"
10797: validation16 = profile3.[End](1)
10798: If CInt(validation16) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation16))
10799: stepName = "profile3.Visible"
10800: profile3.Visible = False
10801: stepName = "helpers.BodyVolume"
10802: volume17 = BodyVolume(doc)
10803: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
10804: array234 = TypedArray("Profile", New Object() {profile3})
10805: model = doc.Models.AddFiniteExtrudedProtrusion(1, array234, PlaneSide(plane1, 2, 2), 0.005)
10806: stepName = "helpers.CheckFeature"
10807: CheckFeature(doc, model, volume17, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
10808: stepName = "model.ExtrudedProtrusions.Item"
10809: feature18 = model.ExtrudedProtrusions.Item(1)
            Case "X01c"
10811: stepName = "helpers.BasePlane"
10812: plane1 = BasePlane(doc, "XY")
10813: stepName = "doc.ProfileSets.Add"
10814: ps2 = doc.ProfileSets.Add()
10815: stepName = "ps2.Profiles.Add"
10816: profile3 = ps2.Profiles.Add(plane1)
10817: stepName = "profile3.Lines2d.AddBy2Points"
10818: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1), Coordinate(profile3, 0.05, 0.0, 0.0, 0), Coordinate(profile3, 0.05, 0.0, 0.0, 1))
10819: stepName = "profile3.Lines2d.AddBy2Points"
10820: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.05, 0.0, 0.0, 0), Coordinate(profile3, 0.05, 0.0, 0.0, 1), Coordinate(profile3, 0.05, 0.01, 0.0, 0), Coordinate(profile3, 0.05, 0.01, 0.0, 1))
10821: stepName = "profile3.Lines2d.AddBy2Points"
10822: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.05, 0.01, 0.0, 0), Coordinate(profile3, 0.05, 0.01, 0.0, 1), Coordinate(profile3, 0.03, 0.01, 0.0, 0), Coordinate(profile3, 0.03, 0.01, 0.0, 1))
10823: stepName = "profile3.Lines2d.AddBy2Points"
10824: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.01, 0.0, 0), Coordinate(profile3, 0.03, 0.01, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1))
10825: stepName = "profile3.Relations2d.AddKeypoint"
10826: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
10827: stepName = "profile3.Relations2d.AddKeypoint"
10828: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
10829: stepName = "profile3.Relations2d.AddKeypoint"
10830: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
10831: stepName = "profile3.Relations2d.AddKeypoint"
10832: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
10833: stepName = "profile3.Relations2d.AddFix"
10834: profile3.Relations2d.AddFix(line4)
10835: stepName = "profile3.Relations2d.AddFix"
10836: profile3.Relations2d.AddFix(line6)
10837: stepName = "profile3.End"
10838: validation8 = profile3.[End](1)
10839: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
10840: stepName = "profile3.Visible"
10841: profile3.Visible = False
10842: stepName = "helpers.BodyVolume"
10843: volume9 = BodyVolume(doc)
10844: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
10845: array235 = TypedArray("Profile", New Object() {profile3})
10846: model = doc.Models.AddFiniteExtrudedProtrusion(1, array235, PlaneSide(plane1, 2, 2), 0.005)
10847: stepName = "helpers.CheckFeature"
10848: CheckFeature(doc, model, volume9, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
10849: stepName = "model.ExtrudedProtrusions.Item"
10850: feature10 = model.ExtrudedProtrusions.Item(1)
            Case "X02a"
10852: stepName = "helpers.BasePlane"
10853: plane1 = BasePlane(doc, "XY")
10854: stepName = "doc.ProfileSets.Add"
10855: ps2 = doc.ProfileSets.Add()
10856: stepName = "ps2.Profiles.Add"
10857: profile3 = ps2.Profiles.Add(plane1)
10858: stepName = "profile3.Lines2d.AddBy2Points"
10859: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.02, -0.015, 0.0, 0), Coordinate(profile3, -0.02, -0.015, 0.0, 1), Coordinate(profile3, 0.02, -0.015, 0.0, 0), Coordinate(profile3, 0.02, -0.015, 0.0, 1))
10860: stepName = "profile3.Lines2d.AddBy2Points"
10861: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, -0.015, 0.0, 0), Coordinate(profile3, 0.02, -0.015, 0.0, 1), Coordinate(profile3, 0.02, 0.015, 0.0, 0), Coordinate(profile3, 0.02, 0.015, 0.0, 1))
10862: stepName = "profile3.Lines2d.AddBy2Points"
10863: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.015, 0.0, 0), Coordinate(profile3, 0.02, 0.015, 0.0, 1), Coordinate(profile3, -0.02, 0.015, 0.0, 0), Coordinate(profile3, -0.02, 0.015, 0.0, 1))
10864: stepName = "profile3.Lines2d.AddBy2Points"
10865: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.02, 0.015, 0.0, 0), Coordinate(profile3, -0.02, 0.015, 0.0, 1), Coordinate(profile3, -0.02, -0.015, 0.0, 0), Coordinate(profile3, -0.02, -0.015, 0.0, 1))
10866: stepName = "profile3.Relations2d.AddKeypoint"
10867: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
10868: stepName = "profile3.Relations2d.AddKeypoint"
10869: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
10870: stepName = "profile3.Relations2d.AddKeypoint"
10871: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
10872: stepName = "profile3.Relations2d.AddKeypoint"
10873: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
10874: stepName = "profile3.Relations2d.AddFix"
10875: profile3.Relations2d.AddFix(line4)
10876: stepName = "profile3.Relations2d.AddFix"
10877: profile3.Relations2d.AddFix(line6)
10878: stepName = "profile3.Dimensions.Constraint"
10879: profile3.Dimensions.Constraint = False
10880: stepName = "profile3.Dimensions.AddLength"
10881: dimension8 = profile3.Dimensions.AddLength(line4)
10882: stepName = "profile3.Dimensions.AddLength"
10883: dimension9 = profile3.Dimensions.AddLength(line5)
10884: stepName = "profile3.Circles2d.AddByCenterRadius"
10885: circle10 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), 0.005)
10886: stepName = "profile3.Relations2d.AddFix"
10887: profile3.Relations2d.AddFix(circle10)
10888: stepName = "profile3.Dimensions.Constraint"
10889: profile3.Dimensions.Constraint = False
10890: stepName = "profile3.Dimensions.AddCircularDiameter"
10891: dimension11 = profile3.Dimensions.AddCircularDiameter(circle10)
10892: stepName = "profile3.End"
10893: validation12 = profile3.[End](8193)
10894: If CInt(validation12) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation12))
10895: stepName = "profile3.Visible"
10896: profile3.Visible = False
10897: stepName = "helpers.BodyVolume"
10898: volume13 = BodyVolume(doc)
10899: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
10900: array236 = TypedArray("Profile", New Object() {profile3})
10901: model = doc.Models.AddFiniteExtrudedProtrusion(1, array236, PlaneSide(plane1, 2, 2), 0.005)
10902: stepName = "helpers.CheckFeature"
10903: CheckFeature(doc, model, volume13, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
10904: stepName = "model.ExtrudedProtrusions.Item"
10905: feature14 = model.ExtrudedProtrusions.Item(1)
            Case "X02b"
10907: stepName = "helpers.BasePlane"
10908: plane1 = BasePlane(doc, "XY")
10909: stepName = "doc.ProfileSets.Add"
10910: ps2 = doc.ProfileSets.Add()
10911: stepName = "ps2.Profiles.Add"
10912: profile3 = ps2.Profiles.Add(plane1)
10913: stepName = "profile3.Circles2d.AddByCenterRadius"
10914: circle4 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), 0.005)
10915: stepName = "profile3.Relations2d.AddFix"
10916: profile3.Relations2d.AddFix(circle4)
10917: stepName = "profile3.End"
10918: validation5 = profile3.[End](1)
10919: If CInt(validation5) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation5))
10920: stepName = "profile3.Visible"
10921: profile3.Visible = False
10922: stepName = "helpers.BodyVolume"
10923: volume6 = BodyVolume(doc)
10924: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
10925: array237 = TypedArray("Profile", New Object() {profile3})
10926: model = doc.Models.AddFiniteExtrudedProtrusion(1, array237, PlaneSide(plane1, 2, 2), 0.005)
10927: stepName = "helpers.CheckFeature"
10928: CheckFeature(doc, model, volume6, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
10929: stepName = "model.ExtrudedProtrusions.Item"
10930: feature7 = model.ExtrudedProtrusions.Item(1)
            Case "X02c"
10932: stepName = "helpers.BasePlane"
10933: plane1 = BasePlane(doc, "XY")
10934: stepName = "doc.ProfileSets.Add"
10935: ps2 = doc.ProfileSets.Add()
10936: stepName = "ps2.Profiles.Add"
10937: profile3 = ps2.Profiles.Add(plane1)
10938: stepName = "profile3.Lines2d.AddBy2Points"
10939: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.02, -0.015, 0.0, 0), Coordinate(profile3, -0.02, -0.015, 0.0, 1), Coordinate(profile3, 0.02, -0.015, 0.0, 0), Coordinate(profile3, 0.02, -0.015, 0.0, 1))
10940: stepName = "profile3.Lines2d.AddBy2Points"
10941: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, -0.015, 0.0, 0), Coordinate(profile3, 0.02, -0.015, 0.0, 1), Coordinate(profile3, 0.02, 0.015, 0.0, 0), Coordinate(profile3, 0.02, 0.015, 0.0, 1))
10942: stepName = "profile3.Lines2d.AddBy2Points"
10943: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.015, 0.0, 0), Coordinate(profile3, 0.02, 0.015, 0.0, 1), Coordinate(profile3, -0.02, 0.015, 0.0, 0), Coordinate(profile3, -0.02, 0.015, 0.0, 1))
10944: stepName = "profile3.Lines2d.AddBy2Points"
10945: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.02, 0.015, 0.0, 0), Coordinate(profile3, -0.02, 0.015, 0.0, 1), Coordinate(profile3, -0.02, -0.015, 0.0, 0), Coordinate(profile3, -0.02, -0.015, 0.0, 1))
10946: stepName = "profile3.Relations2d.AddKeypoint"
10947: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
10948: stepName = "profile3.Relations2d.AddKeypoint"
10949: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
10950: stepName = "profile3.Relations2d.AddKeypoint"
10951: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
10952: stepName = "profile3.Relations2d.AddKeypoint"
10953: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
10954: stepName = "profile3.Relations2d.AddFix"
10955: profile3.Relations2d.AddFix(line4)
10956: stepName = "profile3.Relations2d.AddFix"
10957: profile3.Relations2d.AddFix(line6)
10958: stepName = "profile3.End"
10959: validation8 = profile3.[End](1)
10960: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
10961: stepName = "profile3.Visible"
10962: profile3.Visible = False
10963: stepName = "helpers.BodyVolume"
10964: volume9 = BodyVolume(doc)
10965: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
10966: array238 = TypedArray("Profile", New Object() {profile3})
10967: model = doc.Models.AddFiniteExtrudedProtrusion(1, array238, PlaneSide(plane1, 2, 2), 0.005)
10968: stepName = "helpers.CheckFeature"
10969: CheckFeature(doc, model, volume9, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
10970: stepName = "model.ExtrudedProtrusions.Item"
10971: feature10 = model.ExtrudedProtrusions.Item(1)
            Case "X03a"
10973: stepName = "helpers.BasePlane"
10974: plane1 = BasePlane(doc, "XY")
10975: stepName = "doc.ProfileSets.Add"
10976: ps2 = doc.ProfileSets.Add()
10977: stepName = "ps2.Profiles.Add"
10978: profile3 = ps2.Profiles.Add(plane1)
10979: stepName = "profile3.Lines2d.AddBy2Points"
10980: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.01, 0.0, 0), Coordinate(profile3, 0.02, 0.01, 0.0, 1), Coordinate(profile3, 0.03, 0.01, 0.0, 0), Coordinate(profile3, 0.03, 0.01, 0.0, 1))
10981: stepName = "profile3.Lines2d.AddBy2Points"
10982: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.01, 0.0, 0), Coordinate(profile3, 0.03, 0.01, 0.0, 1), Coordinate(profile3, 0.03, 0.02, 0.0, 0), Coordinate(profile3, 0.03, 0.02, 0.0, 1))
10983: stepName = "profile3.Lines2d.AddBy2Points"
10984: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.02, 0.0, 0), Coordinate(profile3, 0.03, 0.02, 0.0, 1), Coordinate(profile3, 0.02, 0.02, 0.0, 0), Coordinate(profile3, 0.02, 0.02, 0.0, 1))
10985: stepName = "profile3.Lines2d.AddBy2Points"
10986: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.02, 0.0, 0), Coordinate(profile3, 0.02, 0.02, 0.0, 1), Coordinate(profile3, 0.02, 0.01, 0.0, 0), Coordinate(profile3, 0.02, 0.01, 0.0, 1))
10987: stepName = "profile3.Relations2d.AddKeypoint"
10988: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
10989: stepName = "profile3.Relations2d.AddKeypoint"
10990: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
10991: stepName = "profile3.Relations2d.AddKeypoint"
10992: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
10993: stepName = "profile3.Relations2d.AddKeypoint"
10994: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
10995: stepName = "profile3.Relations2d.AddFix"
10996: profile3.Relations2d.AddFix(line4)
10997: stepName = "profile3.Relations2d.AddFix"
10998: profile3.Relations2d.AddFix(line6)
10999: stepName = "profile3.End"
11000: validation8 = profile3.[End](1)
11001: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
11002: stepName = "profile3.Visible"
11003: profile3.Visible = False
11004: stepName = "helpers.BodyVolume"
11005: volume9 = BodyVolume(doc)
11006: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
11007: array239 = TypedArray("Profile", New Object() {profile3})
11008: model = doc.Models.AddFiniteExtrudedProtrusion(1, array239, PlaneSide(plane1, 2, 2), 0.005)
11009: stepName = "helpers.CheckFeature"
11010: CheckFeature(doc, model, volume9, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
11011: stepName = "model.ExtrudedProtrusions.Item"
11012: feature10 = model.ExtrudedProtrusions.Item(1)
            Case "X03b"
11014: stepName = "helpers.BasePlane"
11015: plane1 = BasePlane(doc, "XY")
11016: stepName = "doc.ProfileSets.Add"
11017: ps2 = doc.ProfileSets.Add()
11018: stepName = "ps2.Profiles.Add"
11019: profile3 = ps2.Profiles.Add(plane1)
11020: stepName = "profile3.Lines2d.AddBy2Points"
11021: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.02, 0.0, 0), Coordinate(profile3, 0.0, 0.02, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
11022: stepName = "profile3.Lines2d.AddBy2Points"
11023: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1))
11024: stepName = "profile3.Lines2d.AddBy2Points"
11025: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.02, 0.0, 0), Coordinate(profile3, 0.03, 0.02, 0.0, 1))
11026: stepName = "profile3.Lines2d.AddBy2Points"
11027: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.02, 0.0, 0), Coordinate(profile3, 0.03, 0.02, 0.0, 1), Coordinate(profile3, 0.0, 0.02, 0.0, 0), Coordinate(profile3, 0.0, 0.02, 0.0, 1))
11028: stepName = "profile3.Relations2d.AddKeypoint"
11029: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
11030: stepName = "profile3.Relations2d.AddKeypoint"
11031: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
11032: stepName = "profile3.Relations2d.AddKeypoint"
11033: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
11034: stepName = "profile3.Relations2d.AddKeypoint"
11035: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
11036: stepName = "profile3.Relations2d.AddFix"
11037: profile3.Relations2d.AddFix(line4)
11038: stepName = "profile3.Relations2d.AddFix"
11039: profile3.Relations2d.AddFix(line6)
11040: stepName = "profile3.End"
11041: validation8 = profile3.[End](1)
11042: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
11043: stepName = "profile3.Visible"
11044: profile3.Visible = False
11045: stepName = "helpers.BodyVolume"
11046: volume9 = BodyVolume(doc)
11047: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
11048: array240 = TypedArray("Profile", New Object() {profile3})
11049: model = doc.Models.AddFiniteExtrudedProtrusion(1, array240, PlaneSide(plane1, 2, 2), 0.005)
11050: stepName = "helpers.CheckFeature"
11051: CheckFeature(doc, model, volume9, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
11052: stepName = "model.ExtrudedProtrusions.Item"
11053: feature10 = model.ExtrudedProtrusions.Item(1)
            Case "X03c"
11055: stepName = "helpers.BasePlane"
11056: plane1 = BasePlane(doc, "XY")
11057: stepName = "doc.ProfileSets.Add"
11058: ps2 = doc.ProfileSets.Add()
11059: stepName = "ps2.Profiles.Add"
11060: profile3 = ps2.Profiles.Add(plane1)
11061: stepName = "profile3.Lines2d.AddBy2Points"
11062: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.02, 0.0, 0), Coordinate(profile3, 0.02, 0.02, 0.0, 1), Coordinate(profile3, 0.0, 0.02, 0.0, 0), Coordinate(profile3, 0.0, 0.02, 0.0, 1))
11063: stepName = "profile3.Lines2d.AddBy2Points"
11064: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.02, 0.0, 0), Coordinate(profile3, 0.0, 0.02, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
11065: stepName = "profile3.Lines2d.AddBy2Points"
11066: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1))
11067: stepName = "profile3.Lines2d.AddBy2Points"
11068: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.01, 0.0, 0), Coordinate(profile3, 0.03, 0.01, 0.0, 1))
11069: stepName = "profile3.Lines2d.AddBy2Points"
11070: line8 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.01, 0.0, 0), Coordinate(profile3, 0.03, 0.01, 0.0, 1), Coordinate(profile3, 0.05, 0.01, 0.0, 0), Coordinate(profile3, 0.05, 0.01, 0.0, 1))
11071: stepName = "profile3.Lines2d.AddBy2Points"
11072: line9 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.05, 0.01, 0.0, 0), Coordinate(profile3, 0.05, 0.01, 0.0, 1), Coordinate(profile3, 0.05, 0.03, 0.0, 0), Coordinate(profile3, 0.05, 0.03, 0.0, 1))
11073: stepName = "profile3.Lines2d.AddBy2Points"
11074: line10 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.05, 0.03, 0.0, 0), Coordinate(profile3, 0.05, 0.03, 0.0, 1), Coordinate(profile3, 0.02, 0.03, 0.0, 0), Coordinate(profile3, 0.02, 0.03, 0.0, 1))
11075: stepName = "profile3.Lines2d.AddBy2Points"
11076: line11 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.03, 0.0, 0), Coordinate(profile3, 0.02, 0.03, 0.0, 1), Coordinate(profile3, 0.02, 0.02, 0.0, 0), Coordinate(profile3, 0.02, 0.02, 0.0, 1))
11077: stepName = "profile3.Relations2d.AddKeypoint"
11078: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
11079: stepName = "profile3.Relations2d.AddKeypoint"
11080: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
11081: stepName = "profile3.Relations2d.AddKeypoint"
11082: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
11083: stepName = "profile3.Relations2d.AddKeypoint"
11084: profile3.Relations2d.AddKeypoint(line7, 1, line8, 0)
11085: stepName = "profile3.Relations2d.AddKeypoint"
11086: profile3.Relations2d.AddKeypoint(line8, 1, line9, 0)
11087: stepName = "profile3.Relations2d.AddKeypoint"
11088: profile3.Relations2d.AddKeypoint(line9, 1, line10, 0)
11089: stepName = "profile3.Relations2d.AddKeypoint"
11090: profile3.Relations2d.AddKeypoint(line10, 1, line11, 0)
11091: stepName = "profile3.Relations2d.AddKeypoint"
11092: profile3.Relations2d.AddKeypoint(line11, 1, line4, 0)
11093: stepName = "profile3.Relations2d.AddFix"
11094: profile3.Relations2d.AddFix(line4)
11095: stepName = "profile3.Relations2d.AddFix"
11096: profile3.Relations2d.AddFix(line6)
11097: stepName = "profile3.Relations2d.AddFix"
11098: profile3.Relations2d.AddFix(line8)
11099: stepName = "profile3.Relations2d.AddFix"
11100: profile3.Relations2d.AddFix(line10)
11101: stepName = "profile3.End"
11102: validation12 = profile3.[End](1)
11103: If CInt(validation12) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation12))
11104: stepName = "profile3.Visible"
11105: profile3.Visible = False
11106: stepName = "helpers.BodyVolume"
11107: volume13 = BodyVolume(doc)
11108: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
11109: array241 = TypedArray("Profile", New Object() {profile3})
11110: model = doc.Models.AddFiniteExtrudedProtrusion(1, array241, PlaneSide(plane1, 2, 2), 0.005)
11111: stepName = "helpers.CheckFeature"
11112: CheckFeature(doc, model, volume13, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
11113: stepName = "model.ExtrudedProtrusions.Item"
11114: feature14 = model.ExtrudedProtrusions.Item(1)
            Case "X04a"
11116: stepName = "helpers.BasePlane"
11117: plane1 = BasePlane(doc, "XY")
11118: stepName = "doc.ProfileSets.Add"
11119: ps2 = doc.ProfileSets.Add()
11120: stepName = "ps2.Profiles.Add"
11121: profile3 = ps2.Profiles.Add(plane1)
11122: stepName = "profile3.Lines2d.AddBy2Points"
11123: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
11124: stepName = "profile3.Lines2d.AddBy2Points"
11125: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
11126: stepName = "profile3.Lines2d.AddBy2Points"
11127: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
11128: stepName = "profile3.Lines2d.AddBy2Points"
11129: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
11130: stepName = "profile3.Relations2d.AddKeypoint"
11131: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
11132: stepName = "profile3.Relations2d.AddKeypoint"
11133: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
11134: stepName = "profile3.Relations2d.AddKeypoint"
11135: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
11136: stepName = "profile3.Relations2d.AddKeypoint"
11137: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
11138: stepName = "profile3.Relations2d.AddFix"
11139: profile3.Relations2d.AddFix(line4)
11140: stepName = "profile3.Relations2d.AddFix"
11141: profile3.Relations2d.AddFix(line6)
11142: stepName = "profile3.Dimensions.Constraint"
11143: profile3.Dimensions.Constraint = False
11144: stepName = "profile3.Dimensions.AddLength"
11145: dimension8 = profile3.Dimensions.AddLength(line4)
11146: stepName = "profile3.Dimensions.AddLength"
11147: dimension9 = profile3.Dimensions.AddLength(line5)
11148: stepName = "profile3.End"
11149: validation10 = profile3.[End](12)
11150: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
11151: stepName = "profile3.Visible"
11152: profile3.Visible = False
11153: stepName = "helpers.BodyVolume"
11154: volume11 = BodyVolume(doc)
11155: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
11156: array242 = TypedArray("Profile", New Object() {profile3})
11157: model = doc.Models.AddFiniteExtrudedProtrusion(1, array242, PlaneSide(plane1, 2, 2), 0.01)
11158: stepName = "helpers.CheckFeature"
11159: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
11160: stepName = "model.ExtrudedProtrusions.Item"
11161: feature12 = model.ExtrudedProtrusions.Item(1)
11162: stepName = "helpers.FaceAt"
11163: face13 = FaceAt(model, 0.0, 0.0, 0.01, 0, 0, 1)
11164: stepName = "doc.RefPlanes.AddParallelByDistance"
11165: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
11166: stepName = "doc.ProfileSets.Add"
11167: ps15 = doc.ProfileSets.Add()
11168: stepName = "ps15.Profiles.Add"
11169: profile16 = ps15.Profiles.Add(plane14)
11170: stepName = "profile16.Lines2d.AddBy2Points"
11171: line17 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, -0.005, 0.015, 0.01, 0), Coordinate(profile16, -0.005, 0.015, 0.01, 1), Coordinate(profile16, -0.005, 0.005, 0.01, 0), Coordinate(profile16, -0.005, 0.005, 0.01, 1))
11172: stepName = "profile16.Dimensions.Constraint"
11173: profile16.Dimensions.Constraint = False
11174: stepName = "profile16.Dimensions.AddLength"
11175: dimension18 = profile16.Dimensions.AddLength(line17)
11176: stepName = "profile16.Lines2d.AddBy2Points"
11177: line19 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, -0.005, 0.005, 0.01, 0), Coordinate(profile16, -0.005, 0.005, 0.01, 1), Coordinate(profile16, 0.005, 0.005, 0.01, 0), Coordinate(profile16, 0.005, 0.005, 0.01, 1))
11178: stepName = "profile16.Dimensions.Constraint"
11179: profile16.Dimensions.Constraint = False
11180: stepName = "profile16.Dimensions.AddLength"
11181: dimension20 = profile16.Dimensions.AddLength(line19)
11182: stepName = "profile16.Lines2d.AddBy2Points"
11183: line21 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, 0.005, 0.005, 0.01, 0), Coordinate(profile16, 0.005, 0.005, 0.01, 1), Coordinate(profile16, 0.005, 0.015, 0.01, 0), Coordinate(profile16, 0.005, 0.015, 0.01, 1))
11184: stepName = "profile16.Dimensions.Constraint"
11185: profile16.Dimensions.Constraint = False
11186: stepName = "profile16.Dimensions.AddLength"
11187: dimension22 = profile16.Dimensions.AddLength(line21)
11188: stepName = "profile16.Relations2d.AddKeypoint"
11189: profile16.Relations2d.AddKeypoint(line17, 1, line19, 0)
11190: stepName = "profile16.Relations2d.AddKeypoint"
11191: profile16.Relations2d.AddKeypoint(line19, 1, line21, 0)
11192: stepName = "profile16.Relations2d.AddFix"
11193: profile16.Relations2d.AddFix(line17)
11194: stepName = "helpers.EdgeAt"
11195: edge23 = EdgeAt(model, 0.0, 0.015, 0.01, 0)
11196: stepName = "profile16.ProjectEdge"
11197: profile16.ProjectEdge(edge23)
11198: stepName = "profile16.End"
11199: validation24 = profile16.[End](1)
11200: stepName = "profile16.Visible"
11201: profile16.Visible = False
11202: stepName = "helpers.BodyVolume"
11203: volume26 = BodyVolume(doc)
11204: stepName = "model.ExtrudedProtrusions.AddFinite"
11205: feature25 = model.ExtrudedProtrusions.AddFinite(profile16, 1, PlaneSide(plane14, 2, 2), 0.005)
11206: stepName = "helpers.CheckFeature"
11207: CheckFeature(doc, feature25, volume26, "add", "model.ExtrudedProtrusions.AddFinite", False)
            Case "X04b"
11209: stepName = "helpers.BasePlane"
11210: plane1 = BasePlane(doc, "XY")
11211: stepName = "doc.ProfileSets.Add"
11212: ps2 = doc.ProfileSets.Add()
11213: stepName = "ps2.Profiles.Add"
11214: profile3 = ps2.Profiles.Add(plane1)
11215: stepName = "profile3.Lines2d.AddBy2Points"
11216: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
11217: stepName = "profile3.Lines2d.AddBy2Points"
11218: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
11219: stepName = "profile3.Lines2d.AddBy2Points"
11220: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
11221: stepName = "profile3.Lines2d.AddBy2Points"
11222: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
11223: stepName = "profile3.Relations2d.AddKeypoint"
11224: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
11225: stepName = "profile3.Relations2d.AddKeypoint"
11226: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
11227: stepName = "profile3.Relations2d.AddKeypoint"
11228: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
11229: stepName = "profile3.Relations2d.AddKeypoint"
11230: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
11231: stepName = "profile3.Relations2d.AddFix"
11232: profile3.Relations2d.AddFix(line4)
11233: stepName = "profile3.Relations2d.AddFix"
11234: profile3.Relations2d.AddFix(line6)
11235: stepName = "profile3.Dimensions.Constraint"
11236: profile3.Dimensions.Constraint = False
11237: stepName = "profile3.Dimensions.AddLength"
11238: dimension8 = profile3.Dimensions.AddLength(line4)
11239: stepName = "profile3.Dimensions.AddLength"
11240: dimension9 = profile3.Dimensions.AddLength(line5)
11241: stepName = "profile3.End"
11242: validation10 = profile3.[End](12)
11243: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
11244: stepName = "profile3.Visible"
11245: profile3.Visible = False
11246: stepName = "helpers.BodyVolume"
11247: volume11 = BodyVolume(doc)
11248: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
11249: array243 = TypedArray("Profile", New Object() {profile3})
11250: model = doc.Models.AddFiniteExtrudedProtrusion(1, array243, PlaneSide(plane1, 2, 2), 0.01)
11251: stepName = "helpers.CheckFeature"
11252: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
11253: stepName = "model.ExtrudedProtrusions.Item"
11254: feature12 = model.ExtrudedProtrusions.Item(1)
11255: stepName = "helpers.FaceAt"
11256: face13 = FaceAt(model, 0.0, 0.0, 0.01, 0, 0, 1)
11257: stepName = "doc.RefPlanes.AddParallelByDistance"
11258: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
11259: stepName = "doc.ProfileSets.Add"
11260: ps15 = doc.ProfileSets.Add()
11261: stepName = "ps15.Profiles.Add"
11262: profile16 = ps15.Profiles.Add(plane14)
11263: stepName = "profile16.Lines2d.AddBy2Points"
11264: line17 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, -0.005, 0.015, 0.01, 0), Coordinate(profile16, -0.005, 0.015, 0.01, 1), Coordinate(profile16, -0.005, 0.005, 0.01, 0), Coordinate(profile16, -0.005, 0.005, 0.01, 1))
11265: stepName = "profile16.Dimensions.Constraint"
11266: profile16.Dimensions.Constraint = False
11267: stepName = "profile16.Dimensions.AddLength"
11268: dimension18 = profile16.Dimensions.AddLength(line17)
11269: stepName = "profile16.Lines2d.AddBy2Points"
11270: line19 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, -0.005, 0.005, 0.01, 0), Coordinate(profile16, -0.005, 0.005, 0.01, 1), Coordinate(profile16, 0.005, 0.005, 0.01, 0), Coordinate(profile16, 0.005, 0.005, 0.01, 1))
11271: stepName = "profile16.Dimensions.Constraint"
11272: profile16.Dimensions.Constraint = False
11273: stepName = "profile16.Dimensions.AddLength"
11274: dimension20 = profile16.Dimensions.AddLength(line19)
11275: stepName = "profile16.Lines2d.AddBy2Points"
11276: line21 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, 0.005, 0.005, 0.01, 0), Coordinate(profile16, 0.005, 0.005, 0.01, 1), Coordinate(profile16, 0.005, 0.015, 0.01, 0), Coordinate(profile16, 0.005, 0.015, 0.01, 1))
11277: stepName = "profile16.Dimensions.Constraint"
11278: profile16.Dimensions.Constraint = False
11279: stepName = "profile16.Dimensions.AddLength"
11280: dimension22 = profile16.Dimensions.AddLength(line21)
11281: stepName = "profile16.Relations2d.AddKeypoint"
11282: profile16.Relations2d.AddKeypoint(line17, 1, line19, 0)
11283: stepName = "profile16.Relations2d.AddKeypoint"
11284: profile16.Relations2d.AddKeypoint(line19, 1, line21, 0)
11285: stepName = "profile16.Relations2d.AddFix"
11286: profile16.Relations2d.AddFix(line17)
11287: stepName = "helpers.EdgeAt"
11288: edge23 = EdgeAt(model, 0.0, 0.015, 0.01, 0)
11289: stepName = "profile16.ProjectEdge"
11290: profile16.ProjectEdge(edge23)
11291: stepName = "profile16.End"
11292: validation24 = profile16.[End](1)
11293: stepName = "profile16.Visible"
11294: profile16.Visible = False
11295: stepName = "helpers.BodyVolume"
11296: volume26 = BodyVolume(doc)
11297: stepName = "model.ExtrudedCutouts.AddFinite"
11298: feature25 = model.ExtrudedCutouts.AddFinite(profile16, 1, PlaneSide(plane14, 2, 1), 0.003)
11299: stepName = "helpers.CheckFeature"
11300: CheckFeature(doc, feature25, volume26, "change", "model.ExtrudedCutouts.AddFinite", False)
            Case "X05a"
11302: stepName = "helpers.BasePlane"
11303: plane1 = BasePlane(doc, "XY")
11304: stepName = "doc.ProfileSets.Add"
11305: ps2 = doc.ProfileSets.Add()
11306: stepName = "ps2.Profiles.Add"
11307: profile3 = ps2.Profiles.Add(plane1)
11308: stepName = "profile3.Lines2d.AddBy2Points"
11309: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1))
11310: stepName = "profile3.Lines2d.AddBy2Points"
11311: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1), Coordinate(profile3, 0.02, 0.02, 0.0, 0), Coordinate(profile3, 0.02, 0.02, 0.0, 1))
11312: stepName = "profile3.Lines2d.AddBy2Points"
11313: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.02, 0.0, 0), Coordinate(profile3, 0.02, 0.02, 0.0, 1), Coordinate(profile3, 0.0, 0.02, 0.0, 0), Coordinate(profile3, 0.0, 0.02, 0.0, 1))
11314: stepName = "profile3.Lines2d.AddBy2Points"
11315: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.02, 0.0, 0), Coordinate(profile3, 0.0, 0.02, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
11316: stepName = "profile3.Relations2d.AddKeypoint"
11317: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
11318: stepName = "profile3.Relations2d.AddKeypoint"
11319: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
11320: stepName = "profile3.Relations2d.AddKeypoint"
11321: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
11322: stepName = "profile3.Relations2d.AddKeypoint"
11323: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
11324: stepName = "profile3.Relations2d.AddFix"
11325: profile3.Relations2d.AddFix(line4)
11326: stepName = "profile3.Relations2d.AddFix"
11327: profile3.Relations2d.AddFix(line6)
11328: stepName = "profile3.End"
11329: validation8 = profile3.[End](1)
11330: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
11331: stepName = "profile3.Visible"
11332: profile3.Visible = False
11333: stepName = "helpers.BodyVolume"
11334: volume9 = BodyVolume(doc)
11335: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
11336: array244 = TypedArray("Profile", New Object() {profile3})
11337: model = doc.Models.AddFiniteExtrudedProtrusion(1, array244, PlaneSide(plane1, 2, 2), 0.005)
11338: stepName = "helpers.CheckFeature"
11339: CheckFeature(doc, model, volume9, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
11340: stepName = "model.ExtrudedProtrusions.Item"
11341: feature10 = model.ExtrudedProtrusions.Item(1)
11342: stepName = "helpers.BasePlane"
11343: plane11 = BasePlane(doc, "XY")
11344: stepName = "doc.ProfileSets.Add"
11345: ps12 = doc.ProfileSets.Add()
11346: stepName = "ps12.Profiles.Add"
11347: profile13 = ps12.Profiles.Add(plane11)
11348: stepName = "profile13.Lines2d.AddBy2Points"
11349: line14 = profile13.Lines2d.AddBy2Points(Coordinate(profile13, 0.03, 0.0, 0.0, 0), Coordinate(profile13, 0.03, 0.0, 0.0, 1), Coordinate(profile13, 0.05, 0.0, 0.0, 0), Coordinate(profile13, 0.05, 0.0, 0.0, 1))
11350: stepName = "profile13.Lines2d.AddBy2Points"
11351: line15 = profile13.Lines2d.AddBy2Points(Coordinate(profile13, 0.05, 0.0, 0.0, 0), Coordinate(profile13, 0.05, 0.0, 0.0, 1), Coordinate(profile13, 0.05, 0.02, 0.0, 0), Coordinate(profile13, 0.05, 0.02, 0.0, 1))
11352: stepName = "profile13.Lines2d.AddBy2Points"
11353: line16 = profile13.Lines2d.AddBy2Points(Coordinate(profile13, 0.05, 0.02, 0.0, 0), Coordinate(profile13, 0.05, 0.02, 0.0, 1), Coordinate(profile13, 0.03, 0.02, 0.0, 0), Coordinate(profile13, 0.03, 0.02, 0.0, 1))
11354: stepName = "profile13.Lines2d.AddBy2Points"
11355: line17 = profile13.Lines2d.AddBy2Points(Coordinate(profile13, 0.03, 0.02, 0.0, 0), Coordinate(profile13, 0.03, 0.02, 0.0, 1), Coordinate(profile13, 0.03, 0.0, 0.0, 0), Coordinate(profile13, 0.03, 0.0, 0.0, 1))
11356: stepName = "profile13.Relations2d.AddKeypoint"
11357: profile13.Relations2d.AddKeypoint(line14, 1, line15, 0)
11358: stepName = "profile13.Relations2d.AddKeypoint"
11359: profile13.Relations2d.AddKeypoint(line15, 1, line16, 0)
11360: stepName = "profile13.Relations2d.AddKeypoint"
11361: profile13.Relations2d.AddKeypoint(line16, 1, line17, 0)
11362: stepName = "profile13.Relations2d.AddKeypoint"
11363: profile13.Relations2d.AddKeypoint(line17, 1, line14, 0)
11364: stepName = "profile13.Relations2d.AddFix"
11365: profile13.Relations2d.AddFix(line14)
11366: stepName = "profile13.Relations2d.AddFix"
11367: profile13.Relations2d.AddFix(line16)
11368: stepName = "profile13.End"
11369: validation18 = profile13.[End](1)
11370: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
11371: stepName = "profile13.Visible"
11372: profile13.Visible = False
11373: stepName = "helpers.BodyVolume"
11374: volume20 = BodyVolume(doc)
11375: stepName = "model.ExtrudedProtrusions.AddFinite"
11376: feature19 = model.ExtrudedProtrusions.AddFinite(profile13, 1, PlaneSide(plane11, 2, 2), 0.01)
11377: stepName = "helpers.CheckFeature"
11378: CheckFeature(doc, feature19, volume20, "add", "model.ExtrudedProtrusions.AddFinite", False)
            Case "X05b"
11380: stepName = "helpers.BasePlane"
11381: plane1 = BasePlane(doc, "XY")
11382: stepName = "doc.ProfileSets.Add"
11383: ps2 = doc.ProfileSets.Add()
11384: stepName = "ps2.Profiles.Add"
11385: profile3 = ps2.Profiles.Add(plane1)
11386: stepName = "profile3.Lines2d.AddBy2Points"
11387: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1))
11388: stepName = "profile3.Lines2d.AddBy2Points"
11389: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1), Coordinate(profile3, 0.02, 0.02, 0.0, 0), Coordinate(profile3, 0.02, 0.02, 0.0, 1))
11390: stepName = "profile3.Lines2d.AddBy2Points"
11391: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.02, 0.0, 0), Coordinate(profile3, 0.02, 0.02, 0.0, 1), Coordinate(profile3, 0.0, 0.02, 0.0, 0), Coordinate(profile3, 0.0, 0.02, 0.0, 1))
11392: stepName = "profile3.Lines2d.AddBy2Points"
11393: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.02, 0.0, 0), Coordinate(profile3, 0.0, 0.02, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
11394: stepName = "profile3.Relations2d.AddKeypoint"
11395: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
11396: stepName = "profile3.Relations2d.AddKeypoint"
11397: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
11398: stepName = "profile3.Relations2d.AddKeypoint"
11399: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
11400: stepName = "profile3.Relations2d.AddKeypoint"
11401: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
11402: stepName = "profile3.Relations2d.AddFix"
11403: profile3.Relations2d.AddFix(line4)
11404: stepName = "profile3.Relations2d.AddFix"
11405: profile3.Relations2d.AddFix(line6)
11406: stepName = "profile3.End"
11407: validation8 = profile3.[End](1)
11408: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
11409: stepName = "profile3.Visible"
11410: profile3.Visible = False
11411: stepName = "helpers.BodyVolume"
11412: volume9 = BodyVolume(doc)
11413: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
11414: array245 = TypedArray("Profile", New Object() {profile3})
11415: model = doc.Models.AddFiniteExtrudedProtrusion(1, array245, PlaneSide(plane1, 2, 2), 0.005)
11416: stepName = "helpers.CheckFeature"
11417: CheckFeature(doc, model, volume9, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
11418: stepName = "model.ExtrudedProtrusions.Item"
11419: feature10 = model.ExtrudedProtrusions.Item(1)
11420: stepName = "helpers.BasePlane"
11421: plane11 = BasePlane(doc, "XY")
11422: stepName = "doc.ProfileSets.Add"
11423: ps12 = doc.ProfileSets.Add()
11424: stepName = "ps12.Profiles.Add"
11425: profile13 = ps12.Profiles.Add(plane11)
11426: stepName = "profile13.Lines2d.AddBy2Points"
11427: line14 = profile13.Lines2d.AddBy2Points(Coordinate(profile13, 0.03, 0.0, 0.0, 0), Coordinate(profile13, 0.03, 0.0, 0.0, 1), Coordinate(profile13, 0.05, 0.0, 0.0, 0), Coordinate(profile13, 0.05, 0.0, 0.0, 1))
11428: stepName = "profile13.Lines2d.AddBy2Points"
11429: line15 = profile13.Lines2d.AddBy2Points(Coordinate(profile13, 0.05, 0.0, 0.0, 0), Coordinate(profile13, 0.05, 0.0, 0.0, 1), Coordinate(profile13, 0.05, 0.02, 0.0, 0), Coordinate(profile13, 0.05, 0.02, 0.0, 1))
11430: stepName = "profile13.Lines2d.AddBy2Points"
11431: line16 = profile13.Lines2d.AddBy2Points(Coordinate(profile13, 0.05, 0.02, 0.0, 0), Coordinate(profile13, 0.05, 0.02, 0.0, 1), Coordinate(profile13, 0.03, 0.02, 0.0, 0), Coordinate(profile13, 0.03, 0.02, 0.0, 1))
11432: stepName = "profile13.Lines2d.AddBy2Points"
11433: line17 = profile13.Lines2d.AddBy2Points(Coordinate(profile13, 0.03, 0.02, 0.0, 0), Coordinate(profile13, 0.03, 0.02, 0.0, 1), Coordinate(profile13, 0.03, 0.0, 0.0, 0), Coordinate(profile13, 0.03, 0.0, 0.0, 1))
11434: stepName = "profile13.Relations2d.AddKeypoint"
11435: profile13.Relations2d.AddKeypoint(line14, 1, line15, 0)
11436: stepName = "profile13.Relations2d.AddKeypoint"
11437: profile13.Relations2d.AddKeypoint(line15, 1, line16, 0)
11438: stepName = "profile13.Relations2d.AddKeypoint"
11439: profile13.Relations2d.AddKeypoint(line16, 1, line17, 0)
11440: stepName = "profile13.Relations2d.AddKeypoint"
11441: profile13.Relations2d.AddKeypoint(line17, 1, line14, 0)
11442: stepName = "profile13.Relations2d.AddFix"
11443: profile13.Relations2d.AddFix(line14)
11444: stepName = "profile13.Relations2d.AddFix"
11445: profile13.Relations2d.AddFix(line16)
11446: stepName = "profile13.End"
11447: validation18 = profile13.[End](1)
11448: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
11449: stepName = "profile13.Visible"
11450: profile13.Visible = False
11451: stepName = "helpers.BodyVolume"
11452: volume20 = BodyVolume(doc)
11453: stepName = "model.ExtrudedProtrusions.AddFinite"
11454: feature19 = model.ExtrudedProtrusions.AddFinite(profile13, 1, PlaneSide(plane11, 2, 2), 0.015)
11455: stepName = "helpers.CheckFeature"
11456: CheckFeature(doc, feature19, volume20, "add", "model.ExtrudedProtrusions.AddFinite", False)
            Case "X06a"
11458: stepName = "helpers.BasePlane"
11459: plane1 = BasePlane(doc, "XY")
11460: stepName = "doc.ProfileSets.Add"
11461: ps2 = doc.ProfileSets.Add()
11462: stepName = "ps2.Profiles.Add"
11463: profile3 = ps2.Profiles.Add(plane1)
11464: stepName = "profile3.Lines2d.AddBy2Points"
11465: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.0, 0.0, 0), Coordinate(profile3, -0.01, 0.0, 0.0, 1), Coordinate(profile3, 0.01, 0.0, 0.0, 0), Coordinate(profile3, 0.01, 0.0, 0.0, 1))
11466: stepName = "profile3.Dimensions.Constraint"
11467: profile3.Dimensions.Constraint = False
11468: stepName = "profile3.Dimensions.AddLength"
11469: dimension5 = profile3.Dimensions.AddLength(line4)
11470: stepName = "profile3.Arcs2d.AddByCenterStartEnd"
11471: arc6 = profile3.Arcs2d.AddByCenterStartEnd(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.01, 0.0, 0.0, 0), Coordinate(profile3, 0.01, 0.0, 0.0, 1), Coordinate(profile3, -0.01, 0.0, 0.0, 0), Coordinate(profile3, -0.01, 0.0, 0.0, 1))
11472: stepName = "profile3.Dimensions.Constraint"
11473: profile3.Dimensions.Constraint = False
11474: stepName = "profile3.Dimensions.AddCircularDiameter"
11475: dimension7 = profile3.Dimensions.AddCircularDiameter(arc6)
11476: stepName = "profile3.Relations2d.AddKeypoint"
11477: profile3.Relations2d.AddKeypoint(line4, 1, arc6, 1)
11478: stepName = "profile3.Relations2d.AddFix"
11479: profile3.Relations2d.AddFix(line4)
11480: stepName = "profile3.End"
11481: validation8 = profile3.[End](12)
11482: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
11483: stepName = "profile3.Visible"
11484: profile3.Visible = False
11485: stepName = "helpers.BodyVolume"
11486: volume9 = BodyVolume(doc)
11487: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
11488: array246 = TypedArray("Profile", New Object() {profile3})
11489: model = doc.Models.AddFiniteExtrudedProtrusion(1, array246, PlaneSide(plane1, 2, 2), 0.005)
11490: stepName = "helpers.CheckFeature"
11491: CheckFeature(doc, model, volume9, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
11492: stepName = "model.ExtrudedProtrusions.Item"
11493: feature10 = model.ExtrudedProtrusions.Item(1)
            Case "X06b"
11495: stepName = "helpers.BasePlane"
11496: plane1 = BasePlane(doc, "XY")
11497: stepName = "doc.ProfileSets.Add"
11498: ps2 = doc.ProfileSets.Add()
11499: stepName = "ps2.Profiles.Add"
11500: profile3 = ps2.Profiles.Add(plane1)
11501: stepName = "profile3.Lines2d.AddBy2Points"
11502: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.0, 0.0, 0), Coordinate(profile3, -0.01, 0.0, 0.0, 1), Coordinate(profile3, 0.01, 0.0, 0.0, 0), Coordinate(profile3, 0.01, 0.0, 0.0, 1))
11503: stepName = "profile3.Dimensions.Constraint"
11504: profile3.Dimensions.Constraint = False
11505: stepName = "profile3.Dimensions.AddLength"
11506: dimension5 = profile3.Dimensions.AddLength(line4)
11507: stepName = "profile3.Arcs2d.AddByCenterStartEnd"
11508: arc6 = profile3.Arcs2d.AddByCenterStartEnd(Coordinate(profile3, -0.0, -0.0, 0.0, 0), Coordinate(profile3, -0.0, -0.0, 0.0, 1), Coordinate(profile3, 0.01, 0.0, 0.0, 0), Coordinate(profile3, 0.01, 0.0, 0.0, 1), Coordinate(profile3, -0.01, 0.0, 0.0, 0), Coordinate(profile3, -0.01, 0.0, 0.0, 1))
11509: stepName = "profile3.Dimensions.Constraint"
11510: profile3.Dimensions.Constraint = False
11511: stepName = "profile3.Dimensions.AddCircularDiameter"
11512: dimension7 = profile3.Dimensions.AddCircularDiameter(arc6)
11513: stepName = "profile3.Relations2d.AddKeypoint"
11514: profile3.Relations2d.AddKeypoint(line4, 1, arc6, 1)
11515: stepName = "profile3.Relations2d.AddFix"
11516: profile3.Relations2d.AddFix(line4)
11517: stepName = "profile3.End"
11518: validation8 = profile3.[End](12)
11519: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
11520: stepName = "profile3.Visible"
11521: profile3.Visible = False
11522: stepName = "helpers.BodyVolume"
11523: volume9 = BodyVolume(doc)
11524: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
11525: array247 = TypedArray("Profile", New Object() {profile3})
11526: model = doc.Models.AddFiniteExtrudedProtrusion(1, array247, PlaneSide(plane1, 2, 2), 0.005)
11527: stepName = "helpers.CheckFeature"
11528: CheckFeature(doc, model, volume9, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
11529: stepName = "model.ExtrudedProtrusions.Item"
11530: feature10 = model.ExtrudedProtrusions.Item(1)
            Case "X06c"
11532: stepName = "helpers.BasePlane"
11533: plane1 = BasePlane(doc, "XY")
11534: stepName = "doc.ProfileSets.Add"
11535: ps2 = doc.ProfileSets.Add()
11536: stepName = "ps2.Profiles.Add"
11537: profile3 = ps2.Profiles.Add(plane1)
11538: stepName = "profile3.Lines2d.AddBy2Points"
11539: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.005, 0.0, 0), Coordinate(profile3, -0.01, -0.005, 0.0, 1), Coordinate(profile3, 0.01, -0.005, 0.0, 0), Coordinate(profile3, 0.01, -0.005, 0.0, 1))
11540: stepName = "profile3.Dimensions.Constraint"
11541: profile3.Dimensions.Constraint = False
11542: stepName = "profile3.Dimensions.AddLength"
11543: dimension5 = profile3.Dimensions.AddLength(line4)
11544: stepName = "profile3.Arcs2d.AddByCenterStartEnd"
11545: arc6 = profile3.Arcs2d.AddByCenterStartEnd(Coordinate(profile3, 0.01, 0.0, 0.0, 0), Coordinate(profile3, 0.01, 0.0, 0.0, 1), Coordinate(profile3, 0.01, -0.005, 0.0, 0), Coordinate(profile3, 0.01, -0.005, 0.0, 1), Coordinate(profile3, 0.01, 0.005, 0.0, 0), Coordinate(profile3, 0.01, 0.005, 0.0, 1))
11546: stepName = "profile3.Dimensions.Constraint"
11547: profile3.Dimensions.Constraint = False
11548: stepName = "profile3.Dimensions.AddCircularDiameter"
11549: dimension7 = profile3.Dimensions.AddCircularDiameter(arc6)
11550: stepName = "profile3.Lines2d.AddBy2Points"
11551: line8 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.005, 0.0, 0), Coordinate(profile3, 0.01, 0.005, 0.0, 1), Coordinate(profile3, -0.01, 0.005, 0.0, 0), Coordinate(profile3, -0.01, 0.005, 0.0, 1))
11552: stepName = "profile3.Dimensions.Constraint"
11553: profile3.Dimensions.Constraint = False
11554: stepName = "profile3.Dimensions.AddLength"
11555: dimension9 = profile3.Dimensions.AddLength(line8)
11556: stepName = "profile3.Arcs2d.AddByCenterStartEnd"
11557: arc10 = profile3.Arcs2d.AddByCenterStartEnd(Coordinate(profile3, -0.01, 0.0, 0.0, 0), Coordinate(profile3, -0.01, 0.0, 0.0, 1), Coordinate(profile3, -0.01, 0.005, 0.0, 0), Coordinate(profile3, -0.01, 0.005, 0.0, 1), Coordinate(profile3, -0.01, -0.005, 0.0, 0), Coordinate(profile3, -0.01, -0.005, 0.0, 1))
11558: stepName = "profile3.Dimensions.Constraint"
11559: profile3.Dimensions.Constraint = False
11560: stepName = "profile3.Dimensions.AddCircularDiameter"
11561: dimension11 = profile3.Dimensions.AddCircularDiameter(arc10)
11562: stepName = "profile3.Relations2d.AddKeypoint"
11563: profile3.Relations2d.AddKeypoint(line4, 1, arc6, 1)
11564: stepName = "profile3.Relations2d.AddKeypoint"
11565: profile3.Relations2d.AddKeypoint(arc6, 2, line8, 0)
11566: stepName = "profile3.Relations2d.AddKeypoint"
11567: profile3.Relations2d.AddKeypoint(line8, 1, arc10, 1)
11568: stepName = "profile3.Relations2d.AddFix"
11569: profile3.Relations2d.AddFix(line4)
11570: stepName = "profile3.End"
11571: validation12 = profile3.[End](12)
11572: If CInt(validation12) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation12))
11573: stepName = "profile3.Visible"
11574: profile3.Visible = False
11575: stepName = "helpers.BodyVolume"
11576: volume13 = BodyVolume(doc)
11577: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
11578: array248 = TypedArray("Profile", New Object() {profile3})
11579: model = doc.Models.AddFiniteExtrudedProtrusion(1, array248, PlaneSide(plane1, 2, 2), 0.005)
11580: stepName = "helpers.CheckFeature"
11581: CheckFeature(doc, model, volume13, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
11582: stepName = "model.ExtrudedProtrusions.Item"
11583: feature14 = model.ExtrudedProtrusions.Item(1)
            Case "X07a"
11585: stepName = "helpers.BasePlane"
11586: plane1 = BasePlane(doc, "XY")
11587: stepName = "doc.ProfileSets.Add"
11588: ps2 = doc.ProfileSets.Add()
11589: stepName = "ps2.Profiles.Add"
11590: profile3 = ps2.Profiles.Add(plane1)
11591: stepName = "profile3.Lines2d.AddBy2Points"
11592: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
11593: stepName = "profile3.Lines2d.AddBy2Points"
11594: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
11595: stepName = "profile3.Lines2d.AddBy2Points"
11596: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
11597: stepName = "profile3.Lines2d.AddBy2Points"
11598: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
11599: stepName = "profile3.Relations2d.AddKeypoint"
11600: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
11601: stepName = "profile3.Relations2d.AddKeypoint"
11602: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
11603: stepName = "profile3.Relations2d.AddKeypoint"
11604: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
11605: stepName = "profile3.Relations2d.AddKeypoint"
11606: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
11607: stepName = "profile3.Relations2d.AddFix"
11608: profile3.Relations2d.AddFix(line4)
11609: stepName = "profile3.Relations2d.AddFix"
11610: profile3.Relations2d.AddFix(line6)
11611: stepName = "profile3.Dimensions.Constraint"
11612: profile3.Dimensions.Constraint = False
11613: stepName = "profile3.Dimensions.AddLength"
11614: dimension8 = profile3.Dimensions.AddLength(line4)
11615: stepName = "profile3.Dimensions.AddLength"
11616: dimension9 = profile3.Dimensions.AddLength(line5)
11617: stepName = "profile3.Lines2d.AddBy2Points"
11618: line10 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
11619: stepName = "profile3.ToggleConstruction"
11620: profile3.ToggleConstruction(line10)
11621: stepName = "profile3.Relations2d.AddFix"
11622: profile3.Relations2d.AddFix(line10)
11623: stepName = "profile3.Lines2d.AddBy2Points"
11624: line11 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
11625: stepName = "profile3.ToggleConstruction"
11626: profile3.ToggleConstruction(line11)
11627: stepName = "profile3.Relations2d.AddFix"
11628: profile3.Relations2d.AddFix(line11)
11629: stepName = "profile3.End"
11630: validation12 = profile3.[End](1)
11631: If CInt(validation12) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation12))
11632: stepName = "profile3.Visible"
11633: profile3.Visible = False
11634: stepName = "helpers.BodyVolume"
11635: volume13 = BodyVolume(doc)
11636: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
11637: array249 = TypedArray("Profile", New Object() {profile3})
11638: model = doc.Models.AddFiniteExtrudedProtrusion(1, array249, PlaneSide(plane1, 2, 2), 0.01)
11639: stepName = "helpers.CheckFeature"
11640: CheckFeature(doc, model, volume13, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
11641: stepName = "model.ExtrudedProtrusions.Item"
11642: feature14 = model.ExtrudedProtrusions.Item(1)
            Case "X07b"
11644: stepName = "helpers.BasePlane"
11645: plane1 = BasePlane(doc, "XY")
11646: stepName = "doc.ProfileSets.Add"
11647: ps2 = doc.ProfileSets.Add()
11648: stepName = "ps2.Profiles.Add"
11649: profile3 = ps2.Profiles.Add(plane1)
11650: stepName = "profile3.Lines2d.AddBy2Points"
11651: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
11652: stepName = "profile3.Lines2d.AddBy2Points"
11653: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
11654: stepName = "profile3.Lines2d.AddBy2Points"
11655: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
11656: stepName = "profile3.Lines2d.AddBy2Points"
11657: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
11658: stepName = "profile3.Relations2d.AddKeypoint"
11659: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
11660: stepName = "profile3.Relations2d.AddKeypoint"
11661: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
11662: stepName = "profile3.Relations2d.AddKeypoint"
11663: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
11664: stepName = "profile3.Relations2d.AddKeypoint"
11665: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
11666: stepName = "profile3.Relations2d.AddFix"
11667: profile3.Relations2d.AddFix(line4)
11668: stepName = "profile3.Relations2d.AddFix"
11669: profile3.Relations2d.AddFix(line6)
11670: stepName = "profile3.End"
11671: validation8 = profile3.[End](1)
11672: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
11673: stepName = "profile3.Visible"
11674: profile3.Visible = False
11675: stepName = "helpers.BodyVolume"
11676: volume9 = BodyVolume(doc)
11677: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
11678: array250 = TypedArray("Profile", New Object() {profile3})
11679: model = doc.Models.AddFiniteExtrudedProtrusion(1, array250, PlaneSide(plane1, 2, 2), 0.01)
11680: stepName = "helpers.CheckFeature"
11681: CheckFeature(doc, model, volume9, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
11682: stepName = "model.ExtrudedProtrusions.Item"
11683: feature10 = model.ExtrudedProtrusions.Item(1)
            Case "X08a"
11685: stepName = "helpers.BasePlane"
11686: plane1 = BasePlane(doc, "XY")
11687: stepName = "doc.ProfileSets.Add"
11688: ps2 = doc.ProfileSets.Add()
11689: stepName = "ps2.Profiles.Add"
11690: profile3 = ps2.Profiles.Add(plane1)
11691: stepName = "profile3.Lines2d.AddBy2Points"
11692: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
11693: stepName = "profile3.Dimensions.Constraint"
11694: profile3.Dimensions.Constraint = False
11695: stepName = "profile3.Dimensions.AddLength"
11696: dimension5 = profile3.Dimensions.AddLength(line4)
11697: stepName = "profile3.Lines2d.AddBy2Points"
11698: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.012, 0.0, 0), Coordinate(profile3, 0.01, 0.012, 0.0, 1))
11699: stepName = "profile3.Dimensions.Constraint"
11700: profile3.Dimensions.Constraint = False
11701: stepName = "profile3.Dimensions.AddLength"
11702: dimension7 = profile3.Dimensions.AddLength(line6)
11703: stepName = "profile3.Arcs2d.AddByCenterStartEnd"
11704: arc8 = profile3.Arcs2d.AddByCenterStartEnd(Coordinate(profile3, 0.007, 0.012, 0.0, 0), Coordinate(profile3, 0.007, 0.012, 0.0, 1), Coordinate(profile3, 0.01, 0.012, 0.0, 0), Coordinate(profile3, 0.01, 0.012, 0.0, 1), Coordinate(profile3, 0.007, 0.015, 0.0, 0), Coordinate(profile3, 0.007, 0.015, 0.0, 1))
11705: stepName = "profile3.Dimensions.Constraint"
11706: profile3.Dimensions.Constraint = False
11707: stepName = "profile3.Dimensions.AddCircularDiameter"
11708: dimension9 = profile3.Dimensions.AddCircularDiameter(arc8)
11709: stepName = "profile3.Lines2d.AddBy2Points"
11710: line10 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.007, 0.015, 0.0, 0), Coordinate(profile3, 0.007, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
11711: stepName = "profile3.Dimensions.Constraint"
11712: profile3.Dimensions.Constraint = False
11713: stepName = "profile3.Dimensions.AddLength"
11714: dimension11 = profile3.Dimensions.AddLength(line10)
11715: stepName = "profile3.Lines2d.AddBy2Points"
11716: line12 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
11717: stepName = "profile3.Dimensions.Constraint"
11718: profile3.Dimensions.Constraint = False
11719: stepName = "profile3.Dimensions.AddLength"
11720: dimension13 = profile3.Dimensions.AddLength(line12)
11721: stepName = "profile3.Relations2d.AddKeypoint"
11722: profile3.Relations2d.AddKeypoint(line4, 1, line6, 0)
11723: stepName = "profile3.Relations2d.AddKeypoint"
11724: profile3.Relations2d.AddKeypoint(line6, 1, arc8, 1)
11725: stepName = "profile3.Relations2d.AddKeypoint"
11726: profile3.Relations2d.AddKeypoint(arc8, 2, line10, 0)
11727: stepName = "profile3.Relations2d.AddKeypoint"
11728: profile3.Relations2d.AddKeypoint(line10, 1, line12, 0)
11729: stepName = "profile3.Relations2d.AddFix"
11730: profile3.Relations2d.AddFix(line4)
11731: stepName = "profile3.End"
11732: validation14 = profile3.[End](12)
11733: If CInt(validation14) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation14))
11734: stepName = "profile3.Visible"
11735: profile3.Visible = False
11736: stepName = "helpers.BodyVolume"
11737: volume15 = BodyVolume(doc)
11738: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
11739: array251 = TypedArray("Profile", New Object() {profile3})
11740: model = doc.Models.AddFiniteExtrudedProtrusion(1, array251, PlaneSide(plane1, 2, 2), 0.01)
11741: stepName = "helpers.CheckFeature"
11742: CheckFeature(doc, model, volume15, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
11743: stepName = "model.ExtrudedProtrusions.Item"
11744: feature16 = model.ExtrudedProtrusions.Item(1)
            Case "X08b"
11746: stepName = "helpers.BasePlane"
11747: plane1 = BasePlane(doc, "XY")
11748: stepName = "doc.ProfileSets.Add"
11749: ps2 = doc.ProfileSets.Add()
11750: stepName = "ps2.Profiles.Add"
11751: profile3 = ps2.Profiles.Add(plane1)
11752: stepName = "profile3.Lines2d.AddBy2Points"
11753: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
11754: stepName = "profile3.Dimensions.Constraint"
11755: profile3.Dimensions.Constraint = False
11756: stepName = "profile3.Dimensions.AddLength"
11757: dimension5 = profile3.Dimensions.AddLength(line4)
11758: stepName = "profile3.Lines2d.AddBy2Points"
11759: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.01, 0.0, 0), Coordinate(profile3, 0.01, 0.01, 0.0, 1))
11760: stepName = "profile3.Dimensions.Constraint"
11761: profile3.Dimensions.Constraint = False
11762: stepName = "profile3.Dimensions.AddLength"
11763: dimension7 = profile3.Dimensions.AddLength(line6)
11764: stepName = "profile3.Arcs2d.AddByCenterStartEnd"
11765: arc8 = profile3.Arcs2d.AddByCenterStartEnd(Coordinate(profile3, 0.005, 0.01, 0.0, 0), Coordinate(profile3, 0.005, 0.01, 0.0, 1), Coordinate(profile3, 0.01, 0.01, 0.0, 0), Coordinate(profile3, 0.01, 0.01, 0.0, 1), Coordinate(profile3, 0.005, 0.015, 0.0, 0), Coordinate(profile3, 0.005, 0.015, 0.0, 1))
11766: stepName = "profile3.Dimensions.Constraint"
11767: profile3.Dimensions.Constraint = False
11768: stepName = "profile3.Dimensions.AddCircularDiameter"
11769: dimension9 = profile3.Dimensions.AddCircularDiameter(arc8)
11770: stepName = "profile3.Lines2d.AddBy2Points"
11771: line10 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.005, 0.015, 0.0, 0), Coordinate(profile3, 0.005, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
11772: stepName = "profile3.Dimensions.Constraint"
11773: profile3.Dimensions.Constraint = False
11774: stepName = "profile3.Dimensions.AddLength"
11775: dimension11 = profile3.Dimensions.AddLength(line10)
11776: stepName = "profile3.Lines2d.AddBy2Points"
11777: line12 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
11778: stepName = "profile3.Dimensions.Constraint"
11779: profile3.Dimensions.Constraint = False
11780: stepName = "profile3.Dimensions.AddLength"
11781: dimension13 = profile3.Dimensions.AddLength(line12)
11782: stepName = "profile3.Relations2d.AddKeypoint"
11783: profile3.Relations2d.AddKeypoint(line4, 1, line6, 0)
11784: stepName = "profile3.Relations2d.AddKeypoint"
11785: profile3.Relations2d.AddKeypoint(line6, 1, arc8, 1)
11786: stepName = "profile3.Relations2d.AddKeypoint"
11787: profile3.Relations2d.AddKeypoint(arc8, 2, line10, 0)
11788: stepName = "profile3.Relations2d.AddKeypoint"
11789: profile3.Relations2d.AddKeypoint(line10, 1, line12, 0)
11790: stepName = "profile3.Relations2d.AddFix"
11791: profile3.Relations2d.AddFix(line4)
11792: stepName = "profile3.End"
11793: validation14 = profile3.[End](12)
11794: If CInt(validation14) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation14))
11795: stepName = "profile3.Visible"
11796: profile3.Visible = False
11797: stepName = "helpers.BodyVolume"
11798: volume15 = BodyVolume(doc)
11799: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
11800: array252 = TypedArray("Profile", New Object() {profile3})
11801: model = doc.Models.AddFiniteExtrudedProtrusion(1, array252, PlaneSide(plane1, 2, 2), 0.01)
11802: stepName = "helpers.CheckFeature"
11803: CheckFeature(doc, model, volume15, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
11804: stepName = "model.ExtrudedProtrusions.Item"
11805: feature16 = model.ExtrudedProtrusions.Item(1)
            Case "X09a"
11807: stepName = "helpers.BasePlane"
11808: plane1 = BasePlane(doc, "XY")
11809: stepName = "doc.ProfileSets.Add"
11810: ps2 = doc.ProfileSets.Add()
11811: stepName = "ps2.Profiles.Add"
11812: profile3 = ps2.Profiles.Add(plane1)
11813: stepName = "profile3.BSplineCurves2d.AddByPointsWithCloseOption"
11814: array253 = TypedArray("Double", New Object() {Coordinate(profile3, -0.02, 0.0, 0.0, 0), Coordinate(profile3, -0.02, 0.0, 0.0, 1), Coordinate(profile3, 0.0, -0.01, 0.0, 0), Coordinate(profile3, 0.0, -0.01, 0.0, 1), Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1), Coordinate(profile3, 0.0, 0.01, 0.0, 0), Coordinate(profile3, 0.0, 0.01, 0.0, 1)})
11815: spline4 = profile3.BSplineCurves2d.AddByPointsWithCloseOption(4, 4, array253, True)
11816: stepName = "profile3.End"
11817: validation5 = profile3.[End](12)
11818: If CInt(validation5) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation5))
11819: stepName = "profile3.Visible"
11820: profile3.Visible = False
11821: stepName = "helpers.BodyVolume"
11822: volume6 = BodyVolume(doc)
11823: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
11824: array254 = TypedArray("Profile", New Object() {profile3})
11825: model = doc.Models.AddFiniteExtrudedProtrusion(1, array254, PlaneSide(plane1, 2, 2), 0.005)
11826: stepName = "helpers.CheckFeature"
11827: CheckFeature(doc, model, volume6, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
11828: stepName = "model.ExtrudedProtrusions.Item"
11829: feature7 = model.ExtrudedProtrusions.Item(1)
            Case "X10a"
11831: stepName = "helpers.BasePlane"
11832: plane1 = BasePlane(doc, "XY")
11833: stepName = "doc.ProfileSets.Add"
11834: ps2 = doc.ProfileSets.Add()
11835: stepName = "ps2.Profiles.Add"
11836: profile3 = ps2.Profiles.Add(plane1)
11837: stepName = "profile3.Circles2d.AddByCenterRadius"
11838: circle4 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.01, 0.0, 0.0, 0), Coordinate(profile3, 0.01, 0.0, 0.0, 1), 0.001)
11839: stepName = "profile3.Relations2d.AddFix"
11840: profile3.Relations2d.AddFix(circle4)
11841: stepName = "profile3.Dimensions.Constraint"
11842: profile3.Dimensions.Constraint = False
11843: stepName = "profile3.Dimensions.AddCircularDiameter"
11844: dimension5 = profile3.Dimensions.AddCircularDiameter(circle4)
11845: stepName = "profile3.Lines2d.AddBy2Points"
11846: axisline6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.0, 0.1, 0.0, 0), Coordinate(profile3, 0.0, 0.1, 0.0, 1))
11847: stepName = "profile3.SetAxisOfRevolution"
11848: axis7 = profile3.SetAxisOfRevolution(axisline6)
11849: stepName = "profile3.End"
11850: validation8 = profile3.[End](12)
11851: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
11852: stepName = "profile3.Visible"
11853: profile3.Visible = False
11854: stepName = "helpers.BodyVolume"
11855: volume9 = BodyVolume(doc)
11856: stepName = "doc.Models.AddFiniteBaseHelix"
11857: array255 = TypedArray("Profile", New Object() {profile3})
11858: model = doc.Models.AddFiniteBaseHelix(axis7, ApiConstant("FeaturePropertyConstants", "igStart"), 1, array255, ApiConstant("FeaturePropertyConstants", "igLeft"), 0.02, 0.005, 4, ApiConstant("FeaturePropertyConstants", "igRight"))
11859: stepName = "helpers.CheckFeature"
11860: CheckFeature(doc, model, volume9, "add", "doc.Models.AddFiniteBaseHelix", True)
            Case "X10b"
11862: stepName = "helpers.BasePlane"
11863: plane1 = BasePlane(doc, "XY")
11864: stepName = "doc.ProfileSets.Add"
11865: ps2 = doc.ProfileSets.Add()
11866: stepName = "ps2.Profiles.Add"
11867: profile3 = ps2.Profiles.Add(plane1)
11868: stepName = "profile3.Circles2d.AddByCenterRadius"
11869: circle4 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.01, 0.0, 0.0, 0), Coordinate(profile3, 0.01, 0.0, 0.0, 1), 0.001)
11870: stepName = "profile3.Relations2d.AddFix"
11871: profile3.Relations2d.AddFix(circle4)
11872: stepName = "profile3.Dimensions.Constraint"
11873: profile3.Dimensions.Constraint = False
11874: stepName = "profile3.Dimensions.AddCircularDiameter"
11875: dimension5 = profile3.Dimensions.AddCircularDiameter(circle4)
11876: stepName = "profile3.Lines2d.AddBy2Points"
11877: axisline6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.0, 0.1, 0.0, 0), Coordinate(profile3, 0.0, 0.1, 0.0, 1))
11878: stepName = "profile3.SetAxisOfRevolution"
11879: axis7 = profile3.SetAxisOfRevolution(axisline6)
11880: stepName = "profile3.End"
11881: validation8 = profile3.[End](12)
11882: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
11883: stepName = "profile3.Visible"
11884: profile3.Visible = False
11885: stepName = "helpers.BodyVolume"
11886: volume9 = BodyVolume(doc)
11887: stepName = "doc.Models.AddFiniteBaseHelix"
11888: array256 = TypedArray("Profile", New Object() {profile3})
11889: model = doc.Models.AddFiniteBaseHelix(axis7, ApiConstant("FeaturePropertyConstants", "igEnd"), 1, array256, ApiConstant("FeaturePropertyConstants", "igLeft"), 0.02, 0.005, 4, ApiConstant("FeaturePropertyConstants", "igRight"))
11890: stepName = "helpers.CheckFeature"
11891: CheckFeature(doc, model, volume9, "add", "doc.Models.AddFiniteBaseHelix", True)
            Case "X10c"
11893: stepName = "helpers.BasePlane"
11894: plane1 = BasePlane(doc, "XY")
11895: stepName = "doc.ProfileSets.Add"
11896: ps2 = doc.ProfileSets.Add()
11897: stepName = "ps2.Profiles.Add"
11898: profile3 = ps2.Profiles.Add(plane1)
11899: stepName = "profile3.Circles2d.AddByCenterRadius"
11900: circle4 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.01, 0.0, 0.0, 0), Coordinate(profile3, 0.01, 0.0, 0.0, 1), 0.001)
11901: stepName = "profile3.Relations2d.AddFix"
11902: profile3.Relations2d.AddFix(circle4)
11903: stepName = "profile3.Dimensions.Constraint"
11904: profile3.Dimensions.Constraint = False
11905: stepName = "profile3.Dimensions.AddCircularDiameter"
11906: dimension5 = profile3.Dimensions.AddCircularDiameter(circle4)
11907: stepName = "profile3.Lines2d.AddBy2Points"
11908: axisline6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.0, 0.1, 0.0, 0), Coordinate(profile3, 0.0, 0.1, 0.0, 1))
11909: stepName = "profile3.SetAxisOfRevolution"
11910: axis7 = profile3.SetAxisOfRevolution(axisline6)
11911: stepName = "profile3.End"
11912: validation8 = profile3.[End](12)
11913: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
11914: stepName = "profile3.Visible"
11915: profile3.Visible = False
11916: stepName = "helpers.BodyVolume"
11917: volume9 = BodyVolume(doc)
11918: stepName = "doc.Models.AddFiniteBaseHelix"
11919: array257 = TypedArray("Profile", New Object() {profile3})
11920: model = doc.Models.AddFiniteBaseHelix(axis7, ApiConstant("FeaturePropertyConstants", "igStart"), 1, array257, ApiConstant("FeaturePropertyConstants", "igLeft"), 0.02, 0.005, 4, ApiConstant("FeaturePropertyConstants", "igLeft"))
11921: stepName = "helpers.CheckFeature"
11922: CheckFeature(doc, model, volume9, "add", "doc.Models.AddFiniteBaseHelix", True)
            Case "X10d"
11924: stepName = "helpers.BasePlane"
11925: plane1 = BasePlane(doc, "XY")
11926: stepName = "doc.ProfileSets.Add"
11927: ps2 = doc.ProfileSets.Add()
11928: stepName = "ps2.Profiles.Add"
11929: profile3 = ps2.Profiles.Add(plane1)
11930: stepName = "profile3.Circles2d.AddByCenterRadius"
11931: circle4 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.01, 0.0, 0.0, 0), Coordinate(profile3, 0.01, 0.0, 0.0, 1), 0.001)
11932: stepName = "profile3.Relations2d.AddFix"
11933: profile3.Relations2d.AddFix(circle4)
11934: stepName = "profile3.Dimensions.Constraint"
11935: profile3.Dimensions.Constraint = False
11936: stepName = "profile3.Dimensions.AddCircularDiameter"
11937: dimension5 = profile3.Dimensions.AddCircularDiameter(circle4)
11938: stepName = "profile3.Lines2d.AddBy2Points"
11939: axisline6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.0, 0.1, 0.0, 0), Coordinate(profile3, 0.0, 0.1, 0.0, 1))
11940: stepName = "profile3.SetAxisOfRevolution"
11941: axis7 = profile3.SetAxisOfRevolution(axisline6)
11942: stepName = "profile3.End"
11943: validation8 = profile3.[End](12)
11944: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
11945: stepName = "profile3.Visible"
11946: profile3.Visible = False
11947: stepName = "helpers.BodyVolume"
11948: volume9 = BodyVolume(doc)
11949: stepName = "doc.Models.AddFiniteBaseHelix"
11950: array258 = TypedArray("Profile", New Object() {profile3})
11951: model = doc.Models.AddFiniteBaseHelix(axis7, ApiConstant("FeaturePropertyConstants", "igStart"), 1, array258, ApiConstant("FeaturePropertyConstants", "igLeft"), 0.02, 0.005, 4, ApiConstant("FeaturePropertyConstants", "igRight"))
11952: stepName = "helpers.CheckFeature"
11953: CheckFeature(doc, model, volume9, "add", "doc.Models.AddFiniteBaseHelix", True)
            Case "X10e"
11955: stepName = "helpers.BasePlane"
11956: plane1 = BasePlane(doc, "XY")
11957: stepName = "doc.ProfileSets.Add"
11958: ps2 = doc.ProfileSets.Add()
11959: stepName = "ps2.Profiles.Add"
11960: profile3 = ps2.Profiles.Add(plane1)
11961: stepName = "profile3.Circles2d.AddByCenterRadius"
11962: circle4 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.01, 0.0, 0.0, 0), Coordinate(profile3, 0.01, 0.0, 0.0, 1), 0.001)
11963: stepName = "profile3.Relations2d.AddFix"
11964: profile3.Relations2d.AddFix(circle4)
11965: stepName = "profile3.Dimensions.Constraint"
11966: profile3.Dimensions.Constraint = False
11967: stepName = "profile3.Dimensions.AddCircularDiameter"
11968: dimension5 = profile3.Dimensions.AddCircularDiameter(circle4)
11969: stepName = "profile3.Lines2d.AddBy2Points"
11970: axisline6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.0, 0.1, 0.0, 0), Coordinate(profile3, 0.0, 0.1, 0.0, 1))
11971: stepName = "profile3.SetAxisOfRevolution"
11972: axis7 = profile3.SetAxisOfRevolution(axisline6)
11973: stepName = "profile3.End"
11974: validation8 = profile3.[End](12)
11975: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
11976: stepName = "profile3.Visible"
11977: profile3.Visible = False
11978: stepName = "helpers.BodyVolume"
11979: volume9 = BodyVolume(doc)
11980: stepName = "doc.Models.AddFiniteBaseHelix"
11981: array259 = TypedArray("Profile", New Object() {profile3})
11982: model = doc.Models.AddFiniteBaseHelix(axis7, ApiConstant("FeaturePropertyConstants", "igStart"), 1, array259, ApiConstant("FeaturePropertyConstants", "igLeft"), 0.02, 0.005, 4.0, ApiConstant("FeaturePropertyConstants", "igRight"))
11983: stepName = "helpers.CheckFeature"
11984: CheckFeature(doc, model, volume9, "add", "doc.Models.AddFiniteBaseHelix", True)
            Case "X10g"
11986: stepName = "helpers.BasePlane"
11987: plane1 = BasePlane(doc, "XY")
11988: stepName = "doc.ProfileSets.Add"
11989: ps2 = doc.ProfileSets.Add()
11990: stepName = "ps2.Profiles.Add"
11991: profile3 = ps2.Profiles.Add(plane1)
11992: stepName = "profile3.Circles2d.AddByCenterRadius"
11993: circle4 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.008, -0.006, 0.0, 0), Coordinate(profile3, 0.008, -0.006, 0.0, 1), 0.001)
11994: stepName = "profile3.Relations2d.AddFix"
11995: profile3.Relations2d.AddFix(circle4)
11996: stepName = "profile3.Dimensions.Constraint"
11997: profile3.Dimensions.Constraint = False
11998: stepName = "profile3.Dimensions.AddCircularDiameter"
11999: dimension5 = profile3.Dimensions.AddCircularDiameter(circle4)
12000: stepName = "profile3.Lines2d.AddBy2Points"
12001: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.04, 0.0, 0), Coordinate(profile3, 0.03, 0.04, 0.0, 1))
12002: stepName = "profile3.ToggleConstruction"
12003: profile3.ToggleConstruction(line6)
12004: stepName = "profile3.Relations2d.AddFix"
12005: profile3.Relations2d.AddFix(line6)
12006: stepName = "profile3.SetAxisOfRevolution"
12007: axis7 = profile3.SetAxisOfRevolution(line6)
12008: stepName = "profile3.End"
12009: validation8 = profile3.[End](1)
12010: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
12011: stepName = "profile3.Visible"
12012: profile3.Visible = False
12013: stepName = "helpers.BodyVolume"
12014: volume9 = BodyVolume(doc)
12015: stepName = "doc.Models.AddFiniteBaseHelix"
12016: array260 = TypedArray("Profile", New Object() {profile3})
12017: model = doc.Models.AddFiniteBaseHelix(axis7, ApiConstant("FeaturePropertyConstants", "igStart"), 1, array260, ApiConstant("FeaturePropertyConstants", "igLeft"), 0.02, 0.005, 4, ApiConstant("FeaturePropertyConstants", "igRight"))
12018: stepName = "helpers.CheckFeature"
12019: CheckFeature(doc, model, volume9, "add", "doc.Models.AddFiniteBaseHelix", True)
            Case "X11a"
12021: stepName = "helpers.BasePlane"
12022: plane1 = BasePlane(doc, "XY")
12023: stepName = "doc.ProfileSets.Add"
12024: ps2 = doc.ProfileSets.Add()
12025: stepName = "ps2.Profiles.Add"
12026: profile3 = ps2.Profiles.Add(plane1)
12027: stepName = "profile3.Lines2d.AddBy2Points"
12028: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.0, 0.0, 0), Coordinate(profile3, -0.01, 0.0, 0.0, 1), Coordinate(profile3, 0.01, 0.0, 0.0, 0), Coordinate(profile3, 0.01, 0.0, 0.0, 1))
12029: stepName = "profile3.Dimensions.Constraint"
12030: profile3.Dimensions.Constraint = False
12031: stepName = "profile3.Dimensions.AddLength"
12032: dimension5 = profile3.Dimensions.AddLength(line4)
12033: stepName = "profile3.Arcs2d.AddByCenterStartEnd"
12034: arc6 = profile3.Arcs2d.AddByCenterStartEnd(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.01, 0.0, 0.0, 0), Coordinate(profile3, 0.01, 0.0, 0.0, 1), Coordinate(profile3, -0.01, 0.0, 0.0, 0), Coordinate(profile3, -0.01, 0.0, 0.0, 1))
12035: stepName = "profile3.Dimensions.Constraint"
12036: profile3.Dimensions.Constraint = False
12037: stepName = "profile3.Dimensions.AddCircularDiameter"
12038: dimension7 = profile3.Dimensions.AddCircularDiameter(arc6)
12039: stepName = "profile3.Relations2d.AddKeypoint"
12040: profile3.Relations2d.AddKeypoint(line4, 1, arc6, 1)
12041: stepName = "profile3.Relations2d.AddFix"
12042: profile3.Relations2d.AddFix(line4)
12043: stepName = "profile3.End"
12044: validation8 = profile3.[End](12)
12045: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
12046: stepName = "profile3.Visible"
12047: profile3.Visible = False
12048: stepName = "helpers.BodyVolume"
12049: volume9 = BodyVolume(doc)
12050: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
12051: array261 = TypedArray("Profile", New Object() {profile3})
12052: model = doc.Models.AddFiniteExtrudedProtrusion(1, array261, PlaneSide(plane1, 2, 2), 0.03)
12053: stepName = "helpers.CheckFeature"
12054: CheckFeature(doc, model, volume9, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
12055: stepName = "model.ExtrudedProtrusions.Item"
12056: feature10 = model.ExtrudedProtrusions.Item(1)
12057: stepName = "helpers.BasePlane"
12058: plane11 = BasePlane(doc, "XZ")
12059: stepName = "doc.RefPlanes.AddParallelByDistance"
12060: plane12 = doc.RefPlanes.AddParallelByDistance(plane11, 0.03, PlaneSide(plane11, 1, 2))
12061: stepName = "doc.ProfileSets.Add"
12062: ps13 = doc.ProfileSets.Add()
12063: stepName = "ps13.Profiles.Add"
12064: profile14 = ps13.Profiles.Add(plane12)
12065: stepName = "profile14.Lines2d.AddBy2Points"
12066: line15 = profile14.Lines2d.AddBy2Points(Coordinate(profile14, -0.003, 0.03, 0.012, 0), Coordinate(profile14, -0.003, 0.03, 0.012, 1), Coordinate(profile14, 0.003, 0.03, 0.012, 0), Coordinate(profile14, 0.003, 0.03, 0.012, 1))
12067: stepName = "profile14.Lines2d.AddBy2Points"
12068: line16 = profile14.Lines2d.AddBy2Points(Coordinate(profile14, 0.003, 0.03, 0.012, 0), Coordinate(profile14, 0.003, 0.03, 0.012, 1), Coordinate(profile14, 0.003, 0.03, 0.018, 0), Coordinate(profile14, 0.003, 0.03, 0.018, 1))
12069: stepName = "profile14.Lines2d.AddBy2Points"
12070: line17 = profile14.Lines2d.AddBy2Points(Coordinate(profile14, 0.003, 0.03, 0.018, 0), Coordinate(profile14, 0.003, 0.03, 0.018, 1), Coordinate(profile14, -0.003, 0.03, 0.018, 0), Coordinate(profile14, -0.003, 0.03, 0.018, 1))
12071: stepName = "profile14.Lines2d.AddBy2Points"
12072: line18 = profile14.Lines2d.AddBy2Points(Coordinate(profile14, -0.003, 0.03, 0.018, 0), Coordinate(profile14, -0.003, 0.03, 0.018, 1), Coordinate(profile14, -0.003, 0.03, 0.012, 0), Coordinate(profile14, -0.003, 0.03, 0.012, 1))
12073: stepName = "profile14.Relations2d.AddKeypoint"
12074: profile14.Relations2d.AddKeypoint(line15, 1, line16, 0)
12075: stepName = "profile14.Relations2d.AddKeypoint"
12076: profile14.Relations2d.AddKeypoint(line16, 1, line17, 0)
12077: stepName = "profile14.Relations2d.AddKeypoint"
12078: profile14.Relations2d.AddKeypoint(line17, 1, line18, 0)
12079: stepName = "profile14.Relations2d.AddKeypoint"
12080: profile14.Relations2d.AddKeypoint(line18, 1, line15, 0)
12081: stepName = "profile14.Relations2d.AddFix"
12082: profile14.Relations2d.AddFix(line15)
12083: stepName = "profile14.Relations2d.AddFix"
12084: profile14.Relations2d.AddFix(line17)
12085: stepName = "profile14.Dimensions.Constraint"
12086: profile14.Dimensions.Constraint = False
12087: stepName = "profile14.Dimensions.AddLength"
12088: dimension19 = profile14.Dimensions.AddLength(line15)
12089: stepName = "profile14.Dimensions.AddLength"
12090: dimension20 = profile14.Dimensions.AddLength(line16)
12091: stepName = "profile14.End"
12092: validation21 = profile14.[End](12)
12093: If CInt(validation21) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation21))
12094: stepName = "profile14.Visible"
12095: profile14.Visible = False
12096: stepName = "helpers.FaceAt"
12097: face23 = FaceAt(model, 0.0, 0.01, 0.015, 0, 1, 0)
12098: stepName = "helpers.FromToFace"
12099: feature22 = FromToFace(model, "ExtrudedProtrusions", profile14, plane12, face23, PlaneSide(plane12, 1, 1))
            Case "X11b"
12101: stepName = "helpers.BasePlane"
12102: plane1 = BasePlane(doc, "XY")
12103: stepName = "doc.ProfileSets.Add"
12104: ps2 = doc.ProfileSets.Add()
12105: stepName = "ps2.Profiles.Add"
12106: profile3 = ps2.Profiles.Add(plane1)
12107: stepName = "profile3.Lines2d.AddBy2Points"
12108: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.0, 0.0, 0), Coordinate(profile3, -0.01, 0.0, 0.0, 1), Coordinate(profile3, 0.01, 0.0, 0.0, 0), Coordinate(profile3, 0.01, 0.0, 0.0, 1))
12109: stepName = "profile3.Dimensions.Constraint"
12110: profile3.Dimensions.Constraint = False
12111: stepName = "profile3.Dimensions.AddLength"
12112: dimension5 = profile3.Dimensions.AddLength(line4)
12113: stepName = "profile3.Arcs2d.AddByCenterStartEnd"
12114: arc6 = profile3.Arcs2d.AddByCenterStartEnd(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.01, 0.0, 0.0, 0), Coordinate(profile3, 0.01, 0.0, 0.0, 1), Coordinate(profile3, -0.01, 0.0, 0.0, 0), Coordinate(profile3, -0.01, 0.0, 0.0, 1))
12115: stepName = "profile3.Dimensions.Constraint"
12116: profile3.Dimensions.Constraint = False
12117: stepName = "profile3.Dimensions.AddCircularDiameter"
12118: dimension7 = profile3.Dimensions.AddCircularDiameter(arc6)
12119: stepName = "profile3.Relations2d.AddKeypoint"
12120: profile3.Relations2d.AddKeypoint(line4, 1, arc6, 1)
12121: stepName = "profile3.Relations2d.AddFix"
12122: profile3.Relations2d.AddFix(line4)
12123: stepName = "profile3.End"
12124: validation8 = profile3.[End](12)
12125: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
12126: stepName = "profile3.Visible"
12127: profile3.Visible = False
12128: stepName = "helpers.BodyVolume"
12129: volume9 = BodyVolume(doc)
12130: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
12131: array262 = TypedArray("Profile", New Object() {profile3})
12132: model = doc.Models.AddFiniteExtrudedProtrusion(1, array262, PlaneSide(plane1, 2, 2), 0.03)
12133: stepName = "helpers.CheckFeature"
12134: CheckFeature(doc, model, volume9, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
12135: stepName = "model.ExtrudedProtrusions.Item"
12136: feature10 = model.ExtrudedProtrusions.Item(1)
12137: stepName = "helpers.BasePlane"
12138: plane11 = BasePlane(doc, "XZ")
12139: stepName = "doc.RefPlanes.AddParallelByDistance"
12140: plane12 = doc.RefPlanes.AddParallelByDistance(plane11, 0.03, PlaneSide(plane11, 1, 2))
12141: stepName = "doc.ProfileSets.Add"
12142: ps13 = doc.ProfileSets.Add()
12143: stepName = "ps13.Profiles.Add"
12144: profile14 = ps13.Profiles.Add(plane12)
12145: stepName = "profile14.Lines2d.AddBy2Points"
12146: line15 = profile14.Lines2d.AddBy2Points(Coordinate(profile14, -0.003, 0.03, 0.012, 0), Coordinate(profile14, -0.003, 0.03, 0.012, 1), Coordinate(profile14, 0.003, 0.03, 0.012, 0), Coordinate(profile14, 0.003, 0.03, 0.012, 1))
12147: stepName = "profile14.Lines2d.AddBy2Points"
12148: line16 = profile14.Lines2d.AddBy2Points(Coordinate(profile14, 0.003, 0.03, 0.012, 0), Coordinate(profile14, 0.003, 0.03, 0.012, 1), Coordinate(profile14, 0.003, 0.03, 0.018, 0), Coordinate(profile14, 0.003, 0.03, 0.018, 1))
12149: stepName = "profile14.Lines2d.AddBy2Points"
12150: line17 = profile14.Lines2d.AddBy2Points(Coordinate(profile14, 0.003, 0.03, 0.018, 0), Coordinate(profile14, 0.003, 0.03, 0.018, 1), Coordinate(profile14, -0.003, 0.03, 0.018, 0), Coordinate(profile14, -0.003, 0.03, 0.018, 1))
12151: stepName = "profile14.Lines2d.AddBy2Points"
12152: line18 = profile14.Lines2d.AddBy2Points(Coordinate(profile14, -0.003, 0.03, 0.018, 0), Coordinate(profile14, -0.003, 0.03, 0.018, 1), Coordinate(profile14, -0.003, 0.03, 0.012, 0), Coordinate(profile14, -0.003, 0.03, 0.012, 1))
12153: stepName = "profile14.Relations2d.AddKeypoint"
12154: profile14.Relations2d.AddKeypoint(line15, 1, line16, 0)
12155: stepName = "profile14.Relations2d.AddKeypoint"
12156: profile14.Relations2d.AddKeypoint(line16, 1, line17, 0)
12157: stepName = "profile14.Relations2d.AddKeypoint"
12158: profile14.Relations2d.AddKeypoint(line17, 1, line18, 0)
12159: stepName = "profile14.Relations2d.AddKeypoint"
12160: profile14.Relations2d.AddKeypoint(line18, 1, line15, 0)
12161: stepName = "profile14.Relations2d.AddFix"
12162: profile14.Relations2d.AddFix(line15)
12163: stepName = "profile14.Relations2d.AddFix"
12164: profile14.Relations2d.AddFix(line17)
12165: stepName = "profile14.Dimensions.Constraint"
12166: profile14.Dimensions.Constraint = False
12167: stepName = "profile14.Dimensions.AddLength"
12168: dimension19 = profile14.Dimensions.AddLength(line15)
12169: stepName = "profile14.Dimensions.AddLength"
12170: dimension20 = profile14.Dimensions.AddLength(line16)
12171: stepName = "profile14.End"
12172: validation21 = profile14.[End](12)
12173: If CInt(validation21) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation21))
12174: stepName = "profile14.Visible"
12175: profile14.Visible = False
12176: stepName = "helpers.FaceAt"
12177: face23 = FaceAt(model, 0.0, 0.0, 0.015, 0, -1, 0)
12178: stepName = "helpers.FromToFace"
12179: feature22 = FromToFace(model, "ExtrudedProtrusions", profile14, plane12, face23, PlaneSide(plane12, 1, 1))
            Case "X12a"
12181: stepName = "helpers.BasePlane"
12182: plane1 = BasePlane(doc, "XY")
12183: stepName = "doc.ProfileSets.Add"
12184: ps2 = doc.ProfileSets.Add()
12185: stepName = "ps2.Profiles.Add"
12186: profile3 = ps2.Profiles.Add(plane1)
12187: stepName = "profile3.Lines2d.AddBy2Points"
12188: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.03, -0.02, 0.0, 0), Coordinate(profile3, -0.03, -0.02, 0.0, 1), Coordinate(profile3, 0.03, -0.02, 0.0, 0), Coordinate(profile3, 0.03, -0.02, 0.0, 1))
12189: stepName = "profile3.Lines2d.AddBy2Points"
12190: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, -0.02, 0.0, 0), Coordinate(profile3, 0.03, -0.02, 0.0, 1), Coordinate(profile3, 0.03, 0.02, 0.0, 0), Coordinate(profile3, 0.03, 0.02, 0.0, 1))
12191: stepName = "profile3.Lines2d.AddBy2Points"
12192: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.02, 0.0, 0), Coordinate(profile3, 0.03, 0.02, 0.0, 1), Coordinate(profile3, -0.03, 0.02, 0.0, 0), Coordinate(profile3, -0.03, 0.02, 0.0, 1))
12193: stepName = "profile3.Lines2d.AddBy2Points"
12194: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.03, 0.02, 0.0, 0), Coordinate(profile3, -0.03, 0.02, 0.0, 1), Coordinate(profile3, -0.03, -0.02, 0.0, 0), Coordinate(profile3, -0.03, -0.02, 0.0, 1))
12195: stepName = "profile3.Relations2d.AddKeypoint"
12196: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
12197: stepName = "profile3.Relations2d.AddKeypoint"
12198: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
12199: stepName = "profile3.Relations2d.AddKeypoint"
12200: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
12201: stepName = "profile3.Relations2d.AddKeypoint"
12202: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
12203: stepName = "profile3.Relations2d.AddFix"
12204: profile3.Relations2d.AddFix(line4)
12205: stepName = "profile3.Relations2d.AddFix"
12206: profile3.Relations2d.AddFix(line6)
12207: stepName = "profile3.Dimensions.Constraint"
12208: profile3.Dimensions.Constraint = False
12209: stepName = "profile3.Dimensions.AddLength"
12210: dimension8 = profile3.Dimensions.AddLength(line4)
12211: stepName = "profile3.Dimensions.AddLength"
12212: dimension9 = profile3.Dimensions.AddLength(line5)
12213: stepName = "profile3.End"
12214: validation10 = profile3.[End](12)
12215: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
12216: stepName = "profile3.Visible"
12217: profile3.Visible = False
12218: stepName = "helpers.BodyVolume"
12219: volume11 = BodyVolume(doc)
12220: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
12221: array263 = TypedArray("Profile", New Object() {profile3})
12222: model = doc.Models.AddFiniteExtrudedProtrusion(1, array263, PlaneSide(plane1, 2, 2), 0.005)
12223: stepName = "helpers.CheckFeature"
12224: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
12225: stepName = "model.ExtrudedProtrusions.Item"
12226: feature12 = model.ExtrudedProtrusions.Item(1)
12227: stepName = "helpers.FaceAt"
12228: face13 = FaceAt(model, 0.0, 0.0, 0.005, 0, 0, 1)
12229: stepName = "doc.RefPlanes.AddParallelByDistance"
12230: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
12231: stepName = "doc.ProfileSets.Add"
12232: ps15 = doc.ProfileSets.Add()
12233: stepName = "ps15.Profiles.Add"
12234: profile16 = ps15.Profiles.Add(plane14)
12235: stepName = "profile16.Holes2d.Add"
12236: point17 = profile16.Holes2d.Add(Coordinate(profile16, 0.0, 0.0, 0.005, 0), Coordinate(profile16, 0.0, 0.0, 0.005, 1))
12237: stepName = "profile16.End"
12238: validation18 = profile16.[End](1)
12239: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
12240: stepName = "profile16.Visible"
12241: profile16.Visible = False
12242: stepName = "doc.HoleDataCollection.Add"
12243: holedata19 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.004, 0.0, 0.0, 0.0, 0.0, 0)
12244: stepName = "helpers.BodyVolume"
12245: volume21 = BodyVolume(doc)
12246: stepName = "model.Holes.AddThroughAll"
12247: hole20 = model.Holes.AddThroughAll(profile16, 1, holedata19)
12248: stepName = "helpers.CheckFeature"
12249: CheckFeature(doc, hole20, volume21, "change", "model.Holes.AddThroughAll", False)
12250: stepName = "helpers.BasePlane"
12251: plane22 = BasePlane(doc, "XY")
12252: stepName = "helpers.BodyVolume"
12253: volume24 = BodyVolume(doc)
12254: stepName = "model.Patterns.AddByRectangular"
12255: array264 = TypedArray("Hole", New Object() {hole20})
12256: pattern23 = model.Patterns.AddByRectangular(1, array264, plane22, 3, 2, 0.01, 0.01, 0, ApiConstant("PatternOffsetTypeConstants", "sePatternFixedOffset"), 0)
12257: stepName = "helpers.CheckFeature"
12258: CheckFeature(doc, pattern23, volume24, "change", "model.Patterns.AddByRectangular", False)
            Case "X12b"
12260: stepName = "helpers.BasePlane"
12261: plane1 = BasePlane(doc, "XY")
12262: stepName = "doc.ProfileSets.Add"
12263: ps2 = doc.ProfileSets.Add()
12264: stepName = "ps2.Profiles.Add"
12265: profile3 = ps2.Profiles.Add(plane1)
12266: stepName = "profile3.Lines2d.AddBy2Points"
12267: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.03, -0.02, 0.0, 0), Coordinate(profile3, -0.03, -0.02, 0.0, 1), Coordinate(profile3, 0.03, -0.02, 0.0, 0), Coordinate(profile3, 0.03, -0.02, 0.0, 1))
12268: stepName = "profile3.Lines2d.AddBy2Points"
12269: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, -0.02, 0.0, 0), Coordinate(profile3, 0.03, -0.02, 0.0, 1), Coordinate(profile3, 0.03, 0.02, 0.0, 0), Coordinate(profile3, 0.03, 0.02, 0.0, 1))
12270: stepName = "profile3.Lines2d.AddBy2Points"
12271: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.02, 0.0, 0), Coordinate(profile3, 0.03, 0.02, 0.0, 1), Coordinate(profile3, -0.03, 0.02, 0.0, 0), Coordinate(profile3, -0.03, 0.02, 0.0, 1))
12272: stepName = "profile3.Lines2d.AddBy2Points"
12273: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.03, 0.02, 0.0, 0), Coordinate(profile3, -0.03, 0.02, 0.0, 1), Coordinate(profile3, -0.03, -0.02, 0.0, 0), Coordinate(profile3, -0.03, -0.02, 0.0, 1))
12274: stepName = "profile3.Relations2d.AddKeypoint"
12275: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
12276: stepName = "profile3.Relations2d.AddKeypoint"
12277: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
12278: stepName = "profile3.Relations2d.AddKeypoint"
12279: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
12280: stepName = "profile3.Relations2d.AddKeypoint"
12281: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
12282: stepName = "profile3.Relations2d.AddFix"
12283: profile3.Relations2d.AddFix(line4)
12284: stepName = "profile3.Relations2d.AddFix"
12285: profile3.Relations2d.AddFix(line6)
12286: stepName = "profile3.Dimensions.Constraint"
12287: profile3.Dimensions.Constraint = False
12288: stepName = "profile3.Dimensions.AddLength"
12289: dimension8 = profile3.Dimensions.AddLength(line4)
12290: stepName = "profile3.Dimensions.AddLength"
12291: dimension9 = profile3.Dimensions.AddLength(line5)
12292: stepName = "profile3.End"
12293: validation10 = profile3.[End](12)
12294: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
12295: stepName = "profile3.Visible"
12296: profile3.Visible = False
12297: stepName = "helpers.BodyVolume"
12298: volume11 = BodyVolume(doc)
12299: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
12300: array265 = TypedArray("Profile", New Object() {profile3})
12301: model = doc.Models.AddFiniteExtrudedProtrusion(1, array265, PlaneSide(plane1, 2, 2), 0.005)
12302: stepName = "helpers.CheckFeature"
12303: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
12304: stepName = "model.ExtrudedProtrusions.Item"
12305: feature12 = model.ExtrudedProtrusions.Item(1)
12306: stepName = "helpers.FaceAt"
12307: face13 = FaceAt(model, 0.0, 0.0, 0.005, 0, 0, 1)
12308: stepName = "doc.RefPlanes.AddParallelByDistance"
12309: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
12310: stepName = "doc.ProfileSets.Add"
12311: ps15 = doc.ProfileSets.Add()
12312: stepName = "ps15.Profiles.Add"
12313: profile16 = ps15.Profiles.Add(plane14)
12314: stepName = "profile16.Holes2d.Add"
12315: point17 = profile16.Holes2d.Add(Coordinate(profile16, 0.0, 0.0, 0.005, 0), Coordinate(profile16, 0.0, 0.0, 0.005, 1))
12316: stepName = "profile16.End"
12317: validation18 = profile16.[End](1)
12318: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
12319: stepName = "profile16.Visible"
12320: profile16.Visible = False
12321: stepName = "doc.HoleDataCollection.Add"
12322: holedata19 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.004, 0.0, 0.0, 0.0, 0.0, 0)
12323: stepName = "helpers.BodyVolume"
12324: volume21 = BodyVolume(doc)
12325: stepName = "model.Holes.AddThroughAll"
12326: hole20 = model.Holes.AddThroughAll(profile16, 1, holedata19)
12327: stepName = "helpers.CheckFeature"
12328: CheckFeature(doc, hole20, volume21, "change", "model.Holes.AddThroughAll", False)
12329: stepName = "helpers.BasePlane"
12330: plane22 = BasePlane(doc, "XY")
12331: stepName = "helpers.BodyVolume"
12332: volume24 = BodyVolume(doc)
12333: stepName = "model.Patterns.AddByRectangular"
12334: array266 = TypedArray("Hole", New Object() {hole20})
12335: pattern23 = model.Patterns.AddByRectangular(1, array266, plane22, 3, 2, 0.01, 0.01, 0, ApiConstant("PatternOffsetTypeConstants", "sePatternFixedOffset"), 5)
12336: stepName = "helpers.CheckFeature"
12337: CheckFeature(doc, pattern23, volume24, "change", "model.Patterns.AddByRectangular", False)
12338: stepName = "helpers.CheckHolePattern"
12339: CheckHolePattern(model, 0.004, -0.02, 0.0, 0.0, 0.01)
            Case "X12c"
12341: stepName = "helpers.BasePlane"
12342: plane1 = BasePlane(doc, "XY")
12343: stepName = "doc.ProfileSets.Add"
12344: ps2 = doc.ProfileSets.Add()
12345: stepName = "ps2.Profiles.Add"
12346: profile3 = ps2.Profiles.Add(plane1)
12347: stepName = "profile3.Lines2d.AddBy2Points"
12348: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.03, -0.02, 0.0, 0), Coordinate(profile3, -0.03, -0.02, 0.0, 1), Coordinate(profile3, 0.03, -0.02, 0.0, 0), Coordinate(profile3, 0.03, -0.02, 0.0, 1))
12349: stepName = "profile3.Lines2d.AddBy2Points"
12350: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, -0.02, 0.0, 0), Coordinate(profile3, 0.03, -0.02, 0.0, 1), Coordinate(profile3, 0.03, 0.02, 0.0, 0), Coordinate(profile3, 0.03, 0.02, 0.0, 1))
12351: stepName = "profile3.Lines2d.AddBy2Points"
12352: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.02, 0.0, 0), Coordinate(profile3, 0.03, 0.02, 0.0, 1), Coordinate(profile3, -0.03, 0.02, 0.0, 0), Coordinate(profile3, -0.03, 0.02, 0.0, 1))
12353: stepName = "profile3.Lines2d.AddBy2Points"
12354: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.03, 0.02, 0.0, 0), Coordinate(profile3, -0.03, 0.02, 0.0, 1), Coordinate(profile3, -0.03, -0.02, 0.0, 0), Coordinate(profile3, -0.03, -0.02, 0.0, 1))
12355: stepName = "profile3.Relations2d.AddKeypoint"
12356: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
12357: stepName = "profile3.Relations2d.AddKeypoint"
12358: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
12359: stepName = "profile3.Relations2d.AddKeypoint"
12360: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
12361: stepName = "profile3.Relations2d.AddKeypoint"
12362: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
12363: stepName = "profile3.Relations2d.AddFix"
12364: profile3.Relations2d.AddFix(line4)
12365: stepName = "profile3.Relations2d.AddFix"
12366: profile3.Relations2d.AddFix(line6)
12367: stepName = "profile3.Dimensions.Constraint"
12368: profile3.Dimensions.Constraint = False
12369: stepName = "profile3.Dimensions.AddLength"
12370: dimension8 = profile3.Dimensions.AddLength(line4)
12371: stepName = "profile3.Dimensions.AddLength"
12372: dimension9 = profile3.Dimensions.AddLength(line5)
12373: stepName = "profile3.End"
12374: validation10 = profile3.[End](12)
12375: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
12376: stepName = "profile3.Visible"
12377: profile3.Visible = False
12378: stepName = "helpers.BodyVolume"
12379: volume11 = BodyVolume(doc)
12380: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
12381: array267 = TypedArray("Profile", New Object() {profile3})
12382: model = doc.Models.AddFiniteExtrudedProtrusion(1, array267, PlaneSide(plane1, 2, 2), 0.005)
12383: stepName = "helpers.CheckFeature"
12384: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
12385: stepName = "model.ExtrudedProtrusions.Item"
12386: feature12 = model.ExtrudedProtrusions.Item(1)
12387: stepName = "helpers.FaceAt"
12388: face13 = FaceAt(model, 0.0, 0.0, 0.005, 0, 0, 1)
12389: stepName = "doc.RefPlanes.AddParallelByDistance"
12390: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
12391: stepName = "doc.ProfileSets.Add"
12392: ps15 = doc.ProfileSets.Add()
12393: stepName = "ps15.Profiles.Add"
12394: profile16 = ps15.Profiles.Add(plane14)
12395: stepName = "profile16.Holes2d.Add"
12396: point17 = profile16.Holes2d.Add(Coordinate(profile16, 0.0, 0.0, 0.005, 0), Coordinate(profile16, 0.0, 0.0, 0.005, 1))
12397: stepName = "profile16.End"
12398: validation18 = profile16.[End](1)
12399: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
12400: stepName = "profile16.Visible"
12401: profile16.Visible = False
12402: stepName = "doc.HoleDataCollection.Add"
12403: holedata19 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.004, 0.0, 0.0, 0.0, 0.0, 0)
12404: stepName = "helpers.BodyVolume"
12405: volume21 = BodyVolume(doc)
12406: stepName = "model.Holes.AddThroughAll"
12407: hole20 = model.Holes.AddThroughAll(profile16, 1, holedata19)
12408: stepName = "helpers.CheckFeature"
12409: CheckFeature(doc, hole20, volume21, "change", "model.Holes.AddThroughAll", False)
12410: stepName = "helpers.BasePlane"
12411: plane22 = BasePlane(doc, "XY")
12412: stepName = "helpers.BodyVolume"
12413: volume24 = BodyVolume(doc)
12414: stepName = "model.Patterns.AddByRectangular"
12415: array268 = TypedArray("Hole", New Object() {hole20})
12416: pattern23 = model.Patterns.AddByRectangular(1, array268, plane22, 3, 2, 0.01, 0.01, 0, ApiConstant("PatternOffsetTypeConstants", "sePatternFixedOffset"), 2)
12417: stepName = "helpers.CheckFeature"
12418: CheckFeature(doc, pattern23, volume24, "change", "model.Patterns.AddByRectangular", False)
12419: stepName = "helpers.CheckHolePattern"
12420: CheckHolePattern(model, 0.004, 0.0, 0.02, -0.01, 0.0)
            Case "X13a"
12422: stepName = "helpers.BasePlane"
12423: plane1 = BasePlane(doc, "XZ")
12424: stepName = "doc.ProfileSets.Add"
12425: ps2 = doc.ProfileSets.Add()
12426: stepName = "ps2.Profiles.Add"
12427: profile3 = ps2.Profiles.Add(plane1)
12428: stepName = "profile3.Lines2d.AddBy2Points"
12429: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1))
12430: stepName = "profile3.Lines2d.AddBy2Points"
12431: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.04, 0), Coordinate(profile3, 0.03, 0.0, 0.04, 1))
12432: stepName = "profile3.Lines2d.AddBy2Points"
12433: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.0, 0.04, 0), Coordinate(profile3, 0.03, 0.0, 0.04, 1), Coordinate(profile3, 0.02, 0.0, 0.04, 0), Coordinate(profile3, 0.02, 0.0, 0.04, 1))
12434: stepName = "profile3.Lines2d.AddBy2Points"
12435: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.0, 0.04, 0), Coordinate(profile3, 0.02, 0.0, 0.04, 1), Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1))
12436: stepName = "profile3.Relations2d.AddKeypoint"
12437: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
12438: stepName = "profile3.Relations2d.AddKeypoint"
12439: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
12440: stepName = "profile3.Relations2d.AddKeypoint"
12441: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
12442: stepName = "profile3.Relations2d.AddKeypoint"
12443: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
12444: stepName = "profile3.Relations2d.AddFix"
12445: profile3.Relations2d.AddFix(line4)
12446: stepName = "profile3.Relations2d.AddFix"
12447: profile3.Relations2d.AddFix(line6)
12448: stepName = "profile3.Dimensions.Constraint"
12449: profile3.Dimensions.Constraint = False
12450: stepName = "profile3.Dimensions.AddLength"
12451: dimension8 = profile3.Dimensions.AddLength(line4)
12452: stepName = "profile3.Dimensions.AddLength"
12453: dimension9 = profile3.Dimensions.AddLength(line5)
12454: stepName = "profile3.End"
12455: validation10 = profile3.[End](12)
12456: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
12457: stepName = "profile3.Visible"
12458: profile3.Visible = False
12459: stepName = "profile3.Lines2d.AddBy2Points"
12460: axisline11 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.1, 0), Coordinate(profile3, 0.0, 0.0, 0.1, 1))
12461: stepName = "profile3.SetAxisOfRevolution"
12462: axis12 = profile3.SetAxisOfRevolution(axisline11)
12463: stepName = "helpers.BodyVolume"
12464: volume13 = BodyVolume(doc)
12465: stepName = "doc.Models.AddFiniteRevolvedProtrusion"
12466: array269 = TypedArray("Profile", New Object() {profile3})
12467: model = doc.Models.AddFiniteRevolvedProtrusion(1, array269, axis12, 2, 4.71238898038469)
12468: stepName = "helpers.CheckFeature"
12469: CheckFeature(doc, model, volume13, "add", "doc.Models.AddFiniteRevolvedProtrusion", True)
12470: stepName = "model.RevolvedProtrusions.Item"
12471: feature14 = model.RevolvedProtrusions.Item(1)
            Case "X13b"
12473: stepName = "helpers.BasePlane"
12474: plane1 = BasePlane(doc, "XZ")
12475: stepName = "doc.ProfileSets.Add"
12476: ps2 = doc.ProfileSets.Add()
12477: stepName = "ps2.Profiles.Add"
12478: profile3 = ps2.Profiles.Add(plane1)
12479: stepName = "profile3.Lines2d.AddBy2Points"
12480: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1))
12481: stepName = "profile3.Lines2d.AddBy2Points"
12482: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.04, 0), Coordinate(profile3, 0.03, 0.0, 0.04, 1))
12483: stepName = "profile3.Lines2d.AddBy2Points"
12484: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.0, 0.04, 0), Coordinate(profile3, 0.03, 0.0, 0.04, 1), Coordinate(profile3, 0.02, 0.0, 0.04, 0), Coordinate(profile3, 0.02, 0.0, 0.04, 1))
12485: stepName = "profile3.Lines2d.AddBy2Points"
12486: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.0, 0.04, 0), Coordinate(profile3, 0.02, 0.0, 0.04, 1), Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1))
12487: stepName = "profile3.Relations2d.AddKeypoint"
12488: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
12489: stepName = "profile3.Relations2d.AddKeypoint"
12490: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
12491: stepName = "profile3.Relations2d.AddKeypoint"
12492: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
12493: stepName = "profile3.Relations2d.AddKeypoint"
12494: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
12495: stepName = "profile3.Relations2d.AddFix"
12496: profile3.Relations2d.AddFix(line4)
12497: stepName = "profile3.Relations2d.AddFix"
12498: profile3.Relations2d.AddFix(line6)
12499: stepName = "profile3.Dimensions.Constraint"
12500: profile3.Dimensions.Constraint = False
12501: stepName = "profile3.Dimensions.AddLength"
12502: dimension8 = profile3.Dimensions.AddLength(line4)
12503: stepName = "profile3.Dimensions.AddLength"
12504: dimension9 = profile3.Dimensions.AddLength(line5)
12505: stepName = "profile3.End"
12506: validation10 = profile3.[End](12)
12507: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
12508: stepName = "profile3.Visible"
12509: profile3.Visible = False
12510: stepName = "profile3.Lines2d.AddBy2Points"
12511: axisline11 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.1, 0), Coordinate(profile3, 0.0, 0.0, 0.1, 1))
12512: stepName = "profile3.SetAxisOfRevolution"
12513: axis12 = profile3.SetAxisOfRevolution(axisline11)
12514: stepName = "helpers.BodyVolume"
12515: volume13 = BodyVolume(doc)
12516: stepName = "doc.Models.AddFiniteRevolvedProtrusion"
12517: array270 = TypedArray("Profile", New Object() {profile3})
12518: model = doc.Models.AddFiniteRevolvedProtrusion(1, array270, axis12, 1, 4.71238898038469)
12519: stepName = "helpers.CheckFeature"
12520: CheckFeature(doc, model, volume13, "add", "doc.Models.AddFiniteRevolvedProtrusion", True)
12521: stepName = "model.RevolvedProtrusions.Item"
12522: feature14 = model.RevolvedProtrusions.Item(1)
            Case "X14a"
12524: stepName = "helpers.BasePlane"
12525: plane1 = BasePlane(doc, "XY")
12526: stepName = "doc.ProfileSets.Add"
12527: ps2 = doc.ProfileSets.Add()
12528: stepName = "ps2.Profiles.Add"
12529: profile3 = ps2.Profiles.Add(plane1)
12530: stepName = "profile3.Lines2d.AddBy2Points"
12531: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
12532: stepName = "profile3.Lines2d.AddBy2Points"
12533: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
12534: stepName = "profile3.Lines2d.AddBy2Points"
12535: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
12536: stepName = "profile3.Lines2d.AddBy2Points"
12537: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
12538: stepName = "profile3.Relations2d.AddKeypoint"
12539: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
12540: stepName = "profile3.Relations2d.AddKeypoint"
12541: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
12542: stepName = "profile3.Relations2d.AddKeypoint"
12543: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
12544: stepName = "profile3.Relations2d.AddKeypoint"
12545: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
12546: stepName = "profile3.Relations2d.AddFix"
12547: profile3.Relations2d.AddFix(line4)
12548: stepName = "profile3.Relations2d.AddFix"
12549: profile3.Relations2d.AddFix(line6)
12550: stepName = "profile3.Dimensions.Constraint"
12551: profile3.Dimensions.Constraint = False
12552: stepName = "profile3.Dimensions.AddLength"
12553: dimension8 = profile3.Dimensions.AddLength(line4)
12554: stepName = "profile3.Dimensions.AddLength"
12555: dimension9 = profile3.Dimensions.AddLength(line5)
12556: stepName = "profile3.End"
12557: validation10 = profile3.[End](12)
12558: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
12559: stepName = "profile3.Visible"
12560: profile3.Visible = False
12561: stepName = "helpers.BodyVolume"
12562: volume11 = BodyVolume(doc)
12563: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
12564: array271 = TypedArray("Profile", New Object() {profile3})
12565: model = doc.Models.AddFiniteExtrudedProtrusion(1, array271, PlaneSide(plane1, 2, 2), 0.01)
12566: stepName = "helpers.CheckFeature"
12567: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
12568: stepName = "model.ExtrudedProtrusions.Item"
12569: feature12 = model.ExtrudedProtrusions.Item(1)
12570: stepName = "helpers.FaceAt"
12571: face13 = FaceAt(model, 0.0, 0.015, 0.005, 0, 1, 0)
12572: stepName = "doc.RefPlanes.AddParallelByDistance"
12573: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
12574: stepName = "doc.ProfileSets.Add"
12575: ps15 = doc.ProfileSets.Add()
12576: stepName = "ps15.Profiles.Add"
12577: profile16 = ps15.Profiles.Add(plane14)
12578: stepName = "profile16.Lines2d.AddBy2Points"
12579: line17 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, -0.0025, 0.015, 0.0025, 0), Coordinate(profile16, -0.0025, 0.015, 0.0025, 1), Coordinate(profile16, 0.0025, 0.015, 0.0025, 0), Coordinate(profile16, 0.0025, 0.015, 0.0025, 1))
12580: stepName = "profile16.Lines2d.AddBy2Points"
12581: line18 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, 0.0025, 0.015, 0.0025, 0), Coordinate(profile16, 0.0025, 0.015, 0.0025, 1), Coordinate(profile16, 0.0025, 0.015, 0.0075, 0), Coordinate(profile16, 0.0025, 0.015, 0.0075, 1))
12582: stepName = "profile16.Lines2d.AddBy2Points"
12583: line19 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, 0.0025, 0.015, 0.0075, 0), Coordinate(profile16, 0.0025, 0.015, 0.0075, 1), Coordinate(profile16, -0.0025, 0.015, 0.0075, 0), Coordinate(profile16, -0.0025, 0.015, 0.0075, 1))
12584: stepName = "profile16.Lines2d.AddBy2Points"
12585: line20 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, -0.0025, 0.015, 0.0075, 0), Coordinate(profile16, -0.0025, 0.015, 0.0075, 1), Coordinate(profile16, -0.0025, 0.015, 0.0025, 0), Coordinate(profile16, -0.0025, 0.015, 0.0025, 1))
12586: stepName = "profile16.Relations2d.AddKeypoint"
12587: profile16.Relations2d.AddKeypoint(line17, 1, line18, 0)
12588: stepName = "profile16.Relations2d.AddKeypoint"
12589: profile16.Relations2d.AddKeypoint(line18, 1, line19, 0)
12590: stepName = "profile16.Relations2d.AddKeypoint"
12591: profile16.Relations2d.AddKeypoint(line19, 1, line20, 0)
12592: stepName = "profile16.Relations2d.AddKeypoint"
12593: profile16.Relations2d.AddKeypoint(line20, 1, line17, 0)
12594: stepName = "profile16.Relations2d.AddFix"
12595: profile16.Relations2d.AddFix(line17)
12596: stepName = "profile16.Relations2d.AddFix"
12597: profile16.Relations2d.AddFix(line19)
12598: stepName = "profile16.Dimensions.Constraint"
12599: profile16.Dimensions.Constraint = False
12600: stepName = "profile16.Dimensions.AddLength"
12601: dimension21 = profile16.Dimensions.AddLength(line17)
12602: stepName = "profile16.Dimensions.AddLength"
12603: dimension22 = profile16.Dimensions.AddLength(line18)
12604: stepName = "profile16.End"
12605: validation23 = profile16.[End](1)
12606: If CInt(validation23) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation23))
12607: stepName = "profile16.Visible"
12608: profile16.Visible = False
12609: stepName = "helpers.BodyVolume"
12610: volume25 = BodyVolume(doc)
12611: stepName = "model.ExtrudedProtrusions.AddFinite"
12612: feature24 = model.ExtrudedProtrusions.AddFinite(profile16, 1, PlaneSide(plane14, 1, 2), 0.005)
12613: stepName = "helpers.CheckFeature"
12614: CheckFeature(doc, feature24, volume25, "add", "model.ExtrudedProtrusions.AddFinite", False)
12615: stepName = "helpers.EdgeAt"
12616: edge26 = EdgeAt(model, -0.0025, 0.0175, 0.0025, 1)
12617: stepName = "helpers.EdgeAt"
12618: edge27 = EdgeAt(model, -0.0025, 0.0175, 0.0075, 1)
12619: stepName = "helpers.EdgeAt"
12620: edge28 = EdgeAt(model, 0.0025, 0.0175, 0.0025, 1)
12621: stepName = "helpers.EdgeAt"
12622: edge29 = EdgeAt(model, 0.0025, 0.0175, 0.0075, 1)
12623: stepName = "helpers.BodyVolume"
12624: volume31 = BodyVolume(doc)
12625: stepName = "model.Rounds.Add"
12626: array272 = TypedArray("Edge", New Object() {edge26, edge27, edge28, edge29})
12627: array273 = TypedArray("Double", New Object() {0.001, 0.001, 0.001, 0.001})
12628: round30 = model.Rounds.Add(4, array272, array273)
12629: stepName = "helpers.CheckFeature"
12630: CheckFeature(doc, round30, volume31, "change", "model.Rounds.Add", False)
12631: stepName = "helpers.BasePlane"
12632: plane32 = BasePlane(doc, "XZ")
12633: stepName = "helpers.BodyVolume"
12634: volume34 = BodyVolume(doc)
12635: stepName = "model.MirrorCopies.Add"
12636: array274 = TypedArray("Object", New Object() {feature24, round30})
12637: mirror33 = model.MirrorCopies.Add(plane32, 2, array274)
12638: stepName = "helpers.CheckFeature"
12639: CheckFeature(doc, mirror33, volume34, "change", "model.MirrorCopies.Add", False)
            Case "X14b"
12641: stepName = "helpers.BasePlane"
12642: plane1 = BasePlane(doc, "XY")
12643: stepName = "doc.ProfileSets.Add"
12644: ps2 = doc.ProfileSets.Add()
12645: stepName = "ps2.Profiles.Add"
12646: profile3 = ps2.Profiles.Add(plane1)
12647: stepName = "profile3.Lines2d.AddBy2Points"
12648: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
12649: stepName = "profile3.Lines2d.AddBy2Points"
12650: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
12651: stepName = "profile3.Lines2d.AddBy2Points"
12652: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
12653: stepName = "profile3.Lines2d.AddBy2Points"
12654: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
12655: stepName = "profile3.Relations2d.AddKeypoint"
12656: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
12657: stepName = "profile3.Relations2d.AddKeypoint"
12658: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
12659: stepName = "profile3.Relations2d.AddKeypoint"
12660: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
12661: stepName = "profile3.Relations2d.AddKeypoint"
12662: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
12663: stepName = "profile3.Relations2d.AddFix"
12664: profile3.Relations2d.AddFix(line4)
12665: stepName = "profile3.Relations2d.AddFix"
12666: profile3.Relations2d.AddFix(line6)
12667: stepName = "profile3.Dimensions.Constraint"
12668: profile3.Dimensions.Constraint = False
12669: stepName = "profile3.Dimensions.AddLength"
12670: dimension8 = profile3.Dimensions.AddLength(line4)
12671: stepName = "profile3.Dimensions.AddLength"
12672: dimension9 = profile3.Dimensions.AddLength(line5)
12673: stepName = "profile3.End"
12674: validation10 = profile3.[End](12)
12675: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
12676: stepName = "profile3.Visible"
12677: profile3.Visible = False
12678: stepName = "helpers.BodyVolume"
12679: volume11 = BodyVolume(doc)
12680: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
12681: array275 = TypedArray("Profile", New Object() {profile3})
12682: model = doc.Models.AddFiniteExtrudedProtrusion(1, array275, PlaneSide(plane1, 2, 2), 0.01)
12683: stepName = "helpers.CheckFeature"
12684: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
12685: stepName = "model.ExtrudedProtrusions.Item"
12686: feature12 = model.ExtrudedProtrusions.Item(1)
12687: stepName = "helpers.FaceAt"
12688: face13 = FaceAt(model, 0.0, 0.015, 0.005, 0, 1, 0)
12689: stepName = "doc.RefPlanes.AddParallelByDistance"
12690: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
12691: stepName = "doc.ProfileSets.Add"
12692: ps15 = doc.ProfileSets.Add()
12693: stepName = "ps15.Profiles.Add"
12694: profile16 = ps15.Profiles.Add(plane14)
12695: stepName = "profile16.Lines2d.AddBy2Points"
12696: line17 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, -0.0025, 0.015, 0.0025, 0), Coordinate(profile16, -0.0025, 0.015, 0.0025, 1), Coordinate(profile16, 0.0025, 0.015, 0.0025, 0), Coordinate(profile16, 0.0025, 0.015, 0.0025, 1))
12697: stepName = "profile16.Lines2d.AddBy2Points"
12698: line18 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, 0.0025, 0.015, 0.0025, 0), Coordinate(profile16, 0.0025, 0.015, 0.0025, 1), Coordinate(profile16, 0.0025, 0.015, 0.0075, 0), Coordinate(profile16, 0.0025, 0.015, 0.0075, 1))
12699: stepName = "profile16.Lines2d.AddBy2Points"
12700: line19 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, 0.0025, 0.015, 0.0075, 0), Coordinate(profile16, 0.0025, 0.015, 0.0075, 1), Coordinate(profile16, -0.0025, 0.015, 0.0075, 0), Coordinate(profile16, -0.0025, 0.015, 0.0075, 1))
12701: stepName = "profile16.Lines2d.AddBy2Points"
12702: line20 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, -0.0025, 0.015, 0.0075, 0), Coordinate(profile16, -0.0025, 0.015, 0.0075, 1), Coordinate(profile16, -0.0025, 0.015, 0.0025, 0), Coordinate(profile16, -0.0025, 0.015, 0.0025, 1))
12703: stepName = "profile16.Relations2d.AddKeypoint"
12704: profile16.Relations2d.AddKeypoint(line17, 1, line18, 0)
12705: stepName = "profile16.Relations2d.AddKeypoint"
12706: profile16.Relations2d.AddKeypoint(line18, 1, line19, 0)
12707: stepName = "profile16.Relations2d.AddKeypoint"
12708: profile16.Relations2d.AddKeypoint(line19, 1, line20, 0)
12709: stepName = "profile16.Relations2d.AddKeypoint"
12710: profile16.Relations2d.AddKeypoint(line20, 1, line17, 0)
12711: stepName = "profile16.Relations2d.AddFix"
12712: profile16.Relations2d.AddFix(line17)
12713: stepName = "profile16.Relations2d.AddFix"
12714: profile16.Relations2d.AddFix(line19)
12715: stepName = "profile16.Dimensions.Constraint"
12716: profile16.Dimensions.Constraint = False
12717: stepName = "profile16.Dimensions.AddLength"
12718: dimension21 = profile16.Dimensions.AddLength(line17)
12719: stepName = "profile16.Dimensions.AddLength"
12720: dimension22 = profile16.Dimensions.AddLength(line18)
12721: stepName = "profile16.End"
12722: validation23 = profile16.[End](1)
12723: If CInt(validation23) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation23))
12724: stepName = "profile16.Visible"
12725: profile16.Visible = False
12726: stepName = "helpers.BodyVolume"
12727: volume25 = BodyVolume(doc)
12728: stepName = "model.ExtrudedProtrusions.AddFinite"
12729: feature24 = model.ExtrudedProtrusions.AddFinite(profile16, 1, PlaneSide(plane14, 1, 2), 0.005)
12730: stepName = "helpers.CheckFeature"
12731: CheckFeature(doc, feature24, volume25, "add", "model.ExtrudedProtrusions.AddFinite", False)
12732: stepName = "helpers.EdgeAt"
12733: edge26 = EdgeAt(model, -0.0025, 0.0175, 0.0025, 1)
12734: stepName = "helpers.EdgeAt"
12735: edge27 = EdgeAt(model, -0.0025, 0.0175, 0.0075, 1)
12736: stepName = "helpers.EdgeAt"
12737: edge28 = EdgeAt(model, 0.0025, 0.0175, 0.0025, 1)
12738: stepName = "helpers.EdgeAt"
12739: edge29 = EdgeAt(model, 0.0025, 0.0175, 0.0075, 1)
12740: stepName = "helpers.BodyVolume"
12741: volume31 = BodyVolume(doc)
12742: stepName = "model.Rounds.Add"
12743: array276 = TypedArray("Edge", New Object() {edge26, edge27, edge28, edge29})
12744: array277 = TypedArray("Double", New Object() {0.001, 0.001, 0.001, 0.001})
12745: round30 = model.Rounds.Add(4, array276, array277)
12746: stepName = "helpers.CheckFeature"
12747: CheckFeature(doc, round30, volume31, "change", "model.Rounds.Add", False)
12748: stepName = "helpers.BasePlane"
12749: plane32 = BasePlane(doc, "XZ")
12750: stepName = "helpers.BodyVolume"
12751: volume34 = BodyVolume(doc)
12752: stepName = "model.MirrorCopies.Add"
12753: array278 = TypedArray("ExtrudedProtrusion", New Object() {feature24})
12754: mirror33 = model.MirrorCopies.Add(plane32, 1, array278)
12755: stepName = "helpers.CheckFeature"
12756: CheckFeature(doc, mirror33, volume34, "add", "model.MirrorCopies.Add", False)
            Case "X15a"
12758: stepName = "helpers.BasePlane"
12759: plane1 = BasePlane(doc, "XY")
12760: stepName = "doc.ProfileSets.Add"
12761: ps2 = doc.ProfileSets.Add()
12762: stepName = "ps2.Profiles.Add"
12763: profile3 = ps2.Profiles.Add(plane1)
12764: stepName = "profile3.Lines2d.AddBy2Points"
12765: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
12766: stepName = "profile3.Lines2d.AddBy2Points"
12767: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
12768: stepName = "profile3.Lines2d.AddBy2Points"
12769: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
12770: stepName = "profile3.Lines2d.AddBy2Points"
12771: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
12772: stepName = "profile3.Relations2d.AddKeypoint"
12773: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
12774: stepName = "profile3.Relations2d.AddKeypoint"
12775: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
12776: stepName = "profile3.Relations2d.AddKeypoint"
12777: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
12778: stepName = "profile3.Relations2d.AddKeypoint"
12779: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
12780: stepName = "profile3.Relations2d.AddFix"
12781: profile3.Relations2d.AddFix(line4)
12782: stepName = "profile3.Relations2d.AddFix"
12783: profile3.Relations2d.AddFix(line6)
12784: stepName = "profile3.Dimensions.Constraint"
12785: profile3.Dimensions.Constraint = False
12786: stepName = "profile3.Dimensions.AddLength"
12787: dimension8 = profile3.Dimensions.AddLength(line4)
12788: stepName = "profile3.Dimensions.AddLength"
12789: dimension9 = profile3.Dimensions.AddLength(line5)
12790: stepName = "profile3.End"
12791: validation10 = profile3.[End](12)
12792: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
12793: stepName = "profile3.Visible"
12794: profile3.Visible = False
12795: stepName = "helpers.BodyVolume"
12796: volume11 = BodyVolume(doc)
12797: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
12798: array279 = TypedArray("Profile", New Object() {profile3})
12799: model = doc.Models.AddFiniteExtrudedProtrusion(1, array279, PlaneSide(plane1, 2, 2), 0.01)
12800: stepName = "helpers.CheckFeature"
12801: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
12802: stepName = "model.ExtrudedProtrusions.Item"
12803: feature12 = model.ExtrudedProtrusions.Item(1)
12804: stepName = "helpers.EdgeAt"
12805: edge13 = EdgeAt(model, 0.01, 0.0, 0.01, 1)
12806: stepName = "helpers.BodyVolume"
12807: volume15 = BodyVolume(doc)
12808: stepName = "model.Chamfers.AddEqualSetback"
12809: array280 = TypedArray("Edge", New Object() {edge13})
12810: chamfer14 = model.Chamfers.AddEqualSetback(1, array280, 0.001)
12811: stepName = "helpers.CheckFeature"
12812: CheckFeature(doc, chamfer14, volume15, "change", "model.Chamfers.AddEqualSetback", False)
12813: stepName = "helpers.EdgeAt"
12814: edge16 = EdgeAt(model, 0.01, 0.015, 0.005, 2)
12815: stepName = "helpers.BodyVolume"
12816: volume18 = BodyVolume(doc)
12817: stepName = "model.Rounds.Add"
12818: array281 = TypedArray("Edge", New Object() {edge16})
12819: array282 = TypedArray("Double", New Object() {0.002})
12820: round17 = model.Rounds.Add(1, array281, array282)
12821: stepName = "helpers.CheckFeature"
12822: CheckFeature(doc, round17, volume18, "change", "model.Rounds.Add", False)
            Case "X15b"
12824: stepName = "helpers.BasePlane"
12825: plane1 = BasePlane(doc, "XY")
12826: stepName = "doc.ProfileSets.Add"
12827: ps2 = doc.ProfileSets.Add()
12828: stepName = "ps2.Profiles.Add"
12829: profile3 = ps2.Profiles.Add(plane1)
12830: stepName = "profile3.Lines2d.AddBy2Points"
12831: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
12832: stepName = "profile3.Lines2d.AddBy2Points"
12833: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
12834: stepName = "profile3.Lines2d.AddBy2Points"
12835: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
12836: stepName = "profile3.Lines2d.AddBy2Points"
12837: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
12838: stepName = "profile3.Relations2d.AddKeypoint"
12839: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
12840: stepName = "profile3.Relations2d.AddKeypoint"
12841: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
12842: stepName = "profile3.Relations2d.AddKeypoint"
12843: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
12844: stepName = "profile3.Relations2d.AddKeypoint"
12845: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
12846: stepName = "profile3.Relations2d.AddFix"
12847: profile3.Relations2d.AddFix(line4)
12848: stepName = "profile3.Relations2d.AddFix"
12849: profile3.Relations2d.AddFix(line6)
12850: stepName = "profile3.Dimensions.Constraint"
12851: profile3.Dimensions.Constraint = False
12852: stepName = "profile3.Dimensions.AddLength"
12853: dimension8 = profile3.Dimensions.AddLength(line4)
12854: stepName = "profile3.Dimensions.AddLength"
12855: dimension9 = profile3.Dimensions.AddLength(line5)
12856: stepName = "profile3.End"
12857: validation10 = profile3.[End](12)
12858: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
12859: stepName = "profile3.Visible"
12860: profile3.Visible = False
12861: stepName = "helpers.BodyVolume"
12862: volume11 = BodyVolume(doc)
12863: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
12864: array283 = TypedArray("Profile", New Object() {profile3})
12865: model = doc.Models.AddFiniteExtrudedProtrusion(1, array283, PlaneSide(plane1, 2, 2), 0.01)
12866: stepName = "helpers.CheckFeature"
12867: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
12868: stepName = "model.ExtrudedProtrusions.Item"
12869: feature12 = model.ExtrudedProtrusions.Item(1)
12870: stepName = "helpers.EdgeAt"
12871: edge13 = EdgeAt(model, 0.01, 0.015, 0.005, 2)
12872: stepName = "helpers.BodyVolume"
12873: volume15 = BodyVolume(doc)
12874: stepName = "model.Rounds.Add"
12875: array284 = TypedArray("Edge", New Object() {edge13})
12876: array285 = TypedArray("Double", New Object() {0.002})
12877: round14 = model.Rounds.Add(1, array284, array285)
12878: stepName = "helpers.CheckFeature"
12879: CheckFeature(doc, round14, volume15, "change", "model.Rounds.Add", False)
            Case "E01a"
12881: stepName = "helpers.BasePlane"
12882: plane1 = BasePlane(doc, "XY")
12883: stepName = "doc.RefPlanes.AddParallelByDistance"
12884: plane2 = doc.RefPlanes.AddParallelByDistance(plane1, 0.012, PlaneSide(plane1, 2, 2))
12885: stepName = "helpers.BasePlane"
12886: plane3 = BasePlane(doc, "XY")
12887: stepName = "doc.RefPlanes.AddParallelByDistance"
12888: plane4 = doc.RefPlanes.AddParallelByDistance(plane3, 0.003, PlaneSide(plane3, 2, 1))
12889: stepName = "helpers.BasePlane"
12890: plane5 = BasePlane(doc, "XY")
12891: stepName = "doc.ProfileSets.Add"
12892: ps6 = doc.ProfileSets.Add()
12893: stepName = "ps6.Profiles.Add"
12894: profile7 = ps6.Profiles.Add(plane5)
12895: stepName = "profile7.Lines2d.AddBy2Points"
12896: line8 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, -0.01, -0.015, 0.0, 0), Coordinate(profile7, -0.01, -0.015, 0.0, 1), Coordinate(profile7, 0.01, -0.015, 0.0, 0), Coordinate(profile7, 0.01, -0.015, 0.0, 1))
12897: stepName = "profile7.Lines2d.AddBy2Points"
12898: line9 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, 0.01, -0.015, 0.0, 0), Coordinate(profile7, 0.01, -0.015, 0.0, 1), Coordinate(profile7, 0.01, 0.015, 0.0, 0), Coordinate(profile7, 0.01, 0.015, 0.0, 1))
12899: stepName = "profile7.Lines2d.AddBy2Points"
12900: line10 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, 0.01, 0.015, 0.0, 0), Coordinate(profile7, 0.01, 0.015, 0.0, 1), Coordinate(profile7, -0.01, 0.015, 0.0, 0), Coordinate(profile7, -0.01, 0.015, 0.0, 1))
12901: stepName = "profile7.Lines2d.AddBy2Points"
12902: line11 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, -0.01, 0.015, 0.0, 0), Coordinate(profile7, -0.01, 0.015, 0.0, 1), Coordinate(profile7, -0.01, -0.015, 0.0, 0), Coordinate(profile7, -0.01, -0.015, 0.0, 1))
12903: stepName = "profile7.Relations2d.AddKeypoint"
12904: profile7.Relations2d.AddKeypoint(line8, 1, line9, 0)
12905: stepName = "profile7.Relations2d.AddKeypoint"
12906: profile7.Relations2d.AddKeypoint(line9, 1, line10, 0)
12907: stepName = "profile7.Relations2d.AddKeypoint"
12908: profile7.Relations2d.AddKeypoint(line10, 1, line11, 0)
12909: stepName = "profile7.Relations2d.AddKeypoint"
12910: profile7.Relations2d.AddKeypoint(line11, 1, line8, 0)
12911: stepName = "profile7.Relations2d.AddFix"
12912: profile7.Relations2d.AddFix(line8)
12913: stepName = "profile7.Relations2d.AddFix"
12914: profile7.Relations2d.AddFix(line10)
12915: stepName = "profile7.Dimensions.Constraint"
12916: profile7.Dimensions.Constraint = False
12917: stepName = "profile7.Dimensions.AddLength"
12918: dimension12 = profile7.Dimensions.AddLength(line8)
12919: stepName = "profile7.Dimensions.AddLength"
12920: dimension13 = profile7.Dimensions.AddLength(line9)
12921: stepName = "profile7.End"
12922: validation14 = profile7.[End](12)
12923: If CInt(validation14) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation14))
12924: stepName = "profile7.Visible"
12925: profile7.Visible = False
12926: stepName = "helpers.BodyVolume"
12927: volume15 = BodyVolume(doc)
12928: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
12929: array286 = TypedArray("Profile", New Object() {profile7})
12930: model = doc.Models.AddFiniteExtrudedProtrusion(1, array286, PlaneSide(plane5, 2, 2), 0.01)
12931: stepName = "helpers.CheckFeature"
12932: CheckFeature(doc, model, volume15, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
12933: stepName = "model.ExtrudedProtrusions.Item"
12934: feature16 = model.ExtrudedProtrusions.Item(1)
            Case "E01b"
12936: stepName = "helpers.BasePlane"
12937: plane1 = BasePlane(doc, "XY")
12938: stepName = "doc.RefPlanes.AddParallelByDistance"
12939: plane2 = doc.RefPlanes.AddParallelByDistance(plane1, 0.012, PlaneSide(plane1, 2, 2))
12940: stepName = "helpers.BasePlane"
12941: plane3 = BasePlane(doc, "XY")
12942: stepName = "doc.RefPlanes.AddParallelByDistance"
12943: plane4 = doc.RefPlanes.AddParallelByDistance(plane3, 0.003, PlaneSide(plane3, 2, 1))
12944: stepName = "helpers.BasePlane"
12945: plane5 = BasePlane(doc, "XY")
12946: stepName = "doc.ProfileSets.Add"
12947: ps6 = doc.ProfileSets.Add()
12948: stepName = "ps6.Profiles.Add"
12949: profile7 = ps6.Profiles.Add(plane5)
12950: stepName = "profile7.Lines2d.AddBy2Points"
12951: line8 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, -0.01, -0.015, 0.0, 0), Coordinate(profile7, -0.01, -0.015, 0.0, 1), Coordinate(profile7, 0.01, -0.015, 0.0, 0), Coordinate(profile7, 0.01, -0.015, 0.0, 1))
12952: stepName = "profile7.Lines2d.AddBy2Points"
12953: line9 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, 0.01, -0.015, 0.0, 0), Coordinate(profile7, 0.01, -0.015, 0.0, 1), Coordinate(profile7, 0.01, 0.015, 0.0, 0), Coordinate(profile7, 0.01, 0.015, 0.0, 1))
12954: stepName = "profile7.Lines2d.AddBy2Points"
12955: line10 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, 0.01, 0.015, 0.0, 0), Coordinate(profile7, 0.01, 0.015, 0.0, 1), Coordinate(profile7, -0.01, 0.015, 0.0, 0), Coordinate(profile7, -0.01, 0.015, 0.0, 1))
12956: stepName = "profile7.Lines2d.AddBy2Points"
12957: line11 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, -0.01, 0.015, 0.0, 0), Coordinate(profile7, -0.01, 0.015, 0.0, 1), Coordinate(profile7, -0.01, -0.015, 0.0, 0), Coordinate(profile7, -0.01, -0.015, 0.0, 1))
12958: stepName = "profile7.Relations2d.AddKeypoint"
12959: profile7.Relations2d.AddKeypoint(line8, 1, line9, 0)
12960: stepName = "profile7.Relations2d.AddKeypoint"
12961: profile7.Relations2d.AddKeypoint(line9, 1, line10, 0)
12962: stepName = "profile7.Relations2d.AddKeypoint"
12963: profile7.Relations2d.AddKeypoint(line10, 1, line11, 0)
12964: stepName = "profile7.Relations2d.AddKeypoint"
12965: profile7.Relations2d.AddKeypoint(line11, 1, line8, 0)
12966: stepName = "profile7.Relations2d.AddFix"
12967: profile7.Relations2d.AddFix(line8)
12968: stepName = "profile7.Relations2d.AddFix"
12969: profile7.Relations2d.AddFix(line10)
12970: stepName = "profile7.Dimensions.Constraint"
12971: profile7.Dimensions.Constraint = False
12972: stepName = "profile7.Dimensions.AddLength"
12973: dimension12 = profile7.Dimensions.AddLength(line8)
12974: stepName = "profile7.Dimensions.AddLength"
12975: dimension13 = profile7.Dimensions.AddLength(line9)
12976: stepName = "profile7.End"
12977: validation14 = profile7.[End](12)
12978: If CInt(validation14) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation14))
12979: stepName = "profile7.Visible"
12980: profile7.Visible = False
12981: stepName = "helpers.BodyVolume"
12982: volume15 = BodyVolume(doc)
12983: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
12984: array287 = TypedArray("Profile", New Object() {profile7})
12985: model = doc.Models.AddFiniteExtrudedProtrusion(1, array287, PlaneSide(plane5, 2, 3), 0.01)
12986: stepName = "helpers.CheckFeature"
12987: CheckFeature(doc, model, volume15, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
12988: stepName = "model.ExtrudedProtrusions.Item"
12989: feature16 = model.ExtrudedProtrusions.Item(1)
            Case "E01c"
12991: stepName = "helpers.BasePlane"
12992: plane1 = BasePlane(doc, "XY")
12993: stepName = "doc.RefPlanes.AddParallelByDistance"
12994: plane2 = doc.RefPlanes.AddParallelByDistance(plane1, 0.012, PlaneSide(plane1, 2, 2))
12995: stepName = "helpers.BasePlane"
12996: plane3 = BasePlane(doc, "XY")
12997: stepName = "doc.RefPlanes.AddParallelByDistance"
12998: plane4 = doc.RefPlanes.AddParallelByDistance(plane3, 0.003, PlaneSide(plane3, 2, 1))
12999: stepName = "helpers.BasePlane"
13000: plane5 = BasePlane(doc, "XY")
13001: stepName = "doc.ProfileSets.Add"
13002: ps6 = doc.ProfileSets.Add()
13003: stepName = "ps6.Profiles.Add"
13004: profile7 = ps6.Profiles.Add(plane5)
13005: stepName = "profile7.Lines2d.AddBy2Points"
13006: line8 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, -0.01, -0.015, 0.0, 0), Coordinate(profile7, -0.01, -0.015, 0.0, 1), Coordinate(profile7, 0.01, -0.015, 0.0, 0), Coordinate(profile7, 0.01, -0.015, 0.0, 1))
13007: stepName = "profile7.Lines2d.AddBy2Points"
13008: line9 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, 0.01, -0.015, 0.0, 0), Coordinate(profile7, 0.01, -0.015, 0.0, 1), Coordinate(profile7, 0.01, 0.015, 0.0, 0), Coordinate(profile7, 0.01, 0.015, 0.0, 1))
13009: stepName = "profile7.Lines2d.AddBy2Points"
13010: line10 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, 0.01, 0.015, 0.0, 0), Coordinate(profile7, 0.01, 0.015, 0.0, 1), Coordinate(profile7, -0.01, 0.015, 0.0, 0), Coordinate(profile7, -0.01, 0.015, 0.0, 1))
13011: stepName = "profile7.Lines2d.AddBy2Points"
13012: line11 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, -0.01, 0.015, 0.0, 0), Coordinate(profile7, -0.01, 0.015, 0.0, 1), Coordinate(profile7, -0.01, -0.015, 0.0, 0), Coordinate(profile7, -0.01, -0.015, 0.0, 1))
13013: stepName = "profile7.Relations2d.AddKeypoint"
13014: profile7.Relations2d.AddKeypoint(line8, 1, line9, 0)
13015: stepName = "profile7.Relations2d.AddKeypoint"
13016: profile7.Relations2d.AddKeypoint(line9, 1, line10, 0)
13017: stepName = "profile7.Relations2d.AddKeypoint"
13018: profile7.Relations2d.AddKeypoint(line10, 1, line11, 0)
13019: stepName = "profile7.Relations2d.AddKeypoint"
13020: profile7.Relations2d.AddKeypoint(line11, 1, line8, 0)
13021: stepName = "profile7.Relations2d.AddFix"
13022: profile7.Relations2d.AddFix(line8)
13023: stepName = "profile7.Relations2d.AddFix"
13024: profile7.Relations2d.AddFix(line10)
13025: stepName = "profile7.Dimensions.Constraint"
13026: profile7.Dimensions.Constraint = False
13027: stepName = "profile7.Dimensions.AddLength"
13028: dimension12 = profile7.Dimensions.AddLength(line8)
13029: stepName = "profile7.Dimensions.AddLength"
13030: dimension13 = profile7.Dimensions.AddLength(line9)
13031: stepName = "profile7.End"
13032: validation14 = profile7.[End](12)
13033: If CInt(validation14) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation14))
13034: stepName = "profile7.Visible"
13035: profile7.Visible = False
13036: stepName = "helpers.BodyVolume"
13037: volume15 = BodyVolume(doc)
13038: stepName = "helpers.ExtrudeTwoSided"
13039: model = ExtrudeTwoSided(doc, profile7, 0.01, 0.004)
13040: stepName = "helpers.CheckFeature"
13041: CheckFeature(doc, model, volume15, "add", "two-sided extrusion", True)
13042: stepName = "model.ExtrudedProtrusions.Item"
13043: feature16 = model.ExtrudedProtrusions.Item(1)
            Case "E01d"
13045: stepName = "helpers.BasePlane"
13046: plane1 = BasePlane(doc, "XY")
13047: stepName = "doc.RefPlanes.AddParallelByDistance"
13048: plane2 = doc.RefPlanes.AddParallelByDistance(plane1, 0.012, PlaneSide(plane1, 2, 2))
13049: stepName = "helpers.BasePlane"
13050: plane3 = BasePlane(doc, "XY")
13051: stepName = "doc.RefPlanes.AddParallelByDistance"
13052: plane4 = doc.RefPlanes.AddParallelByDistance(plane3, 0.003, PlaneSide(plane3, 2, 1))
13053: stepName = "helpers.BasePlane"
13054: plane5 = BasePlane(doc, "XY")
13055: stepName = "doc.ProfileSets.Add"
13056: ps6 = doc.ProfileSets.Add()
13057: stepName = "ps6.Profiles.Add"
13058: profile7 = ps6.Profiles.Add(plane5)
13059: stepName = "profile7.Lines2d.AddBy2Points"
13060: line8 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, -0.01, -0.015, 0.0, 0), Coordinate(profile7, -0.01, -0.015, 0.0, 1), Coordinate(profile7, 0.01, -0.015, 0.0, 0), Coordinate(profile7, 0.01, -0.015, 0.0, 1))
13061: stepName = "profile7.Lines2d.AddBy2Points"
13062: line9 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, 0.01, -0.015, 0.0, 0), Coordinate(profile7, 0.01, -0.015, 0.0, 1), Coordinate(profile7, 0.01, 0.015, 0.0, 0), Coordinate(profile7, 0.01, 0.015, 0.0, 1))
13063: stepName = "profile7.Lines2d.AddBy2Points"
13064: line10 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, 0.01, 0.015, 0.0, 0), Coordinate(profile7, 0.01, 0.015, 0.0, 1), Coordinate(profile7, -0.01, 0.015, 0.0, 0), Coordinate(profile7, -0.01, 0.015, 0.0, 1))
13065: stepName = "profile7.Lines2d.AddBy2Points"
13066: line11 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, -0.01, 0.015, 0.0, 0), Coordinate(profile7, -0.01, 0.015, 0.0, 1), Coordinate(profile7, -0.01, -0.015, 0.0, 0), Coordinate(profile7, -0.01, -0.015, 0.0, 1))
13067: stepName = "profile7.Relations2d.AddKeypoint"
13068: profile7.Relations2d.AddKeypoint(line8, 1, line9, 0)
13069: stepName = "profile7.Relations2d.AddKeypoint"
13070: profile7.Relations2d.AddKeypoint(line9, 1, line10, 0)
13071: stepName = "profile7.Relations2d.AddKeypoint"
13072: profile7.Relations2d.AddKeypoint(line10, 1, line11, 0)
13073: stepName = "profile7.Relations2d.AddKeypoint"
13074: profile7.Relations2d.AddKeypoint(line11, 1, line8, 0)
13075: stepName = "profile7.Relations2d.AddFix"
13076: profile7.Relations2d.AddFix(line8)
13077: stepName = "profile7.Relations2d.AddFix"
13078: profile7.Relations2d.AddFix(line10)
13079: stepName = "profile7.Dimensions.Constraint"
13080: profile7.Dimensions.Constraint = False
13081: stepName = "profile7.Dimensions.AddLength"
13082: dimension12 = profile7.Dimensions.AddLength(line8)
13083: stepName = "profile7.Dimensions.AddLength"
13084: dimension13 = profile7.Dimensions.AddLength(line9)
13085: stepName = "profile7.End"
13086: validation14 = profile7.[End](12)
13087: If CInt(validation14) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation14))
13088: stepName = "profile7.Visible"
13089: profile7.Visible = False
13090: stepName = "helpers.BasePlane"
13091: plane15 = BasePlane(doc, "XY")
13092: stepName = "doc.RefPlanes.AddParallelByDistance"
13093: plane16 = doc.RefPlanes.AddParallelByDistance(plane15, 0.012, PlaneSide(plane15, 2, 2))
13094: stepName = "helpers.BodyVolume"
13095: volume17 = BodyVolume(doc)
13096: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
13097: array288 = TypedArray("Profile", New Object() {profile7})
13098: model = doc.Models.AddFiniteExtrudedProtrusion(1, array288, PlaneSide(plane5, 2, 2), 0.01, System.Reflection.Missing.Value, System.Reflection.Missing.Value, plane5, plane16)
13099: stepName = "helpers.CheckFeature"
13100: CheckFeature(doc, model, volume17, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
13101: stepName = "model.ExtrudedProtrusions.Item"
13102: feature18 = model.ExtrudedProtrusions.Item(1)
            Case "E01e"
13104: stepName = "helpers.BasePlane"
13105: plane1 = BasePlane(doc, "XY")
13106: stepName = "doc.RefPlanes.AddParallelByDistance"
13107: plane2 = doc.RefPlanes.AddParallelByDistance(plane1, 0.012, PlaneSide(plane1, 2, 2))
13108: stepName = "helpers.BasePlane"
13109: plane3 = BasePlane(doc, "XY")
13110: stepName = "doc.RefPlanes.AddParallelByDistance"
13111: plane4 = doc.RefPlanes.AddParallelByDistance(plane3, 0.003, PlaneSide(plane3, 2, 1))
13112: stepName = "helpers.BasePlane"
13113: plane5 = BasePlane(doc, "XY")
13114: stepName = "doc.ProfileSets.Add"
13115: ps6 = doc.ProfileSets.Add()
13116: stepName = "ps6.Profiles.Add"
13117: profile7 = ps6.Profiles.Add(plane5)
13118: stepName = "profile7.Lines2d.AddBy2Points"
13119: line8 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, -0.01, -0.015, 0.0, 0), Coordinate(profile7, -0.01, -0.015, 0.0, 1), Coordinate(profile7, 0.01, -0.015, 0.0, 0), Coordinate(profile7, 0.01, -0.015, 0.0, 1))
13120: stepName = "profile7.Lines2d.AddBy2Points"
13121: line9 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, 0.01, -0.015, 0.0, 0), Coordinate(profile7, 0.01, -0.015, 0.0, 1), Coordinate(profile7, 0.01, 0.015, 0.0, 0), Coordinate(profile7, 0.01, 0.015, 0.0, 1))
13122: stepName = "profile7.Lines2d.AddBy2Points"
13123: line10 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, 0.01, 0.015, 0.0, 0), Coordinate(profile7, 0.01, 0.015, 0.0, 1), Coordinate(profile7, -0.01, 0.015, 0.0, 0), Coordinate(profile7, -0.01, 0.015, 0.0, 1))
13124: stepName = "profile7.Lines2d.AddBy2Points"
13125: line11 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, -0.01, 0.015, 0.0, 0), Coordinate(profile7, -0.01, 0.015, 0.0, 1), Coordinate(profile7, -0.01, -0.015, 0.0, 0), Coordinate(profile7, -0.01, -0.015, 0.0, 1))
13126: stepName = "profile7.Relations2d.AddKeypoint"
13127: profile7.Relations2d.AddKeypoint(line8, 1, line9, 0)
13128: stepName = "profile7.Relations2d.AddKeypoint"
13129: profile7.Relations2d.AddKeypoint(line9, 1, line10, 0)
13130: stepName = "profile7.Relations2d.AddKeypoint"
13131: profile7.Relations2d.AddKeypoint(line10, 1, line11, 0)
13132: stepName = "profile7.Relations2d.AddKeypoint"
13133: profile7.Relations2d.AddKeypoint(line11, 1, line8, 0)
13134: stepName = "profile7.Relations2d.AddFix"
13135: profile7.Relations2d.AddFix(line8)
13136: stepName = "profile7.Relations2d.AddFix"
13137: profile7.Relations2d.AddFix(line10)
13138: stepName = "profile7.Dimensions.Constraint"
13139: profile7.Dimensions.Constraint = False
13140: stepName = "profile7.Dimensions.AddLength"
13141: dimension12 = profile7.Dimensions.AddLength(line8)
13142: stepName = "profile7.Dimensions.AddLength"
13143: dimension13 = profile7.Dimensions.AddLength(line9)
13144: stepName = "profile7.End"
13145: validation14 = profile7.[End](12)
13146: If CInt(validation14) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation14))
13147: stepName = "profile7.Visible"
13148: profile7.Visible = False
13149: stepName = "helpers.BasePlane"
13150: plane15 = BasePlane(doc, "XY")
13151: stepName = "doc.RefPlanes.AddParallelByDistance"
13152: plane16 = doc.RefPlanes.AddParallelByDistance(plane15, 0.012, PlaneSide(plane15, 2, 2))
13153: stepName = "helpers.BasePlane"
13154: plane17 = BasePlane(doc, "XY")
13155: stepName = "doc.RefPlanes.AddParallelByDistance"
13156: plane18 = doc.RefPlanes.AddParallelByDistance(plane17, 0.003, PlaneSide(plane17, 2, 1))
13157: stepName = "helpers.BodyVolume"
13158: volume19 = BodyVolume(doc)
13159: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
13160: array289 = TypedArray("Profile", New Object() {profile7})
13161: model = doc.Models.AddFiniteExtrudedProtrusion(1, array289, PlaneSide(plane5, 2, 2), 0.01, System.Reflection.Missing.Value, System.Reflection.Missing.Value, plane18, plane16)
13162: stepName = "helpers.CheckFeature"
13163: CheckFeature(doc, model, volume19, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
13164: stepName = "model.ExtrudedProtrusions.Item"
13165: feature20 = model.ExtrudedProtrusions.Item(1)
            Case "E01f"
13167: stepName = "helpers.BasePlane"
13168: plane1 = BasePlane(doc, "XY")
13169: stepName = "doc.RefPlanes.AddParallelByDistance"
13170: plane2 = doc.RefPlanes.AddParallelByDistance(plane1, 0.012, PlaneSide(plane1, 2, 2))
13171: stepName = "helpers.BasePlane"
13172: plane3 = BasePlane(doc, "XY")
13173: stepName = "doc.RefPlanes.AddParallelByDistance"
13174: plane4 = doc.RefPlanes.AddParallelByDistance(plane3, 0.003, PlaneSide(plane3, 2, 1))
13175: stepName = "helpers.BasePlane"
13176: plane5 = BasePlane(doc, "XY")
13177: stepName = "doc.ProfileSets.Add"
13178: ps6 = doc.ProfileSets.Add()
13179: stepName = "ps6.Profiles.Add"
13180: profile7 = ps6.Profiles.Add(plane5)
13181: stepName = "profile7.Lines2d.AddBy2Points"
13182: line8 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, -0.01, -0.015, 0.0, 0), Coordinate(profile7, -0.01, -0.015, 0.0, 1), Coordinate(profile7, 0.01, -0.015, 0.0, 0), Coordinate(profile7, 0.01, -0.015, 0.0, 1))
13183: stepName = "profile7.Lines2d.AddBy2Points"
13184: line9 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, 0.01, -0.015, 0.0, 0), Coordinate(profile7, 0.01, -0.015, 0.0, 1), Coordinate(profile7, 0.01, 0.015, 0.0, 0), Coordinate(profile7, 0.01, 0.015, 0.0, 1))
13185: stepName = "profile7.Lines2d.AddBy2Points"
13186: line10 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, 0.01, 0.015, 0.0, 0), Coordinate(profile7, 0.01, 0.015, 0.0, 1), Coordinate(profile7, -0.01, 0.015, 0.0, 0), Coordinate(profile7, -0.01, 0.015, 0.0, 1))
13187: stepName = "profile7.Lines2d.AddBy2Points"
13188: line11 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, -0.01, 0.015, 0.0, 0), Coordinate(profile7, -0.01, 0.015, 0.0, 1), Coordinate(profile7, -0.01, -0.015, 0.0, 0), Coordinate(profile7, -0.01, -0.015, 0.0, 1))
13189: stepName = "profile7.Relations2d.AddKeypoint"
13190: profile7.Relations2d.AddKeypoint(line8, 1, line9, 0)
13191: stepName = "profile7.Relations2d.AddKeypoint"
13192: profile7.Relations2d.AddKeypoint(line9, 1, line10, 0)
13193: stepName = "profile7.Relations2d.AddKeypoint"
13194: profile7.Relations2d.AddKeypoint(line10, 1, line11, 0)
13195: stepName = "profile7.Relations2d.AddKeypoint"
13196: profile7.Relations2d.AddKeypoint(line11, 1, line8, 0)
13197: stepName = "profile7.Relations2d.AddFix"
13198: profile7.Relations2d.AddFix(line8)
13199: stepName = "profile7.Relations2d.AddFix"
13200: profile7.Relations2d.AddFix(line10)
13201: stepName = "profile7.Dimensions.Constraint"
13202: profile7.Dimensions.Constraint = False
13203: stepName = "profile7.Dimensions.AddLength"
13204: dimension12 = profile7.Dimensions.AddLength(line8)
13205: stepName = "profile7.Dimensions.AddLength"
13206: dimension13 = profile7.Dimensions.AddLength(line9)
13207: stepName = "profile7.End"
13208: validation14 = profile7.[End](12)
13209: If CInt(validation14) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation14))
13210: stepName = "profile7.Visible"
13211: profile7.Visible = False
13212: stepName = "helpers.BodyVolume"
13213: volume15 = BodyVolume(doc)
13214: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
13215: array290 = TypedArray("Profile", New Object() {profile7})
13216: model = doc.Models.AddFiniteExtrudedProtrusion(1, array290, PlaneSide(plane5, 2, 2), 0.01)
13217: stepName = "helpers.CheckFeature"
13218: CheckFeature(doc, model, volume15, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
13219: stepName = "model.ExtrudedProtrusions.Item"
13220: feature16 = model.ExtrudedProtrusions.Item(1)
13221: stepName = "helpers.BodyVolume"
13222: volume17 = BodyVolume(doc)
13223: stepName = "helpers.TaperExtrusion"
13224: TaperExtrusion(doc, feature16, 0.08726646259971647, True)
13225: stepName = "helpers.CheckFeature"
13226: CheckFeature(doc, model, volume17, "change", "taper", True)
            Case "E02a"
13228: stepName = "helpers.BasePlane"
13229: plane1 = BasePlane(doc, "XY")
13230: stepName = "doc.ProfileSets.Add"
13231: ps2 = doc.ProfileSets.Add()
13232: stepName = "ps2.Profiles.Add"
13233: profile3 = ps2.Profiles.Add(plane1)
13234: stepName = "profile3.Lines2d.AddBy2Points"
13235: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
13236: stepName = "profile3.Lines2d.AddBy2Points"
13237: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
13238: stepName = "profile3.Lines2d.AddBy2Points"
13239: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
13240: stepName = "profile3.Lines2d.AddBy2Points"
13241: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
13242: stepName = "profile3.Relations2d.AddKeypoint"
13243: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
13244: stepName = "profile3.Relations2d.AddKeypoint"
13245: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
13246: stepName = "profile3.Relations2d.AddKeypoint"
13247: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
13248: stepName = "profile3.Relations2d.AddKeypoint"
13249: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
13250: stepName = "profile3.Relations2d.AddFix"
13251: profile3.Relations2d.AddFix(line4)
13252: stepName = "profile3.Relations2d.AddFix"
13253: profile3.Relations2d.AddFix(line6)
13254: stepName = "profile3.Dimensions.Constraint"
13255: profile3.Dimensions.Constraint = False
13256: stepName = "profile3.Dimensions.AddLength"
13257: dimension8 = profile3.Dimensions.AddLength(line4)
13258: stepName = "profile3.Dimensions.AddLength"
13259: dimension9 = profile3.Dimensions.AddLength(line5)
13260: stepName = "profile3.End"
13261: validation10 = profile3.[End](12)
13262: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
13263: stepName = "profile3.Visible"
13264: profile3.Visible = False
13265: stepName = "helpers.BodyVolume"
13266: volume11 = BodyVolume(doc)
13267: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
13268: array291 = TypedArray("Profile", New Object() {profile3})
13269: model = doc.Models.AddFiniteExtrudedProtrusion(1, array291, PlaneSide(plane1, 2, 2), 0.01)
13270: stepName = "helpers.CheckFeature"
13271: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
13272: stepName = "model.ExtrudedProtrusions.Item"
13273: feature12 = model.ExtrudedProtrusions.Item(1)
13274: stepName = "helpers.BasePlane"
13275: plane13 = BasePlane(doc, "XY")
13276: stepName = "doc.ProfileSets.Add"
13277: ps14 = doc.ProfileSets.Add()
13278: stepName = "ps14.Profiles.Add"
13279: profile15 = ps14.Profiles.Add(plane13)
13280: stepName = "profile15.Circles2d.AddByCenterRadius"
13281: circle16 = profile15.Circles2d.AddByCenterRadius(Coordinate(profile15, 0.0, 0.0, 0.0, 0), Coordinate(profile15, 0.0, 0.0, 0.0, 1), 0.008)
13282: stepName = "profile15.Relations2d.AddFix"
13283: profile15.Relations2d.AddFix(circle16)
13284: stepName = "profile15.Dimensions.Constraint"
13285: profile15.Dimensions.Constraint = False
13286: stepName = "profile15.Dimensions.AddCircularDiameter"
13287: dimension17 = profile15.Dimensions.AddCircularDiameter(circle16)
13288: stepName = "profile15.End"
13289: validation18 = profile15.[End](12)
13290: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
13291: stepName = "profile15.Visible"
13292: profile15.Visible = False
13293: stepName = "helpers.NewBody"
13294: NewBody(doc, "Body3")
13295: stepName = "helpers.BodyVolume"
13296: volume19 = BodyVolume(doc)
13297: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
13298: array292 = TypedArray("Profile", New Object() {profile15})
13299: model = doc.Models.AddFiniteExtrudedProtrusion(1, array292, PlaneSide(plane13, 2, 2), 0.015)
13300: stepName = "helpers.CheckFeature"
13301: CheckFeature(doc, model, volume19, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
            Case "E02b"
13303: stepName = "helpers.BasePlane"
13304: plane1 = BasePlane(doc, "XY")
13305: stepName = "doc.ProfileSets.Add"
13306: ps2 = doc.ProfileSets.Add()
13307: stepName = "ps2.Profiles.Add"
13308: profile3 = ps2.Profiles.Add(plane1)
13309: stepName = "profile3.Lines2d.AddBy2Points"
13310: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
13311: stepName = "profile3.Lines2d.AddBy2Points"
13312: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
13313: stepName = "profile3.Lines2d.AddBy2Points"
13314: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
13315: stepName = "profile3.Lines2d.AddBy2Points"
13316: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
13317: stepName = "profile3.Relations2d.AddKeypoint"
13318: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
13319: stepName = "profile3.Relations2d.AddKeypoint"
13320: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
13321: stepName = "profile3.Relations2d.AddKeypoint"
13322: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
13323: stepName = "profile3.Relations2d.AddKeypoint"
13324: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
13325: stepName = "profile3.Relations2d.AddFix"
13326: profile3.Relations2d.AddFix(line4)
13327: stepName = "profile3.Relations2d.AddFix"
13328: profile3.Relations2d.AddFix(line6)
13329: stepName = "profile3.Dimensions.Constraint"
13330: profile3.Dimensions.Constraint = False
13331: stepName = "profile3.Dimensions.AddLength"
13332: dimension8 = profile3.Dimensions.AddLength(line4)
13333: stepName = "profile3.Dimensions.AddLength"
13334: dimension9 = profile3.Dimensions.AddLength(line5)
13335: stepName = "profile3.End"
13336: validation10 = profile3.[End](12)
13337: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
13338: stepName = "profile3.Visible"
13339: profile3.Visible = False
13340: stepName = "helpers.BodyVolume"
13341: volume11 = BodyVolume(doc)
13342: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
13343: array293 = TypedArray("Profile", New Object() {profile3})
13344: model = doc.Models.AddFiniteExtrudedProtrusion(1, array293, PlaneSide(plane1, 2, 2), 0.01)
13345: stepName = "helpers.CheckFeature"
13346: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
13347: stepName = "model.ExtrudedProtrusions.Item"
13348: feature12 = model.ExtrudedProtrusions.Item(1)
13349: stepName = "helpers.BasePlane"
13350: plane13 = BasePlane(doc, "XY")
13351: stepName = "doc.ProfileSets.Add"
13352: ps14 = doc.ProfileSets.Add()
13353: stepName = "ps14.Profiles.Add"
13354: profile15 = ps14.Profiles.Add(plane13)
13355: stepName = "profile15.Circles2d.AddByCenterRadius"
13356: circle16 = profile15.Circles2d.AddByCenterRadius(Coordinate(profile15, 0.0, 0.0, 0.0, 0), Coordinate(profile15, 0.0, 0.0, 0.0, 1), 0.008)
13357: stepName = "profile15.Relations2d.AddFix"
13358: profile15.Relations2d.AddFix(circle16)
13359: stepName = "profile15.Dimensions.Constraint"
13360: profile15.Dimensions.Constraint = False
13361: stepName = "profile15.Dimensions.AddCircularDiameter"
13362: dimension17 = profile15.Dimensions.AddCircularDiameter(circle16)
13363: stepName = "profile15.End"
13364: validation18 = profile15.[End](12)
13365: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
13366: stepName = "profile15.Visible"
13367: profile15.Visible = False
13368: stepName = "helpers.BodyVolume"
13369: volume20 = BodyVolume(doc)
13370: stepName = "model.ExtrudedProtrusions.AddFinite"
13371: feature19 = model.ExtrudedProtrusions.AddFinite(profile15, 1, PlaneSide(plane13, 2, 2), 0.015)
13372: stepName = "helpers.CheckFeature"
13373: CheckFeature(doc, feature19, volume20, "add", "model.ExtrudedProtrusions.AddFinite", False)
            Case "E02c"
13375: stepName = "helpers.BasePlane"
13376: plane1 = BasePlane(doc, "XY")
13377: stepName = "doc.ProfileSets.Add"
13378: ps2 = doc.ProfileSets.Add()
13379: stepName = "ps2.Profiles.Add"
13380: profile3 = ps2.Profiles.Add(plane1)
13381: stepName = "profile3.Lines2d.AddBy2Points"
13382: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
13383: stepName = "profile3.Lines2d.AddBy2Points"
13384: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
13385: stepName = "profile3.Lines2d.AddBy2Points"
13386: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
13387: stepName = "profile3.Lines2d.AddBy2Points"
13388: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
13389: stepName = "profile3.Relations2d.AddKeypoint"
13390: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
13391: stepName = "profile3.Relations2d.AddKeypoint"
13392: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
13393: stepName = "profile3.Relations2d.AddKeypoint"
13394: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
13395: stepName = "profile3.Relations2d.AddKeypoint"
13396: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
13397: stepName = "profile3.Relations2d.AddFix"
13398: profile3.Relations2d.AddFix(line4)
13399: stepName = "profile3.Relations2d.AddFix"
13400: profile3.Relations2d.AddFix(line6)
13401: stepName = "profile3.Dimensions.Constraint"
13402: profile3.Dimensions.Constraint = False
13403: stepName = "profile3.Dimensions.AddLength"
13404: dimension8 = profile3.Dimensions.AddLength(line4)
13405: stepName = "profile3.Dimensions.AddLength"
13406: dimension9 = profile3.Dimensions.AddLength(line5)
13407: stepName = "profile3.End"
13408: validation10 = profile3.[End](12)
13409: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
13410: stepName = "profile3.Visible"
13411: profile3.Visible = False
13412: stepName = "helpers.BodyVolume"
13413: volume11 = BodyVolume(doc)
13414: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
13415: array294 = TypedArray("Profile", New Object() {profile3})
13416: model = doc.Models.AddFiniteExtrudedProtrusion(1, array294, PlaneSide(plane1, 2, 2), 0.01)
13417: stepName = "helpers.CheckFeature"
13418: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
13419: stepName = "model.ExtrudedProtrusions.Item"
13420: feature12 = model.ExtrudedProtrusions.Item(1)
13421: stepName = "helpers.BasePlane"
13422: plane13 = BasePlane(doc, "XY")
13423: stepName = "doc.ProfileSets.Add"
13424: ps14 = doc.ProfileSets.Add()
13425: stepName = "ps14.Profiles.Add"
13426: profile15 = ps14.Profiles.Add(plane13)
13427: stepName = "profile15.Circles2d.AddByCenterRadius"
13428: circle16 = profile15.Circles2d.AddByCenterRadius(Coordinate(profile15, 0.0, 0.0, 0.0, 0), Coordinate(profile15, 0.0, 0.0, 0.0, 1), 0.008)
13429: stepName = "profile15.Relations2d.AddFix"
13430: profile15.Relations2d.AddFix(circle16)
13431: stepName = "profile15.Dimensions.Constraint"
13432: profile15.Dimensions.Constraint = False
13433: stepName = "profile15.Dimensions.AddCircularDiameter"
13434: dimension17 = profile15.Dimensions.AddCircularDiameter(circle16)
13435: stepName = "profile15.End"
13436: validation18 = profile15.[End](12)
13437: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
13438: stepName = "profile15.Visible"
13439: profile15.Visible = False
13440: stepName = "helpers.BodyVolume"
13441: volume20 = BodyVolume(doc)
13442: stepName = "model.ExtrudedCutouts.AddFinite"
13443: feature19 = model.ExtrudedCutouts.AddFinite(profile15, 1, PlaneSide(plane13, 2, 2), 0.015)
13444: stepName = "helpers.CheckFeature"
13445: CheckFeature(doc, feature19, volume20, "change", "model.ExtrudedCutouts.AddFinite", False)
            Case "E02d"
13447: stepName = "helpers.BasePlane"
13448: plane1 = BasePlane(doc, "XY")
13449: stepName = "doc.ProfileSets.Add"
13450: ps2 = doc.ProfileSets.Add()
13451: stepName = "ps2.Profiles.Add"
13452: profile3 = ps2.Profiles.Add(plane1)
13453: stepName = "profile3.Lines2d.AddBy2Points"
13454: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
13455: stepName = "profile3.Lines2d.AddBy2Points"
13456: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
13457: stepName = "profile3.Lines2d.AddBy2Points"
13458: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
13459: stepName = "profile3.Lines2d.AddBy2Points"
13460: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
13461: stepName = "profile3.Relations2d.AddKeypoint"
13462: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
13463: stepName = "profile3.Relations2d.AddKeypoint"
13464: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
13465: stepName = "profile3.Relations2d.AddKeypoint"
13466: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
13467: stepName = "profile3.Relations2d.AddKeypoint"
13468: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
13469: stepName = "profile3.Relations2d.AddFix"
13470: profile3.Relations2d.AddFix(line4)
13471: stepName = "profile3.Relations2d.AddFix"
13472: profile3.Relations2d.AddFix(line6)
13473: stepName = "profile3.Dimensions.Constraint"
13474: profile3.Dimensions.Constraint = False
13475: stepName = "profile3.Dimensions.AddLength"
13476: dimension8 = profile3.Dimensions.AddLength(line4)
13477: stepName = "profile3.Dimensions.AddLength"
13478: dimension9 = profile3.Dimensions.AddLength(line5)
13479: stepName = "profile3.End"
13480: validation10 = profile3.[End](12)
13481: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
13482: stepName = "profile3.Visible"
13483: profile3.Visible = False
13484: stepName = "helpers.BodyVolume"
13485: volume11 = BodyVolume(doc)
13486: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
13487: array295 = TypedArray("Profile", New Object() {profile3})
13488: model = doc.Models.AddFiniteExtrudedProtrusion(1, array295, PlaneSide(plane1, 2, 2), 0.01)
13489: stepName = "helpers.CheckFeature"
13490: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
13491: stepName = "model.ExtrudedProtrusions.Item"
13492: feature12 = model.ExtrudedProtrusions.Item(1)
13493: stepName = "helpers.BasePlane"
13494: plane13 = BasePlane(doc, "XY")
13495: stepName = "doc.ProfileSets.Add"
13496: ps14 = doc.ProfileSets.Add()
13497: stepName = "ps14.Profiles.Add"
13498: profile15 = ps14.Profiles.Add(plane13)
13499: stepName = "profile15.Circles2d.AddByCenterRadius"
13500: circle16 = profile15.Circles2d.AddByCenterRadius(Coordinate(profile15, 0.0, 0.0, 0.0, 0), Coordinate(profile15, 0.0, 0.0, 0.0, 1), 0.008)
13501: stepName = "profile15.Relations2d.AddFix"
13502: profile15.Relations2d.AddFix(circle16)
13503: stepName = "profile15.Dimensions.Constraint"
13504: profile15.Dimensions.Constraint = False
13505: stepName = "profile15.Dimensions.AddCircularDiameter"
13506: dimension17 = profile15.Dimensions.AddCircularDiameter(circle16)
13507: stepName = "profile15.End"
13508: validation18 = profile15.[End](12)
13509: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
13510: stepName = "profile15.Visible"
13511: profile15.Visible = False
13512: stepName = "helpers.NewBody"
13513: NewBody(doc, "Body3")
13514: stepName = "helpers.BodyVolume"
13515: volume19 = BodyVolume(doc)
13516: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
13517: array296 = TypedArray("Profile", New Object() {profile15})
13518: model = doc.Models.AddFiniteExtrudedProtrusion(1, array296, PlaneSide(plane13, 2, 2), 0.015)
13519: stepName = "helpers.CheckFeature"
13520: CheckFeature(doc, model, volume19, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
13521: stepName = "helpers.BodyVolume"
13522: volume20 = BodyVolume(doc)
13523: stepName = "helpers.IntersectBodies"
13524: IntersectBodies(doc, 1, 2)
13525: stepName = "helpers.CheckFeature"
13526: CheckFeature(doc, model, volume20, "change", "intersect", True)
            Case "E02e"
13528: stepName = "helpers.BasePlane"
13529: plane1 = BasePlane(doc, "XY")
13530: stepName = "doc.ProfileSets.Add"
13531: ps2 = doc.ProfileSets.Add()
13532: stepName = "ps2.Profiles.Add"
13533: profile3 = ps2.Profiles.Add(plane1)
13534: stepName = "profile3.Lines2d.AddBy2Points"
13535: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
13536: stepName = "profile3.Lines2d.AddBy2Points"
13537: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
13538: stepName = "profile3.Lines2d.AddBy2Points"
13539: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
13540: stepName = "profile3.Lines2d.AddBy2Points"
13541: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
13542: stepName = "profile3.Relations2d.AddKeypoint"
13543: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
13544: stepName = "profile3.Relations2d.AddKeypoint"
13545: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
13546: stepName = "profile3.Relations2d.AddKeypoint"
13547: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
13548: stepName = "profile3.Relations2d.AddKeypoint"
13549: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
13550: stepName = "profile3.Relations2d.AddFix"
13551: profile3.Relations2d.AddFix(line4)
13552: stepName = "profile3.Relations2d.AddFix"
13553: profile3.Relations2d.AddFix(line6)
13554: stepName = "profile3.Dimensions.Constraint"
13555: profile3.Dimensions.Constraint = False
13556: stepName = "profile3.Dimensions.AddLength"
13557: dimension8 = profile3.Dimensions.AddLength(line4)
13558: stepName = "profile3.Dimensions.AddLength"
13559: dimension9 = profile3.Dimensions.AddLength(line5)
13560: stepName = "profile3.End"
13561: validation10 = profile3.[End](12)
13562: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
13563: stepName = "profile3.Visible"
13564: profile3.Visible = False
13565: stepName = "helpers.BodyVolume"
13566: volume11 = BodyVolume(doc)
13567: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
13568: array297 = TypedArray("Profile", New Object() {profile3})
13569: model = doc.Models.AddFiniteExtrudedProtrusion(1, array297, PlaneSide(plane1, 2, 2), 0.01)
13570: stepName = "helpers.CheckFeature"
13571: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
13572: stepName = "model.ExtrudedProtrusions.Item"
13573: feature12 = model.ExtrudedProtrusions.Item(1)
13574: stepName = "helpers.BasePlane"
13575: plane13 = BasePlane(doc, "XY")
13576: stepName = "doc.ProfileSets.Add"
13577: ps14 = doc.ProfileSets.Add()
13578: stepName = "ps14.Profiles.Add"
13579: profile15 = ps14.Profiles.Add(plane13)
13580: stepName = "profile15.Circles2d.AddByCenterRadius"
13581: circle16 = profile15.Circles2d.AddByCenterRadius(Coordinate(profile15, 0.0, 0.0, 0.0, 0), Coordinate(profile15, 0.0, 0.0, 0.0, 1), 0.008)
13582: stepName = "profile15.Relations2d.AddFix"
13583: profile15.Relations2d.AddFix(circle16)
13584: stepName = "profile15.Dimensions.Constraint"
13585: profile15.Dimensions.Constraint = False
13586: stepName = "profile15.Dimensions.AddCircularDiameter"
13587: dimension17 = profile15.Dimensions.AddCircularDiameter(circle16)
13588: stepName = "profile15.End"
13589: validation18 = profile15.[End](12)
13590: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
13591: stepName = "profile15.Visible"
13592: profile15.Visible = False
13593: stepName = "helpers.BodyVolume"
13594: volume20 = BodyVolume(doc)
13595: stepName = "model.ExtrudedCutouts.AddThroughAll"
13596: feature19 = model.ExtrudedCutouts.AddThroughAll(profile15, 1, PlaneSide(plane13, 2, 2))
13597: stepName = "helpers.CheckFeature"
13598: CheckFeature(doc, feature19, volume20, "change", "model.ExtrudedCutouts.AddThroughAll", False)
            Case "E03a"
13600: stepName = "helpers.BasePlane"
13601: plane1 = BasePlane(doc, "XY")
13602: stepName = "doc.ProfileSets.Add"
13603: ps2 = doc.ProfileSets.Add()
13604: stepName = "ps2.Profiles.Add"
13605: profile3 = ps2.Profiles.Add(plane1)
13606: stepName = "profile3.Lines2d.AddBy2Points"
13607: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
13608: stepName = "profile3.Lines2d.AddBy2Points"
13609: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
13610: stepName = "profile3.Lines2d.AddBy2Points"
13611: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
13612: stepName = "profile3.Lines2d.AddBy2Points"
13613: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
13614: stepName = "profile3.Relations2d.AddKeypoint"
13615: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
13616: stepName = "profile3.Relations2d.AddKeypoint"
13617: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
13618: stepName = "profile3.Relations2d.AddKeypoint"
13619: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
13620: stepName = "profile3.Relations2d.AddKeypoint"
13621: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
13622: stepName = "profile3.Relations2d.AddFix"
13623: profile3.Relations2d.AddFix(line4)
13624: stepName = "profile3.Relations2d.AddFix"
13625: profile3.Relations2d.AddFix(line6)
13626: stepName = "profile3.Dimensions.Constraint"
13627: profile3.Dimensions.Constraint = False
13628: stepName = "profile3.Dimensions.AddLength"
13629: dimension8 = profile3.Dimensions.AddLength(line4)
13630: stepName = "profile3.Dimensions.AddLength"
13631: dimension9 = profile3.Dimensions.AddLength(line5)
13632: stepName = "profile3.End"
13633: validation10 = profile3.[End](12)
13634: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
13635: stepName = "profile3.Visible"
13636: profile3.Visible = False
13637: stepName = "helpers.BodyVolume"
13638: volume11 = BodyVolume(doc)
13639: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
13640: array298 = TypedArray("Profile", New Object() {profile3})
13641: model = doc.Models.AddFiniteExtrudedProtrusion(1, array298, PlaneSide(plane1, 2, 2), 0.01)
13642: stepName = "helpers.CheckFeature"
13643: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
13644: stepName = "model.ExtrudedProtrusions.Item"
13645: feature12 = model.ExtrudedProtrusions.Item(1)
13646: stepName = "helpers.BasePlane"
13647: plane13 = BasePlane(doc, "YZ")
13648: stepName = "doc.RefPlanes.AddParallelByDistance"
13649: plane14 = doc.RefPlanes.AddParallelByDistance(plane13, 0.03, PlaneSide(plane13, 0, 2))
13650: stepName = "helpers.BasePlane"
13651: plane15 = BasePlane(doc, "YZ")
13652: stepName = "doc.RefPlanes.AddParallelByDistance"
13653: plane16 = doc.RefPlanes.AddParallelByDistance(plane15, 0.03, PlaneSide(plane15, 0, 2))
13654: stepName = "helpers.SplitBody"
13655: SplitBody(doc, model, plane16)
            Case "E03b"
13657: stepName = "helpers.BasePlane"
13658: plane1 = BasePlane(doc, "XY")
13659: stepName = "doc.ProfileSets.Add"
13660: ps2 = doc.ProfileSets.Add()
13661: stepName = "ps2.Profiles.Add"
13662: profile3 = ps2.Profiles.Add(plane1)
13663: stepName = "profile3.Lines2d.AddBy2Points"
13664: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
13665: stepName = "profile3.Lines2d.AddBy2Points"
13666: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
13667: stepName = "profile3.Lines2d.AddBy2Points"
13668: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
13669: stepName = "profile3.Lines2d.AddBy2Points"
13670: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
13671: stepName = "profile3.Relations2d.AddKeypoint"
13672: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
13673: stepName = "profile3.Relations2d.AddKeypoint"
13674: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
13675: stepName = "profile3.Relations2d.AddKeypoint"
13676: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
13677: stepName = "profile3.Relations2d.AddKeypoint"
13678: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
13679: stepName = "profile3.Relations2d.AddFix"
13680: profile3.Relations2d.AddFix(line4)
13681: stepName = "profile3.Relations2d.AddFix"
13682: profile3.Relations2d.AddFix(line6)
13683: stepName = "profile3.Dimensions.Constraint"
13684: profile3.Dimensions.Constraint = False
13685: stepName = "profile3.Dimensions.AddLength"
13686: dimension8 = profile3.Dimensions.AddLength(line4)
13687: stepName = "profile3.Dimensions.AddLength"
13688: dimension9 = profile3.Dimensions.AddLength(line5)
13689: stepName = "profile3.End"
13690: validation10 = profile3.[End](12)
13691: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
13692: stepName = "profile3.Visible"
13693: profile3.Visible = False
13694: stepName = "helpers.BodyVolume"
13695: volume11 = BodyVolume(doc)
13696: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
13697: array299 = TypedArray("Profile", New Object() {profile3})
13698: model = doc.Models.AddFiniteExtrudedProtrusion(1, array299, PlaneSide(plane1, 2, 2), 0.01)
13699: stepName = "helpers.CheckFeature"
13700: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
13701: stepName = "model.ExtrudedProtrusions.Item"
13702: feature12 = model.ExtrudedProtrusions.Item(1)
13703: stepName = "helpers.BasePlane"
13704: plane13 = BasePlane(doc, "YZ")
13705: stepName = "doc.RefPlanes.AddParallelByDistance"
13706: plane14 = doc.RefPlanes.AddParallelByDistance(plane13, 0.03, PlaneSide(plane13, 0, 2))
13707: stepName = "helpers.BodyVolume"
13708: volume15 = BodyVolume(doc)
13709: stepName = "helpers.BasePlane"
13710: plane16 = BasePlane(doc, "YZ")
13711: stepName = "doc.RefPlanes.AddParallelByDistance"
13712: plane17 = doc.RefPlanes.AddParallelByDistance(plane16, 0.03, PlaneSide(plane16, 0, 2))
13713: stepName = "helpers.TrimBody"
13714: TrimBody(model, plane17, 5)
13715: stepName = "helpers.CheckFeature"
13716: CheckFeature(doc, model, volume15, "change", "trim", True)
            Case "E03c"
13718: stepName = "helpers.BasePlane"
13719: plane1 = BasePlane(doc, "XY")
13720: stepName = "doc.ProfileSets.Add"
13721: ps2 = doc.ProfileSets.Add()
13722: stepName = "ps2.Profiles.Add"
13723: profile3 = ps2.Profiles.Add(plane1)
13724: stepName = "profile3.Lines2d.AddBy2Points"
13725: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
13726: stepName = "profile3.Lines2d.AddBy2Points"
13727: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
13728: stepName = "profile3.Lines2d.AddBy2Points"
13729: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
13730: stepName = "profile3.Lines2d.AddBy2Points"
13731: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
13732: stepName = "profile3.Relations2d.AddKeypoint"
13733: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
13734: stepName = "profile3.Relations2d.AddKeypoint"
13735: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
13736: stepName = "profile3.Relations2d.AddKeypoint"
13737: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
13738: stepName = "profile3.Relations2d.AddKeypoint"
13739: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
13740: stepName = "profile3.Relations2d.AddFix"
13741: profile3.Relations2d.AddFix(line4)
13742: stepName = "profile3.Relations2d.AddFix"
13743: profile3.Relations2d.AddFix(line6)
13744: stepName = "profile3.Dimensions.Constraint"
13745: profile3.Dimensions.Constraint = False
13746: stepName = "profile3.Dimensions.AddLength"
13747: dimension8 = profile3.Dimensions.AddLength(line4)
13748: stepName = "profile3.Dimensions.AddLength"
13749: dimension9 = profile3.Dimensions.AddLength(line5)
13750: stepName = "profile3.End"
13751: validation10 = profile3.[End](12)
13752: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
13753: stepName = "profile3.Visible"
13754: profile3.Visible = False
13755: stepName = "helpers.BodyVolume"
13756: volume11 = BodyVolume(doc)
13757: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
13758: array300 = TypedArray("Profile", New Object() {profile3})
13759: model = doc.Models.AddFiniteExtrudedProtrusion(1, array300, PlaneSide(plane1, 2, 2), 0.01)
13760: stepName = "helpers.CheckFeature"
13761: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
13762: stepName = "model.ExtrudedProtrusions.Item"
13763: feature12 = model.ExtrudedProtrusions.Item(1)
13764: stepName = "helpers.BasePlane"
13765: plane13 = BasePlane(doc, "YZ")
13766: stepName = "doc.RefPlanes.AddParallelByDistance"
13767: plane14 = doc.RefPlanes.AddParallelByDistance(plane13, 0.03, PlaneSide(plane13, 0, 2))
13768: stepName = "helpers.BodyVolume"
13769: volume15 = BodyVolume(doc)
13770: stepName = "helpers.BasePlane"
13771: plane16 = BasePlane(doc, "YZ")
13772: stepName = "doc.RefPlanes.AddParallelByDistance"
13773: plane17 = doc.RefPlanes.AddParallelByDistance(plane16, 0.03, PlaneSide(plane16, 0, 2))
13774: stepName = "helpers.TrimBody"
13775: TrimBody(model, plane17, 4)
13776: stepName = "helpers.CheckFeature"
13777: CheckFeature(doc, model, volume15, "change", "trim", True)
            Case "E03d"
13779: stepName = "helpers.BasePlane"
13780: plane1 = BasePlane(doc, "XY")
13781: stepName = "doc.ProfileSets.Add"
13782: ps2 = doc.ProfileSets.Add()
13783: stepName = "ps2.Profiles.Add"
13784: profile3 = ps2.Profiles.Add(plane1)
13785: stepName = "profile3.Lines2d.AddBy2Points"
13786: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
13787: stepName = "profile3.Lines2d.AddBy2Points"
13788: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
13789: stepName = "profile3.Lines2d.AddBy2Points"
13790: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
13791: stepName = "profile3.Lines2d.AddBy2Points"
13792: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
13793: stepName = "profile3.Relations2d.AddKeypoint"
13794: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
13795: stepName = "profile3.Relations2d.AddKeypoint"
13796: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
13797: stepName = "profile3.Relations2d.AddKeypoint"
13798: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
13799: stepName = "profile3.Relations2d.AddKeypoint"
13800: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
13801: stepName = "profile3.Relations2d.AddFix"
13802: profile3.Relations2d.AddFix(line4)
13803: stepName = "profile3.Relations2d.AddFix"
13804: profile3.Relations2d.AddFix(line6)
13805: stepName = "profile3.Dimensions.Constraint"
13806: profile3.Dimensions.Constraint = False
13807: stepName = "profile3.Dimensions.AddLength"
13808: dimension8 = profile3.Dimensions.AddLength(line4)
13809: stepName = "profile3.Dimensions.AddLength"
13810: dimension9 = profile3.Dimensions.AddLength(line5)
13811: stepName = "profile3.End"
13812: validation10 = profile3.[End](12)
13813: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
13814: stepName = "profile3.Visible"
13815: profile3.Visible = False
13816: stepName = "helpers.BodyVolume"
13817: volume11 = BodyVolume(doc)
13818: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
13819: array301 = TypedArray("Profile", New Object() {profile3})
13820: model = doc.Models.AddFiniteExtrudedProtrusion(1, array301, PlaneSide(plane1, 2, 2), 0.01)
13821: stepName = "helpers.CheckFeature"
13822: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
13823: stepName = "model.ExtrudedProtrusions.Item"
13824: feature12 = model.ExtrudedProtrusions.Item(1)
13825: stepName = "helpers.BasePlane"
13826: plane13 = BasePlane(doc, "YZ")
13827: stepName = "doc.RefPlanes.AddParallelByDistance"
13828: plane14 = doc.RefPlanes.AddParallelByDistance(plane13, 0.03, PlaneSide(plane13, 0, 2))
13829: stepName = "helpers.FaceAt"
13830: face15 = FaceAt(model, 0.05, 0.03, 0.01, 0, 0, 1)
13831: stepName = "helpers.BasePlane"
13832: plane16 = BasePlane(doc, "YZ")
13833: stepName = "doc.RefPlanes.AddParallelByDistance"
13834: plane17 = doc.RefPlanes.AddParallelByDistance(plane16, 0.03, PlaneSide(plane16, 0, 2))
13835: stepName = "helpers.SplitFaceBy"
13836: SplitFaceBy(model, face15, plane17)
            Case "E03e"
13838: stepName = "helpers.BasePlane"
13839: plane1 = BasePlane(doc, "XY")
13840: stepName = "doc.ProfileSets.Add"
13841: ps2 = doc.ProfileSets.Add()
13842: stepName = "ps2.Profiles.Add"
13843: profile3 = ps2.Profiles.Add(plane1)
13844: stepName = "profile3.Lines2d.AddBy2Points"
13845: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
13846: stepName = "profile3.Lines2d.AddBy2Points"
13847: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
13848: stepName = "profile3.Lines2d.AddBy2Points"
13849: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
13850: stepName = "profile3.Lines2d.AddBy2Points"
13851: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
13852: stepName = "profile3.Relations2d.AddKeypoint"
13853: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
13854: stepName = "profile3.Relations2d.AddKeypoint"
13855: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
13856: stepName = "profile3.Relations2d.AddKeypoint"
13857: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
13858: stepName = "profile3.Relations2d.AddKeypoint"
13859: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
13860: stepName = "profile3.Relations2d.AddFix"
13861: profile3.Relations2d.AddFix(line4)
13862: stepName = "profile3.Relations2d.AddFix"
13863: profile3.Relations2d.AddFix(line6)
13864: stepName = "profile3.Dimensions.Constraint"
13865: profile3.Dimensions.Constraint = False
13866: stepName = "profile3.Dimensions.AddLength"
13867: dimension8 = profile3.Dimensions.AddLength(line4)
13868: stepName = "profile3.Dimensions.AddLength"
13869: dimension9 = profile3.Dimensions.AddLength(line5)
13870: stepName = "profile3.End"
13871: validation10 = profile3.[End](12)
13872: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
13873: stepName = "profile3.Visible"
13874: profile3.Visible = False
13875: stepName = "helpers.BodyVolume"
13876: volume11 = BodyVolume(doc)
13877: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
13878: array302 = TypedArray("Profile", New Object() {profile3})
13879: model = doc.Models.AddFiniteExtrudedProtrusion(1, array302, PlaneSide(plane1, 2, 2), 0.01)
13880: stepName = "helpers.CheckFeature"
13881: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
13882: stepName = "model.ExtrudedProtrusions.Item"
13883: feature12 = model.ExtrudedProtrusions.Item(1)
13884: stepName = "helpers.BasePlane"
13885: plane13 = BasePlane(doc, "YZ")
13886: stepName = "doc.RefPlanes.AddParallelByDistance"
13887: plane14 = doc.RefPlanes.AddParallelByDistance(plane13, 0.03, PlaneSide(plane13, 0, 2))
13888: stepName = "helpers.BasePlane"
13889: plane15 = BasePlane(doc, "XY")
13890: stepName = "doc.ProfileSets.Add"
13891: ps16 = doc.ProfileSets.Add()
13892: stepName = "ps16.Profiles.Add"
13893: profile17 = ps16.Profiles.Add(plane15)
13894: stepName = "profile17.Lines2d.AddBy2Points"
13895: line18 = profile17.Lines2d.AddBy2Points(Coordinate(profile17, 0.03, -0.01, 0.0, 0), Coordinate(profile17, 0.03, -0.01, 0.0, 1), Coordinate(profile17, 0.03, 0.07, 0.0, 0), Coordinate(profile17, 0.03, 0.07, 0.0, 1))
13896: stepName = "profile17.Dimensions.Constraint"
13897: profile17.Dimensions.Constraint = False
13898: stepName = "profile17.Dimensions.AddLength"
13899: dimension19 = profile17.Dimensions.AddLength(line18)
13900: stepName = "profile17.Relations2d.AddFix"
13901: profile17.Relations2d.AddFix(line18)
13902: stepName = "profile17.End"
13903: validation20 = profile17.[End](12)
13904: If CInt(validation20) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation20))
13905: stepName = "profile17.Visible"
13906: profile17.Visible = False
13907: stepName = "helpers.SurfaceBody"
13908: surface21 = SurfaceBody(doc, profile17, PlaneSide(plane15, 2, 3), 0.03)
13909: stepName = "helpers.SplitBody"
13910: SplitBody(doc, model, surface21)
            Case "F01a"
13912: stepName = "helpers.BasePlane"
13913: plane1 = BasePlane(doc, "XY")
13914: stepName = "doc.ProfileSets.Add"
13915: ps2 = doc.ProfileSets.Add()
13916: stepName = "ps2.Profiles.Add"
13917: profile3 = ps2.Profiles.Add(plane1)
13918: stepName = "profile3.Lines2d.AddBy2Points"
13919: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
13920: stepName = "profile3.Lines2d.AddBy2Points"
13921: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
13922: stepName = "profile3.Lines2d.AddBy2Points"
13923: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
13924: stepName = "profile3.Lines2d.AddBy2Points"
13925: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
13926: stepName = "profile3.Relations2d.AddKeypoint"
13927: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
13928: stepName = "profile3.Relations2d.AddKeypoint"
13929: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
13930: stepName = "profile3.Relations2d.AddKeypoint"
13931: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
13932: stepName = "profile3.Relations2d.AddKeypoint"
13933: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
13934: stepName = "profile3.Relations2d.AddFix"
13935: profile3.Relations2d.AddFix(line4)
13936: stepName = "profile3.Relations2d.AddFix"
13937: profile3.Relations2d.AddFix(line6)
13938: stepName = "profile3.Dimensions.Constraint"
13939: profile3.Dimensions.Constraint = False
13940: stepName = "profile3.Dimensions.AddLength"
13941: dimension8 = profile3.Dimensions.AddLength(line4)
13942: stepName = "profile3.Dimensions.AddLength"
13943: dimension9 = profile3.Dimensions.AddLength(line5)
13944: stepName = "profile3.End"
13945: validation10 = profile3.[End](12)
13946: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
13947: stepName = "profile3.Visible"
13948: profile3.Visible = False
13949: stepName = "helpers.BodyVolume"
13950: volume11 = BodyVolume(doc)
13951: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
13952: array303 = TypedArray("Profile", New Object() {profile3})
13953: model = doc.Models.AddFiniteExtrudedProtrusion(1, array303, PlaneSide(plane1, 2, 2), 0.01)
13954: stepName = "helpers.CheckFeature"
13955: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
13956: stepName = "model.ExtrudedProtrusions.Item"
13957: feature12 = model.ExtrudedProtrusions.Item(1)
            Case "F01b"
13959: stepName = "helpers.BasePlane"
13960: plane1 = BasePlane(doc, "XY")
13961: stepName = "doc.ProfileSets.Add"
13962: ps2 = doc.ProfileSets.Add()
13963: stepName = "ps2.Profiles.Add"
13964: profile3 = ps2.Profiles.Add(plane1)
13965: stepName = "profile3.Lines2d.AddBy2Points"
13966: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
13967: stepName = "profile3.Lines2d.AddBy2Points"
13968: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
13969: stepName = "profile3.Lines2d.AddBy2Points"
13970: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
13971: stepName = "profile3.Lines2d.AddBy2Points"
13972: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
13973: stepName = "profile3.Relations2d.AddKeypoint"
13974: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
13975: stepName = "profile3.Relations2d.AddKeypoint"
13976: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
13977: stepName = "profile3.Relations2d.AddKeypoint"
13978: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
13979: stepName = "profile3.Relations2d.AddKeypoint"
13980: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
13981: stepName = "profile3.Relations2d.AddFix"
13982: profile3.Relations2d.AddFix(line4)
13983: stepName = "profile3.Relations2d.AddFix"
13984: profile3.Relations2d.AddFix(line6)
13985: stepName = "profile3.Dimensions.Constraint"
13986: profile3.Dimensions.Constraint = False
13987: stepName = "profile3.Dimensions.AddLength"
13988: dimension8 = profile3.Dimensions.AddLength(line4)
13989: stepName = "profile3.Dimensions.AddLength"
13990: dimension9 = profile3.Dimensions.AddLength(line5)
13991: stepName = "profile3.End"
13992: validation10 = profile3.[End](12)
13993: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
13994: stepName = "profile3.Visible"
13995: profile3.Visible = False
13996: stepName = "helpers.BodyVolume"
13997: volume11 = BodyVolume(doc)
13998: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
13999: array304 = TypedArray("Profile", New Object() {profile3})
14000: model = doc.Models.AddFiniteExtrudedProtrusion(1, array304, PlaneSide(plane1, 2, 2), 0.012)
14001: stepName = "helpers.CheckFeature"
14002: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
14003: stepName = "model.ExtrudedProtrusions.Item"
14004: feature12 = model.ExtrudedProtrusions.Item(1)
            Case "F04a"
14006: stepName = "helpers.BasePlane"
14007: plane1 = BasePlane(doc, "XY")
14008: stepName = "doc.ProfileSets.Add"
14009: ps2 = doc.ProfileSets.Add()
14010: stepName = "ps2.Profiles.Add"
14011: profile3 = ps2.Profiles.Add(plane1)
14012: stepName = "profile3.Lines2d.AddBy2Points"
14013: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
14014: stepName = "profile3.Lines2d.AddBy2Points"
14015: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
14016: stepName = "profile3.Lines2d.AddBy2Points"
14017: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
14018: stepName = "profile3.Lines2d.AddBy2Points"
14019: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
14020: stepName = "profile3.Relations2d.AddKeypoint"
14021: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
14022: stepName = "profile3.Relations2d.AddKeypoint"
14023: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
14024: stepName = "profile3.Relations2d.AddKeypoint"
14025: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
14026: stepName = "profile3.Relations2d.AddKeypoint"
14027: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
14028: stepName = "profile3.Relations2d.AddFix"
14029: profile3.Relations2d.AddFix(line4)
14030: stepName = "profile3.Relations2d.AddFix"
14031: profile3.Relations2d.AddFix(line6)
14032: stepName = "profile3.Dimensions.Constraint"
14033: profile3.Dimensions.Constraint = False
14034: stepName = "profile3.Dimensions.AddLength"
14035: dimension8 = profile3.Dimensions.AddLength(line4)
14036: stepName = "profile3.Dimensions.AddLength"
14037: dimension9 = profile3.Dimensions.AddLength(line5)
14038: stepName = "profile3.End"
14039: validation10 = profile3.[End](12)
14040: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
14041: stepName = "profile3.Visible"
14042: profile3.Visible = False
14043: stepName = "helpers.BodyVolume"
14044: volume11 = BodyVolume(doc)
14045: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
14046: array305 = TypedArray("Profile", New Object() {profile3})
14047: model = doc.Models.AddFiniteExtrudedProtrusion(1, array305, PlaneSide(plane1, 2, 2), 0.01)
14048: stepName = "helpers.CheckFeature"
14049: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
14050: stepName = "model.ExtrudedProtrusions.Item"
14051: feature12 = model.ExtrudedProtrusions.Item(1)
14052: stepName = "helpers.FaceAt"
14053: face13 = FaceAt(model, 0.0, 0.0, 0.01, 0, 0, 1)
14054: stepName = "doc.RefPlanes.AddParallelByDistance"
14055: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
14056: stepName = "doc.ProfileSets.Add"
14057: ps15 = doc.ProfileSets.Add()
14058: stepName = "ps15.Profiles.Add"
14059: profile16 = ps15.Profiles.Add(plane14)
14060: stepName = "profile16.Holes2d.Add"
14061: point17 = profile16.Holes2d.Add(Coordinate(profile16, 0.0, 0.0, 0.01, 0), Coordinate(profile16, 0.0, 0.0, 0.01, 1))
14062: stepName = "profile16.End"
14063: validation18 = profile16.[End](1)
14064: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
14065: stepName = "profile16.Visible"
14066: profile16.Visible = False
14067: stepName = "doc.HoleDataCollection.Add"
14068: holedata19 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.005, 0.0, 0.0, 0.0, 0.0, 0)
14069: stepName = "helpers.BodyVolume"
14070: volume21 = BodyVolume(doc)
14071: stepName = "model.Holes.AddThroughAll"
14072: hole20 = model.Holes.AddThroughAll(profile16, 1, holedata19)
14073: stepName = "helpers.CheckFeature"
14074: CheckFeature(doc, hole20, volume21, "change", "model.Holes.AddThroughAll", False)
            Case "F04b"
14076: stepName = "helpers.BasePlane"
14077: plane1 = BasePlane(doc, "XY")
14078: stepName = "doc.ProfileSets.Add"
14079: ps2 = doc.ProfileSets.Add()
14080: stepName = "ps2.Profiles.Add"
14081: profile3 = ps2.Profiles.Add(plane1)
14082: stepName = "profile3.Lines2d.AddBy2Points"
14083: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
14084: stepName = "profile3.Lines2d.AddBy2Points"
14085: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
14086: stepName = "profile3.Lines2d.AddBy2Points"
14087: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
14088: stepName = "profile3.Lines2d.AddBy2Points"
14089: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
14090: stepName = "profile3.Relations2d.AddKeypoint"
14091: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
14092: stepName = "profile3.Relations2d.AddKeypoint"
14093: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
14094: stepName = "profile3.Relations2d.AddKeypoint"
14095: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
14096: stepName = "profile3.Relations2d.AddKeypoint"
14097: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
14098: stepName = "profile3.Relations2d.AddFix"
14099: profile3.Relations2d.AddFix(line4)
14100: stepName = "profile3.Relations2d.AddFix"
14101: profile3.Relations2d.AddFix(line6)
14102: stepName = "profile3.Dimensions.Constraint"
14103: profile3.Dimensions.Constraint = False
14104: stepName = "profile3.Dimensions.AddLength"
14105: dimension8 = profile3.Dimensions.AddLength(line4)
14106: stepName = "profile3.Dimensions.AddLength"
14107: dimension9 = profile3.Dimensions.AddLength(line5)
14108: stepName = "profile3.End"
14109: validation10 = profile3.[End](12)
14110: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
14111: stepName = "profile3.Visible"
14112: profile3.Visible = False
14113: stepName = "helpers.BodyVolume"
14114: volume11 = BodyVolume(doc)
14115: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
14116: array306 = TypedArray("Profile", New Object() {profile3})
14117: model = doc.Models.AddFiniteExtrudedProtrusion(1, array306, PlaneSide(plane1, 2, 2), 0.01)
14118: stepName = "helpers.CheckFeature"
14119: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
14120: stepName = "model.ExtrudedProtrusions.Item"
14121: feature12 = model.ExtrudedProtrusions.Item(1)
14122: stepName = "helpers.FaceAt"
14123: face13 = FaceAt(model, 0.0, 0.0, 0.01, 0, 0, 1)
14124: stepName = "doc.RefPlanes.AddParallelByDistance"
14125: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
14126: stepName = "doc.ProfileSets.Add"
14127: ps15 = doc.ProfileSets.Add()
14128: stepName = "ps15.Profiles.Add"
14129: profile16 = ps15.Profiles.Add(plane14)
14130: stepName = "profile16.Holes2d.Add"
14131: point17 = profile16.Holes2d.Add(Coordinate(profile16, 0.0, 0.0, 0.01, 0), Coordinate(profile16, 0.0, 0.0, 0.01, 1))
14132: stepName = "profile16.End"
14133: validation18 = profile16.[End](1)
14134: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
14135: stepName = "profile16.Visible"
14136: profile16.Visible = False
14137: stepName = "doc.HoleDataCollection.Add"
14138: holedata19 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igCounterboreHole"), 0.005, 0.009, 0.003, 0.0, 0.0, 0)
14139: stepName = "helpers.BodyVolume"
14140: volume21 = BodyVolume(doc)
14141: stepName = "model.Holes.AddThroughAll"
14142: hole20 = model.Holes.AddThroughAll(profile16, 1, holedata19)
14143: stepName = "helpers.CheckFeature"
14144: CheckFeature(doc, hole20, volume21, "change", "model.Holes.AddThroughAll", False)
            Case "F04c"
14146: stepName = "helpers.BasePlane"
14147: plane1 = BasePlane(doc, "XY")
14148: stepName = "doc.ProfileSets.Add"
14149: ps2 = doc.ProfileSets.Add()
14150: stepName = "ps2.Profiles.Add"
14151: profile3 = ps2.Profiles.Add(plane1)
14152: stepName = "profile3.Lines2d.AddBy2Points"
14153: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
14154: stepName = "profile3.Lines2d.AddBy2Points"
14155: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
14156: stepName = "profile3.Lines2d.AddBy2Points"
14157: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
14158: stepName = "profile3.Lines2d.AddBy2Points"
14159: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
14160: stepName = "profile3.Relations2d.AddKeypoint"
14161: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
14162: stepName = "profile3.Relations2d.AddKeypoint"
14163: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
14164: stepName = "profile3.Relations2d.AddKeypoint"
14165: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
14166: stepName = "profile3.Relations2d.AddKeypoint"
14167: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
14168: stepName = "profile3.Relations2d.AddFix"
14169: profile3.Relations2d.AddFix(line4)
14170: stepName = "profile3.Relations2d.AddFix"
14171: profile3.Relations2d.AddFix(line6)
14172: stepName = "profile3.Dimensions.Constraint"
14173: profile3.Dimensions.Constraint = False
14174: stepName = "profile3.Dimensions.AddLength"
14175: dimension8 = profile3.Dimensions.AddLength(line4)
14176: stepName = "profile3.Dimensions.AddLength"
14177: dimension9 = profile3.Dimensions.AddLength(line5)
14178: stepName = "profile3.End"
14179: validation10 = profile3.[End](12)
14180: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
14181: stepName = "profile3.Visible"
14182: profile3.Visible = False
14183: stepName = "helpers.BodyVolume"
14184: volume11 = BodyVolume(doc)
14185: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
14186: array307 = TypedArray("Profile", New Object() {profile3})
14187: model = doc.Models.AddFiniteExtrudedProtrusion(1, array307, PlaneSide(plane1, 2, 2), 0.01)
14188: stepName = "helpers.CheckFeature"
14189: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
14190: stepName = "model.ExtrudedProtrusions.Item"
14191: feature12 = model.ExtrudedProtrusions.Item(1)
14192: stepName = "helpers.FaceAt"
14193: face13 = FaceAt(model, 0.0, 0.0, 0.01, 0, 0, 1)
14194: stepName = "doc.RefPlanes.AddParallelByDistance"
14195: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
14196: stepName = "doc.ProfileSets.Add"
14197: ps15 = doc.ProfileSets.Add()
14198: stepName = "ps15.Profiles.Add"
14199: profile16 = ps15.Profiles.Add(plane14)
14200: stepName = "profile16.Holes2d.Add"
14201: point17 = profile16.Holes2d.Add(Coordinate(profile16, 0.0, 0.0, 0.01, 0), Coordinate(profile16, 0.0, 0.0, 0.01, 1))
14202: stepName = "profile16.End"
14203: validation18 = profile16.[End](1)
14204: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
14205: stepName = "profile16.Visible"
14206: profile16.Visible = False
14207: stepName = "doc.HoleDataCollection.Add"
14208: holedata19 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.005, 0.0, 0.0, 0.0, 0.0, 0)
14209: stepName = "helpers.BodyVolume"
14210: volume21 = BodyVolume(doc)
14211: stepName = "model.Holes.AddFinite"
14212: hole20 = model.Holes.AddFinite(profile16, 1, 0.006, holedata19)
14213: stepName = "helpers.CheckFeature"
14214: CheckFeature(doc, hole20, volume21, "change", "model.Holes.AddFinite", False)
            Case "F04d"
14216: stepName = "helpers.BasePlane"
14217: plane1 = BasePlane(doc, "XY")
14218: stepName = "doc.ProfileSets.Add"
14219: ps2 = doc.ProfileSets.Add()
14220: stepName = "ps2.Profiles.Add"
14221: profile3 = ps2.Profiles.Add(plane1)
14222: stepName = "profile3.Lines2d.AddBy2Points"
14223: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
14224: stepName = "profile3.Lines2d.AddBy2Points"
14225: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
14226: stepName = "profile3.Lines2d.AddBy2Points"
14227: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
14228: stepName = "profile3.Lines2d.AddBy2Points"
14229: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
14230: stepName = "profile3.Relations2d.AddKeypoint"
14231: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
14232: stepName = "profile3.Relations2d.AddKeypoint"
14233: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
14234: stepName = "profile3.Relations2d.AddKeypoint"
14235: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
14236: stepName = "profile3.Relations2d.AddKeypoint"
14237: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
14238: stepName = "profile3.Relations2d.AddFix"
14239: profile3.Relations2d.AddFix(line4)
14240: stepName = "profile3.Relations2d.AddFix"
14241: profile3.Relations2d.AddFix(line6)
14242: stepName = "profile3.Dimensions.Constraint"
14243: profile3.Dimensions.Constraint = False
14244: stepName = "profile3.Dimensions.AddLength"
14245: dimension8 = profile3.Dimensions.AddLength(line4)
14246: stepName = "profile3.Dimensions.AddLength"
14247: dimension9 = profile3.Dimensions.AddLength(line5)
14248: stepName = "profile3.End"
14249: validation10 = profile3.[End](12)
14250: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
14251: stepName = "profile3.Visible"
14252: profile3.Visible = False
14253: stepName = "helpers.BodyVolume"
14254: volume11 = BodyVolume(doc)
14255: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
14256: array308 = TypedArray("Profile", New Object() {profile3})
14257: model = doc.Models.AddFiniteExtrudedProtrusion(1, array308, PlaneSide(plane1, 2, 2), 0.01)
14258: stepName = "helpers.CheckFeature"
14259: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
14260: stepName = "model.ExtrudedProtrusions.Item"
14261: feature12 = model.ExtrudedProtrusions.Item(1)
14262: stepName = "helpers.FaceAt"
14263: face13 = FaceAt(model, 0.0, 0.0, 0.01, 0, 0, 1)
14264: stepName = "doc.RefPlanes.AddParallelByDistance"
14265: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
14266: stepName = "doc.ProfileSets.Add"
14267: ps15 = doc.ProfileSets.Add()
14268: stepName = "ps15.Profiles.Add"
14269: profile16 = ps15.Profiles.Add(plane14)
14270: stepName = "profile16.Holes2d.Add"
14271: point17 = profile16.Holes2d.Add(Coordinate(profile16, 0.0, 0.0, 0.01, 0), Coordinate(profile16, 0.0, 0.0, 0.01, 1))
14272: stepName = "profile16.End"
14273: validation18 = profile16.[End](1)
14274: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
14275: stepName = "profile16.Visible"
14276: profile16.Visible = False
14277: stepName = "doc.HoleDataCollection.Add"
14278: holedata19 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.005, 0.0, 0.0, 0.0, 0.0, 0)
14279: stepName = "helpers.FaceAt"
14280: face21 = FaceAt(model, 0.0, 0.0, 0.01, 0, 0, 1)
14281: stepName = "helpers.FaceAt"
14282: face22 = FaceAt(model, 0.0, 0.0, 0.0, 0, 0, -1)
14283: stepName = "helpers.BodyVolume"
14284: volume23 = BodyVolume(doc)
14285: stepName = "model.Holes.AddFromTo"
14286: hole20 = model.Holes.AddFromTo(profile16, face21, face22, holedata19)
14287: stepName = "helpers.CheckFeature"
14288: CheckFeature(doc, hole20, volume23, "change", "model.Holes.AddFromTo", False)
            Case "F04e"
14290: stepName = "helpers.BasePlane"
14291: plane1 = BasePlane(doc, "XY")
14292: stepName = "doc.ProfileSets.Add"
14293: ps2 = doc.ProfileSets.Add()
14294: stepName = "ps2.Profiles.Add"
14295: profile3 = ps2.Profiles.Add(plane1)
14296: stepName = "profile3.Lines2d.AddBy2Points"
14297: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
14298: stepName = "profile3.Lines2d.AddBy2Points"
14299: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
14300: stepName = "profile3.Lines2d.AddBy2Points"
14301: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
14302: stepName = "profile3.Lines2d.AddBy2Points"
14303: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
14304: stepName = "profile3.Relations2d.AddKeypoint"
14305: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
14306: stepName = "profile3.Relations2d.AddKeypoint"
14307: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
14308: stepName = "profile3.Relations2d.AddKeypoint"
14309: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
14310: stepName = "profile3.Relations2d.AddKeypoint"
14311: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
14312: stepName = "profile3.Relations2d.AddFix"
14313: profile3.Relations2d.AddFix(line4)
14314: stepName = "profile3.Relations2d.AddFix"
14315: profile3.Relations2d.AddFix(line6)
14316: stepName = "profile3.Dimensions.Constraint"
14317: profile3.Dimensions.Constraint = False
14318: stepName = "profile3.Dimensions.AddLength"
14319: dimension8 = profile3.Dimensions.AddLength(line4)
14320: stepName = "profile3.Dimensions.AddLength"
14321: dimension9 = profile3.Dimensions.AddLength(line5)
14322: stepName = "profile3.End"
14323: validation10 = profile3.[End](12)
14324: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
14325: stepName = "profile3.Visible"
14326: profile3.Visible = False
14327: stepName = "helpers.BodyVolume"
14328: volume11 = BodyVolume(doc)
14329: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
14330: array309 = TypedArray("Profile", New Object() {profile3})
14331: model = doc.Models.AddFiniteExtrudedProtrusion(1, array309, PlaneSide(plane1, 2, 2), 0.01)
14332: stepName = "helpers.CheckFeature"
14333: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
14334: stepName = "model.ExtrudedProtrusions.Item"
14335: feature12 = model.ExtrudedProtrusions.Item(1)
14336: stepName = "helpers.FaceAt"
14337: face13 = FaceAt(model, 0.0, 0.0, 0.01, 0, 0, 1)
14338: stepName = "doc.RefPlanes.AddParallelByDistance"
14339: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
14340: stepName = "doc.ProfileSets.Add"
14341: ps15 = doc.ProfileSets.Add()
14342: stepName = "ps15.Profiles.Add"
14343: profile16 = ps15.Profiles.Add(plane14)
14344: stepName = "profile16.Holes2d.Add"
14345: point17 = profile16.Holes2d.Add(Coordinate(profile16, 0.0, 0.0, 0.01, 0), Coordinate(profile16, 0.0, 0.0, 0.01, 1))
14346: stepName = "profile16.End"
14347: validation18 = profile16.[End](1)
14348: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
14349: stepName = "profile16.Visible"
14350: profile16.Visible = False
14351: stepName = "doc.HoleDataCollection.Add"
14352: holedata19 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.005, 0.0, 0.0, 0.0, 0.0, 118)
14353: stepName = "helpers.BodyVolume"
14354: volume21 = BodyVolume(doc)
14355: stepName = "model.Holes.AddFinite"
14356: hole20 = model.Holes.AddFinite(profile16, 1, 0.006, holedata19)
14357: stepName = "helpers.CheckFeature"
14358: CheckFeature(doc, hole20, volume21, "change", "model.Holes.AddFinite", False)
            Case "F10a"
14360: stepName = "helpers.ComponentFile"
14361: filename1 = ComponentFile(doc, "F10a-block")
14362: stepName = "doc.Occurrences.AddByFilename"
14363: occurrence2 = doc.Occurrences.AddByFilename(filename1)
14364: stepName = "helpers.ClearInitialRelations"
14365: ClearInitialRelations(occurrence2)
14366: stepName = "occurrence2.PutTransform"
14367: occurrence2.PutTransform(0, 0, 0, 0, 0, 0)
14368: stepName = "doc.Relations3d.AddGround"
14369: ground3 = doc.Relations3d.AddGround(occurrence2)
14370: stepName = "helpers.ComponentFile"
14371: filename4 = ComponentFile(doc, "F10a-pin")
14372: stepName = "doc.Occurrences.AddByFilename"
14373: occurrence5 = doc.Occurrences.AddByFilename(filename4)
14374: stepName = "helpers.ClearInitialRelations"
14375: ClearInitialRelations(occurrence5)
14376: stepName = "occurrence5.PutTransform"
14377: occurrence5.PutTransform(0, 0, 0, 0, 0, 0)
14378: stepName = "helpers.FusionJoint"
14379: FusionJoint(doc, occurrence2, occurrence5, "rigid", 0.0)
14380: stepName = "helpers.CheckAssembly"
14381: CheckAssembly(doc, 2, 4, 3)
            Case "F10b"
14383: stepName = "helpers.ComponentFile"
14384: filename1 = ComponentFile(doc, "F10b-block")
14385: stepName = "doc.Occurrences.AddByFilename"
14386: occurrence2 = doc.Occurrences.AddByFilename(filename1)
14387: stepName = "helpers.ClearInitialRelations"
14388: ClearInitialRelations(occurrence2)
14389: stepName = "occurrence2.PutTransform"
14390: occurrence2.PutTransform(0, 0, 0, 0, 0, 0)
14391: stepName = "doc.Relations3d.AddGround"
14392: ground3 = doc.Relations3d.AddGround(occurrence2)
14393: stepName = "helpers.ComponentFile"
14394: filename4 = ComponentFile(doc, "F10b-pin")
14395: stepName = "doc.Occurrences.AddByFilename"
14396: occurrence5 = doc.Occurrences.AddByFilename(filename4)
14397: stepName = "helpers.ClearInitialRelations"
14398: ClearInitialRelations(occurrence5)
14399: stepName = "occurrence5.PutTransform"
14400: occurrence5.PutTransform(0, 0, 0, 0, 0, 0)
14401: stepName = "helpers.FusionJoint"
14402: FusionJoint(doc, occurrence2, occurrence5, "revolute", 0.0)
14403: stepName = "helpers.CheckAssembly"
14404: CheckAssembly(doc, 2, 3, 2)
            Case "F10c"
14406: stepName = "helpers.ComponentFile"
14407: filename1 = ComponentFile(doc, "F10c-block")
14408: stepName = "doc.Occurrences.AddByFilename"
14409: occurrence2 = doc.Occurrences.AddByFilename(filename1)
14410: stepName = "helpers.ClearInitialRelations"
14411: ClearInitialRelations(occurrence2)
14412: stepName = "occurrence2.PutTransform"
14413: occurrence2.PutTransform(0, 0, 0, 0, 0, 0)
14414: stepName = "doc.Relations3d.AddGround"
14415: ground3 = doc.Relations3d.AddGround(occurrence2)
14416: stepName = "helpers.ComponentFile"
14417: filename4 = ComponentFile(doc, "F10c-pin")
14418: stepName = "doc.Occurrences.AddByFilename"
14419: occurrence5 = doc.Occurrences.AddByFilename(filename4)
14420: stepName = "helpers.ClearInitialRelations"
14421: ClearInitialRelations(occurrence5)
14422: stepName = "occurrence5.PutTransform"
14423: occurrence5.PutTransform(0, 0, 0, 0, 0, 0)
14424: stepName = "helpers.FusionJoint"
14425: FusionJoint(doc, occurrence2, occurrence5, "slider", 0.0)
14426: stepName = "helpers.CheckAssembly"
14427: CheckAssembly(doc, 2, 3, 2)
            Case "F10d"
14429: stepName = "helpers.ComponentFile"
14430: filename1 = ComponentFile(doc, "F10d-block")
14431: stepName = "doc.Occurrences.AddByFilename"
14432: occurrence2 = doc.Occurrences.AddByFilename(filename1)
14433: stepName = "helpers.ClearInitialRelations"
14434: ClearInitialRelations(occurrence2)
14435: stepName = "occurrence2.PutTransform"
14436: occurrence2.PutTransform(0, 0, 0, 0, 0, 0)
14437: stepName = "doc.Relations3d.AddGround"
14438: ground3 = doc.Relations3d.AddGround(occurrence2)
14439: stepName = "helpers.ComponentFile"
14440: filename4 = ComponentFile(doc, "F10d-pin")
14441: stepName = "doc.Occurrences.AddByFilename"
14442: occurrence5 = doc.Occurrences.AddByFilename(filename4)
14443: stepName = "helpers.ClearInitialRelations"
14444: ClearInitialRelations(occurrence5)
14445: stepName = "occurrence5.PutTransform"
14446: occurrence5.PutTransform(0, 0, 0, 0, 0, 0)
14447: stepName = "helpers.FusionJoint"
14448: FusionJoint(doc, occurrence2, occurrence5, "rigid", 0.0)
14449: stepName = "ground3.Delete"
14450: ground3.Delete()
14451: stepName = "helpers.CheckAssembly"
14452: CheckAssembly(doc, 2, 3, 3)
            Case "F10e"
14454: stepName = "helpers.ComponentFile"
14455: filename1 = ComponentFile(doc, "F10e-block")
14456: stepName = "doc.Occurrences.AddByFilename"
14457: occurrence2 = doc.Occurrences.AddByFilename(filename1)
14458: stepName = "helpers.ClearInitialRelations"
14459: ClearInitialRelations(occurrence2)
14460: stepName = "occurrence2.PutTransform"
14461: occurrence2.PutTransform(0, 0, 0, 0, 0, 0)
14462: stepName = "doc.Relations3d.AddGround"
14463: ground3 = doc.Relations3d.AddGround(occurrence2)
14464: stepName = "helpers.ComponentFile"
14465: filename4 = ComponentFile(doc, "F10e-pin")
14466: stepName = "doc.Occurrences.AddByFilename"
14467: occurrence5 = doc.Occurrences.AddByFilename(filename4)
14468: stepName = "helpers.ClearInitialRelations"
14469: ClearInitialRelations(occurrence5)
14470: stepName = "occurrence5.PutTransform"
14471: occurrence5.PutTransform(0, 0, 0, 0, 0, 0)
14472: stepName = "helpers.FusionJoint"
14473: FusionJoint(doc, occurrence2, occurrence5, "rigid", 0.0)
14474: stepName = "occurrence5.Visible"
14475: occurrence5.Visible = False
14476: stepName = "helpers.CheckAssembly"
14477: CheckAssembly(doc, 2, 4, 3)
            Case "F10f"
14479: stepName = "helpers.ComponentFile"
14480: filename1 = ComponentFile(doc, "F10f-block")
14481: stepName = "doc.Occurrences.AddByFilename"
14482: occurrence2 = doc.Occurrences.AddByFilename(filename1)
14483: stepName = "helpers.ClearInitialRelations"
14484: ClearInitialRelations(occurrence2)
14485: stepName = "occurrence2.PutTransform"
14486: occurrence2.PutTransform(0, 0, 0, 0, 0, 0)
14487: stepName = "doc.Relations3d.AddGround"
14488: ground3 = doc.Relations3d.AddGround(occurrence2)
14489: stepName = "helpers.ComponentFile"
14490: filename4 = ComponentFile(doc, "F10f-pin")
14491: stepName = "doc.Occurrences.AddByFilename"
14492: occurrence5 = doc.Occurrences.AddByFilename(filename4)
14493: stepName = "helpers.ClearInitialRelations"
14494: ClearInitialRelations(occurrence5)
14495: stepName = "occurrence5.PutTransform"
14496: occurrence5.PutTransform(0, 0, 0, 0, 0, 0)
14497: stepName = "helpers.FusionJoint"
14498: FusionJoint(doc, occurrence2, occurrence5, "slider", 0.0)
14499: stepName = "helpers.DriveJoint"
14500: DriveJoint(occurrence5, "slider", 0.005, 0)
14501: stepName = "helpers.CheckAssembly"
14502: CheckAssembly(doc, 2, 3, 2)
            Case "F10g"
14504: stepName = "helpers.ComponentFile"
14505: filename1 = ComponentFile(doc, "F10g-block")
14506: stepName = "doc.Occurrences.AddByFilename"
14507: occurrence2 = doc.Occurrences.AddByFilename(filename1)
14508: stepName = "helpers.ClearInitialRelations"
14509: ClearInitialRelations(occurrence2)
14510: stepName = "occurrence2.PutTransform"
14511: occurrence2.PutTransform(0, 0, 0, 0, 0, 0)
14512: stepName = "doc.Relations3d.AddGround"
14513: ground3 = doc.Relations3d.AddGround(occurrence2)
14514: stepName = "helpers.ComponentFile"
14515: filename4 = ComponentFile(doc, "F10g-pin")
14516: stepName = "doc.Occurrences.AddByFilename"
14517: occurrence5 = doc.Occurrences.AddByFilename(filename4)
14518: stepName = "helpers.ClearInitialRelations"
14519: ClearInitialRelations(occurrence5)
14520: stepName = "occurrence5.PutTransform"
14521: occurrence5.PutTransform(0, 0, 0, 0, 0, 0)
14522: stepName = "helpers.FusionJoint"
14523: FusionJoint(doc, occurrence2, occurrence5, "revolute", 0.0)
14524: stepName = "helpers.DriveJoint"
14525: DriveJoint(occurrence5, "revolute", 0.0, 90)
14526: stepName = "helpers.CheckAssembly"
14527: CheckAssembly(doc, 2, 3, 2)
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
14541: stepName = "helpers.BasePlane"
14542: plane1 = BasePlane(doc, "XZ")
14543: stepName = "doc.ProfileSets.Add"
14544: ps2 = doc.ProfileSets.Add()
14545: stepName = "ps2.Profiles.Add"
14546: profile3 = ps2.Profiles.Add(plane1)
14547: stepName = "profile3.Lines2d.AddBy2Points"
14548: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.04, 0.0, 0.0, 0), Coordinate(profile3, 0.04, 0.0, 0.0, 1))
14549: stepName = "profile3.Dimensions.Constraint"
14550: profile3.Dimensions.Constraint = False
14551: stepName = "profile3.Dimensions.AddLength"
14552: dimension5 = profile3.Dimensions.AddLength(line4)
14553: stepName = "profile3.Lines2d.AddBy2Points"
14554: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.04, 0.0, 0.0, 0), Coordinate(profile3, 0.04, 0.0, 0.0, 1), Coordinate(profile3, 0.04, 0.0, 0.005, 0), Coordinate(profile3, 0.04, 0.0, 0.005, 1))
14555: stepName = "profile3.Dimensions.Constraint"
14556: profile3.Dimensions.Constraint = False
14557: stepName = "profile3.Dimensions.AddLength"
14558: dimension7 = profile3.Dimensions.AddLength(line6)
14559: stepName = "profile3.Lines2d.AddBy2Points"
14560: line8 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.04, 0.0, 0.005, 0), Coordinate(profile3, 0.04, 0.0, 0.005, 1), Coordinate(profile3, 0.005, 0.0, 0.005, 0), Coordinate(profile3, 0.005, 0.0, 0.005, 1))
14561: stepName = "profile3.Dimensions.Constraint"
14562: profile3.Dimensions.Constraint = False
14563: stepName = "profile3.Dimensions.AddLength"
14564: dimension9 = profile3.Dimensions.AddLength(line8)
14565: stepName = "profile3.Lines2d.AddBy2Points"
14566: line10 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.005, 0.0, 0.005, 0), Coordinate(profile3, 0.005, 0.0, 0.005, 1), Coordinate(profile3, 0.005, 0.0, 0.03, 0), Coordinate(profile3, 0.005, 0.0, 0.03, 1))
14567: stepName = "profile3.Dimensions.Constraint"
14568: profile3.Dimensions.Constraint = False
14569: stepName = "profile3.Dimensions.AddLength"
14570: dimension11 = profile3.Dimensions.AddLength(line10)
14571: stepName = "profile3.Lines2d.AddBy2Points"
14572: line12 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.005, 0.0, 0.03, 0), Coordinate(profile3, 0.005, 0.0, 0.03, 1), Coordinate(profile3, 0.0, 0.0, 0.03, 0), Coordinate(profile3, 0.0, 0.0, 0.03, 1))
14573: stepName = "profile3.Dimensions.Constraint"
14574: profile3.Dimensions.Constraint = False
14575: stepName = "profile3.Dimensions.AddLength"
14576: dimension13 = profile3.Dimensions.AddLength(line12)
14577: stepName = "profile3.Lines2d.AddBy2Points"
14578: line14 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.03, 0), Coordinate(profile3, 0.0, 0.0, 0.03, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
14579: stepName = "profile3.Dimensions.Constraint"
14580: profile3.Dimensions.Constraint = False
14581: stepName = "profile3.Dimensions.AddLength"
14582: dimension15 = profile3.Dimensions.AddLength(line14)
14583: stepName = "profile3.Relations2d.AddKeypoint"
14584: profile3.Relations2d.AddKeypoint(line4, 1, line6, 0)
14585: stepName = "profile3.Relations2d.AddKeypoint"
14586: profile3.Relations2d.AddKeypoint(line6, 1, line8, 0)
14587: stepName = "profile3.Relations2d.AddKeypoint"
14588: profile3.Relations2d.AddKeypoint(line8, 1, line10, 0)
14589: stepName = "profile3.Relations2d.AddKeypoint"
14590: profile3.Relations2d.AddKeypoint(line10, 1, line12, 0)
14591: stepName = "profile3.Relations2d.AddKeypoint"
14592: profile3.Relations2d.AddKeypoint(line12, 1, line14, 0)
14593: stepName = "profile3.Relations2d.AddFix"
14594: profile3.Relations2d.AddFix(line4)
14595: stepName = "profile3.End"
14596: validation16 = profile3.[End](12)
14597: If CInt(validation16) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation16))
14598: stepName = "profile3.Visible"
14599: profile3.Visible = False
14600: stepName = "helpers.BodyVolume"
14601: volume17 = BodyVolume(doc)
14602: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
14603: array310 = TypedArray("Profile", New Object() {profile3})
14604: model = doc.Models.AddFiniteExtrudedProtrusion(1, array310, PlaneSide(plane1, 1, 2), 0.03)
14605: stepName = "helpers.CheckFeature"
14606: CheckFeature(doc, model, volume17, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
14607: stepName = "model.ExtrudedProtrusions.Item"
14608: feature18 = model.ExtrudedProtrusions.Item(1)
14609: stepName = "helpers.FaceAt"
14610: face19 = FaceAt(model, 0.025, 0.015, 0.005, 0, 0, 1)
14611: stepName = "doc.RefPlanes.AddParallelByDistance"
14612: plane20 = doc.RefPlanes.AddParallelByDistance(face19, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
14613: stepName = "doc.ProfileSets.Add"
14614: ps21 = doc.ProfileSets.Add()
14615: stepName = "ps21.Profiles.Add"
14616: profile22 = ps21.Profiles.Add(plane20)
14617: stepName = "profile22.Holes2d.Add"
14618: point23 = profile22.Holes2d.Add(Coordinate(profile22, 0.025, 0.015, 0.005, 0), Coordinate(profile22, 0.025, 0.015, 0.005, 1))
14619: stepName = "profile22.End"
14620: validation24 = profile22.[End](1)
14621: If CInt(validation24) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation24))
14622: stepName = "profile22.Visible"
14623: profile22.Visible = False
14624: stepName = "doc.HoleDataCollection.Add"
14625: holedata25 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.006, 0.0, 0.0, 0.0, 0.0, 0)
14626: stepName = "helpers.BodyVolume"
14627: volume27 = BodyVolume(doc)
14628: stepName = "model.Holes.AddThroughAll"
14629: hole26 = model.Holes.AddThroughAll(profile22, 1, holedata25)
14630: stepName = "helpers.CheckFeature"
14631: CheckFeature(doc, hole26, volume27, "change", "model.Holes.AddThroughAll", False)
            Case "D05a"
            Case "D06a"
14634: stepName = "helpers.BasePlane"
14635: plane1 = BasePlane(doc, "XY")
14636: stepName = "doc.ProfileSets.Add"
14637: ps2 = doc.ProfileSets.Add()
14638: stepName = "ps2.Profiles.Add"
14639: profile3 = ps2.Profiles.Add(plane1)
14640: stepName = "profile3.Lines2d.AddBy2Points"
14641: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.06, 0.0, 0.0, 0), Coordinate(profile3, 0.06, 0.0, 0.0, 1))
14642: stepName = "profile3.Dimensions.Constraint"
14643: profile3.Dimensions.Constraint = False
14644: stepName = "profile3.Dimensions.AddLength"
14645: dimension5 = profile3.Dimensions.AddLength(line4)
14646: stepName = "profile3.Lines2d.AddBy2Points"
14647: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.06, 0.0, 0.0, 0), Coordinate(profile3, 0.06, 0.0, 0.0, 1), Coordinate(profile3, 0.06, 0.02, 0.0, 0), Coordinate(profile3, 0.06, 0.02, 0.0, 1))
14648: stepName = "profile3.Dimensions.Constraint"
14649: profile3.Dimensions.Constraint = False
14650: stepName = "profile3.Dimensions.AddLength"
14651: dimension7 = profile3.Dimensions.AddLength(line6)
14652: stepName = "profile3.Lines2d.AddBy2Points"
14653: line8 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.06, 0.02, 0.0, 0), Coordinate(profile3, 0.06, 0.02, 0.0, 1), Coordinate(profile3, 0.04, 0.04, 0.0, 0), Coordinate(profile3, 0.04, 0.04, 0.0, 1))
14654: stepName = "profile3.Dimensions.Constraint"
14655: profile3.Dimensions.Constraint = False
14656: stepName = "profile3.Dimensions.AddLength"
14657: dimension9 = profile3.Dimensions.AddLength(line8)
14658: stepName = "profile3.Lines2d.AddBy2Points"
14659: line10 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.04, 0.04, 0.0, 0), Coordinate(profile3, 0.04, 0.04, 0.0, 1), Coordinate(profile3, 0.0, 0.04, 0.0, 0), Coordinate(profile3, 0.0, 0.04, 0.0, 1))
14660: stepName = "profile3.Dimensions.Constraint"
14661: profile3.Dimensions.Constraint = False
14662: stepName = "profile3.Dimensions.AddLength"
14663: dimension11 = profile3.Dimensions.AddLength(line10)
14664: stepName = "profile3.Lines2d.AddBy2Points"
14665: line12 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.04, 0.0, 0), Coordinate(profile3, 0.0, 0.04, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
14666: stepName = "profile3.Dimensions.Constraint"
14667: profile3.Dimensions.Constraint = False
14668: stepName = "profile3.Dimensions.AddLength"
14669: dimension13 = profile3.Dimensions.AddLength(line12)
14670: stepName = "profile3.Relations2d.AddKeypoint"
14671: profile3.Relations2d.AddKeypoint(line4, 1, line6, 0)
14672: stepName = "profile3.Relations2d.AddKeypoint"
14673: profile3.Relations2d.AddKeypoint(line6, 1, line8, 0)
14674: stepName = "profile3.Relations2d.AddKeypoint"
14675: profile3.Relations2d.AddKeypoint(line8, 1, line10, 0)
14676: stepName = "profile3.Relations2d.AddKeypoint"
14677: profile3.Relations2d.AddKeypoint(line10, 1, line12, 0)
14678: stepName = "profile3.Relations2d.AddFix"
14679: profile3.Relations2d.AddFix(line4)
14680: stepName = "profile3.End"
14681: validation14 = profile3.[End](12)
14682: If CInt(validation14) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation14))
14683: stepName = "profile3.Visible"
14684: profile3.Visible = False
14685: stepName = "helpers.BodyVolume"
14686: volume15 = BodyVolume(doc)
14687: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
14688: array311 = TypedArray("Profile", New Object() {profile3})
14689: model = doc.Models.AddFiniteExtrudedProtrusion(1, array311, PlaneSide(plane1, 2, 2), 0.01)
14690: stepName = "helpers.CheckFeature"
14691: CheckFeature(doc, model, volume15, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
14692: stepName = "model.ExtrudedProtrusions.Item"
14693: feature16 = model.ExtrudedProtrusions.Item(1)
14694: stepName = "helpers.FaceAt"
14695: face17 = FaceAt(model, 0.02, 0.02, 0.01, 0, 0, 1)
14696: stepName = "doc.RefPlanes.AddParallelByDistance"
14697: plane18 = doc.RefPlanes.AddParallelByDistance(face17, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
14698: stepName = "doc.ProfileSets.Add"
14699: ps19 = doc.ProfileSets.Add()
14700: stepName = "ps19.Profiles.Add"
14701: profile20 = ps19.Profiles.Add(plane18)
14702: stepName = "profile20.Holes2d.Add"
14703: point21 = profile20.Holes2d.Add(Coordinate(profile20, 0.02, 0.02, 0.01, 0), Coordinate(profile20, 0.02, 0.02, 0.01, 1))
14704: stepName = "profile20.End"
14705: validation22 = profile20.[End](1)
14706: If CInt(validation22) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation22))
14707: stepName = "profile20.Visible"
14708: profile20.Visible = False
14709: stepName = "doc.HoleDataCollection.Add"
14710: holedata23 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.01, 0.0, 0.0, 0.0, 0.0, 0)
14711: stepName = "helpers.BodyVolume"
14712: volume25 = BodyVolume(doc)
14713: stepName = "model.Holes.AddThroughAll"
14714: hole24 = model.Holes.AddThroughAll(profile20, 1, holedata23)
14715: stepName = "helpers.CheckFeature"
14716: CheckFeature(doc, hole24, volume25, "change", "model.Holes.AddThroughAll", False)
            Case "D08a"
            Case "D08b"
            Case "D09a"
            Case "D09b"
            Case "A12a/A12-sub"
14722: stepName = "helpers.Dependency"
14723: filename1 = Dependency("P01a")
14724: stepName = "doc.Occurrences.AddByFilename"
14725: occurrence2 = doc.Occurrences.AddByFilename(filename1)
14726: stepName = "helpers.ClearInitialRelations"
14727: ClearInitialRelations(occurrence2)
14728: stepName = "occurrence2.PutTransform"
14729: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
14730: stepName = "doc.Relations3d.AddGround"
14731: ground3 = doc.Relations3d.AddGround(occurrence2)
14732: stepName = "helpers.Dependency"
14733: filename4 = Dependency("P16a")
14734: stepName = "doc.Occurrences.AddByFilename"
14735: occurrence5 = doc.Occurrences.AddByFilename(filename4)
14736: stepName = "helpers.ClearInitialRelations"
14737: ClearInitialRelations(occurrence5)
14738: stepName = "occurrence5.PutTransform"
14739: occurrence5.PutTransform(0.0, 0.0, 0.01, 0, 0, 0)
14740: stepName = "doc.Relations3d.AddGround"
14741: ground6 = doc.Relations3d.AddGround(occurrence5)
14742: stepName = "helpers.CheckAssembly"
14743: CheckAssembly(doc, 2, 2, 0)
            Case "A12b/A12-sub"
14745: stepName = "helpers.Dependency"
14746: filename1 = Dependency("P01a")
14747: stepName = "doc.Occurrences.AddByFilename"
14748: occurrence2 = doc.Occurrences.AddByFilename(filename1)
14749: stepName = "helpers.ClearInitialRelations"
14750: ClearInitialRelations(occurrence2)
14751: stepName = "occurrence2.PutTransform"
14752: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
14753: stepName = "doc.Relations3d.AddGround"
14754: ground3 = doc.Relations3d.AddGround(occurrence2)
14755: stepName = "helpers.Dependency"
14756: filename4 = Dependency("P16a")
14757: stepName = "doc.Occurrences.AddByFilename"
14758: occurrence5 = doc.Occurrences.AddByFilename(filename4)
14759: stepName = "helpers.ClearInitialRelations"
14760: ClearInitialRelations(occurrence5)
14761: stepName = "occurrence5.PutTransform"
14762: occurrence5.PutTransform(0.0, 0.0, 0.01, 0, 0, 0)
14763: stepName = "doc.Relations3d.AddGround"
14764: ground6 = doc.Relations3d.AddGround(occurrence5)
14765: stepName = "helpers.CheckAssembly"
14766: CheckAssembly(doc, 2, 2, 0)
            Case "A12c/A12-sub"
14768: stepName = "helpers.Dependency"
14769: filename1 = Dependency("P01a")
14770: stepName = "doc.Occurrences.AddByFilename"
14771: occurrence2 = doc.Occurrences.AddByFilename(filename1)
14772: stepName = "helpers.ClearInitialRelations"
14773: ClearInitialRelations(occurrence2)
14774: stepName = "occurrence2.PutTransform"
14775: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
14776: stepName = "doc.Relations3d.AddGround"
14777: ground3 = doc.Relations3d.AddGround(occurrence2)
14778: stepName = "helpers.Dependency"
14779: filename4 = Dependency("P16a")
14780: stepName = "doc.Occurrences.AddByFilename"
14781: occurrence5 = doc.Occurrences.AddByFilename(filename4)
14782: stepName = "helpers.ClearInitialRelations"
14783: ClearInitialRelations(occurrence5)
14784: stepName = "occurrence5.PutTransform"
14785: occurrence5.PutTransform(0.0, 0.0, 0.01, 0, 0, 0)
14786: stepName = "doc.Relations3d.AddGround"
14787: ground6 = doc.Relations3d.AddGround(occurrence5)
14788: stepName = "helpers.CheckAssembly"
14789: CheckAssembly(doc, 2, 2, 0)
            Case "A13a/A13-pair"
14791: stepName = "helpers.Dependency"
14792: filename1 = Dependency("P01a")
14793: stepName = "doc.Occurrences.AddByFilename"
14794: occurrence2 = doc.Occurrences.AddByFilename(filename1)
14795: stepName = "helpers.ClearInitialRelations"
14796: ClearInitialRelations(occurrence2)
14797: stepName = "occurrence2.PutTransform"
14798: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
14799: stepName = "doc.Relations3d.AddGround"
14800: ground3 = doc.Relations3d.AddGround(occurrence2)
14801: stepName = "helpers.Dependency"
14802: filename4 = Dependency("P16a")
14803: stepName = "doc.Occurrences.AddByFilename"
14804: occurrence5 = doc.Occurrences.AddByFilename(filename4)
14805: stepName = "helpers.ClearInitialRelations"
14806: ClearInitialRelations(occurrence5)
14807: stepName = "occurrence5.PutTransform"
14808: occurrence5.PutTransform(0.0, 0.0, 0.01, 0, 0, 0)
14809: stepName = "doc.Relations3d.AddGround"
14810: ground6 = doc.Relations3d.AddGround(occurrence5)
14811: stepName = "helpers.CheckAssembly"
14812: CheckAssembly(doc, 2, 2, 0)
            Case "A13a/A13-mid"
14814: stepName = "helpers.Dependency"
14815: filename1 = Dependency("P02a")
14816: stepName = "doc.Occurrences.AddByFilename"
14817: occurrence2 = doc.Occurrences.AddByFilename(filename1)
14818: stepName = "helpers.ClearInitialRelations"
14819: ClearInitialRelations(occurrence2)
14820: stepName = "occurrence2.PutTransform"
14821: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
14822: stepName = "doc.Relations3d.AddGround"
14823: ground3 = doc.Relations3d.AddGround(occurrence2)
14824: stepName = "helpers.SubAssemblyFile"
14825: filename4 = SubAssemblyFile(doc, "A13a/A13-pair", "A13-pair")
14826: stepName = "doc.Occurrences.AddByFilename"
14827: occurrence5 = doc.Occurrences.AddByFilename(filename4)
14828: stepName = "helpers.ClearInitialRelations"
14829: ClearInitialRelations(occurrence5)
14830: stepName = "occurrence5.PutTransform"
14831: occurrence5.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
14832: stepName = "doc.Relations3d.AddGround"
14833: ground6 = doc.Relations3d.AddGround(occurrence5)
14834: stepName = "helpers.CheckAssembly"
14835: CheckAssembly(doc, 2, 2, 0)
            Case "A13b/A13-pair"
14837: stepName = "helpers.Dependency"
14838: filename1 = Dependency("P01a")
14839: stepName = "doc.Occurrences.AddByFilename"
14840: occurrence2 = doc.Occurrences.AddByFilename(filename1)
14841: stepName = "helpers.ClearInitialRelations"
14842: ClearInitialRelations(occurrence2)
14843: stepName = "occurrence2.PutTransform"
14844: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
14845: stepName = "doc.Relations3d.AddGround"
14846: ground3 = doc.Relations3d.AddGround(occurrence2)
14847: stepName = "helpers.Dependency"
14848: filename4 = Dependency("P16a")
14849: stepName = "doc.Occurrences.AddByFilename"
14850: occurrence5 = doc.Occurrences.AddByFilename(filename4)
14851: stepName = "helpers.ClearInitialRelations"
14852: ClearInitialRelations(occurrence5)
14853: stepName = "occurrence5.PutTransform"
14854: occurrence5.PutTransform(0.0, 0.0, 0.01, 0, 0, 0)
14855: stepName = "doc.Relations3d.AddGround"
14856: ground6 = doc.Relations3d.AddGround(occurrence5)
14857: stepName = "helpers.CheckAssembly"
14858: CheckAssembly(doc, 2, 2, 0)
            Case "A13b/A13-mid"
14860: stepName = "helpers.Dependency"
14861: filename1 = Dependency("P02a")
14862: stepName = "doc.Occurrences.AddByFilename"
14863: occurrence2 = doc.Occurrences.AddByFilename(filename1)
14864: stepName = "helpers.ClearInitialRelations"
14865: ClearInitialRelations(occurrence2)
14866: stepName = "occurrence2.PutTransform"
14867: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
14868: stepName = "doc.Relations3d.AddGround"
14869: ground3 = doc.Relations3d.AddGround(occurrence2)
14870: stepName = "helpers.SubAssemblyFile"
14871: filename4 = SubAssemblyFile(doc, "A13b/A13-pair", "A13-pair")
14872: stepName = "doc.Occurrences.AddByFilename"
14873: occurrence5 = doc.Occurrences.AddByFilename(filename4)
14874: stepName = "helpers.ClearInitialRelations"
14875: ClearInitialRelations(occurrence5)
14876: stepName = "occurrence5.PutTransform"
14877: occurrence5.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
14878: stepName = "doc.Relations3d.AddGround"
14879: ground6 = doc.Relations3d.AddGround(occurrence5)
14880: stepName = "helpers.CheckAssembly"
14881: CheckAssembly(doc, 2, 2, 0)
            Case "A21a/A21-pair"
14883: stepName = "helpers.Dependency"
14884: filename1 = Dependency("P01a")
14885: stepName = "doc.Occurrences.AddByFilename"
14886: occurrence2 = doc.Occurrences.AddByFilename(filename1)
14887: stepName = "helpers.ClearInitialRelations"
14888: ClearInitialRelations(occurrence2)
14889: stepName = "occurrence2.PutTransform"
14890: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
14891: stepName = "doc.Relations3d.AddGround"
14892: ground3 = doc.Relations3d.AddGround(occurrence2)
14893: stepName = "helpers.Dependency"
14894: filename4 = Dependency("P16a")
14895: stepName = "doc.Occurrences.AddByFilename"
14896: occurrence5 = doc.Occurrences.AddByFilename(filename4)
14897: stepName = "helpers.ClearInitialRelations"
14898: ClearInitialRelations(occurrence5)
14899: stepName = "occurrence5.PutTransform"
14900: occurrence5.PutTransform(0.0, 0.0, 0.01, 0, 0, 0)
14901: stepName = "doc.Relations3d.AddGround"
14902: ground6 = doc.Relations3d.AddGround(occurrence5)
14903: stepName = "helpers.CheckAssembly"
14904: CheckAssembly(doc, 2, 2, 0)
            Case "A21b/A21-pair"
14906: stepName = "helpers.Dependency"
14907: filename1 = Dependency("P01a")
14908: stepName = "doc.Occurrences.AddByFilename"
14909: occurrence2 = doc.Occurrences.AddByFilename(filename1)
14910: stepName = "helpers.ClearInitialRelations"
14911: ClearInitialRelations(occurrence2)
14912: stepName = "occurrence2.PutTransform"
14913: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
14914: stepName = "doc.Relations3d.AddGround"
14915: ground3 = doc.Relations3d.AddGround(occurrence2)
14916: stepName = "helpers.Dependency"
14917: filename4 = Dependency("P16a")
14918: stepName = "doc.Occurrences.AddByFilename"
14919: occurrence5 = doc.Occurrences.AddByFilename(filename4)
14920: stepName = "helpers.ClearInitialRelations"
14921: ClearInitialRelations(occurrence5)
14922: stepName = "occurrence5.PutTransform"
14923: occurrence5.PutTransform(0.0, 0.0, 0.01, 0, 0, 0)
14924: stepName = "doc.Relations3d.AddGround"
14925: ground6 = doc.Relations3d.AddGround(occurrence5)
14926: stepName = "helpers.CheckAssembly"
14927: CheckAssembly(doc, 2, 2, 0)
            Case "A21c/A21-pair"
14929: stepName = "helpers.Dependency"
14930: filename1 = Dependency("P01a")
14931: stepName = "doc.Occurrences.AddByFilename"
14932: occurrence2 = doc.Occurrences.AddByFilename(filename1)
14933: stepName = "helpers.ClearInitialRelations"
14934: ClearInitialRelations(occurrence2)
14935: stepName = "occurrence2.PutTransform"
14936: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
14937: stepName = "doc.Relations3d.AddGround"
14938: ground3 = doc.Relations3d.AddGround(occurrence2)
14939: stepName = "helpers.Dependency"
14940: filename4 = Dependency("P16a")
14941: stepName = "doc.Occurrences.AddByFilename"
14942: occurrence5 = doc.Occurrences.AddByFilename(filename4)
14943: stepName = "helpers.ClearInitialRelations"
14944: ClearInitialRelations(occurrence5)
14945: stepName = "occurrence5.PutTransform"
14946: occurrence5.PutTransform(0.0, 0.0, 0.01, 0, 0, 0)
14947: stepName = "doc.Relations3d.AddGround"
14948: ground6 = doc.Relations3d.AddGround(occurrence5)
14949: stepName = "helpers.CheckAssembly"
14950: CheckAssembly(doc, 2, 2, 0)
            Case "A22a/A21-pair"
14952: stepName = "helpers.Dependency"
14953: filename1 = Dependency("P01a")
14954: stepName = "doc.Occurrences.AddByFilename"
14955: occurrence2 = doc.Occurrences.AddByFilename(filename1)
14956: stepName = "helpers.ClearInitialRelations"
14957: ClearInitialRelations(occurrence2)
14958: stepName = "occurrence2.PutTransform"
14959: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
14960: stepName = "doc.Relations3d.AddGround"
14961: ground3 = doc.Relations3d.AddGround(occurrence2)
14962: stepName = "helpers.Dependency"
14963: filename4 = Dependency("P16a")
14964: stepName = "doc.Occurrences.AddByFilename"
14965: occurrence5 = doc.Occurrences.AddByFilename(filename4)
14966: stepName = "helpers.ClearInitialRelations"
14967: ClearInitialRelations(occurrence5)
14968: stepName = "occurrence5.PutTransform"
14969: occurrence5.PutTransform(0.0, 0.0, 0.01, 0, 0, 0)
14970: stepName = "doc.Relations3d.AddGround"
14971: ground6 = doc.Relations3d.AddGround(occurrence5)
14972: stepName = "helpers.CheckAssembly"
14973: CheckAssembly(doc, 2, 2, 0)
            Case "A22b/A21-pair"
14975: stepName = "helpers.Dependency"
14976: filename1 = Dependency("P01a")
14977: stepName = "doc.Occurrences.AddByFilename"
14978: occurrence2 = doc.Occurrences.AddByFilename(filename1)
14979: stepName = "helpers.ClearInitialRelations"
14980: ClearInitialRelations(occurrence2)
14981: stepName = "occurrence2.PutTransform"
14982: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
14983: stepName = "doc.Relations3d.AddGround"
14984: ground3 = doc.Relations3d.AddGround(occurrence2)
14985: stepName = "helpers.Dependency"
14986: filename4 = Dependency("P16a")
14987: stepName = "doc.Occurrences.AddByFilename"
14988: occurrence5 = doc.Occurrences.AddByFilename(filename4)
14989: stepName = "helpers.ClearInitialRelations"
14990: ClearInitialRelations(occurrence5)
14991: stepName = "occurrence5.PutTransform"
14992: occurrence5.PutTransform(0.0, 0.0, 0.01, 0, 0, 0)
14993: stepName = "doc.Relations3d.AddGround"
14994: ground6 = doc.Relations3d.AddGround(occurrence5)
14995: stepName = "helpers.CheckAssembly"
14996: CheckAssembly(doc, 2, 2, 0)
            Case "A24a/A24-pair"
14998: stepName = "helpers.Dependency"
14999: filename1 = Dependency("P01a")
15000: stepName = "doc.Occurrences.AddByFilename"
15001: occurrence2 = doc.Occurrences.AddByFilename(filename1)
15002: stepName = "helpers.ClearInitialRelations"
15003: ClearInitialRelations(occurrence2)
15004: stepName = "occurrence2.PutTransform"
15005: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
15006: stepName = "doc.Relations3d.AddGround"
15007: ground3 = doc.Relations3d.AddGround(occurrence2)
15008: stepName = "helpers.Dependency"
15009: filename4 = Dependency("P16a")
15010: stepName = "doc.Occurrences.AddByFilename"
15011: occurrence5 = doc.Occurrences.AddByFilename(filename4)
15012: stepName = "helpers.ClearInitialRelations"
15013: ClearInitialRelations(occurrence5)
15014: stepName = "occurrence5.PutTransform"
15015: occurrence5.PutTransform(0.0, 0.0, 0.01, 0, 0, 0)
15016: stepName = "occurrence5.OccurrenceDocument.Models.Item"
15017: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
15018: stepName = "helpers.FaceAt"
15019: face7 = FaceAt(componentmodel6, 0.0, 0.0, 0.0, 0, 0, -1)
15020: stepName = "doc.CreateReference"
15021: reference8 = doc.CreateReference(occurrence5, face7)
15022: stepName = "occurrence2.OccurrenceDocument.Models.Item"
15023: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
15024: stepName = "helpers.FaceAt"
15025: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.01, 0, 0, 1)
15026: stepName = "doc.CreateReference"
15027: reference11 = doc.CreateReference(occurrence2, face10)
15028: stepName = "doc.Relations3d.AddPlanar"
15029: array312 = TypedArray("Double", New Object() {0.0, 0.0, 0.0})
15030: array313 = TypedArray("Double", New Object() {0.0, 0.0, 0.01})
15031: relation12 = doc.Relations3d.AddPlanar(reference8, reference11, False, array312, array313)
15032: stepName = "relation12.FixedOffset"
15033: relation12.FixedOffset = True
15034: stepName = "relation12.Offset"
15035: relation12.Offset = 0.0
15036: stepName = "relation12.NormalsAligned"
15037: relation12.NormalsAligned = False
15038: stepName = "helpers.CheckJoint"
15039: CheckJoint(relation12, "planar", 0.0, 0.0, False)
15040: stepName = "helpers.CheckAssembly"
15041: CheckAssembly(doc, 2, 2, 1)
            Case "A24b/A24-pair"
15043: stepName = "helpers.Dependency"
15044: filename1 = Dependency("P01a")
15045: stepName = "doc.Occurrences.AddByFilename"
15046: occurrence2 = doc.Occurrences.AddByFilename(filename1)
15047: stepName = "helpers.ClearInitialRelations"
15048: ClearInitialRelations(occurrence2)
15049: stepName = "occurrence2.PutTransform"
15050: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
15051: stepName = "doc.Relations3d.AddGround"
15052: ground3 = doc.Relations3d.AddGround(occurrence2)
15053: stepName = "helpers.Dependency"
15054: filename4 = Dependency("P16a")
15055: stepName = "doc.Occurrences.AddByFilename"
15056: occurrence5 = doc.Occurrences.AddByFilename(filename4)
15057: stepName = "helpers.ClearInitialRelations"
15058: ClearInitialRelations(occurrence5)
15059: stepName = "occurrence5.PutTransform"
15060: occurrence5.PutTransform(0.0, 0.0, 0.01, 0, 0, 0)
15061: stepName = "occurrence5.OccurrenceDocument.Models.Item"
15062: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
15063: stepName = "helpers.FaceAt"
15064: face7 = FaceAt(componentmodel6, 0.0, 0.0, 0.0, 0, 0, -1)
15065: stepName = "doc.CreateReference"
15066: reference8 = doc.CreateReference(occurrence5, face7)
15067: stepName = "occurrence2.OccurrenceDocument.Models.Item"
15068: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
15069: stepName = "helpers.FaceAt"
15070: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.01, 0, 0, 1)
15071: stepName = "doc.CreateReference"
15072: reference11 = doc.CreateReference(occurrence2, face10)
15073: stepName = "doc.Relations3d.AddPlanar"
15074: array314 = TypedArray("Double", New Object() {0.0, 0.0, 0.0})
15075: array315 = TypedArray("Double", New Object() {0.0, 0.0, 0.01})
15076: relation12 = doc.Relations3d.AddPlanar(reference8, reference11, False, array314, array315)
15077: stepName = "relation12.FixedOffset"
15078: relation12.FixedOffset = True
15079: stepName = "relation12.Offset"
15080: relation12.Offset = 0.0
15081: stepName = "relation12.NormalsAligned"
15082: relation12.NormalsAligned = False
15083: stepName = "helpers.CheckJoint"
15084: CheckJoint(relation12, "planar", 0.0, 0.0, False)
15085: stepName = "helpers.CheckAssembly"
15086: CheckAssembly(doc, 2, 2, 1)
            Case "F10a-block"
15088: stepName = "helpers.BasePlane"
15089: plane1 = BasePlane(doc, "XY")
15090: stepName = "doc.ProfileSets.Add"
15091: ps2 = doc.ProfileSets.Add()
15092: stepName = "ps2.Profiles.Add"
15093: profile3 = ps2.Profiles.Add(plane1)
15094: stepName = "profile3.Lines2d.AddBy2Points"
15095: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
15096: stepName = "profile3.Lines2d.AddBy2Points"
15097: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
15098: stepName = "profile3.Lines2d.AddBy2Points"
15099: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
15100: stepName = "profile3.Lines2d.AddBy2Points"
15101: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
15102: stepName = "profile3.Relations2d.AddKeypoint"
15103: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
15104: stepName = "profile3.Relations2d.AddKeypoint"
15105: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
15106: stepName = "profile3.Relations2d.AddKeypoint"
15107: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
15108: stepName = "profile3.Relations2d.AddKeypoint"
15109: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
15110: stepName = "profile3.Relations2d.AddFix"
15111: profile3.Relations2d.AddFix(line4)
15112: stepName = "profile3.Relations2d.AddFix"
15113: profile3.Relations2d.AddFix(line6)
15114: stepName = "profile3.Dimensions.Constraint"
15115: profile3.Dimensions.Constraint = False
15116: stepName = "profile3.Dimensions.AddLength"
15117: dimension8 = profile3.Dimensions.AddLength(line4)
15118: stepName = "profile3.Dimensions.AddLength"
15119: dimension9 = profile3.Dimensions.AddLength(line5)
15120: stepName = "profile3.End"
15121: validation10 = profile3.[End](12)
15122: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
15123: stepName = "profile3.Visible"
15124: profile3.Visible = False
15125: stepName = "helpers.BodyVolume"
15126: volume11 = BodyVolume(doc)
15127: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
15128: array316 = TypedArray("Profile", New Object() {profile3})
15129: model = doc.Models.AddFiniteExtrudedProtrusion(1, array316, PlaneSide(plane1, 2, 2), 0.01)
15130: stepName = "helpers.CheckFeature"
15131: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
15132: stepName = "model.ExtrudedProtrusions.Item"
15133: feature12 = model.ExtrudedProtrusions.Item(1)
            Case "F10a-pin"
15135: stepName = "helpers.BasePlane"
15136: plane1 = BasePlane(doc, "XY")
15137: stepName = "doc.ProfileSets.Add"
15138: ps2 = doc.ProfileSets.Add()
15139: stepName = "ps2.Profiles.Add"
15140: profile3 = ps2.Profiles.Add(plane1)
15141: stepName = "profile3.Circles2d.AddByCenterRadius"
15142: circle4 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), 0.0025)
15143: stepName = "profile3.Relations2d.AddFix"
15144: profile3.Relations2d.AddFix(circle4)
15145: stepName = "profile3.Dimensions.Constraint"
15146: profile3.Dimensions.Constraint = False
15147: stepName = "profile3.Dimensions.AddCircularDiameter"
15148: dimension5 = profile3.Dimensions.AddCircularDiameter(circle4)
15149: stepName = "profile3.End"
15150: validation6 = profile3.[End](12)
15151: If CInt(validation6) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation6))
15152: stepName = "profile3.Visible"
15153: profile3.Visible = False
15154: stepName = "helpers.BodyVolume"
15155: volume7 = BodyVolume(doc)
15156: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
15157: array317 = TypedArray("Profile", New Object() {profile3})
15158: model = doc.Models.AddFiniteExtrudedProtrusion(1, array317, PlaneSide(plane1, 2, 2), 0.02)
15159: stepName = "helpers.CheckFeature"
15160: CheckFeature(doc, model, volume7, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
15161: stepName = "model.ExtrudedProtrusions.Item"
15162: feature8 = model.ExtrudedProtrusions.Item(1)
            Case "F10b-block"
15164: stepName = "helpers.BasePlane"
15165: plane1 = BasePlane(doc, "XY")
15166: stepName = "doc.ProfileSets.Add"
15167: ps2 = doc.ProfileSets.Add()
15168: stepName = "ps2.Profiles.Add"
15169: profile3 = ps2.Profiles.Add(plane1)
15170: stepName = "profile3.Lines2d.AddBy2Points"
15171: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
15172: stepName = "profile3.Lines2d.AddBy2Points"
15173: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
15174: stepName = "profile3.Lines2d.AddBy2Points"
15175: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
15176: stepName = "profile3.Lines2d.AddBy2Points"
15177: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
15178: stepName = "profile3.Relations2d.AddKeypoint"
15179: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
15180: stepName = "profile3.Relations2d.AddKeypoint"
15181: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
15182: stepName = "profile3.Relations2d.AddKeypoint"
15183: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
15184: stepName = "profile3.Relations2d.AddKeypoint"
15185: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
15186: stepName = "profile3.Relations2d.AddFix"
15187: profile3.Relations2d.AddFix(line4)
15188: stepName = "profile3.Relations2d.AddFix"
15189: profile3.Relations2d.AddFix(line6)
15190: stepName = "profile3.Dimensions.Constraint"
15191: profile3.Dimensions.Constraint = False
15192: stepName = "profile3.Dimensions.AddLength"
15193: dimension8 = profile3.Dimensions.AddLength(line4)
15194: stepName = "profile3.Dimensions.AddLength"
15195: dimension9 = profile3.Dimensions.AddLength(line5)
15196: stepName = "profile3.End"
15197: validation10 = profile3.[End](12)
15198: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
15199: stepName = "profile3.Visible"
15200: profile3.Visible = False
15201: stepName = "helpers.BodyVolume"
15202: volume11 = BodyVolume(doc)
15203: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
15204: array318 = TypedArray("Profile", New Object() {profile3})
15205: model = doc.Models.AddFiniteExtrudedProtrusion(1, array318, PlaneSide(plane1, 2, 2), 0.01)
15206: stepName = "helpers.CheckFeature"
15207: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
15208: stepName = "model.ExtrudedProtrusions.Item"
15209: feature12 = model.ExtrudedProtrusions.Item(1)
            Case "F10b-pin"
15211: stepName = "helpers.BasePlane"
15212: plane1 = BasePlane(doc, "XY")
15213: stepName = "doc.ProfileSets.Add"
15214: ps2 = doc.ProfileSets.Add()
15215: stepName = "ps2.Profiles.Add"
15216: profile3 = ps2.Profiles.Add(plane1)
15217: stepName = "profile3.Circles2d.AddByCenterRadius"
15218: circle4 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), 0.0025)
15219: stepName = "profile3.Relations2d.AddFix"
15220: profile3.Relations2d.AddFix(circle4)
15221: stepName = "profile3.Dimensions.Constraint"
15222: profile3.Dimensions.Constraint = False
15223: stepName = "profile3.Dimensions.AddCircularDiameter"
15224: dimension5 = profile3.Dimensions.AddCircularDiameter(circle4)
15225: stepName = "profile3.End"
15226: validation6 = profile3.[End](12)
15227: If CInt(validation6) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation6))
15228: stepName = "profile3.Visible"
15229: profile3.Visible = False
15230: stepName = "helpers.BodyVolume"
15231: volume7 = BodyVolume(doc)
15232: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
15233: array319 = TypedArray("Profile", New Object() {profile3})
15234: model = doc.Models.AddFiniteExtrudedProtrusion(1, array319, PlaneSide(plane1, 2, 2), 0.02)
15235: stepName = "helpers.CheckFeature"
15236: CheckFeature(doc, model, volume7, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
15237: stepName = "model.ExtrudedProtrusions.Item"
15238: feature8 = model.ExtrudedProtrusions.Item(1)
            Case "F10c-block"
15240: stepName = "helpers.BasePlane"
15241: plane1 = BasePlane(doc, "XY")
15242: stepName = "doc.ProfileSets.Add"
15243: ps2 = doc.ProfileSets.Add()
15244: stepName = "ps2.Profiles.Add"
15245: profile3 = ps2.Profiles.Add(plane1)
15246: stepName = "profile3.Lines2d.AddBy2Points"
15247: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
15248: stepName = "profile3.Lines2d.AddBy2Points"
15249: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
15250: stepName = "profile3.Lines2d.AddBy2Points"
15251: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
15252: stepName = "profile3.Lines2d.AddBy2Points"
15253: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
15254: stepName = "profile3.Relations2d.AddKeypoint"
15255: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
15256: stepName = "profile3.Relations2d.AddKeypoint"
15257: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
15258: stepName = "profile3.Relations2d.AddKeypoint"
15259: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
15260: stepName = "profile3.Relations2d.AddKeypoint"
15261: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
15262: stepName = "profile3.Relations2d.AddFix"
15263: profile3.Relations2d.AddFix(line4)
15264: stepName = "profile3.Relations2d.AddFix"
15265: profile3.Relations2d.AddFix(line6)
15266: stepName = "profile3.Dimensions.Constraint"
15267: profile3.Dimensions.Constraint = False
15268: stepName = "profile3.Dimensions.AddLength"
15269: dimension8 = profile3.Dimensions.AddLength(line4)
15270: stepName = "profile3.Dimensions.AddLength"
15271: dimension9 = profile3.Dimensions.AddLength(line5)
15272: stepName = "profile3.End"
15273: validation10 = profile3.[End](12)
15274: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
15275: stepName = "profile3.Visible"
15276: profile3.Visible = False
15277: stepName = "helpers.BodyVolume"
15278: volume11 = BodyVolume(doc)
15279: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
15280: array320 = TypedArray("Profile", New Object() {profile3})
15281: model = doc.Models.AddFiniteExtrudedProtrusion(1, array320, PlaneSide(plane1, 2, 2), 0.01)
15282: stepName = "helpers.CheckFeature"
15283: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
15284: stepName = "model.ExtrudedProtrusions.Item"
15285: feature12 = model.ExtrudedProtrusions.Item(1)
            Case "F10c-pin"
15287: stepName = "helpers.BasePlane"
15288: plane1 = BasePlane(doc, "XY")
15289: stepName = "doc.ProfileSets.Add"
15290: ps2 = doc.ProfileSets.Add()
15291: stepName = "ps2.Profiles.Add"
15292: profile3 = ps2.Profiles.Add(plane1)
15293: stepName = "profile3.Circles2d.AddByCenterRadius"
15294: circle4 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), 0.0025)
15295: stepName = "profile3.Relations2d.AddFix"
15296: profile3.Relations2d.AddFix(circle4)
15297: stepName = "profile3.Dimensions.Constraint"
15298: profile3.Dimensions.Constraint = False
15299: stepName = "profile3.Dimensions.AddCircularDiameter"
15300: dimension5 = profile3.Dimensions.AddCircularDiameter(circle4)
15301: stepName = "profile3.End"
15302: validation6 = profile3.[End](12)
15303: If CInt(validation6) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation6))
15304: stepName = "profile3.Visible"
15305: profile3.Visible = False
15306: stepName = "helpers.BodyVolume"
15307: volume7 = BodyVolume(doc)
15308: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
15309: array321 = TypedArray("Profile", New Object() {profile3})
15310: model = doc.Models.AddFiniteExtrudedProtrusion(1, array321, PlaneSide(plane1, 2, 2), 0.02)
15311: stepName = "helpers.CheckFeature"
15312: CheckFeature(doc, model, volume7, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
15313: stepName = "model.ExtrudedProtrusions.Item"
15314: feature8 = model.ExtrudedProtrusions.Item(1)
            Case "F10d-block"
15316: stepName = "helpers.BasePlane"
15317: plane1 = BasePlane(doc, "XY")
15318: stepName = "doc.ProfileSets.Add"
15319: ps2 = doc.ProfileSets.Add()
15320: stepName = "ps2.Profiles.Add"
15321: profile3 = ps2.Profiles.Add(plane1)
15322: stepName = "profile3.Lines2d.AddBy2Points"
15323: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
15324: stepName = "profile3.Lines2d.AddBy2Points"
15325: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
15326: stepName = "profile3.Lines2d.AddBy2Points"
15327: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
15328: stepName = "profile3.Lines2d.AddBy2Points"
15329: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
15330: stepName = "profile3.Relations2d.AddKeypoint"
15331: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
15332: stepName = "profile3.Relations2d.AddKeypoint"
15333: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
15334: stepName = "profile3.Relations2d.AddKeypoint"
15335: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
15336: stepName = "profile3.Relations2d.AddKeypoint"
15337: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
15338: stepName = "profile3.Relations2d.AddFix"
15339: profile3.Relations2d.AddFix(line4)
15340: stepName = "profile3.Relations2d.AddFix"
15341: profile3.Relations2d.AddFix(line6)
15342: stepName = "profile3.Dimensions.Constraint"
15343: profile3.Dimensions.Constraint = False
15344: stepName = "profile3.Dimensions.AddLength"
15345: dimension8 = profile3.Dimensions.AddLength(line4)
15346: stepName = "profile3.Dimensions.AddLength"
15347: dimension9 = profile3.Dimensions.AddLength(line5)
15348: stepName = "profile3.End"
15349: validation10 = profile3.[End](12)
15350: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
15351: stepName = "profile3.Visible"
15352: profile3.Visible = False
15353: stepName = "helpers.BodyVolume"
15354: volume11 = BodyVolume(doc)
15355: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
15356: array322 = TypedArray("Profile", New Object() {profile3})
15357: model = doc.Models.AddFiniteExtrudedProtrusion(1, array322, PlaneSide(plane1, 2, 2), 0.01)
15358: stepName = "helpers.CheckFeature"
15359: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
15360: stepName = "model.ExtrudedProtrusions.Item"
15361: feature12 = model.ExtrudedProtrusions.Item(1)
            Case "F10d-pin"
15363: stepName = "helpers.BasePlane"
15364: plane1 = BasePlane(doc, "XY")
15365: stepName = "doc.ProfileSets.Add"
15366: ps2 = doc.ProfileSets.Add()
15367: stepName = "ps2.Profiles.Add"
15368: profile3 = ps2.Profiles.Add(plane1)
15369: stepName = "profile3.Circles2d.AddByCenterRadius"
15370: circle4 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), 0.0025)
15371: stepName = "profile3.Relations2d.AddFix"
15372: profile3.Relations2d.AddFix(circle4)
15373: stepName = "profile3.Dimensions.Constraint"
15374: profile3.Dimensions.Constraint = False
15375: stepName = "profile3.Dimensions.AddCircularDiameter"
15376: dimension5 = profile3.Dimensions.AddCircularDiameter(circle4)
15377: stepName = "profile3.End"
15378: validation6 = profile3.[End](12)
15379: If CInt(validation6) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation6))
15380: stepName = "profile3.Visible"
15381: profile3.Visible = False
15382: stepName = "helpers.BodyVolume"
15383: volume7 = BodyVolume(doc)
15384: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
15385: array323 = TypedArray("Profile", New Object() {profile3})
15386: model = doc.Models.AddFiniteExtrudedProtrusion(1, array323, PlaneSide(plane1, 2, 2), 0.02)
15387: stepName = "helpers.CheckFeature"
15388: CheckFeature(doc, model, volume7, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
15389: stepName = "model.ExtrudedProtrusions.Item"
15390: feature8 = model.ExtrudedProtrusions.Item(1)
            Case "F10e-block"
15392: stepName = "helpers.BasePlane"
15393: plane1 = BasePlane(doc, "XY")
15394: stepName = "doc.ProfileSets.Add"
15395: ps2 = doc.ProfileSets.Add()
15396: stepName = "ps2.Profiles.Add"
15397: profile3 = ps2.Profiles.Add(plane1)
15398: stepName = "profile3.Lines2d.AddBy2Points"
15399: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
15400: stepName = "profile3.Lines2d.AddBy2Points"
15401: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
15402: stepName = "profile3.Lines2d.AddBy2Points"
15403: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
15404: stepName = "profile3.Lines2d.AddBy2Points"
15405: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
15406: stepName = "profile3.Relations2d.AddKeypoint"
15407: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
15408: stepName = "profile3.Relations2d.AddKeypoint"
15409: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
15410: stepName = "profile3.Relations2d.AddKeypoint"
15411: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
15412: stepName = "profile3.Relations2d.AddKeypoint"
15413: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
15414: stepName = "profile3.Relations2d.AddFix"
15415: profile3.Relations2d.AddFix(line4)
15416: stepName = "profile3.Relations2d.AddFix"
15417: profile3.Relations2d.AddFix(line6)
15418: stepName = "profile3.Dimensions.Constraint"
15419: profile3.Dimensions.Constraint = False
15420: stepName = "profile3.Dimensions.AddLength"
15421: dimension8 = profile3.Dimensions.AddLength(line4)
15422: stepName = "profile3.Dimensions.AddLength"
15423: dimension9 = profile3.Dimensions.AddLength(line5)
15424: stepName = "profile3.End"
15425: validation10 = profile3.[End](12)
15426: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
15427: stepName = "profile3.Visible"
15428: profile3.Visible = False
15429: stepName = "helpers.BodyVolume"
15430: volume11 = BodyVolume(doc)
15431: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
15432: array324 = TypedArray("Profile", New Object() {profile3})
15433: model = doc.Models.AddFiniteExtrudedProtrusion(1, array324, PlaneSide(plane1, 2, 2), 0.01)
15434: stepName = "helpers.CheckFeature"
15435: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
15436: stepName = "model.ExtrudedProtrusions.Item"
15437: feature12 = model.ExtrudedProtrusions.Item(1)
            Case "F10e-pin"
15439: stepName = "helpers.BasePlane"
15440: plane1 = BasePlane(doc, "XY")
15441: stepName = "doc.ProfileSets.Add"
15442: ps2 = doc.ProfileSets.Add()
15443: stepName = "ps2.Profiles.Add"
15444: profile3 = ps2.Profiles.Add(plane1)
15445: stepName = "profile3.Circles2d.AddByCenterRadius"
15446: circle4 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), 0.0025)
15447: stepName = "profile3.Relations2d.AddFix"
15448: profile3.Relations2d.AddFix(circle4)
15449: stepName = "profile3.Dimensions.Constraint"
15450: profile3.Dimensions.Constraint = False
15451: stepName = "profile3.Dimensions.AddCircularDiameter"
15452: dimension5 = profile3.Dimensions.AddCircularDiameter(circle4)
15453: stepName = "profile3.End"
15454: validation6 = profile3.[End](12)
15455: If CInt(validation6) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation6))
15456: stepName = "profile3.Visible"
15457: profile3.Visible = False
15458: stepName = "helpers.BodyVolume"
15459: volume7 = BodyVolume(doc)
15460: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
15461: array325 = TypedArray("Profile", New Object() {profile3})
15462: model = doc.Models.AddFiniteExtrudedProtrusion(1, array325, PlaneSide(plane1, 2, 2), 0.02)
15463: stepName = "helpers.CheckFeature"
15464: CheckFeature(doc, model, volume7, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
15465: stepName = "model.ExtrudedProtrusions.Item"
15466: feature8 = model.ExtrudedProtrusions.Item(1)
            Case "F10f-block"
15468: stepName = "helpers.BasePlane"
15469: plane1 = BasePlane(doc, "XY")
15470: stepName = "doc.ProfileSets.Add"
15471: ps2 = doc.ProfileSets.Add()
15472: stepName = "ps2.Profiles.Add"
15473: profile3 = ps2.Profiles.Add(plane1)
15474: stepName = "profile3.Lines2d.AddBy2Points"
15475: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
15476: stepName = "profile3.Lines2d.AddBy2Points"
15477: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
15478: stepName = "profile3.Lines2d.AddBy2Points"
15479: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
15480: stepName = "profile3.Lines2d.AddBy2Points"
15481: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
15482: stepName = "profile3.Relations2d.AddKeypoint"
15483: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
15484: stepName = "profile3.Relations2d.AddKeypoint"
15485: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
15486: stepName = "profile3.Relations2d.AddKeypoint"
15487: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
15488: stepName = "profile3.Relations2d.AddKeypoint"
15489: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
15490: stepName = "profile3.Relations2d.AddFix"
15491: profile3.Relations2d.AddFix(line4)
15492: stepName = "profile3.Relations2d.AddFix"
15493: profile3.Relations2d.AddFix(line6)
15494: stepName = "profile3.Dimensions.Constraint"
15495: profile3.Dimensions.Constraint = False
15496: stepName = "profile3.Dimensions.AddLength"
15497: dimension8 = profile3.Dimensions.AddLength(line4)
15498: stepName = "profile3.Dimensions.AddLength"
15499: dimension9 = profile3.Dimensions.AddLength(line5)
15500: stepName = "profile3.End"
15501: validation10 = profile3.[End](12)
15502: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
15503: stepName = "profile3.Visible"
15504: profile3.Visible = False
15505: stepName = "helpers.BodyVolume"
15506: volume11 = BodyVolume(doc)
15507: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
15508: array326 = TypedArray("Profile", New Object() {profile3})
15509: model = doc.Models.AddFiniteExtrudedProtrusion(1, array326, PlaneSide(plane1, 2, 2), 0.01)
15510: stepName = "helpers.CheckFeature"
15511: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
15512: stepName = "model.ExtrudedProtrusions.Item"
15513: feature12 = model.ExtrudedProtrusions.Item(1)
            Case "F10f-pin"
15515: stepName = "helpers.BasePlane"
15516: plane1 = BasePlane(doc, "XY")
15517: stepName = "doc.ProfileSets.Add"
15518: ps2 = doc.ProfileSets.Add()
15519: stepName = "ps2.Profiles.Add"
15520: profile3 = ps2.Profiles.Add(plane1)
15521: stepName = "profile3.Circles2d.AddByCenterRadius"
15522: circle4 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), 0.0025)
15523: stepName = "profile3.Relations2d.AddFix"
15524: profile3.Relations2d.AddFix(circle4)
15525: stepName = "profile3.Dimensions.Constraint"
15526: profile3.Dimensions.Constraint = False
15527: stepName = "profile3.Dimensions.AddCircularDiameter"
15528: dimension5 = profile3.Dimensions.AddCircularDiameter(circle4)
15529: stepName = "profile3.End"
15530: validation6 = profile3.[End](12)
15531: If CInt(validation6) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation6))
15532: stepName = "profile3.Visible"
15533: profile3.Visible = False
15534: stepName = "helpers.BodyVolume"
15535: volume7 = BodyVolume(doc)
15536: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
15537: array327 = TypedArray("Profile", New Object() {profile3})
15538: model = doc.Models.AddFiniteExtrudedProtrusion(1, array327, PlaneSide(plane1, 2, 2), 0.02)
15539: stepName = "helpers.CheckFeature"
15540: CheckFeature(doc, model, volume7, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
15541: stepName = "model.ExtrudedProtrusions.Item"
15542: feature8 = model.ExtrudedProtrusions.Item(1)
            Case "F10g-block"
15544: stepName = "helpers.BasePlane"
15545: plane1 = BasePlane(doc, "XY")
15546: stepName = "doc.ProfileSets.Add"
15547: ps2 = doc.ProfileSets.Add()
15548: stepName = "ps2.Profiles.Add"
15549: profile3 = ps2.Profiles.Add(plane1)
15550: stepName = "profile3.Lines2d.AddBy2Points"
15551: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
15552: stepName = "profile3.Lines2d.AddBy2Points"
15553: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
15554: stepName = "profile3.Lines2d.AddBy2Points"
15555: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
15556: stepName = "profile3.Lines2d.AddBy2Points"
15557: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
15558: stepName = "profile3.Relations2d.AddKeypoint"
15559: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
15560: stepName = "profile3.Relations2d.AddKeypoint"
15561: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
15562: stepName = "profile3.Relations2d.AddKeypoint"
15563: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
15564: stepName = "profile3.Relations2d.AddKeypoint"
15565: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
15566: stepName = "profile3.Relations2d.AddFix"
15567: profile3.Relations2d.AddFix(line4)
15568: stepName = "profile3.Relations2d.AddFix"
15569: profile3.Relations2d.AddFix(line6)
15570: stepName = "profile3.Dimensions.Constraint"
15571: profile3.Dimensions.Constraint = False
15572: stepName = "profile3.Dimensions.AddLength"
15573: dimension8 = profile3.Dimensions.AddLength(line4)
15574: stepName = "profile3.Dimensions.AddLength"
15575: dimension9 = profile3.Dimensions.AddLength(line5)
15576: stepName = "profile3.End"
15577: validation10 = profile3.[End](12)
15578: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
15579: stepName = "profile3.Visible"
15580: profile3.Visible = False
15581: stepName = "helpers.BodyVolume"
15582: volume11 = BodyVolume(doc)
15583: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
15584: array328 = TypedArray("Profile", New Object() {profile3})
15585: model = doc.Models.AddFiniteExtrudedProtrusion(1, array328, PlaneSide(plane1, 2, 2), 0.01)
15586: stepName = "helpers.CheckFeature"
15587: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
15588: stepName = "model.ExtrudedProtrusions.Item"
15589: feature12 = model.ExtrudedProtrusions.Item(1)
            Case "F10g-pin"
15591: stepName = "helpers.BasePlane"
15592: plane1 = BasePlane(doc, "XY")
15593: stepName = "doc.ProfileSets.Add"
15594: ps2 = doc.ProfileSets.Add()
15595: stepName = "ps2.Profiles.Add"
15596: profile3 = ps2.Profiles.Add(plane1)
15597: stepName = "profile3.Circles2d.AddByCenterRadius"
15598: circle4 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), 0.0025)
15599: stepName = "profile3.Relations2d.AddFix"
15600: profile3.Relations2d.AddFix(circle4)
15601: stepName = "profile3.Dimensions.Constraint"
15602: profile3.Dimensions.Constraint = False
15603: stepName = "profile3.Dimensions.AddCircularDiameter"
15604: dimension5 = profile3.Dimensions.AddCircularDiameter(circle4)
15605: stepName = "profile3.End"
15606: validation6 = profile3.[End](12)
15607: If CInt(validation6) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation6))
15608: stepName = "profile3.Visible"
15609: profile3.Visible = False
15610: stepName = "helpers.BodyVolume"
15611: volume7 = BodyVolume(doc)
15612: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
15613: array329 = TypedArray("Profile", New Object() {profile3})
15614: model = doc.Models.AddFiniteExtrudedProtrusion(1, array329, PlaneSide(plane1, 2, 2), 0.02)
15615: stepName = "helpers.CheckFeature"
15616: CheckFeature(doc, model, volume7, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
15617: stepName = "model.ExtrudedProtrusions.Item"
15618: feature8 = model.ExtrudedProtrusions.Item(1)
            Case "D09a-D09-part"
15620: stepName = "helpers.BasePlane"
15621: plane1 = BasePlane(doc, "XY")
15622: stepName = "doc.ProfileSets.Add"
15623: ps2 = doc.ProfileSets.Add()
15624: stepName = "ps2.Profiles.Add"
15625: profile3 = ps2.Profiles.Add(plane1)
15626: stepName = "profile3.Lines2d.AddBy2Points"
15627: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
15628: stepName = "profile3.Lines2d.AddBy2Points"
15629: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
15630: stepName = "profile3.Lines2d.AddBy2Points"
15631: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
15632: stepName = "profile3.Lines2d.AddBy2Points"
15633: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
15634: stepName = "profile3.Relations2d.AddKeypoint"
15635: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
15636: stepName = "profile3.Relations2d.AddKeypoint"
15637: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
15638: stepName = "profile3.Relations2d.AddKeypoint"
15639: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
15640: stepName = "profile3.Relations2d.AddKeypoint"
15641: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
15642: stepName = "profile3.Relations2d.AddFix"
15643: profile3.Relations2d.AddFix(line4)
15644: stepName = "profile3.Relations2d.AddFix"
15645: profile3.Relations2d.AddFix(line6)
15646: stepName = "profile3.Dimensions.Constraint"
15647: profile3.Dimensions.Constraint = False
15648: stepName = "profile3.Dimensions.AddLength"
15649: dimension8 = profile3.Dimensions.AddLength(line4)
15650: stepName = "profile3.Dimensions.AddLength"
15651: dimension9 = profile3.Dimensions.AddLength(line5)
15652: stepName = "profile3.End"
15653: validation10 = profile3.[End](12)
15654: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
15655: stepName = "profile3.Visible"
15656: profile3.Visible = False
15657: stepName = "helpers.BodyVolume"
15658: volume11 = BodyVolume(doc)
15659: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
15660: array330 = TypedArray("Profile", New Object() {profile3})
15661: model = doc.Models.AddFiniteExtrudedProtrusion(1, array330, PlaneSide(plane1, 2, 2), 0.01)
15662: stepName = "helpers.CheckFeature"
15663: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
15664: stepName = "model.ExtrudedProtrusions.Item"
15665: feature12 = model.ExtrudedProtrusions.Item(1)
            Case "D09b-D09-part"
15667: stepName = "helpers.BasePlane"
15668: plane1 = BasePlane(doc, "XY")
15669: stepName = "doc.ProfileSets.Add"
15670: ps2 = doc.ProfileSets.Add()
15671: stepName = "ps2.Profiles.Add"
15672: profile3 = ps2.Profiles.Add(plane1)
15673: stepName = "profile3.Lines2d.AddBy2Points"
15674: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
15675: stepName = "profile3.Lines2d.AddBy2Points"
15676: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
15677: stepName = "profile3.Lines2d.AddBy2Points"
15678: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
15679: stepName = "profile3.Lines2d.AddBy2Points"
15680: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
15681: stepName = "profile3.Relations2d.AddKeypoint"
15682: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
15683: stepName = "profile3.Relations2d.AddKeypoint"
15684: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
15685: stepName = "profile3.Relations2d.AddKeypoint"
15686: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
15687: stepName = "profile3.Relations2d.AddKeypoint"
15688: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
15689: stepName = "profile3.Relations2d.AddFix"
15690: profile3.Relations2d.AddFix(line4)
15691: stepName = "profile3.Relations2d.AddFix"
15692: profile3.Relations2d.AddFix(line6)
15693: stepName = "profile3.Dimensions.Constraint"
15694: profile3.Dimensions.Constraint = False
15695: stepName = "profile3.Dimensions.AddLength"
15696: dimension8 = profile3.Dimensions.AddLength(line4)
15697: stepName = "profile3.Dimensions.AddLength"
15698: dimension9 = profile3.Dimensions.AddLength(line5)
15699: stepName = "profile3.End"
15700: validation10 = profile3.[End](12)
15701: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
15702: stepName = "profile3.Visible"
15703: profile3.Visible = False
15704: stepName = "helpers.BodyVolume"
15705: volume11 = BodyVolume(doc)
15706: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
15707: array331 = TypedArray("Profile", New Object() {profile3})
15708: model = doc.Models.AddFiniteExtrudedProtrusion(1, array331, PlaneSide(plane1, 2, 2), 0.01)
15709: stepName = "helpers.CheckFeature"
15710: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
15711: stepName = "model.ExtrudedProtrusions.Item"
15712: feature12 = model.ExtrudedProtrusions.Item(1)
            Case Else
15714: Throw New Exception("No emitted design: " & id)
        End Select
        Catch ex As Exception
15717: If flangeDiagnosticText <> "" Then LogMessage(id & ": " & flangeDiagnosticText)
15718: If Not ex.Data.Contains("FixtureLine") Then ex.Data("FixtureLine") = Erl()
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
15729: Return ConvertLibrary(DirectCast(library, System.Runtime.InteropServices.ComTypes.ITypeLib))
    End Function
    Public Shared Function ConvertLibrary(ByVal library As System.Runtime.InteropServices.ComTypes.ITypeLib) As System.Reflection.Assembly
15732: Dim name As String = System.Runtime.InteropServices.Marshal.GetTypeLibName(library)
15733: If Cache.ContainsKey(name) Then Return Cache(name)
15734: Dim converter As New System.Runtime.InteropServices.TypeLibConverter()
15735: Dim result As System.Reflection.Assembly = converter.ConvertTypeLibToAssembly(library, "Interop." & name & ".dll", System.Runtime.InteropServices.TypeLibImporterFlags.None, New InteropSink(), Nothing, Nothing, "Interop." & name, Nothing)
        Cache.Add(name, result)
15737: Return result
    End Function
End Class

'@
Add-Type -TypeDefinition $source -Language VisualBasic -ReferencedAssemblies 'System.dll','System.Core.dll','Microsoft.VisualBasic.dll','System.Web.Extensions.dll'
[SolidEdgeFixtureBuilder]::DiagnoseFlange($OutputFolder)
