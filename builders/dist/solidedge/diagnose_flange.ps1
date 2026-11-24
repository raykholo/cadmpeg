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
        ElseIf kind="ranged" Then
            ' offset = range low, angle = range high (metres), aligned = normals aligned; re-read after the poses.
            record("range_mm")=New Double(){CDbl(relation.RangeLow)*1000,CDbl(relation.RangeHigh)*1000}
934: If Not CBool(relation.RangedOffset) Then misses.Add("joint travel range is no longer set")
            CompareNumber(misses,"joint range low mm",CDbl(relation.RangeLow)*1000,offset*1000,LengthTolerance)
            CompareNumber(misses,"joint range high mm",CDbl(relation.RangeHigh)*1000,angle*1000,LengthTolerance)
937: If CBool(relation.NormalsAligned)<>aligned Then misses.Add("joint normal alignment: measured " & CStr(relation.NormalsAligned) & ", expected " & CStr(aligned))
        ElseIf kind="axialz" Then
            ' aligned = the turn about the axis is free
            record("fixed_rotate")=CBool(relation.FixedRotate)
941: If CBool(relation.FixedRotate)=aligned Then misses.Add("axial FixedRotate is " & CStr(relation.FixedRotate) & ", expected " & CStr(Not aligned))
        ElseIf kind="angular" Then
            record("angle_deg")=CDbl(relation.Angle)*180/Math.PI
            CompareNumber(misses,"joint angle deg",record("angle_deg"),angle*180/Math.PI,0.01)
        End If
946: If misses.Count>0 Then
947: Dim ex As New Exception(String.Join("; ",misses.ToArray()))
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
961: Dim keep As String = currentRecipe
        Try
            DBuildPart(doc.Application, partId)
        Finally
            currentRecipe = keep
        End Try
967: Return Dependency(partId)
    End Function
    Private Function OccurrenceFaceZ(ByVal occurrence As Object, ByVal z As Double, ByVal halfWidth As Double) As Object
970: Dim faces As Object = occurrence.OccurrenceDocument.Models.Item(1).Body.Faces(ApiConstant("FeatureTopologyQueryTypeConstants", "igQueryAll"))
971: Dim found As New List(Of Object)()
        For i As Integer = 1 To CInt(faces.Count)
973: Dim f As Object = faces.Item(i)
974: Dim lo(2), hi(2) As Double
            f.GetRange(lo, hi)
976: If Math.Abs(hi(2) - lo(2)) < 0.0000001 AndAlso Math.Abs(lo(2) - z) < 0.000001 AndAlso (halfWidth = 0 OrElse Math.Abs(hi(0) - halfWidth) < 0.000001) Then found.Add(f)
        Next
978: Return Unique(found, "planar face at z " & CStr(z * 1000) & " mm")
    End Function
    Private Function JointPlanar(ByVal doc As Object, ByVal a As Object, ByVal b As Object, ByVal aligned As Boolean, ByVal offset As Double, ByVal pa As Double(), ByVal pb As Double()) As Object
981: Dim relation As Object = doc.Relations3d.AddPlanar(a, b, aligned, pa, pb)
        relation.FixedOffset = True
        relation.Offset = offset
        relation.NormalsAligned = aligned
985: Return relation
    End Function
    Private Function PoseOf(ByVal occurrence As Object) As Double()
988: Dim x, y, z, ax, ay, az As Double
        occurrence.GetTransform(x, y, z, ax, ay, az)
990: Return New Double() {x, y, z, ax, ay, az}
    End Function
    Private Sub FusionJoint(ByVal doc As Object, ByVal block As Object, ByVal pin As Object, ByVal kind As String, ByVal offset As Double)
993: stepName = "joint " & kind
994: Dim z0 As Double = 0.01 + offset
        ' Start the pin away from the joint so the solver has to pull it in (a slider keeps its height, so it starts at the joint height).
        pin.PutTransform(0.03, 0.02, If(kind = "slider", z0, 0.05), 0, 0, 0)
997: Dim top As Object = doc.CreateReference(block, OccurrenceFaceZ(block, 0.01, 0))
998: Dim bottom As Object = doc.CreateReference(pin, OccurrenceFaceZ(pin, 0, 0.0025))
999: Dim mid As Double() = {0, 0, 0.005}
1000: If kind = "revolute" Then
1001: Dim axial As Object = doc.Relations3d.AddAxial(doc.CreateReference(pin, pin.OccurrenceDocument.CoordinateSystems.Item(1).Axis(3)), doc.CreateReference(block, block.OccurrenceDocument.CoordinateSystems.Item(1).Axis(3)), True)
            axial.FixedRotate = False
            CheckJoint(axial, "axial", 0, 0, False)
        Else
            For Each name As String In New String() {"YZ", "XZ"}
                CheckJoint(JointPlanar(doc, doc.CreateReference(pin, BasePlane(pin.OccurrenceDocument, name)), doc.CreateReference(block, BasePlane(block.OccurrenceDocument, name)), True, 0, mid, mid), "planar", 0, 0, True)
            Next
        End If
1009: If kind <> "slider" Then CheckJoint(JointPlanar(doc, bottom, top, False, offset, New Double() {0, 0, 0}, New Double() {0, 0, 0.01}), "planar", offset, 0, False)
1010: Dim pose As Double() = PoseOf(pin)
1011: Dim misses As New List(Of String)()
        CompareNumber(misses, "joint pin x mm", pose(0) * 1000, 0, LengthTolerance)
        CompareNumber(misses, "joint pin y mm", pose(1) * 1000, 0, LengthTolerance)
        CompareNumber(misses, "joint pin z mm", pose(2) * 1000, z0 * 1000, LengthTolerance)
        ' name, coordinate index, delta, free for this joint
1016: Dim tests As Object()() = {New Object() {"z +7 mm", 2, 0.007, kind = "slider"}, New Object() {"x +3 mm", 0, 0.003, False}, New Object() {"y +3 mm", 1, 0.003, False},
                                   New Object() {"turn about z +40", 5, 40 * Math.PI / 180, kind = "revolute"}, New Object() {"tilt about x +10", 3, 10 * Math.PI / 180, False}}
1018: Dim freedom As New List(Of String)()
        For Each t As Object() In tests
1020: Dim k As Integer = CInt(t(1)), target As Double() = CType(pose.Clone(), Double())
            target(k) += CDbl(t(2))
            pin.PutTransform(target(0), target(1), target(2), target(3), target(4), target(5))
1023: Dim got As Double() = PoseOf(pin)
1024: Dim kept As Boolean = Math.Abs(got(k) - target(k)) < 0.000001
1025: Dim back As Boolean = Math.Abs(got(k) - pose(k)) < 0.000001
            freedom.Add(CStr(t(0)) & If(kept, " free", If(back, " locked", " moved elsewhere")))
1027: If CBool(t(3)) AndAlso Not kept Then misses.Add("joint " & kind & ": " & CStr(t(0)) & " should stay free but went to " & CStr(got(k)))
1028: If Not CBool(t(3)) AndAlso Not back Then misses.Add("joint " & kind & ": " & CStr(t(0)) & " should be locked but read " & CStr(got(k)))
            pin.PutTransform(pose(0), pose(1), pose(2), pose(3), pose(4), pose(5))
        Next
        LogMessage("joint " & kind & ": " & String.Join(", ", freedom.ToArray()))
1032: If misses.Count > 0 Then
1033: Dim ex As New Exception(String.Join("; ", misses.ToArray()))
            ex.Data("ExpectationMismatch") = True
            Throw ex
        End If
    End Sub
    ' Drive a slider (distance up from the joint) or a revolute (angle about Z) without capturing the position: the pin is
    ' moved along its free direction and must stay there (measured on z87: the relations stay solved and the pose persists).
    Private Sub DriveJoint(ByVal pin As Object, ByVal kind As String, ByVal distance As Double, ByVal angleDeg As Double)
1041: stepName = "drive joint " & kind
1042: Dim pose As Double() = PoseOf(pin)
1043: Dim k As Integer = If(kind = "slider", 2, 5)
1044: Dim target As Double = If(kind = "slider", 0.01 + distance, angleDeg * Math.PI / 180)
        pose(k) = target
        pin.PutTransform(pose(0), pose(1), pose(2), pose(3), pose(4), pose(5))
1047: Dim got As Double() = PoseOf(pin)
1048: If Math.Abs(got(k) - target) > 0.000001 Then
1049: Dim ex As New Exception("driven " & kind & " did not stay: expected " & CStr(target) & ", read " & CStr(got(k)))
            ex.Data("ExpectationMismatch") = True
            Throw ex
        End If
    End Sub
    Private Sub CheckAssembly(ByVal doc As Object, ByVal components As Integer, ByVal relations As Integer, ByVal joints As Integer)
1055: Dim misses As New List(Of String)()
1056: If components >= 0 Then CompareNumber(misses,"assembly components",doc.Occurrences.Count,components,0)
        CompareNumber(misses,"assembly relationships",doc.Relations3d.Count,relations,0)
        CompareNumber(misses,"assembly joints",jointRecords.Count,joints,0)
1059: If misses.Count>0 Then
1060: Dim ex As New Exception(String.Join("; ",misses.ToArray()))
            ex.Data("ExpectationMismatch")=True
            Throw ex
        End If
    End Sub

    Private Function CurvedEdgeAt(ByVal model As Object, ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal tx As Double, ByVal ty As Double, ByVal tz As Double) As Object
1067: Dim matches As New List(Of Object)()
1068: Dim edges As Object=model.Body.Edges(ApiConstant("FeatureTopologyQueryTypeConstants","igQueryAll"))
        For i As Integer=1 To CInt(edges.Count)
1070: Dim edge As Object=edges.Item(i)
1071: If Not CBool(edge.IsClosed) Then Continue For
1072: Dim points() As Double={x,y,z}, guess(0), deviations(0), parameters(0), evaluated(2), tangent(2) As Double
1073: Dim flags(0) As Integer
            deviations(0)=0.0000001
1075: edge.GetParamAtPoint(1,points,guess,deviations,parameters,flags)
1076: edge.GetPointAtParam(1,parameters,evaluated)
1077: edge.GetTangent(1,parameters,tangent)
1078: Dim distance As Double=Math.Sqrt((evaluated(0)-x)^2+(evaluated(1)-y)^2+(evaluated(2)-z)^2)
1079: Dim norm As Double=Math.Sqrt(tangent(0)^2+tangent(1)^2+tangent(2)^2)*Math.Sqrt(tx^2+ty^2+tz^2)
1080: If flags(0)=0 AndAlso distance<0.0000001 AndAlso norm>0 AndAlso Math.Abs(tangent(0)*tx+tangent(1)*ty+tangent(2)*tz)/norm>0.999999 Then matches.Add(edge)
        Next
1082: Return Unique(matches,"closed curved edge")
    End Function
    ' ---- Assemblies A11 and up (booklet v1.80). Every route below was measured on z87 (Solid Edge 2026, 2026-11-23, own
    ' hidden instance, probe logs seb-a9feas2..8); see builders/docs/solidedge-api.md, "Assemblies A11 and up".
    Private cardNotes As New List(Of String)()
    Private Sub CardNote(ByVal text As String)
1088: If Not cardNotes.Contains(text) Then cardNotes.Add(text)
    End Sub
    Private Function Mismatch(ByVal text As String) As Exception
1091: Dim ex As New Exception(text)
        ex.Data("ExpectationMismatch") = True
1093: Return ex
    End Function
    Private Function InvokeByRef(ByVal iface As String, ByVal target As Object, ByVal member As String, ByVal args() As Object) As Object
        ' Members with ByRef or typed array arguments (SetSuppressComponent, AssemblyPatterns.Create, MirrorParts.AddByBodies)
        ' raise a type mismatch through late binding; the installed interface takes them.
1098: Return ApiType(iface).GetMethod(member).Invoke(target, args)
    End Function
    ' A failed build must not leave a half-built file that a later design would reuse, so closing and deleting never throw here.
    Private Sub CloseQuietly(ByVal document As Object)
1102: If document Is Nothing Then Return
        Try
            document.Close(False, System.Reflection.Missing.Value, False)
        Catch ex As Exception
            LogMessage(currentRecipe & " close after failure: " & SafeError(ex))
        End Try
    End Sub
    Private Sub DeleteQuietly(ByVal filename As String)
        Try
1111: If File.Exists(filename) Then File.Delete(filename)
        Catch ex As Exception
            LogMessage(currentRecipe & " cleanup " & Path.GetFileName(filename) & ": " & SafeError(ex))
        End Try
    End Sub
    ' A subassembly: its own case <design>/<name>, saved once per run as <name>.asm beside the assembly that places it.
    Private Function SubAssemblyFile(ByVal doc As Object, ByVal caseId As String, ByVal name As String) As String
1118: Dim target As String = Path.Combine(RunFolder, name & ".asm")
1119: If File.Exists(target) Then Return target
1120: Dim keepRecipe As String = currentRecipe
1121: Dim keepJoints As New List(Of Object)(jointRecords)
1122: Dim subDoc As Object = Nothing
1123: Dim done As Boolean = False
        Try
1125: stepName = "subassembly " & name
            subDoc = doc.Application.Documents.Add("SolidEdge.AssemblyDocument")
1127: BlankProperties(subDoc)
            subDoc.SaveAs(target)
1129: BuildDesign(subDoc, caseId)
1130: BlankProperties(subDoc)
            subDoc.Save()
            done = True
        Finally
            CloseQuietly(subDoc)
1135: If Not done Then DeleteQuietly(target)
            jointRecords.Clear()
            jointRecords.AddRange(keepJoints)
            currentRecipe = keepRecipe
        End Try
1140: Return target
    End Function
    ' Family of Parts (A26): a w x d x h block plus a top step of the extra height; "Default" suppresses the step, "Tall" keeps it.
    Private Function FamilyPartFile(ByVal doc As Object, ByVal name As String, ByVal w As Double, ByVal d As Double, ByVal h As Double, ByVal extra As Double) As String
1144: Dim target As String = Path.Combine(RunFolder, name & ".par")
1145: If File.Exists(target) Then Return target
1146: Dim part As Object = Nothing
1147: Dim done As Boolean = False
        Try
1149: stepName = "family part " & name
            part = doc.Application.Documents.Add("SolidEdge.PartDocument")
            part.ModelingMode = 2
1152: Dim xy As Object = BasePlane(part, "XY")
1153: Dim stepFeature As Object = Nothing
            For Each level As Integer In New Integer() {0, 1}
1155: Dim plane As Object = If(level = 0, xy, part.RefPlanes.AddParallelByDistance(xy, h, ApiConstant("ReferenceElementConstants", "igNormalSide"), False, False, True))
1156: Dim profile As Object = part.ProfileSets.Add().Profiles.Add(plane)
1157: Dim corners As Double()() = {New Double() {-w / 2, -d / 2}, New Double() {w / 2, -d / 2}, New Double() {w / 2, d / 2}, New Double() {-w / 2, d / 2}}
1158: Dim lines(3) As Object
                For i As Integer = 0 To 3
1160: Dim a As Double() = corners(i), b As Double() = corners((i + 1) Mod 4)
                    lines(i) = profile.Lines2d.AddBy2Points(Coordinate(profile, a(0), a(1), 0, 0), Coordinate(profile, a(0), a(1), 0, 1), Coordinate(profile, b(0), b(1), 0, 0), Coordinate(profile, b(0), b(1), 0, 1))
                Next
                For i As Integer = 0 To 3
                    profile.Relations2d.AddKeypoint(lines(i), 1, lines((i + 1) Mod 4), 0)
                Next
1166: If CInt(profile.[End](1)) <> 0 Then Throw New Exception("family part profile did not close")
                profile.Visible = False
1168: If level = 0 Then
1169: Dim profiles As Array = Array.CreateInstance(ApiType("Profile"), 1)
                    profiles.SetValue(profile, 0)
                    part.Models.AddFiniteExtrudedProtrusion(1, profiles, 2, h)
                Else
                    stepFeature = part.Models.Item(1).ExtrudedProtrusions.AddFinite(profile, 2, 2, extra)
                End If
            Next
1176: BlankProperties(part)
            part.SaveAs(target)
1178: Dim members As Object = part.FamilyMembers
1179: Dim tall As Object = members.Add("Tall")
1180: Dim normal As Object = members.Add("Default")
            normal.AddSuppressedFeature(stepFeature)
1182: Dim lo(2), hi(2) As Double
            normal.Apply()
            part.Models.Item(1).Body.GetExactRange(lo, hi)
1185: If Math.Abs(hi(2) - h) > 0.0000001 Then Throw New Exception("family member Default is " & CStr(hi(2) * 1000) & " mm high, expected " & CStr(h * 1000))
            ' Each member's own file (<name>_<member>.par), written by Populate: an assembly places the member file
            ' (measured on z87: AddFamilyByFilename(master, member) places the master's active state, 12 high for Default).
            For Each member As Object In New Object() {normal, tall}
                member.DocumentName = Path.Combine(RunFolder, name & "_" & CStr(member.Name) & ".par")
                member.Populate()
1191: If Not File.Exists(CStr(member.DocumentName)) Then Throw New Exception("family member file " & CStr(member.DocumentName) & " was not written")
            Next
            tall.Apply()
            part.Models.Item(1).Body.GetExactRange(lo, hi)
1195: If Math.Abs(hi(2) - h - extra) > 0.0000001 Then Throw New Exception("family member Tall is " & CStr(hi(2) * 1000) & " mm high, expected " & CStr((h + extra) * 1000))
1196: BlankProperties(part)
            part.Save()
            done = True
        Finally
            CloseQuietly(part)
1201: If Not done Then
                DeleteQuietly(target)
                For Each member As String In New String() {"Default", "Tall"}
                    DeleteQuietly(Path.Combine(RunFolder, name & "_" & member & ".par"))
                Next
            End If
        End Try
1208: Return target
    End Function
    ' Occurrences.AddFamilyByFilename places the named member (switching an existing occurrence to the other member
    ' fails: SwapFamilyMember E_FAIL, Replace leaves it unchanged), so each twin places its member directly.
    Private Function PlaceFamilyMember(ByVal doc As Object, ByVal filename As String, ByVal member As String) As Object
1213: Dim memberFile As String = Path.Combine(Path.GetDirectoryName(filename), Path.GetFileNameWithoutExtension(filename) & "_" & member & ".par")
1214: Dim occurrence As Object = doc.Occurrences.AddByFilename(memberFile)
1215: If Not CBool(occurrence.IsFamilyOfParts) Then Throw Mismatch("placed member " & member & " is not a family member")
1216: Return occurrence
    End Function
    Private Function CopyPartFile(ByVal source As String, ByVal name As String) As String
1219: Dim target As String = Path.Combine(RunFolder, name & ".par")
        File.Copy(source, target, True)
1221: Return target
    End Function
    ' The source part edited in place after the assembly references it (A23c): its first extrusion set to the height,
    ' saved, and the assembly then shows the new height.
    Private Sub EditPartHeight(ByVal doc As Object, ByVal occurrence As Object, ByVal height As Double)
1226: stepName = "edit source part"
        doc.Save()
1228: Dim filename As String = CStr(occurrence.OccurrenceFileName)
        ' The assembly may already hold the part open; then the edit goes through that document and it is not closed here.
1230: Dim alreadyOpen As Boolean = False
        For i As Integer = 1 To CInt(doc.Application.Documents.Count)
1232: If String.Equals(CStr(doc.Application.Documents.Item(i).FullName), filename, StringComparison.OrdinalIgnoreCase) Then alreadyOpen = True
        Next
1234: Dim part As Object = doc.Application.Documents.Open(filename)
        Try
1236: Dim lo0(2), hi0(2) As Double
        part.Models.Item(1).Body.GetExactRange(lo0, hi0)
1238: Dim extrusion As Object = part.Models.Item(1).ExtrudedProtrusions.Item(1)
        ' Measured on z87: ExtrudedProtrusion has no Get/SetDistanceExtent; its finite extent is the Depth property.
        extrusion.Depth = height
        part.Models.Item(1).Recompute()
1242: Dim lo1(2), hi1(2) As Double
        part.Models.Item(1).Body.GetExactRange(lo1, hi1)
1244: If Math.Abs(hi1(2) - lo1(2) - height) > 0.0000001 Then Throw Mismatch("edited source part is " & CStr((hi1(2) - lo1(2)) * 1000) & " mm high, expected " & CStr(height * 1000))
1245: BlankProperties(part)
        part.Save()
        Finally
1248: If Not alreadyOpen Then part.Close(False, System.Reflection.Missing.Value, False)
        End Try
1250: Dim lo(2), hi(2) As Double
        occurrence.OccurrenceDocument.Models.Item(1).Body.GetExactRange(lo, hi)
1252: If Math.Abs(hi(2) - lo(2) - height) > 0.0000001 Then Throw Mismatch("the assembly still shows the source part " & CStr((hi(2) - lo(2)) * 1000) & " mm high after the edit")
    End Sub
    ' A new mirrored part file (A20c): the source design rebuilt, then Mirror Part of its body about a base plane, the original removed.
    Private Function MirroredPartFile(ByVal doc As Object, ByVal sourceId As String, ByVal name As String, ByVal plane As String) As String
1256: Dim target As String = Path.Combine(RunFolder, name & ".par")
1257: If File.Exists(target) Then Return target
1258: Dim keepRecipe As String = currentRecipe
1259: Dim keepJoints As New List(Of Object)(jointRecords)
1260: Dim part As Object = Nothing
1261: Dim done As Boolean = False
        Try
1263: stepName = "mirrored part " & name
            part = doc.Application.Documents.Add("SolidEdge.PartDocument")
            part.ModelingMode = 2
1266: BuildDesign(part, sourceId)
1267: Dim model As Object = part.Models.Item(1)
1268: Dim before As Double = ExactVolume(model.Body)
1269: Dim lo(2), hi(2) As Double
            model.Body.GetExactRange(lo, hi)
1271: Dim owner As Object = Nothing
            Try
                owner = model.MirrorParts
            Catch
                owner = part.MirrorParts
            End Try
            ' Two points just inside the source's box corners at +Y (one is cut away by a rounded corner), tested before the mirror.
1278: Dim corners As Double()() = {New Double() {hi(0) - 0.0001, hi(1) - 0.0001, (lo(2) + hi(2)) / 2}, New Double() {lo(0) + 0.0001, hi(1) - 0.0001, (lo(2) + hi(2)) / 2}}
1279: Dim sourceIn(1) As Boolean
            For c As Integer = 0 To 1
                sourceIn(c) = BodyContains(model.Body, corners(c))
            Next
1283: Dim bodies() As Object = {model.Body}
            InvokeByRef("MirrorParts", owner, "AddByBodies", New Object() {BasePlane(part, plane), 1, bodies, True})
            model = part.Models.Item(1)
1286: Dim after As Double = ExactVolume(model.Body)
1287: Dim lo2(2), hi2(2) As Double
            model.Body.GetExactRange(lo2, hi2)
1289: Dim k As Integer = If(plane = "YZ", 0, If(plane = "XZ", 1, 2))
            ' The body must be the mirror image: a point inside the source near its box corner is outside the result
            ' when the corner is rounded, and its mirror point the other way round (checked on both sides).
            For c As Integer = 0 To 1
1293: Dim mirrored As Double() = CType(corners(c).Clone(), Double())
                mirrored(k) = -corners(c)(k)
1295: If sourceIn(c) <> BodyContains(model.Body, mirrored) Then Throw Mismatch("mirrored part is not the mirror image of " & sourceId & " (corner test at " & CStr(mirrored(0) * 1000) & ", " & CStr(mirrored(1) * 1000) & " mm)")
            Next
1297: If Math.Abs(after - before) > before * 0.000001 OrElse Math.Abs(lo2(k) + hi(k)) > 0.0000001 OrElse Math.Abs(hi2(k) + lo(k)) > 0.0000001 Then
                Throw Mismatch("mirrored part: volume " & CStr(after * 1.0E9) & " (was " & CStr(before * 1.0E9) & ") mm3, range on the mirror axis " & CStr(lo2(k) * 1000) & ".." & CStr(hi2(k) * 1000) & " mm")
            End If
1300: BlankProperties(part)
            part.SaveAs(target)
1302: BlankProperties(part)
            part.SaveAs(Path.ChangeExtension(target, ".step"))
            done = True
        Finally
            CloseQuietly(part)
1307: If Not done Then
                DeleteQuietly(target)
                DeleteQuietly(Path.ChangeExtension(target, ".step"))
            End If
            jointRecords.Clear()
            jointRecords.AddRange(keepJoints)
            currentRecipe = keepRecipe
        End Try
1315: Return target
    End Function
    ' The assembly's own base plane normal to an axis (X -> the YZ plane), found by its normal like BasePlane.
    Private Function AsmBasePlane(ByVal doc As Object, ByVal axisName As String) As Object
1319: Dim axis As Integer = "XYZ".IndexOf(axisName)
1320: Dim matches As New List(Of Object)()
        Try
            For i As Integer = 1 To 3
1323: Dim candidate As Object = doc.AsmRefPlanes.Item(i)
1324: Dim normal(2), root(2) As Double
1325: candidate.GetNormal(normal)
1326: candidate.GetRootPoint(root)
1327: If Math.Abs(normal(axis)) > 0.999999 AndAlso Math.Abs(root(axis)) < 0.0000001 Then matches.Add(candidate)
            Next
        Catch ex As Exception
            ' Measured order of a new assembly's base planes: 1 = XY (top), 2 = YZ (right), 3 = XZ (front).
            matches.Clear()
            matches.Add(doc.AsmRefPlanes.Item(If(axis = 2, 1, If(axis = 0, 2, 3))))
        End Try
1334: If matches.Count <> 1 Then Throw New Exception("Expected one assembly base plane normal to " & axisName & "; found " & matches.Count)
1335: Return matches(0)
    End Function
    ' Occurrence.Mirror makes a new instance of the same file, turned 180 degrees about an axis in the plane (no
    ' reflection: AssemblyMirrors has no Add). Its box must be the original's mirrored across the plane.
    Private Function MirrorOccurrence(ByVal doc As Object, ByVal occurrence As Object, ByVal axisName As String, ByVal offset As Double) As Object
1340: Dim count As Integer = CInt(doc.Occurrences.Count)
1341: Dim basePlane As Object = AsmBasePlane(doc, axisName)
1342: Dim normal(2) As Double
1343: Dim side As Double = 1
        Try
            basePlane.GetNormal(normal)
            side = Math.Sign(normal("XYZ".IndexOf(axisName)))
        Catch
        End Try
        ' Measured on z87: the assembly XZ base plane's normal is -Y, so the offset is taken along the plane's own normal.
1350: Dim plane As Object = doc.AsmRefPlanes.AddParallelByDistance(basePlane, offset * side, ApiConstant("ReferenceElementConstants", "igNormalSide"), False, False)
        occurrence.Mirror(plane)
1352: If CInt(doc.Occurrences.Count) <> count + 1 Then Throw Mismatch("Mirror added " & CStr(CInt(doc.Occurrences.Count) - count) & " occurrences, expected 1")
1353: Dim made As Object = doc.Occurrences.Item(CInt(doc.Occurrences.Count))
1354: Dim lo(2), hi(2), lo2(2), hi2(2) As Double
        occurrence.GetRangeBox(lo, hi)
        made.GetRangeBox(lo2, hi2)
1357: Dim k As Integer = "XYZ".IndexOf(axisName)
        For i As Integer = 0 To 2
1359: Dim wantLo As Double = If(i = k, 2 * offset - hi(i), lo(i)), wantHi As Double = If(i = k, 2 * offset - lo(i), hi(i))
1360: If Math.Abs(lo2(i) - wantLo) > 0.000001 OrElse Math.Abs(hi2(i) - wantHi) > 0.000001 Then Throw Mismatch("mirrored occurrence box axis " & CStr(i) & ": " & CStr(lo2(i) * 1000) & ".." & CStr(hi2(i) * 1000) & " mm, expected " & CStr(wantLo * 1000) & ".." & CStr(wantHi * 1000))
        Next
        For i As Integer = CInt(made.Relations3d.Count) To 1 Step -1
            made.Relations3d.Item(i).Delete()
        Next
1365: Return made
    End Function
    ' Pattern Parts on an occurrence (a part or a subassembly): a Layout sketch on the assembly XY plane holds a circle at
    ' the occurrence and a rectangular or circular sketch pattern of it; AssemblyPatterns.Create copies the occurrence.
    Private Sub PatternOccurrence(ByVal doc As Object, ByVal occurrence As Object, ByVal kind As String, ByVal count As Integer, ByVal stepValue As Double, ByVal direction As String)
1370: stepName = "pattern " & kind
1371: Dim x, y, z, ax, ay, az As Double
        occurrence.GetTransform(x, y, z, ax, ay, az)
1373: Dim layout As Object = doc.Layouts.Add(AsmBasePlane(doc, "Z"))
1374: Dim profile As Object = layout.Profile
1375: Dim circle As Object
1376: Dim sketchPattern As Object
1377: Dim items(0) As Object
1378: If kind = "linear" Then
1379: Dim px As Double = Coordinate(profile, x, y, 0, 0), py As Double = Coordinate(profile, x, y, 0, 1)
            circle = profile.Circles2d.AddByCenterRadius(px, py, 0.002)
            items(0) = circle
1382: Dim span As Double = stepValue * (count - 1)
            ' Fixed offset: the spacing is used as given (fit spreads the count over the span, which lost a copy for 2 and off-origin masters).
1384: If direction = "X" Then
                sketchPattern = profile.RectangularPatterns2d.AddEx(items, 1, px, py, span, 0.01, 0, ApiConstant("PatternOffsetTypeConstants", "sePatternFixedOffset"), count, 1, stepValue, 0.01)
            Else
                sketchPattern = profile.RectangularPatterns2d.AddEx(items, 1, px, py, 0.01, span, 0, ApiConstant("PatternOffsetTypeConstants", "sePatternFixedOffset"), 1, count, 0.01, stepValue)
            End If
        Else
1390: Dim px As Double = Coordinate(profile, x, y, 0, 0), py As Double = Coordinate(profile, x, y, 0, 1)
            circle = profile.Circles2d.AddByCenterRadius(px, py, 0.002)
            items(0) = circle
            sketchPattern = profile.CircularPatterns2d.AddByCircleEx(items, 1, 0, 0, Math.Sqrt(x * x + y * y), Math.Atan2(py, px), ApiConstant("Geom2dOrientationConstants", "igGeom2dOrientCounterClockwise"), ApiConstant("PatternOffsetTypeConstants", "sePatternFixedOffset"), count, stepValue)
        End If
        Try
            profile.[End](1)
        Catch ex As Exception
            LogMessage(currentRecipe & " pattern layout End: " & SafeError(ex))
        End Try
1400: Dim masters(0) As Object
        masters(0) = occurrence
1402: Dim before As Integer = CInt(doc.AssemblyPatterns.Count)
1403: Dim occurrencesBefore As Integer = CInt(doc.Occurrences.Count)
        InvokeByRef("AssemblyPatterns", doc.AssemblyPatterns, "Create", New Object() {"Pattern" & CStr(before + 1), masters, sketchPattern, circle})
1405: Dim made As Object = doc.AssemblyPatterns.Item(before + 1)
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
1420: If attempt = 3 Then Throw
                System.Threading.Thread.Sleep(2000)
            End Try
        Next
    End Sub
    ' Move a part inside a flexible subassembly occurrence (SubOccurrence matrices are in the top assembly frame).
    Private Sub MoveSubOccurrence(ByVal occurrence As Object, ByVal index As Integer, ByVal dx As Double, ByVal dy As Double, ByVal dz As Double)
1427: stepName = "move in flexible subassembly"
1428: Dim child As Object = occurrence.SubOccurrences.Item(index)
1429: Dim m(15) As Double
        child.GetMatrix(m)
1431: Dim want As Double() = {m(12) + dx, m(13) + dy, m(14) + dz}
        m(12) = want(0) : m(13) = want(1) : m(14) = want(2)
1433: Dim got(15) As Double
        child.PutMatrix(m, True)
        occurrence.SubOccurrences.Item(index).GetMatrix(got)
        For i As Integer = 0 To 2
1437: If Math.Abs(got(12 + i) - want(i)) > 0.000001 Then Throw Mismatch("part in the flexible subassembly is at " & CStr(got(12) * 1000) & ", " & CStr(got(13) * 1000) & ", " & CStr(got(14) * 1000) & " mm after the move")
        Next
    End Sub
    Private Sub SuppressRelation(ByVal relation As Object)
        relation.Suppress = True
1442: If Not CBool(relation.Suppress) Then Throw Mismatch("relationship suppression did not stay")
    End Sub
    ' Axial align of the two parts' base coordinate-system Z axes; FixedRotate False leaves the turn about it free (it defaults to True).
    Private Function AxialZ(ByVal doc As Object, ByVal a As Object, ByVal b As Object, ByVal free As Boolean) As Object
1446: Dim relation As Object = doc.Relations3d.AddAxial(doc.CreateReference(a, a.OccurrenceDocument.CoordinateSystems.Item(1).Axis(3)), doc.CreateReference(b, b.OccurrenceDocument.CoordinateSystems.Item(1).Axis(3)), True)
        relation.FixedRotate = Not free
1448: If CBool(relation.FixedRotate) = free Then Throw Mismatch("axial FixedRotate did not stay " & CStr(Not free))
1449: Return relation
    End Function
    ' Planar align of two base reference planes, flush or opposed, at a fixed offset or with a travel range (RangedOffset,
    ' RangeLow/RangeHigh: measured to clamp the travel and to stay after reopening).
    Private Function PlaneAlign(ByVal doc As Object, ByVal a As Object, ByVal planeA As String, ByVal b As Object, ByVal planeB As String, ByVal aligned As Boolean, ByVal offset As Double, ByVal low As Double, ByVal high As Double, ByVal ranged As Boolean) As Object
1454: Dim origin As Double() = {0, 0, 0}
1455: Dim relation As Object = doc.Relations3d.AddPlanar(doc.CreateReference(a, BasePlane(a.OccurrenceDocument, planeA)), doc.CreateReference(b, BasePlane(b.OccurrenceDocument, planeB)), aligned, origin, origin)
        relation.NormalsAligned = aligned
1457: If ranged Then
            relation.FixedOffset = False
            relation.RangedOffset = True
            relation.RangeLow = low
            relation.RangeHigh = high
1462: If Not CBool(relation.RangedOffset) OrElse Math.Abs(CDbl(relation.RangeLow) - low) > 0.0000001 OrElse Math.Abs(CDbl(relation.RangeHigh) - high) > 0.0000001 Then Throw Mismatch("travel range did not stay")
        Else
            relation.FixedOffset = True
            relation.Offset = offset
        End If
1467: Return relation
    End Function
    ' Ball (A19): the pin's origin point (the centre of its bottom circle edge) held on the block's top face and on its
    ' YZ and XZ base planes: three point-on-plane connects leave the three turns free and lock the translation.
    Private Sub BallJoint(ByVal doc As Object, ByVal pin As Object, ByVal block As Object, ByVal ex As Double, ByVal ey As Double, ByVal ez As Double, ByVal px As Double, ByVal py As Double, ByVal pz As Double)
1472: stepName = "ball joint"
1473: Dim circle As Object = CurvedEdgeAt(pin.OccurrenceDocument.Models.Item(1), ex, ey, ez, 0, 1, 0)
1474: Dim centre As Object = ApiConstant("Relation3dGeometryConstants", "igRelation3dCenterPoint")
1475: Dim onPlane As Object = ApiConstant("Relation3dGeometryConstants", "igRelation3dGeometryPlane")
1476: Dim top As Object = FaceAt(block.OccurrenceDocument.Models.Item(1), px, py, pz, 0, 0, 1)
1477: Dim names As String() = {"top face", "YZ", "XZ"}
1478: Dim targets As Object() = {top, BasePlane(block.OccurrenceDocument, "YZ"), BasePlane(block.OccurrenceDocument, "XZ")}
1479: Dim assemblyPlanes As Object() = {Nothing, AsmBasePlane(doc, "X"), AsmBasePlane(doc, "Y")}
        For i As Integer = 0 To 2
1481: Dim relation As Object = Nothing
1482: Dim tries As New List(Of String)()
            ' Measured on z87 (seb-b3): AddPoint solves only with the connect key point left out (Missing); every typed
            ' value, as an enum or an integer, raises E_FAIL.
1485: Dim candidates As New List(Of Object()) From {New Object() {"part reference", doc.CreateReference(block, targets(i))}}
1486: If assemblyPlanes(i) IsNot Nothing Then candidates.Add(New Object() {"assembly plane", assemblyPlanes(i)})
            For Each candidate As Object In candidates
1488: Dim c As Object() = CType(candidate, Object())
                Try
                    relation = doc.Relations3d.AddPoint(doc.CreateReference(pin, circle), centre, c(1), System.Reflection.Missing.Value)
                    tries.Add(CStr(c(0)) & " ok")
                    Exit For
                Catch failure As Exception
                    tries.Add(CStr(c(0)) & " " & SafeError(failure))
                End Try
            Next
            LogMessage(currentRecipe & " ball " & names(i) & ": " & String.Join("; ", tries.ToArray()))
1498: If relation Is Nothing Then Throw New Exception("ball: no point-on-plane connect to the " & names(i))
            CheckJoint(relation, "point", 0, 0, False)
        Next
    End Sub
    ' Free motion, proved like the F10 joints: each coordinate of the pose is moved both ways with PutTransform; a free one
    ' keeps a new pose (a limited one at least one way), a locked one snaps back. rot/trans name the free world axes.
    Private Function SamePose(ByVal a As Double(), ByVal b As Double()) As Boolean
        For i As Integer = 0 To 5
1506: Dim d As Double = Math.Abs(a(i) - b(i))
1507: If i >= 3 Then d = Math.Min(d, Math.Abs(d - 2 * Math.PI))
1508: If d > If(i < 3, 0.000001, 0.00001) Then Return False
        Next
1510: Return True
    End Function
    Private Sub CheckFree(ByVal occurrence As Object, ByVal name As String, ByVal rot As String, ByVal trans As String)
1513: stepName = "free motion " & name
1514: Dim pose As Double() = PoseOf(occurrence)
1515: Dim original(15) As Double
        occurrence.GetMatrix(original)
        ' At a 90 degree turn about Y the X and Z turns are one Euler freedom: there a turn counts as free when the matrix changes.
1518: Dim gimbal As Boolean = Math.Abs(Math.Cos(pose(4))) < 0.000001
1519: Dim misses As New List(Of String)()
1520: Dim found As New List(Of String)()
        For k As Integer = 0 To 5
1522: Dim axisName As String = "XYZ".Substring(k Mod 3, 1)
1523: Dim free As Boolean = If(k < 3, trans, rot).Contains(axisName)
1524: Dim kept As Boolean = False
1525: Dim result As String = ""
            For Each sign As Double In New Double() {1, -1}
1527: Dim target As Double() = CType(pose.Clone(), Double())
                target(k) += sign * If(k < 3, 0.003, 10 * Math.PI / 180)
                occurrence.PutTransform(target(0), target(1), target(2), target(3), target(4), target(5))
1530: Dim got As Double() = PoseOf(occurrence)
1531: Dim now(15) As Double
                occurrence.GetMatrix(now)
1533: Dim changed As Boolean = False
                For i As Integer = 0 To 15
1535: If Math.Abs(now(i) - original(i)) * If(i >= 12, 1000, 1) > 0.001 Then changed = True
                Next
1537: If SamePose(got, target) OrElse (gimbal AndAlso k <> 4 AndAlso k >= 3 AndAlso changed) Then kept = True
                result &= If(sign > 0, "+", "-") & If(SamePose(got, target), "kept", If(changed, "elsewhere", "back")) & " "
                occurrence.PutTransform(pose(0), pose(1), pose(2), pose(3), pose(4), pose(5))
            Next
            found.Add(If(k < 3, "move ", "turn ") & axisName & If(kept, " free", " locked") & " (" & result.Trim() & ")")
1542: If kept <> free Then misses.Add(name & ": " & If(k < 3, "move along ", "turn about ") & axisName & " should be " & If(free, "free", "locked") & " but is " & If(kept, "free", "locked"))
        Next
1544: If Not SamePose(PoseOf(occurrence), pose) Then misses.Add(name & ": did not return to its saved pose after the free-motion check")
        LogMessage(currentRecipe & " " & name & ": " & String.Join(", ", found.ToArray()))
1546: If misses.Count > 0 Then Throw Mismatch(String.Join("; ", misses.ToArray()))
    End Sub
    ' Inside test of a world point (metres) against a leaf part: the point moved into the part's frame (R^T (p - t)) and
    ' asked of each shell of its body (Shell.IsPointInside; Body has no point test, measured on z87).
    Private Function LeafContains(ByVal document As Object, ByVal m As Double(), ByVal p As Double()) As Boolean
1551: Dim d As Double() = {p(0) - m(12), p(1) - m(13), p(2) - m(14)}
1552: Dim local As Double() = {m(0) * d(0) + m(1) * d(1) + m(2) * d(2), m(4) * d(0) + m(5) * d(1) + m(6) * d(2), m(8) * d(0) + m(9) * d(1) + m(10) * d(2)}
1553: Return BodyContains(document.Models.Item(1).Body, local)
    End Function
    Private Function BodyContains(ByVal body As Object, ByVal local As Double()) As Boolean
1556: Dim shells As Object = body.Shells
        For i As Integer = 1 To CInt(shells.Count)
1558: If CBool(shells.Item(i).IsPointInside(local)) Then Return True
        Next
1560: Return False
    End Function
    Private Function LeafDocument(ByVal occurrence As Object) As Object
        For Each member As String In New String() {"OccurrenceDocument", "SubOccurrenceDocument"}
            Try
1565: Return CallByName(occurrence, member, CallType.Get)
            Catch
            End Try
        Next
1569: Return occurrence.ThisAsOccurrence.OccurrenceDocument
    End Function
    ' The answer key's probe points (world mm, "in" = inside some part, "out" = in none): they see which side a mirror
    ' put the rounded corner on, and an edited source part's new height.
    Private Sub CheckProbes(ByVal doc As Object, ByVal probes As Array)
1574: stepName = "probe points"
1575: Dim leaves As New List(Of Object())()
        For i As Integer = 1 To CInt(doc.Occurrences.Count)
            CollectProbeLeaves(doc.Occurrences.Item(i), leaves)
        Next
1579: Dim misses As New List(Of String)()
        For k As Integer = 0 To probes.Length \ 4 - 1
1581: Dim p As Double() = {CDbl(probes.GetValue(k * 4)) / 1000, CDbl(probes.GetValue(k * 4 + 1)) / 1000, CDbl(probes.GetValue(k * 4 + 2)) / 1000}
1582: Dim want As Boolean = CDbl(probes.GetValue(k * 4 + 3)) <> 0
1583: Dim inside As Boolean = False
            For Each leaf As Object() In leaves
1585: If LeafContains(leaf(0), CType(leaf(1), Double()), p) Then inside = True
            Next
1587: If inside <> want Then misses.Add("point (" & CStr(p(0) * 1000) & ", " & CStr(p(1) * 1000) & ", " & CStr(p(2) * 1000) & ") is " & If(inside, "inside", "outside") & " the parts, expected " & If(want, "inside", "outside"))
        Next
        LogMessage(currentRecipe & " probes: " & CStr(probes.Length \ 4) & " checked, " & CStr(misses.Count) & " wrong")
1590: If misses.Count > 0 Then Throw Mismatch(String.Join("; ", misses.ToArray()))
    End Sub
    Private Sub CollectProbeLeaves(ByVal occurrence As Object, ByVal leaves As List(Of Object()))
1593: Dim children As Object = Nothing
        Try
            children = occurrence.SubOccurrences
        Catch
        End Try
1598: If children IsNot Nothing AndAlso CInt(children.Count) > 0 Then
            For i As Integer = 1 To CInt(children.Count)
                CollectProbeLeaves(children.Item(i), leaves)
            Next
            Return
        End If
1604: Dim m(15) As Double
        occurrence.GetMatrix(m)
        leaves.Add(New Object() {LeafDocument(occurrence), m})
    End Sub
    ' Free motion of a part inside a flexible (or rigid) subassembly occurrence: SubOccurrence.PutMatrix moved along
    ' each world axis and turned about each world axis through the part's origin; a free coordinate keeps the new
    ' matrix, a locked one does not (a rigid subassembly refuses every move).
    ' In a flexible occurrence Solid Edge does not solve the subassembly's relations for a part moved through the API
    ' (measured on z87, seb-b5: a 3 mm lift off its mate stays after UpdateAll and after save and reopen), so there only
    ' the free moves are proved (they must be kept); a rigid occurrence must refuse every move.
    Private Sub CheckFreeInSub(ByVal occurrence As Object, ByVal index As Integer, ByVal name As String, ByVal rot As String, ByVal trans As String, ByVal flexible As Boolean)
1615: stepName = "free motion " & name
1616: Dim child As Object = occurrence.SubOccurrences.Item(index)
1617: Dim original(15) As Double
        child.GetMatrix(original)
1619: Dim misses As New List(Of String)()
1620: Dim found As New List(Of String)()
        For k As Integer = 0 To 5
1622: Dim axisName As String = "XYZ".Substring(k Mod 3, 1)
1623: Dim free As Boolean = If(k < 3, trans, rot).Contains(axisName)
1624: Dim kept As Boolean = False
            For Each sign As Double In New Double() {1, -1}
1626: Dim target As Double() = CType(original.Clone(), Double())
1627: If k < 3 Then
                    target(12 + k) += sign * 0.003
                Else
                    ' world turn about axis k-3: each column (local axis image) is rotated
1631: Dim a As Double = sign * 10 * Math.PI / 180, c As Double = Math.Cos(a), s As Double = Math.Sin(a)
1632: Dim i1 As Integer = (k - 3 + 1) Mod 3, i2 As Integer = (k - 3 + 2) Mod 3
                    For col As Integer = 0 To 2
1634: Dim u As Double = original(col * 4 + i1), v As Double = original(col * 4 + i2)
                        target(col * 4 + i1) = c * u - s * v
                        target(col * 4 + i2) = s * u + c * v
                    Next
                End If
                child.PutMatrix(target, True)
1640: Dim now(15) As Double
                occurrence.SubOccurrences.Item(index).GetMatrix(now)
1642: Dim same As Boolean = True
                For i As Integer = 0 To 15
1644: If Math.Abs(now(i) - target(i)) * If(i >= 12, 1000, 1) > 0.0001 Then same = False
                Next
1646: If same Then kept = True
                occurrence.SubOccurrences.Item(index).PutMatrix(original, True)
            Next
            found.Add(If(k < 3, "move ", "turn ") & axisName & If(kept, " free", " locked"))
1650: If kept <> free AndAlso (free OrElse Not flexible) Then misses.Add(name & ": " & If(k < 3, "move along ", "turn about ") & axisName & " should be " & If(free, "free", "locked") & " but is " & If(kept, "free", "locked"))
        Next
1652: Dim back(15) As Double
        occurrence.SubOccurrences.Item(index).GetMatrix(back)
        For i As Integer = 0 To 15
1655: If Math.Abs(back(i) - original(i)) * If(i >= 12, 1000, 1) > 0.0001 Then
                misses.Add(name & ": did not return to its saved pose after the free-motion check")
                Exit For
            End If
        Next
        LogMessage(currentRecipe & " " & name & ": " & String.Join(", ", found.ToArray()))
1661: If misses.Count > 0 Then Throw Mismatch(String.Join("; ", misses.ToArray()))
    End Sub
    ' Distinct top-level occurrences (part or subassembly name and placement): Occurrences lists pattern copies once or
    ' twice (measured), so a pattern design checks this count instead of Occurrences.Count.
    Private Sub CheckDistinctOccurrences(ByVal doc As Object, ByVal expected As Integer)
1666: Dim seen As New HashSet(Of String)()
        For i As Integer = 1 To CInt(doc.Occurrences.Count)
1668: Dim o As Object = doc.Occurrences.Item(i)
1669: Dim m(15) As Double
            o.GetMatrix(m)
1671: Dim key As String = System.Text.RegularExpressions.Regex.Replace(CStr(o.Name), ":\d+\z", "")
            For Each v As Double In m
                key &= ";" & Math.Round(v, 4).ToString("0.0000", System.Globalization.CultureInfo.InvariantCulture)
            Next
            seen.Add(key)
        Next
1677: If seen.Count <> expected Then Throw Mismatch("assembly has " & CStr(seen.Count) & " distinct occurrences, expected " & CStr(expected))
    End Sub
    Private Sub CollectLeaves(ByVal occurrence As Object, ByVal leaves As List(Of Double()), ByVal seen As HashSet(Of String))
1680: Dim children As Object = Nothing
        Try
            children = occurrence.SubOccurrences
        Catch
        End Try
1685: If children IsNot Nothing AndAlso CInt(children.Count) > 0 Then
            For i As Integer = 1 To CInt(children.Count)
                CollectLeaves(children.Item(i), leaves, seen)
            Next
            Return
        End If
1691: Dim m(15) As Double
        occurrence.GetMatrix(m)
        ' world point = R * local + t; m holds the columns of R (images of the local X, Y, Z axes), then t in metres
1694: Dim leaf As Double() = {m(12) * 1000, m(13) * 1000, m(14) * 1000, m(0), m(4), m(8), m(1), m(5), m(9), m(2), m(6), m(10)}
1695: Dim key As String = ""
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
1708: If seen.Add(key) Then leaves.Add(leaf)
    End Sub
    ' Every leaf part's placement in the top assembly against the answer key: per expected leaf t(3), R(9) row-major and
    ' two flags (check t, check R). Leaves are matched as a set (Solid Edge does not keep the recipe's names).
    Private Sub CheckPlacements(ByVal doc As Object, ByVal expected As Array)
1713: stepName = "placements"
1714: Dim leaves As New List(Of Double())()
1715: Dim seen As New HashSet(Of String)()
        For i As Integer = 1 To CInt(doc.Occurrences.Count)
            CollectLeaves(doc.Occurrences.Item(i), leaves, seen)
        Next
1719: Dim count As Integer = expected.Length \ 14
1720: Dim used(leaves.Count - 1) As Boolean
1721: Dim misses As New List(Of String)()
        ' Leaves with a scored rotation are matched first, so a leaf whose rotation is not scored (a ring or pin at the same
        ' place) cannot take the occurrence another leaf needs.
1724: Dim order As New List(Of Integer)()
        For pass As Integer = 0 To 1
            For e As Integer = 0 To count - 1
1727: If (CDbl(expected.GetValue(e * 14 + 13)) <> 0) = (pass = 0) Then order.Add(e)
            Next
        Next
        For Each e As Integer In order
1731: Dim checkT As Boolean = CDbl(expected.GetValue(e * 14 + 12)) <> 0, checkR As Boolean = CDbl(expected.GetValue(e * 14 + 13)) <> 0
1732: Dim hit As Integer = -1
            For l As Integer = 0 To leaves.Count - 1
1734: If used(l) Then Continue For
1735: Dim ok As Boolean = True
                For j As Integer = 0 To 11
1737: If (j < 3 AndAlso checkT AndAlso Math.Abs(leaves(l)(j) - CDbl(expected.GetValue(e * 14 + j))) > 0.01) OrElse (j >= 3 AndAlso checkR AndAlso Math.Abs(leaves(l)(j) - CDbl(expected.GetValue(e * 14 + j))) > 0.00001) Then ok = False
                Next
1739: If ok Then
                    hit = l
                    Exit For
                End If
            Next
1744: If hit < 0 Then
                misses.Add("no part placed at t=(" & CStr(expected.GetValue(e * 14)) & ", " & CStr(expected.GetValue(e * 14 + 1)) & ", " & CStr(expected.GetValue(e * 14 + 2)) & ")" & If(checkR, " with the expected rotation", ""))
            Else
                used(hit) = True
            End If
        Next
1750: Dim text As New List(Of String)()
        For Each leaf As Double() In leaves
1752: Dim parts As New List(Of String)()
            For Each v As Double In leaf
                parts.Add(Math.Round(v, 4).ToString(System.Globalization.CultureInfo.InvariantCulture))
            Next
            text.Add("[" & String.Join(",", parts.ToArray()) & "]")
        Next
        LogMessage(currentRecipe & " placements: " & String.Join(" ", text.ToArray()))
1759: If leaves.Count <> count Then misses.Add(CStr(leaves.Count) & " part placements, expected " & CStr(count))
1760: If misses.Count > 0 Then Throw Mismatch(String.Join("; ", misses.ToArray()))
    End Sub
    Private Sub SuppressOccurrence(ByVal occurrence As Object, ByVal suppress As Boolean)
1763: Dim variable As Object=If(CBool(occurrence.HasSuppressionVariable()),occurrence.GetSuppressionVariable(),occurrence.AddSuppressionVariable())
        variable.Suppress=suppress
1765: If CBool(variable.Suppress)<>suppress Then Throw New Exception("Occurrence suppression did not persist")
    End Sub
    Private Sub AssemblyState(ByVal doc As Object, ByVal occurrences As Array, ByVal name As String, ByVal active As String, ByVal modelState As Boolean)
1768: BlankProperties(doc)
        doc.Save()
1770: If modelState Then
            stepName="CreateFamilyFile"
            doc.CreateFamilyFile("master",name,False)
1773: Dim members As Object=doc.AssemblyFamilyMembers
            stepName="Family.ActivateMember/second"
            members.ActivateMember(name)
            For Each occurrence As Object In occurrences
                stepName="Family.ExcludeObject"
                members.Item(name).ExcludeObject(occurrence)
            Next
            stepName="Family.ActivateMember/final"
            members.ActivateMember(active)
1782: If CStr(members.ActiveMember)<>active Then Throw New Exception("Assembly member activation did not persist")
        Else
            ' Measured on Solid Edge 2026 (z87, 2026-11-23): Configurations.Apply changes the occurrences' display state only when Solid Edge
            ' has a visible window. Hidden (Application.Visible = False) every occurrence stays Visible = True after Apply, so the view
            ' representation cannot be applied and read back; the recipe is then reported as not scripted, never as built.
1787: If Not CBool(doc.Application.Visible) Then
1788: Dim hidden As New Exception("View representations need a visible Solid Edge window: with Application.Visible = False, Configurations.Apply leaves every occurrence Visible = True (measured on Solid Edge 2026), so the hidden view cannot be applied and read back. Start Solid Edge visibly to build this recipe")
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
1804: If CBool(occurrence.Visible)<>(active="Default") Then Throw New Exception("View representation visibility did not persist")
            Next
        End If
    End Sub

    Private Function MultiFlange(ByVal doc As Object, ByVal model As Object, ByVal payload As String, ByVal thickness As Double, ByVal radius As Double, ByVal neutral As Double) As Object
1810: Dim serializer As New JavaScriptSerializer(),settings As Object=serializer.DeserializeObject(payload)
1811: Dim originalLow(2),originalHigh(2) As Double:model.Body.GetExactRange(originalLow,originalHigh)
1812: If settings.ContainsKey("bend_radius") Then radius=CDbl(settings("bend_radius"))/1000
        For Each selector As Object In settings("edges")
            stepName="multi-edge MultiEdgeFlanges.Add"
1815: Dim geometry As Object=selector("edge"),point As Object=geometry("through")
1816: Dim edge As Object=EdgeAt(model,CDbl(point(0))/1000,CDbl(point(1))/1000,CDbl(point(2))/1000,"XYZ".IndexOf(CStr(geometry("dir"))))
1817: Dim before As Double=BodyVolume(doc),m As Object=System.Reflection.Missing.Value
1818: Dim feature As Object=InvokeMultiEdgeFlange(model.MultiEdgeFlanges,New Object(){1,New Object(){edge},If(CStr(settings("direction"))="+Z",2,1),CDbl(settings("height"))/1000,m,m,ApiConstant("FeaturePropertyConstants","igOutsideDimension"),m,m,m,m,m,m,m,m,CDbl(settings("angle"))*Math.PI/180,134,m,m,m,m,m,m,m,m,m})
            CheckFeature(doc,feature,before,"add","multi flange edge",False)
1820: Dim grownLow(2),grownHigh(2) As Double:model.Body.GetExactRange(grownLow,grownHigh)
1821: Dim z1 As Double=grownLow(2),z2 As Double=grownHigh(2)
1822: If CStr(settings("direction"))="+Z" AndAlso (z2<=originalHigh(2)+0.0000001 OrElse z1<originalLow(2)-0.0000001) Then Throw New Exception("Multi-edge flange direction differs from +Z")
1823: Dim relief As String=If(settings.ContainsKey("bend_relief"),CStr(settings("bend_relief")),"default")
1824: Dim width As Double=-1
1825: If settings.ContainsKey("bend_relief_width") AndAlso Not TypeOf settings("bend_relief_width") Is String Then width=CDbl(settings("bend_relief_width"))/1000
1826: If relief<>"default" OrElse width>=0 Then FlangeRelief(feature,relief,width,-1)
        Next
        stepName="CloseCorners.Add/base thickness edge"
1829: Dim input As Object=EdgeAt(model,originalHigh(0)-radius-thickness,originalHigh(1)-radius-thickness,(originalLow(2)+originalHigh(2))/2,2)
1830: Dim treatment As Integer
        Select Case CStr(settings("corner_relief"))
        Case "round":treatment=5
        Case "square":treatment=8
        Case "tear":treatment=4
        Case Else:Throw New Exception("Unknown corner relief shape")
        End Select
1837: Dim size As Double=CDbl(settings("corner_relief_size"))/1000,gap As Double=CDbl(settings("corner_gap"))/1000
1838: Dim previous As Double=BodyVolume(doc)
1839: Dim corner As Object=ApiType("CloseCorners").GetMethod("Add").Invoke(model.CloseCorners,New Object(){input,1,treatment,size,gap,0.5,0.0,size,Math.PI/4})
1840: If CInt(corner.Status)<>ApiConstant("FeatureStatusConstants","igFeatureOK") Then Throw New Exception("Corner relief Status=" & corner.Status)
        CheckFeature(doc,corner,previous,"change","corner relief",False)
1842: If CInt(corner.TreatmentType)<>treatment OrElse Math.Abs(CDbl(corner.CornerGap)-gap)>0.000000001 Then Throw New Exception("Corner relief type/gap differs from recipe")
1843: If treatment=5 AndAlso Math.Abs(CDbl(corner.TreatmentDiameter)-size)>0.000000001 Then Throw New Exception("Corner relief diameter differs from recipe")
1844: If treatment=8 AndAlso Math.Abs(CDbl(corner.SquareSize)-size)>0.000000001 Then Throw New Exception("Square corner relief size differs from recipe")
1845: Return corner
    End Function

    Private Function MakeHem(ByVal doc As Object, ByVal model As Object, ByVal kind As String, ByVal direction As String, ByVal gap As Double, ByVal length As Double, ByVal thickness As Double, ByVal neutral As Double) As Object
        stepName="Hems.Add"
1850: Dim low(2),high(2) As Double:model.Body.GetExactRange(low,high)
1851: Dim y As Double=If(direction="-Y",high(1)-thickness,high(1))
1852: Dim edge As Object=EdgeAt(model,(low(0)+high(0))/2,y,high(2),0)
1853: Dim radius As Double,straight As Double,hemType As Integer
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
1865: Throw New Exception("Unknown hem type " & kind)
        End Select
1867: If radius<=0 OrElse straight<=0 Then Throw New Exception("Invalid hem radius or straight length")
1868: Dim method As System.Reflection.MethodInfo=ApiType("Hems").GetMethod("Add")
1869: Dim args As Object()={edge,hemType,radius,straight,9,11,14,thickness/2,4*thickness,1.5*Math.PI,0.0,thickness,thickness,neutral}
1870: Dim feature As Object=method.Invoke(model.Hems,BindFlangeArguments(method,args))
1871: If CInt(feature.Status)<>ApiConstant("FeatureStatusConstants","igFeatureOK") Then Throw New Exception("Hem feature Status=" & feature.Status & "; type=" & hemType & ", radius=" & radius & ", straight=" & straight)
1872: Dim afterLow(2),afterHigh(2) As Double:model.Body.GetExactRange(afterLow,afterHigh)
1873: If direction="-Y" AndAlso afterHigh(1)>high(1)+0.0000001 Then Throw New Exception("Hem grew in +Y; expected -Y")
1874: If direction="+Y" AndAlso afterHigh(1)<=high(1)+0.0000001 Then Throw New Exception("Hem did not grow in +Y")
1875: Return feature
    End Function

    Private Function UpperFlangeBounds(ByVal model As Object) As Double()
1879: Dim bodyLow(2),bodyHigh(2) As Double
        model.Body.GetExactRange(bodyLow,bodyHigh)
1881: Dim matches As New List(Of Double())(),faces As Object=model.Body.Faces(ApiConstant("FeatureTopologyQueryTypeConstants","igQueryAll"))
        For i As Integer=1 To CInt(faces.Count)
1883: Dim low(2),high(2) As Double
            faces.Item(i).GetRange(low,high)
1885: If Math.Abs(low(1)-bodyHigh(1))<0.0000001 AndAlso Math.Abs(high(1)-bodyHigh(1))<0.0000001 AndAlso high(2)>0.01 AndAlso high(0)-low(0)>0.0000001 Then matches.Add(New Double(){low(0),high(0)})
        Next
1887: If matches.Count<>1 Then Throw New Exception("Partial flange outer face expected one match; measured " & matches.Count)
1888: Return matches(0)
    End Function
    Private Sub PartialFlange(ByVal doc As Object, ByVal model As Object, ByVal firstOffset As Double, ByVal width As Double, ByVal secondOffset As Double)
        stepName="partial flange extent"
        ' The extent was set in the MultiEdgeFlanges.Add call (this edge type has no editable width variables); read it
        ' back from the faces of the body: the flange's outer face must span the requested x range.
1894: Dim low(2),high(2) As Double:model.Body.GetExactRange(low,high)
1895: Dim span As Double=high(0)-low(0)
1896: Dim wantedHigh As Double=If(width>=0,firstOffset+width,span-secondOffset)
1897: Dim actual() As Double=UpperFlangeBounds(model)
1898: If Math.Abs(actual(0)-(low(0)+firstOffset))>0.0000001 OrElse Math.Abs(actual(1)-(low(0)+wantedHigh))>0.0000001 Then Throw New Exception("Partial flange X bounds: measured " & actual(0)*1000 & "," & actual(1)*1000 & "; expected " & (low(0)+firstOffset)*1000 & "," & (low(0)+wantedHigh)*1000 & " mm")
        ' CheckFeature already gated the Status and the volume. Installed 2026 CE sometimes raises E_FAIL when a feature's
        ' Status is read right after the add, so this second read is best effort: the face bounds above are the gate.
1901: Dim healthy As Integer = -1
        For attempt As Integer = 1 To 3
            Try
                healthy = CInt(model.MultiEdgeFlanges.Item(model.MultiEdgeFlanges.Count).Status)
                Exit For
            Catch ex As Exception
                LogMessage("Partial flange Status unreadable (attempt " & CStr(attempt) & "): " & SafeError(ex))
                System.Threading.Thread.Sleep(300)
            End Try
        Next
1911: If healthy <> -1 AndAlso healthy <> CInt(ApiConstant("FeatureStatusConstants","igFeatureOK")) Then Throw New Exception("Partial flange edit left an unhealthy feature")
    End Sub
    Private Sub MakeFlatPattern(ByVal doc As Object, ByVal model As Object)
        stepName="FlatPatternModels.Add"
1915: Dim flat As Object=doc.FlatPatternModels.Add(model)
1916: Dim edge As Object=EdgeAt(model,0.05,0,0,0)
1917: Dim face As Object=FaceAt(model,0.05,0.03,0.002,0,0,1)
1918: Dim method As System.Reflection.MethodInfo=ApiType("FlatPatterns").GetMethod("Add")
        stepName="FlatPatterns.Add"
1920: Dim feature As Object=method.Invoke(flat.FlatPatterns,New Object(){edge,face,edge.StartVertex,0})
1921: If CInt(feature.Status)<>ApiConstant("FeatureStatusConstants","igFeatureOK") Then Throw New Exception("Flat pattern feature Status=" & feature.Status)
1922: Dim low(2),high(2) As Double
        flat.Body.GetExactRange(low,high)
1924: If (high(0)-low(0))*(high(1)-low(1))*(high(2)-low(2))<=0 Then Throw New Exception("Flat pattern has no solid bounds")
        model.MakeActive()
1926: If Not CBool(model.IsModelActive) Then Throw New Exception("Folded model did not reactivate")
    End Sub

    Private contourNote As String = ""
    Private Function InvokeTyped(ByVal owner As Object, ByVal typeName As String, ByVal member As String, ByVal values As Object()) As Object
1931: Dim method As System.Reflection.MethodInfo = ApiType(typeName).GetMethod(member)
1932: If method Is Nothing Then Throw New Exception("Installed " & typeName & "." & member & " signature missing")
1933: If method.GetParameters().Length <> values.Length Then Throw New Exception(typeName & "." & member & " has " & CStr(method.GetParameters().Length) & " parameters; expected " & CStr(values.Length))
1934: Return method.Invoke(owner, BindFlangeArguments(method, values))
    End Function
    ' Contour flange as the first feature. The L profile is the outer face when the thickness goes to the inside of the
    ' corner and the inner face when it goes to the outside; both cross sections are computed here from the legs, the
    ' bend radius and the thickness, and the measured volume and bounds must equal one of them. Real z87 run
    ' (2026-11-22): thickness inside gave 6171.327 mm3 and bounds x 0..50, z 0..30; outside 6491.327 and z -2..30, x to 52.
    Private Sub CheckContourBase(ByVal doc As Object, ByVal model As Object, ByVal legA As Double, ByVal legB As Double, ByVal width As Double, ByVal thickness As Double, ByVal radius As Double)
        stepName="contour flange geometry"
1942: Dim measured As Double=ExactVolume(model.Body)
1943: Dim bend As Double=(Math.PI/2)*(radius+thickness/2)
1944: Dim inside As Double=width*thickness*((legA-radius-thickness)+(legB-radius-thickness)+bend)
1945: Dim outside As Double=width*thickness*((legA-radius)+(legB-radius)+bend)
1946: Dim low(2),high(2) As Double:model.Body.GetExactRange(low,high)
1947: Dim insideBox As Boolean=Math.Abs(low(2))<0.0000001 AndAlso Math.Abs(high(0)-legA)<0.0000001
1948: Dim outsideBox As Boolean=Math.Abs(low(2)+thickness)<0.0000001 AndAlso Math.Abs(high(0)-legA-thickness)<0.0000001
1949: If insideBox AndAlso Math.Abs(measured-inside)<=inside*0.0001 Then
            contourNote="thickness inside the corner"
        ElseIf outsideBox AndAlso Math.Abs(measured-outside)<=outside*0.0001 Then
            contourNote="thickness outside the corner"
        Else
1954: Throw New Exception("Contour flange volume " & CStr(measured*1000000000.0) & " mm3 matches neither side of the L: inside " & CStr(inside*1000000000.0) & ", outside " & CStr(outside*1000000000.0))
        End If
1956: If Math.Abs(high(1)-low(1)-width)>0.0000001 Then Throw New Exception("Contour flange width " & CStr((high(1)-low(1))*1000) & " mm; expected " & CStr(width*1000))
        LogMessage("Contour flange: " & contourNote)
    End Sub
    ' The flange's bend: the first of its two cylindrical faces (inner and outer). Unbends.Add takes one bend face and
    ' unfolds the whole bend (real run: S11a volume 15390.619, flat y to 76.953).
    Private Function BendFace(ByVal model As Object) As Object
        stepName="bend face lookup"
1963: Dim found As New List(Of Object)()
1964: Dim faces As Object=model.Body.Faces(ApiConstant("FeatureTopologyQueryTypeConstants","igQueryAll"))
        For i As Integer=1 To CInt(faces.Count)
1966: Dim face As Object=faces.Item(i)
1967: If IsBendFace(face) Then found.Add(face)
        Next
1969: If found.Count<>2 Then Throw New Exception("Expected the inner and outer bend face of one bend; found " & CStr(found.Count))
1970: Return found(0)
    End Function
    ' The flat face of an unfolded bend zone: a planar face on the top plane (z = thickness) that is narrower than 10 mm along y.
    ' Rebends.Add takes this one face and folds the whole bend back (real run on Solid Edge 2026).
    Private Function FlatBendFace(ByVal model As Object, ByVal thickness As Double) As Object
        stepName="flat bend face lookup"
1976: Dim found As New List(Of Object)()
1977: Dim faces As Object=model.Body.Faces(ApiConstant("FeatureTopologyQueryTypeConstants","igQueryAll"))
        For i As Integer=1 To CInt(faces.Count)
1979: Dim face As Object=faces.Item(i)
1980: Dim low(2),high(2) As Double
1981: face.GetRange(low,high)
1982: If high(2)-low(2)<0.0000001 AndAlso Math.Abs(low(2)-thickness)<0.0000001 AndAlso high(1)-low(1)>0.0001 AndAlso high(1)-low(1)<0.01 Then found.Add(face)
        Next
1984: If found.Count=0 Then Throw New Exception("No flat bend face on the unfolded sheet")
1985: Return found(0)
    End Function
    Private Function IsBendFace(ByVal face As Object) As Boolean
1988: Dim low(2),high(2) As Double
1989: face.GetRange(low,high)
1990: Dim spans As Integer=0
        For k As Integer=0 To 2
1992: If high(k)-low(k)>0.0000001 Then spans+=1
        Next
        ' a planar face of this part is flat in one axis; a bend face is curved in two
1995: Dim a1 As Double=high(1)-low(1),a2 As Double=high(2)-low(2),a0 As Double=high(0)-low(0)
1996: Return spans=3 OrElse (spans=2 AndAlso a0>0.0000001 AndAlso a1>0.0000001 AndAlso a2>0.0000001)
    End Function

    Private Function ParametricPlate(ByVal doc As Object, ByVal name As String, ByVal width As Double, ByVal height As Double, ByVal distance As Double, ByVal expression As String) As Object
        stepName="Variables.Add/plate_w"
2001: Dim variable As Object=doc.Variables.Add(name,width.ToString("R",Globalization.CultureInfo.InvariantCulture) & " mm",1)
2002: Dim profile As Object=doc.ProfileSets.Add().Profiles.Add(BasePlane(doc,"XY"))
2003: Dim points As Double(,)={{-width/2000,-height/2000},{width/2000,-height/2000},{width/2000,height/2000},{-width/2000,height/2000}}
2004: Dim lines(3) As Object
        For i As Integer=0 To 3
2006: Dim j As Integer=(i+1) Mod 4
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
2018: Dim dimension As Object=profile.Dimensions.AddLength(lines(0))
        dimension.Value=width/1000
        dimension.Formula=name
2021: If CInt(profile.End(1))<>0 Then Throw New Exception("Parametric rectangle invalid")
2022: Dim profiles As Array=TypedArray("Profile",New Object(){profile})
2023: Dim model As Object=doc.Models.AddFiniteExtrudedProtrusion(1,profiles,PlaneSide(profile.Plane,2,2),distance/1000)
        stepName="depth variable query"
2025: Dim variables As Object=doc.Variables.Query("*")
2026: Dim bound As Integer=0
        For i As Integer=1 To CInt(variables.Count)
2028: Dim candidate As Object=variables.Item(i)
            Try
2030: Dim variableName As String=CStr(doc.Variables.GetName(candidate))
2031: If variableName<>name AndAlso Math.Abs(CDbl(candidate.Value)-distance/1000)<0.000000001 Then
2032: candidate.Formula=expression
2033: If CStr(candidate.Formula).Replace(" ","").ToLowerInvariant()<>expression.Replace(" ","").ToLowerInvariant() Then Throw New Exception("Depth formula did not persist")
                    bound+=1
                End If
            Catch ex As System.MissingMemberException
                ' Query can include non-numeric table rows; those cannot be depth dimensions.
            End Try
        Next
2040: If bound<>1 Then Throw New Exception("Depth expression expected one dimension; bound " & bound)
2041: If Math.Abs(CDbl(variable.Value)-width/1000)>0.000000001 OrElse CStr(dimension.Formula).ToLowerInvariant()<>name.ToLowerInvariant() Then Throw New Exception("Native width parameter binding differs from recipe")
2042: Return model
    End Function

    Private Sub FlangeRelief(ByVal feature As Object, ByVal relief As String, ByVal width As Double, ByVal depth As Double)
2046: If relief<>"default" Then
2047: Dim value As Integer=ApiConstant("FlangeFeatureConstants",If(relief="round","seFlangeBendReliefRound","seFlangeBendReliefSquare"))
            stepName="FlangeRelief/Type"
            feature.BendReliefType=value
2050: If CInt(feature.BendReliefType)<>value Then Throw New Exception("Flange relief type did not persist")
        End If
2052: If width>=0 Then
            stepName="FlangeRelief/UseGlobalWidth"
            feature.UseGlobalBendReliefWidth=False
            stepName="FlangeRelief/Width"
            feature.BendReliefWidth=width
2057: If Math.Abs(CDbl(feature.BendReliefWidth)-width)>0.00000001 Then Throw New Exception("Flange relief width did not persist")
        End If
2059: If depth>=0 Then
            feature.UseGlobalBendReliefDepth=False
            stepName="FlangeRelief/Depth"
            feature.BendReliefDepth=depth
2063: If Math.Abs(CDbl(feature.BendReliefDepth)-depth)>0.00000001 Then Throw New Exception("Flange relief depth did not persist")
        End If
2065: If CInt(feature.Status)<>ApiConstant("FeatureStatusConstants","igFeatureOK") Then Throw New Exception("Flange relief edit left unhealthy feature Status=" & feature.Status)
    End Sub

    Private Sub ApplyAppearance(ByVal doc As Object, ByVal target As Object, ByVal color As String, ByVal kind As String)
        stepName="FaceStyles.Add"
2070: Dim parent As String = ""
2071: Dim style As Object=Nothing
        Try
            style=doc.FaceStyles.Item("FixtureBuilderSE_" & color)
        Catch ex As Exception
            style=doc.FaceStyles.Add("FixtureBuilderSE_" & color,parent)
        End Try
2077: Dim red As Single = If(color = "red", CSng(1), CSng(0)), blue As Single = If(color = "blue", CSng(1), CSng(0))
2078: Dim green As Single = If(color = "green", CSng(1), CSng(0))
        stepName="FaceStyle.SetDiffuse"
        style.SetDiffuse(red, green, blue)
        stepName="ApplyAppearance/" & kind
2082: If kind = "model" Then
            ApiType("Body").GetProperty("Style").SetValue(target.Body, style, Nothing)
        ElseIf kind = "occurrence" Then
            ApiType("Occurrence").GetProperty("FaceStyle").SetValue(target, style, Nothing)
        Else
            ApiType("Face").GetProperty("Style").SetValue(target, style, Nothing)
        End If
2089: Dim assigned As Object
2090: If kind="model" Then
            assigned=ApiType("Body").GetProperty("Style").GetValue(target.Body,Nothing)
        ElseIf kind="occurrence" Then
            assigned=ApiType("Occurrence").GetProperty("FaceStyle").GetValue(target,Nothing)
        Else
            assigned=ApiType("Face").GetProperty("Style").GetValue(target,Nothing)
        End If
2097: Dim r, g, b As Single
        assigned.GetDiffuse(r,g,b)
2099: If Math.Abs(r-red) > 0.00001 OrElse Math.Abs(g-green) > 0.00001 OrElse Math.Abs(b-blue) > 0.00001 Then Throw New Exception("Appearance did not retain requested RGB")
    End Sub

    Private Function Dependency(ByVal id As String) As String
        Try
2104: Dim filename As String = Path.Combine(RunFolder, id & ".par")
2105: If Not File.Exists(filename) Then Throw New Exception("Missing successful native dependency " & id)
2106: Return filename
        Catch ex As Exception
2108: If Not ex.Data.Contains("FixtureLine") Then ex.Data("FixtureLine") = Erl()
            Throw
        End Try
    End Function
    Private Sub ClearInitialRelations(ByVal occurrence As Object)
        Try
        ' Newly inserted occurrence has no user relations; remove automatic ground.
        For i As Integer = occurrence.Relations3d.Count To 1 Step -1
2116: occurrence.Relations3d.Item(i).Delete()
        Next
        Catch ex As Exception
2119: If Not ex.Data.Contains("FixtureLine") Then ex.Data("FixtureLine") = Erl()
            Throw
        End Try
    End Sub
    Private Function SafeError(ByVal ex As Exception) As String
        While ex.InnerException IsNot Nothing
            ex = ex.InnerException
        End While
2127: Dim message As String = ex.Message
        message = System.Text.RegularExpressions.Regex.Replace(message, "(?i)[A-Z]:\\[^\r\n""<>|]*|\\\\[^\r\n""<>|]+", "<path>")
        message = System.Text.RegularExpressions.Regex.Replace(message, "/(?:[^\s/]+/)+[^\s]*", "<path>")
        For Each value As String In New String() {Environment.UserName, Environment.MachineName}
2131: If value.Length > 0 Then message = System.Text.RegularExpressions.Regex.Replace(message, "(?i)\b" & System.Text.RegularExpressions.Regex.Escape(value) & "\b", "<private>")
        Next
2133: Return message
    End Function

    Private Sub BlankProperties(ByVal doc As Object)
2137: Dim sets As Object = doc.Properties
2138: Dim summary As Object = doc.SummaryInfo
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
2153: If prop Is Nothing Then Continue For
                Try
2155: Dim key As String = CStr(prop.Name).Replace(" ", "").Replace("-", "").ToLowerInvariant()
2156: If New List(Of String)(New String() {"author", "company", "lastauthor", "lastsavedby", "manager", "username", "hardware"}).Contains(key) Then prop.Value = ""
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
2168: Dim low() As Double = {Double.PositiveInfinity, Double.PositiveInfinity, Double.PositiveInfinity}
2169: Dim high() As Double = {Double.NegativeInfinity, Double.NegativeInfinity, Double.NegativeInfinity}
2170: Dim volume As Double = 0, bodies As Integer = 0, faces As Integer = 0, edges As Integer = 0
2171: Dim vertices As New SortedSet(Of String)()
2172: Dim readable As New List(Of Object)()
        For i As Integer = 1 To CInt(doc.Models.Count)
            Try
2175: Dim candidate As Object = doc.Models.Item(i).Body
2176: Dim probe(2), probe2(2) As Double
2177: candidate.GetExactRange(probe, probe2)
                readable.Add(candidate)
            Catch readFailure As System.Runtime.InteropServices.COMException
                LogMessage("model " & CStr(i) & " has no readable body; skipped in the measurement")
            End Try
        Next
        For Each body As Object In readable
2184: Dim a(2), b(2) As Double
            body.GetExactRange(a, b)
            ' Measured on z87: with several bodies the exact physical-properties call reports the whole part for each body,
            ' so each body is read with its own Body.Volume (exact for planar and cylindrical solids) instead.
            volume += If(readable.Count > 1, CDbl(body.Volume), ExactVolume(body)) * 1000000000.0
            bodies += 1
            faces += CInt(body.Faces(ApiConstant("FeatureTopologyQueryTypeConstants", "igQueryAll")).Count)
            edges += CInt(body.Edges(ApiConstant("FeatureTopologyQueryTypeConstants", "igQueryAll")).Count)
            For j As Integer=1 To CInt(body.Vertices.Count)
2193: Dim point(2) As Double
                body.Vertices.Item(j).GetPointData(point)
                vertices.Add(String.Join(",",Array.ConvertAll(point,Function(v) Math.Round(v*1000,6).ToString("F6",Globalization.CultureInfo.InvariantCulture))))
            Next
            For k As Integer = 0 To 2
                low(k) = Math.Min(low(k), a(k) * 1000.0)
                high(k) = Math.Max(high(k), b(k) * 1000.0)
            Next
        Next
2202: If bodies = 0 OrElse Double.IsNaN(volume) OrElse Double.IsInfinity(volume) OrElse volume <= 0 Then Throw New Exception("Invalid measured solid volume")
        For k As Integer = 0 To 2
2204: If Double.IsNaN(low(k)) OrElse Double.IsInfinity(low(k)) OrElse Double.IsNaN(high(k)) OrElse Double.IsInfinity(high(k)) OrElse low(k) > high(k) Then Throw New Exception("Invalid measured bounds")
        Next
2206: Dim fingerprint As String
        Using hash As System.Security.Cryptography.SHA256=System.Security.Cryptography.SHA256.Create()
            fingerprint=Convert.ToBase64String(hash.ComputeHash(System.Text.Encoding.UTF8.GetBytes(String.Join(";",vertices))))
        End Using
2210: Return New Dictionary(Of String, Object) From {{"vertex_fingerprint",fingerprint},{"volume", volume}, {"bbox", New Object() {low, high}}, {"size", New Double() {high(0)-low(0), high(1)-low(1), high(2)-low(2)}}, {"bodies", bodies}, {"faces", faces}, {"edges", edges}}
    End Function
    Private acceptedMeasurements As New Dictionary(Of String,Dictionary(Of String,Object))()
    Private Sub MeasureSheet(ByVal doc As Object, ByVal measured As Dictionary(Of String,Object))
2214: Dim settings As New Dictionary(Of String,Object)()
        For Each entry As String() In New String()(){New String(){"thickness","seSheetMetalGlobalMaterialThickness"},New String(){"bend_radius","seSheetMetalGlobalBendRadius"},New String(){"k_factor","seSheetMetalGlobalNeutralFactor"}}
2216: Dim value As Object=Nothing
            doc.GetGlobalParameter(ApiConstant("SheetMetalGlobalConstants",entry(1)),value)
            settings(entry(0))=CDbl(value)*If(entry(0)="k_factor",1,1000)
        Next
        measured("solidworks_sheet")=settings
2221: If CInt(doc.FlatPatternModels.Count)>0 Then
2222: Dim low(2),high(2) As Double
            doc.FlatPatternModels.Item(1).Body.GetExactRange(low,high)
2224: Dim sizes() As Double={(high(0)-low(0))*1000,(high(1)-low(1))*1000,(high(2)-low(2))*1000}
            Array.Sort(sizes)
            measured("flat")=New Double(){sizes(2),sizes(1)}
        End If
    End Sub
    Private Sub CompareTwin(ByVal id As String, ByVal measured As Dictionary(Of String,Object), ByVal expected As Object, ByVal misses As List(Of String))
2230: Dim baseId As String=Nothing
2231: If expected.ContainsKey("differs_from") Then baseId=id.Substring(0,id.Length-1) & CStr(expected("differs_from"))
2232: If expected.ContainsKey("manual") AndAlso (id="P05d" OrElse id="P05f") Then baseId=If(id="P05d","P05c","P05e")
2233: If baseId Is Nothing Then Return
2234: If Not acceptedMeasurements.ContainsKey(baseId) Then
            misses.Add("differs_from: measured missing successful " & baseId & ", expected own base measurement")
            Return
        End If
2238: Dim previous As Dictionary(Of String,Object)=acceptedMeasurements(baseId)
2239: Dim same As Boolean=CDbl(previous("faces"))=CDbl(measured("faces")) AndAlso Math.Abs(CDbl(previous("volume"))-CDbl(measured("volume")))<=Math.Abs(CDbl(previous("volume")))*VolumeTolerance
        For i As Integer=0 To 1
            For k As Integer=0 To 2
2242: If Math.Abs(CDbl(previous("bbox")(i)(k))-CDbl(measured("bbox")(i)(k)))>LengthTolerance Then same=False
            Next
        Next
2245: If CStr(previous("vertex_fingerprint"))<>CStr(measured("vertex_fingerprint")) Then same=False
2246: If same Then misses.Add("differs_from " & baseId & ": measured identical volume=" & measured("volume") & ", faces=" & measured("faces") & " and bounds/vertices; expected changed geometry")
    End Sub

    Private Sub CompareNumber(ByVal misses As List(Of String), ByVal label As String, ByVal actual As Object, ByVal expected As Object, ByVal tolerance As Double)
2250: If expected Is Nothing Then Return
2251: Dim a As Double = CDbl(actual), b As Double = CDbl(expected)
2252: If Double.IsNaN(a) OrElse Double.IsInfinity(a) OrElse Math.Abs(a-b) > tolerance Then misses.Add(label & ": measured " & a.ToString("R", Globalization.CultureInfo.InvariantCulture) & ", expected " & b.ToString("R", Globalization.CultureInfo.InvariantCulture))
    End Sub
    Private Function ImportTemplate(ByVal pattern As String) As String
        ' STEP import needs a template; any installed metric template of the right kind works, ANSI Metric preferred.
2256: Dim root As String = Path.Combine(Path.GetDirectoryName(programFolder), "Template")
2257: If Not Directory.Exists(root) Then Return Nothing
2258: Dim found As New List(Of String)(Directory.GetFiles(root, pattern, SearchOption.AllDirectories))
        found.Sort(StringComparer.OrdinalIgnoreCase)
        For Each candidate As String In found
2261: If candidate.IndexOf("ANSI Metric", StringComparison.OrdinalIgnoreCase) >= 0 Then Return candidate
        Next
2263: Return If(found.Count > 0, found(0), Nothing)
    End Function
    Private Function BytesContain(ByVal data As Byte(), ByVal needle As Byte()) As Boolean
        For i As Integer = 0 To data.Length - needle.Length
2267: If data(i) = needle(0) Then
2268: Dim j As Integer = 1
                While j < needle.Length AndAlso data(i + j) = needle(j)
                    j += 1
                End While
2272: If j = needle.Length Then Return True
            End If
        Next
2275: Return False
    End Function
    Private Function StepSolidCount(ByVal stepPath As String) As Integer
2278: Return System.Text.RegularExpressions.Regex.Matches(File.ReadAllText(stepPath), "=\s*MANIFOLD_SOLID_BREP\s*\(").Count
    End Function
    ' Measured on z87 (Solid Edge 2026): the STEP export of a part split into two bodies writes only one of them (E03a holds
    ' 42000 + 18000 mm3; its STEP held one 18000 solid; the Parasolid export holds both; hiding, activating, renaming or
    ' recomputing a body changes nothing). When the STEP holds fewer solids than the part has bodies, every body is exported
    ' on its own (Model.SaveBody to Parasolid, re-entered through the metric part template, saved as STEP by Solid Edge) and
    ' those solids are joined into one shape representation of one STEP file.
    Private Sub CompleteStepBodies(ByVal app As Object, ByVal doc As Object, ByVal id As String, ByVal row As Dictionary(Of String, Object))
        ' The bodies are the models MeasurePart counts: a model whose body has no readable range (the tool body an
        ' intersect consumed, E02d) is not a body of the part.
2288: Dim models As New List(Of Object)()
        For i As Integer = 1 To CInt(doc.Models.Count)
            Try
2291: Dim probe(2), probe2(2) As Double
                doc.Models.Item(i).Body.GetExactRange(probe, probe2)
                models.Add(doc.Models.Item(i))
            Catch unreadable As System.Runtime.InteropServices.COMException
            End Try
        Next
2297: Dim bodies As Integer = models.Count
2298: Dim stepPath As String = Path.Combine(RunFolder, id & ".step")
2299: If bodies <= 1 OrElse StepSolidCount(stepPath) >= bodies Then Return
2300: stepName = "STEP/each body"
2301: Dim written As Integer = StepSolidCount(stepPath)
2302: Dim template As String = ImportTemplate("*metric part.par")
2303: If template Is Nothing Then Throw New Exception("the STEP holds " & CStr(written) & " of " & CStr(bodies) & " bodies, and no installed metric part template can re-enter one body")
2304: Dim pieces As New List(Of String)()
2305: Dim scratch As New List(Of String)()
        Try
            For i As Integer = 1 To bodies
2308: Dim stem As String = Path.Combine(RunFolder, id & "-body" & CStr(i))
                models(i - 1).SaveBody(stem, System.Reflection.Missing.Value, System.Reflection.Missing.Value)
2310: Dim xt As String = stem & ".x_t"
2311: If Not File.Exists(xt) Then xt = stem
2312: If Not File.Exists(xt) Then Throw New Exception("Model.SaveBody wrote no Parasolid file for body " & CStr(i))
                scratch.Add(xt)
                scratch.Add(stem & ".log")
                scratch.Add(stem & ".step")
2316: Dim one As Object = app.Documents.OpenWithTemplate(xt, template, False)
                Try
2318: BlankProperties(one)
                    one.SaveAs(stem & ".step")
                Finally
                    one.Close(False, System.Reflection.Missing.Value, False)
                End Try
2323: If StepSolidCount(stem & ".step") <> 1 Then Throw New Exception("the STEP of body " & CStr(i) & " alone holds " & CStr(StepSolidCount(stem & ".step")) & " solids")
                pieces.Add(File.ReadAllText(stem & ".step"))
            Next
            File.WriteAllText(stepPath, MergeStepSolids(pieces), New System.Text.UTF8Encoding(False))
        Finally
            For Each f As String In scratch
                Try
2330: If File.Exists(f) Then File.Delete(f)
                Catch
                End Try
            Next
        End Try
2335: If StepSolidCount(stepPath) <> bodies Then Throw New Exception("the joined STEP holds " & CStr(StepSolidCount(stepPath)) & " solids, expected " & CStr(bodies))
        row("step_note") = "Solid Edge's STEP export wrote " & CStr(written) & " of the " & CStr(bodies) & " bodies; the STEP joins each body's own Solid Edge STEP"
        LogMessage(id & ": " & CStr(row("step_note")))
    End Sub
    ' Joins the solids of several STEP files written by Solid Edge into the first file: every entity reachable from each
    ' further MANIFOLD_SOLID_BREP is renumbered past the first file's numbers and appended, and the solids are added to the
    ' first file's ADVANCED_BREP_SHAPE_REPRESENTATION. Units and context are the first file's (every piece is a metric part).
    Private Function MergeStepSolids(ByVal texts As List(Of String)) As String
2343: Dim entityPattern As New System.Text.RegularExpressions.Regex("#(\d+)\s*=\s*(.*?);\s*(?=#\d+\s*=|ENDSEC\s*;)", System.Text.RegularExpressions.RegexOptions.Singleline)
2344: Dim refPattern As New System.Text.RegularExpressions.Regex("#(\d+)")
2345: Dim baseText As String = texts(0)
2346: Dim maxId As Integer = 0
        For Each m As System.Text.RegularExpressions.Match In entityPattern.Matches(baseText)
            maxId = Math.Max(maxId, CInt(m.Groups(1).Value))
        Next
2350: Dim added As New System.Text.StringBuilder()
2351: Dim newSolids As New List(Of String)()
        For t As Integer = 1 To texts.Count - 1
2353: Dim entities As New Dictionary(Of Integer, String)()
            For Each m As System.Text.RegularExpressions.Match In entityPattern.Matches(texts(t))
                entities(CInt(m.Groups(1).Value)) = m.Groups(2).Value
            Next
2357: Dim keep As New SortedSet(Of Integer)()
2358: Dim todo As New Stack(Of Integer)()
            For Each kv As KeyValuePair(Of Integer, String) In entities
2360: If System.Text.RegularExpressions.Regex.IsMatch(kv.Value, "^MANIFOLD_SOLID_BREP\s*\(") Then
                    todo.Push(kv.Key)
                    newSolids.Add("#" & CStr(kv.Key + maxId))
                End If
            Next
2365: If todo.Count = 0 Then Throw New Exception("a body's STEP holds no MANIFOLD_SOLID_BREP")
            While todo.Count > 0
2367: Dim n As Integer = todo.Pop()
2368: If keep.Contains(n) Then Continue While
2369: If Not entities.ContainsKey(n) Then Throw New Exception("a body's STEP refers to #" & CStr(n) & ", which it does not define")
                keep.Add(n)
                For Each r As System.Text.RegularExpressions.Match In refPattern.Matches(entities(n))
                    todo.Push(CInt(r.Groups(1).Value))
                Next
            End While
2375: Dim offset As Integer = maxId
            For Each n As Integer In keep
2377: Dim body As String = refPattern.Replace(entities(n), Function(r As System.Text.RegularExpressions.Match) "#" & CStr(CInt(r.Groups(1).Value) + offset))
                added.Append("#" & CStr(n + offset) & "=" & body & ";" & vbLf)
            Next
            For Each kv As KeyValuePair(Of Integer, String) In entities
                maxId = Math.Max(maxId, offset + kv.Key)
            Next
        Next
2384: Dim shape As New System.Text.RegularExpressions.Regex("(=\s*ADVANCED_BREP_SHAPE_REPRESENTATION\s*\(\s*'[^']*'\s*,\s*\()([^)]*)(\))")
2385: If shape.Matches(baseText).Count <> 1 Then Throw New Exception("the first body's STEP has " & CStr(shape.Matches(baseText).Count) & " ADVANCED_BREP_SHAPE_REPRESENTATION entities, expected 1")
2386: Dim merged As String = shape.Replace(baseText, Function(m As System.Text.RegularExpressions.Match) m.Groups(1).Value & m.Groups(2).Value & "," & String.Join(",", newSolids.ToArray()) & m.Groups(3).Value)
2387: Dim dataEnd As Integer = merged.LastIndexOf("ENDSEC;")
2388: If dataEnd < 0 Then Throw New Exception("the first body's STEP has no ENDSEC")
2389: Return merged.Substring(0, dataEnd) & added.ToString() & merged.Substring(dataEnd)
    End Function
    Private Sub Readback(ByVal app As Object, ByVal id As String, ByVal nativeSuffix As String, ByVal row As Dictionary(Of String, Object))
        ' Reopen what was just saved (native, then the STEP translated back in) and compare with the pre-save measurement.
2393: Dim measured As Dictionary(Of String, Object) = CType(row("measured"), Dictionary(Of String, Object))
2394: Dim report As New Dictionary(Of String, Object)()
        For Each suffix As String In New String() {nativeSuffix, ".step"}
2396: Dim doc As Object = Nothing
2397: Dim misses As New List(Of String)()
2398: Dim kind As String = If(suffix = ".step", "STEP", "native")
            Try
2400: stepName = "readback/open " & kind
2401: Dim target As String = Path.Combine(RunFolder, id & suffix)
2402: If suffix <> ".step" AndAlso nativeSuffix <> ".asm" Then
                    ' A saved part or sheet metal file always carries its solid in the PARASOLID storage (stream STREAM0.P_B, stored as UTF-16 names in the
                    ' directory). A file without it opens as an empty part (a loft once saved that way), so it never counts as built.
2405: If Not BytesContain(File.ReadAllBytes(target), System.Text.Encoding.Unicode.GetBytes("STREAM0.P_B")) Then Throw New Exception(id & " saved native file has no solid body stream (PARASOLID/STREAM0.P_B)")
                End If
2407: If suffix = ".step" Then
2408: Dim template As String = ImportTemplate(If(nativeSuffix = ".asm", "*metric assembly.asm", "*metric part.par"))
2409: If template Is Nothing Then
                        report(kind) = "skipped: no installed metric template for STEP import"
                        Continue For
                    End If
2413: doc = app.Documents.OpenWithTemplate(target, template, False)
                Else
2415: doc = app.Documents.Open(target)
                End If
2417: stepName = "readback/measure " & kind
2418: If nativeSuffix = ".asm" Then
                    ' A suppressed or excluded occurrence is not counted by the live session but is stored in the file, so a
                    ' reopened assembly may hold more occurrences, never fewer.
2421: If CInt(doc.Occurrences.Count) < CInt(measured("components")) Then misses.Add(id & " " & kind & " components: measured " & CStr(doc.Occurrences.Count) & ", expected at least " & CStr(measured("components")))
2422: If suffix <> ".step" Then CompareNumber(misses, id & " native relationships", doc.Relations3d.Count, measured("relationships"), 0)
                    report(kind) = New Dictionary(Of String, Object) From {{"components", CInt(doc.Occurrences.Count)}}
                Else
2425: Dim got As Dictionary(Of String, Object) = MeasurePart(doc)
2426: If suffix = ".step" AndAlso CInt(measured("bodies")) > 1 Then
                        ' Measured on z87: Solid Edge re-enters a STEP of several bodies as one body (Import Boolean Solids joins them), so the
                        ' reopened STEP only has to be a solid no bigger than the part; the file itself must hold one solid per body.
2429: Dim solids As Integer = StepSolidCount(target)
2430: If solids <> CInt(measured("bodies")) Then misses.Add(id & " STEP solids: " & CStr(solids) & " in the file, expected " & CStr(measured("bodies")))
2431: If CDbl(got("volume")) <= 0 OrElse CDbl(got("volume")) > CDbl(measured("volume")) * 1.0001 Then misses.Add(id & " STEP volume: measured " & CStr(got("volume")) & ", expected a solid of at most " & CStr(measured("volume")))
                        report(kind) = New Dictionary(Of String, Object) From {{"volume", got("volume")}, {"bbox", got("bbox")}, {"faces", got("faces")}, {"solids", solids}, {"note", "several-body part: the file holds one solid per body; Solid Edge re-enters it as one body, so only a size bound is checked on the reopened STEP"}}
2433: If misses.Count > 0 Then Throw New Exception("saved " & kind & " readback differs: " & String.Join("; ", misses.ToArray()))
                        Continue For
                    End If
                    CompareNumber(misses, id & " " & kind & " volume", got("volume"), measured("volume"), Math.Abs(CDbl(measured("volume"))) * 0.0001)
2437: Dim lowGot As Double() = DirectCast(DirectCast(got("bbox"), Object())(0), Double()), highGot As Double() = DirectCast(DirectCast(got("bbox"), Object())(1), Double())
2438: Dim lowWant As Double() = DirectCast(DirectCast(measured("bbox"), Object())(0), Double()), highWant As Double() = DirectCast(DirectCast(measured("bbox"), Object())(1), Double())
                    For k As Integer = 0 To 2
                        CompareNumber(misses, id & " " & kind & " bbox low[" & CStr(k) & "]", lowGot(k), lowWant(k), 0.01)
                        CompareNumber(misses, id & " " & kind & " bbox high[" & CStr(k) & "]", highGot(k), highWant(k), 0.01)
                    Next
2443: If suffix <> ".step" Then CompareNumber(misses, id & " native faces", got("faces"), measured("faces"), 0)
                    report(kind) = New Dictionary(Of String, Object) From {{"volume", got("volume")}, {"bbox", got("bbox")}, {"faces", got("faces")}}
                End If
            Finally
2447: If doc IsNot Nothing Then doc.Close(False, System.Reflection.Missing.Value, False)
            End Try
2449: If misses.Count > 0 Then Throw New Exception("saved " & kind & " readback differs: " & String.Join("; ", misses.ToArray()))
        Next
        row("readback") = report
    End Sub
    Private Function CompareExpected(ByVal measured As Dictionary(Of String, Object), ByVal expected As Object) As List(Of String)
2454: Dim misses As New List(Of String)()
2455: If expected.ContainsKey("volume") AndAlso expected("volume") IsNot Nothing Then CompareNumber(misses, "volume", measured("volume"), expected("volume"), Math.Abs(CDbl(expected("volume"))) * VolumeTolerance)
2456: If expected.ContainsKey("bbox") AndAlso expected("bbox") IsNot Nothing Then
            For i As Integer = 0 To 1
                For k As Integer = 0 To 2
                    CompareNumber(misses, "bbox[" & i & "][" & k & "]", measured("bbox")(i)(k), expected("bbox")(i)(k), LengthTolerance)
                Next
            Next
        End If
2463: If expected.ContainsKey("size") AndAlso expected("size") IsNot Nothing Then
            For k As Integer = 0 To 2
                CompareNumber(misses, "size[" & k & "]", measured("size")(k), expected("size")(k), LengthTolerance)
            Next
        End If
        For Each key As String In New String() {"bodies", "faces", "edges"}
2469: If expected.ContainsKey(key) Then CompareNumber(misses, key, measured(key), expected(key), 0)
        Next
2471: If expected.ContainsKey("solidworks_sheet") Then
2472: If Not measured.ContainsKey("solidworks_sheet") Then
                misses.Add("sheet settings: measured missing, expected native sheet settings")
            Else
                For Each key As String In New String(){"thickness","bend_radius","k_factor"}
2476: If expected("solidworks_sheet").ContainsKey(key) Then CompareNumber(misses,"sheet." & key,measured("solidworks_sheet")(key),expected("solidworks_sheet")(key),If(key="k_factor",0.00000001,LengthTolerance))
                Next
            End If
        End If
2480: If expected.ContainsKey("flat") AndAlso expected("flat") IsNot Nothing Then
2481: If Not measured.ContainsKey("flat") Then
                misses.Add("flat: measured missing, expected flat dimensions")
            Else
                For k As Integer=0 To 1
                    CompareNumber(misses,"flat[" & k & "]",measured("flat")(k),expected("flat")(k),LengthTolerance)
                Next
            End If
        End If
2489: Return misses
    End Function

    ' ---- Drawings (Draft documents). Everything below is read by the emitter from solidedge_draft.vb. Lengths are metres in the API.
    Private draftDims As New List(Of Object)()

    Private Function DNum(ByVal v As Object) As Double
2496: Return Convert.ToDouble(v, Globalization.CultureInfo.InvariantCulture)
    End Function
    Private Function DDict(ByVal v As Object) As Dictionary(Of String, Object)
2499: Return CType(v, Dictionary(Of String, Object))
    End Function
    Private Function DList(ByVal v As Object) As Object()
2502: If v Is Nothing Then Return New Object() {}
2503: Return CType(v, Object())
    End Function
    Private Function DHas(ByVal d As Dictionary(Of String, Object), ByVal key As String) As Boolean
2506: Return d.ContainsKey(key) AndAlso d(key) IsNot Nothing
    End Function
    Private Function DScale(ByVal text As Object) As Double
2509: If text Is Nothing Then Return 1.0
2510: Dim p As String() = CStr(text).Split(":"c)
2511: Return DNum(p(0)) / DNum(p(1))
    End Function
    Private Function DSheetCode(ByVal size As String, ByVal orientation As String) As Integer
2514: Dim tall As Boolean = orientation.StartsWith("portrait")
2515: If size = "A4" Then Return If(tall, 28, 29)
2516: If size = "A3" Then Return If(tall, 30, 31)
2517: If size = "Letter" Then Return If(tall, 12, 13)
2518: Throw New Exception("Sheet size " & size & " is not mapped")
    End Function
    Private Function DTemplate() As String
2521: Dim p As String = Path.Combine(Path.GetDirectoryName(programFolder), "Template", "ISO Metric", "iso metric draft.dft")
2522: If Not File.Exists(p) Then Throw New Exception("The installed Solid Edge has no ISO Metric draft template")
2523: Return p
    End Function
    Private Sub DBuildPart(ByVal app As Object, ByVal partId As String)
2526: Dim target As String = Path.Combine(RunFolder, partId & ".par")
2527: If File.Exists(target) Then Return
2528: Dim doc As Object = Nothing
        Try
2530: stepName = "draft model " & partId
            currentRecipe = partId
2532: doc = app.Documents.Add("SolidEdge.PartDocument")
2533: doc.ModelingMode = 2
            InitializeInterop(app)
2535: BuildDesign(doc, partId)
2536: BlankProperties(doc)
2537: doc.SaveAs(target)
            ' The STEP copy is the reference a reader's result is compared with, as for every other recipe.
2539: stepName = "draft model STEP " & partId
2540: BlankProperties(doc)
2541: doc.SaveAs(Path.ChangeExtension(target, ".step"))
        Finally
            currentRecipe = ""
2544: If doc IsNot Nothing Then doc.Close(False, System.Reflection.Missing.Value, False)
        End Try
    End Sub
    Private Sub DBuildModel(ByVal app As Object, ByVal model As Dictionary(Of String, Object))
        For Each part As Object In DList(model("parts"))
            DBuildPart(app, CStr(DDict(part)("id")))
        Next
2551: If CStr(model("kind")) <> "assembly" Then Return
2552: Dim target As String = Path.Combine(RunFolder, CStr(model("file")))
2553: If File.Exists(target) Then Return
2554: Dim doc As Object = Nothing
        Try
2556: stepName = "draft assembly " & CStr(model("name"))
2557: doc = app.Documents.Add("SolidEdge.AssemblyDocument")
2558: BlankProperties(doc)
2559: doc.SaveAs(target)
            For Each c As Object In DList(model("components"))
2561: Dim comp As Dictionary(Of String, Object) = DDict(c)
2562: Dim occ As Object = doc.Occurrences.AddByFilename(Dependency(Path.GetFileNameWithoutExtension(CStr(comp("file")))))
                ClearInitialRelations(occ)
2564: Dim at As Object() = DList(comp("at"))
                occ.PutTransform(DNum(at(0)) / 1000, DNum(at(1)) / 1000, DNum(at(2)) / 1000, 0, 0, 0)
2566: If CBool(comp("grounded")) Then doc.Relations3d.AddGround(occ)
            Next
2568: BlankProperties(doc)
2569: doc.SaveAs(target)
2570: stepName = "draft assembly STEP " & CStr(model("name"))
2571: BlankProperties(doc)
2572: doc.SaveAs(Path.ChangeExtension(target, ".step"))
        Finally
2574: If doc IsNot Nothing Then doc.Close(False, System.Reflection.Missing.Value, False)
        End Try
    End Sub
    Private Function DLines(ByVal view As Object) As List(Of Double())
        ' straight edges of a view: x1,y1,x2,y2 in metres in the view's own sheet frame
2579: Dim result As New List(Of Double())()
2580: Dim lines As Object = view.DVLines2d
        For i As Integer = 1 To CInt(lines.Count)
2582: Dim x1, y1, x2, y2 As Double
            lines.Item(i).GetStartPoint(x1, y1)
            lines.Item(i).GetEndPoint(x2, y2)
            result.Add(New Double() {x1, y1, x2, y2})
        Next
2587: Return result
    End Function
    Private Function DLineIndex(ByVal view As Object, ByVal horizontal As Boolean, ByVal length As Double, ByVal pick As String) As Integer
        ' index (1 based) of the horizontal or vertical edge of the wanted length; pick = min/max of the cross coordinate
2591: Dim best As Integer = 0, bestCross As Double = 0
2592: Dim all As List(Of Double()) = DLines(view)
        For i As Integer = 0 To all.Count - 1
2594: Dim l As Double() = all(i)
2595: Dim len As Double = Math.Sqrt((l(2) - l(0)) ^ 2 + (l(3) - l(1)) ^ 2)
2596: Dim isH As Boolean = Math.Abs(l(3) - l(1)) < 0.0000001
2597: Dim isV As Boolean = Math.Abs(l(2) - l(0)) < 0.0000001
2598: If Math.Abs(len - length) > 0.00001 Then Continue For
2599: If horizontal AndAlso Not isH Then Continue For
2600: If Not horizontal AndAlso Not isV Then Continue For
2601: Dim cross As Double = If(horizontal, l(1), l(0))
2602: If best = 0 OrElse (pick = "min" AndAlso cross < bestCross) OrElse (pick = "max" AndAlso cross > bestCross) Then
                best = i + 1
                bestCross = cross
            End If
        Next
2607: If best = 0 Then Throw New Exception("no " & If(horizontal, "horizontal", "vertical") & " edge of length " & CStr(Math.Round(length * 1000, 3)) & " mm in the view")
2608: Return best
    End Function
    Private Function DDump(ByVal view As Object) As String
2611: Dim parts As New List(Of String)()
        For Each l As Double() In DLines(view)
            parts.Add("(" & CStr(Math.Round(l(0) * 1000, 2)) & "," & CStr(Math.Round(l(1) * 1000, 2)) & ")-(" & CStr(Math.Round(l(2) * 1000, 2)) & "," & CStr(Math.Round(l(3) * 1000, 2)) & ")")
        Next
2615: Dim circles As Object = view.DVCircles2d
        For i As Integer = 1 To CInt(circles.Count)
2617: Dim cx, cy As Double
            circles.Item(i).GetCenterPoint(cx, cy)
            parts.Add("circle@" & CStr(Math.Round(cx * 1000, 2)) & "," & CStr(Math.Round(cy * 1000, 2)))
        Next
2621: Return String.Join(" ", parts.ToArray())
    End Function
    Private Function DDimValue(ByVal d As Object) As Double
2624: Return CDbl(d.Value)
    End Function
    Private Sub DMakeHoleCenterline(ByVal sh As Object, ByVal view As Object)
        ' The centerline of a hole seen in section: Centerlines.AddBetweenTwoParallelLines on the two wall edges (the two vertical edges closest to the view centre line).
2628: Dim all As List(Of Double()) = DLines(view)
2629: Dim first As Integer = 0, second As Integer = 0
        For i As Integer = 0 To all.Count - 1
2631: If Math.Abs(all(i)(2) - all(i)(0)) < 0.0000001 AndAlso Math.Abs(all(i)(3) - all(i)(1)) > 0.0000001 Then
2632: If first = 0 OrElse Math.Abs(all(i)(0)) < Math.Abs(all(first - 1)(0)) - 0.0000001 Then
                    second = first
                    first = i + 1
                ElseIf second = 0 OrElse Math.Abs(all(i)(0)) < Math.Abs(all(second - 1)(0)) - 0.0000001 Then
                    second = i + 1
                End If
            End If
        Next
2640: If first = 0 OrElse second = 0 Then Throw New Exception("the section view shows no pair of hole wall edges for a centerline")
        ' Measured on Solid Edge 2026: AddBetweenTwoParallelLines, AddBetweenTwoLines, AddByStart(End) and CenterMarks all raise the TabletPC
        ' inking error and leave the document unsaveable; Add with two points saves and reads back. The line runs along the hole axis (the middle
        ' of the two walls), 2 mm past the walls at both ends, in sheet coordinates (the edge lists are relative to the view origin).
2644: Dim ox, oy As Double
        view.GetOrigin(ox, oy)
2646: Dim axisX As Double = (all(first - 1)(0) + all(second - 1)(0)) / 2
2647: Dim lowY As Double = Math.Min(Math.Min(all(first - 1)(1), all(first - 1)(3)), Math.Min(all(second - 1)(1), all(second - 1)(3)))
2648: Dim highY As Double = Math.Max(Math.Max(all(first - 1)(1), all(first - 1)(3)), Math.Max(all(second - 1)(1), all(second - 1)(3)))
        sh.CenterLines.Add(ox + axisX, oy + lowY - 0.002, 0, ox + axisX, oy + highY + 0.002, 0)
    End Sub
    Private Function DMakeDimension(ByVal sh As Object, ByVal views As List(Of Object), ByVal spec As Dictionary(Of String, Object), ByVal model As String) As Dictionary(Of String, Object)
2652: Dim kind As String = CStr(spec("type"))
2653: stepName = "dimension " & kind & If(DHas(spec, "across"), " across the hole", If(DHas(spec, "between"), " between points", ""))
2654: Dim want As Double = If(DHas(spec, "value"), DNum(spec("value")), 0.0)
2655: Dim view As Object = views(0)
2656: Dim d As Object = Nothing
2657: Dim record As New Dictionary(Of String, Object) From {{"type", kind}, {"want", want}}
2658: If DHas(spec, "view") AndAlso views.Count > 1 Then view = views(views.Count - 1)
2659: If DHas(spec, "across") Then
            ' distance between the two wall edges of the hole in the section view
2661: Dim verticals As New List(Of Integer)()
2662: Dim all As List(Of Double()) = DLines(view)
            For i As Integer = 0 To all.Count - 1
2664: If Math.Abs(all(i)(2) - all(i)(0)) < 0.0000001 AndAlso Math.Abs(Math.Abs(all(i)(3) - all(i)(1)) - 0.01) < 0.00001 AndAlso Math.Abs(all(i)(0)) < want / 1000 * 0.51 Then verticals.Add(i + 1)
            Next
2666: If verticals.Count < 2 Then Throw New Exception("the section view shows " & CStr(verticals.Count) & " hole wall edges, expected 2")
2667: Dim a As Object = view.DVLines2d.Item(verticals(0)), b As Object = view.DVLines2d.Item(verticals(1))
            ' Measured on Solid Edge 2026: with keyPoint False the call reads the whole 10 mm height of the walls, not the gap between them;
            ' with keyPoint True on the lower end point of each wall it reads the gap (5 mm).
2670: Dim xa, ya, xb, yb, xe, ye As Double
            a.GetStartPoint(xa, ya)
            a.GetEndPoint(xe, ye)
2673: If ye < ya Then
                xa = xe
                ya = ye
            End If
            b.GetStartPoint(xb, yb)
            b.GetEndPoint(xe, ye)
2679: If ye < yb Then
                xb = xe
                yb = ye
            End If
            d = sh.Dimensions.AddDistanceBetweenObjects(a, xa, ya, 0, True, b, xb, yb, 0, True)
        ElseIf kind = "radius" Then
            For Each candidate As Object In views
2686: If CInt(candidate.DVCircles2d.Count) > 0 Then view = candidate
            Next
2688: Dim circles As Object = view.DVCircles2d
2689: If CInt(circles.Count) < 1 Then Throw New Exception("the view shows no circle for a radius dimension")
            d = sh.Dimensions.AddRadius(circles.Item(1))
        ElseIf kind = "angle" Then
2692: Dim all As List(Of Double()) = DLines(view)
2693: Dim topIdx As Integer = 0, slopeIdx As Integer = 0
            For i As Integer = 0 To all.Count - 1
2695: Dim l As Double() = all(i)
2696: If Math.Abs(l(3) - l(1)) < 0.0000001 AndAlso (topIdx = 0 OrElse l(1) > all(topIdx - 1)(1)) Then topIdx = i + 1
2697: If Math.Abs(l(3) - l(1)) > 0.0000001 AndAlso Math.Abs(l(2) - l(0)) > 0.0000001 Then slopeIdx = i + 1
            Next
2699: If topIdx = 0 OrElse slopeIdx = 0 Then Throw New Exception("the view has no sloped edge or top edge for an angle")
2700: Dim t As Object = view.DVLines2d.Item(topIdx), s As Object = view.DVLines2d.Item(slopeIdx)
2701: Dim tx, ty, sx, sy As Double
            t.GetStartPoint(tx, ty)
            s.GetEndPoint(sx, sy)
            d = sh.Dimensions.AddAngleBetweenObjects(t, tx, ty, 0, False, s, sx, sy, 0, False)
        ElseIf kind = "aligned" Then
2706: Dim all As List(Of Double()) = DLines(view)
2707: Dim idx As Integer = 0
            For i As Integer = 0 To all.Count - 1
2709: Dim l As Double() = all(i)
2710: If Math.Abs(l(3) - l(1)) > 0.0000001 AndAlso Math.Abs(l(2) - l(0)) > 0.0000001 Then idx = i + 1
            Next
2712: If idx = 0 Then Throw New Exception("the view shows no sloped edge")
            d = sh.Dimensions.AddLength(view.DVLines2d.Item(idx))
        ElseIf DHas(spec, "between") Then
2715: Dim p As Object() = DList(spec("between"))
2716: Dim p0 As Object() = DList(p(0)), p1 As Object() = DList(p(1))
2717: Dim dx As Double = Math.Abs(DNum(p1(0)) - DNum(p0(0))), dy As Double = Math.Abs(DNum(p1(1)) - DNum(p0(1))), dz As Double = Math.Abs(DNum(p1(2)) - DNum(p0(2)))
2718: If model = "D04a" AndAlso Math.Abs(DNum(p0(1)) - 15) < 0.001 AndAlso Math.Abs(DNum(p1(1)) - 15) < 0.001 Then
                For Each candidate As Object In views
2720: If CInt(candidate.DVCircles2d.Count) > 0 Then view = candidate
                Next
                ' hole centre from the back face (x = 0): in the top view, the left edge to the circle centre. Measured on Solid Edge 2026: keyPoint True on both
                ' objects reads the horizontal distance (25); keyPoint False on the edge reads 15 (the distance to the far edge).
2724: Dim circles As Object = view.DVCircles2d
2725: If CInt(circles.Count) < 1 Then Throw New Exception("the view shows no hole circle")
2726: Dim cx, cy As Double
                circles.Item(1).GetCenterPoint(cx, cy)
2728: Dim all As List(Of Double()) = DLines(view)
2729: Dim li As Integer = 0
                For i As Integer = 0 To all.Count - 1
2731: If Math.Abs(all(i)(2) - all(i)(0)) < 0.0000001 AndAlso (li = 0 OrElse all(i)(0) < all(li - 1)(0)) Then li = i + 1
                Next
2733: Dim le As Object = view.DVLines2d.Item(li)
2734: Dim lx, ly As Double
                le.GetStartPoint(lx, ly)
                d = sh.Dimensions.AddDistanceBetweenObjects(le, lx, cy, 0, True, circles.Item(1), cx, cy, 0, True)
            Else
                ' an edge of the model: pick the horizontal / vertical edge of that length, in the view that shows it
2739: Dim horizontal As Boolean = (dx > dz)
2740: Dim length As Double = Math.Max(dx, dz) / 1000
2741: Dim pickView As Object = view
2742: Dim index As Integer = 0
                For Each candidate As Object In views
                    Try
                        index = DLineIndex(candidate, horizontal, length, If(horizontal, "min", If(dz > 0 AndAlso Math.Abs(DNum(p0(0))) < 0.001, "min", "max")))
                        pickView = candidate
                        Exit For
                    Catch
                    End Try
                Next
2751: If index = 0 Then Throw New Exception("no view shows an edge of " & CStr(Math.Max(dx, dz)) & " mm")
                d = sh.Dimensions.AddLength(pickView.DVLines2d.Item(index))
            End If
        Else
            ' linear: width (horizontal) or height (vertical) of the view; without an axis, the bottom horizontal edge of that length
2756: Dim horizontal As Boolean = (Not DHas(spec, "axis")) OrElse (CStr(spec("axis")) = "width")
2757: Dim index As Integer = DLineIndex(view, horizontal, want / 1000, "min")
            d = sh.Dimensions.AddLength(view.DVLines2d.Item(index))
        End If
2760: Dim got As Double = DDimValue(d)
2761: If kind = "angle" Then
            record("got") = got * 180.0 / Math.PI
            record("unit") = "deg"
        Else
            record("got") = got * 1000
            record("unit") = "mm"
        End If
2768: Dim wantCmp As Double = want
2769: If kind = "angle" Then
            ' between the top edge and the sloped edge of the plate: 135 degrees inside the part (45 as the supplement)
2771: Dim g As Double = CDbl(record("got"))
            record("want") = 135.0
2773: If Math.Abs(g - 135.0) > 0.05 AndAlso Math.Abs(g - 45.0) > 0.05 Then Throw New Exception("angle dimension reads " & CStr(Math.Round(g, 4)) & " degrees, expected 135 (or 45)")
        Else
2775: If Math.Abs(CDbl(record("got")) - want) > 0.01 Then Throw New Exception(kind & " dimension reads " & CStr(Math.Round(CDbl(record("got")), 4)) & " mm, expected " & CStr(want) & "; view edges " & DDump(view))
        End If
2777: Return record
    End Function

    Private Sub DDraftRun(ByVal app As Object, ByVal id As String, ByVal data As Dictionary(Of String, Object), ByVal row As Dictionary(Of String, Object))
2781: Dim notes As New List(Of String)()
2782: Dim models As New Dictionary(Of String, Dictionary(Of String, Object))()
        For Each m As Object In DList(data("models"))
2784: Dim md As Dictionary(Of String, Object) = DDict(m)
            models(CStr(md("name"))) = md
            DBuildModel(app, md)
        Next
2788: Dim dft As Object = Nothing
2789: Dim sheetsData As Object() = DList(data("sheets"))
2790: Dim dftPath As String = Path.Combine(RunFolder, id & ".dft")
2791: Dim pdfPath As String = Path.Combine(RunFolder, id & ".pdf")
2792: Dim files As New List(Of String)()
2793: Dim dimRecords As New List(Of Object)()
2794: Dim viewCounts As New List(Of Object)()
2795: Dim extentBefore As String = ""
        Try
2797: stepName = "Documents.Add draft"
            dft = app.Documents.Add("SolidEdge.DraftDocument", DTemplate())
2799: Dim links As New Dictionary(Of String, Object)()
2800: Dim projection As String = ""
            Try
2802: Dim pv As Integer = CInt(dft.FilePreferences.DVProjectionAngle)
                projection = Convert.ToString([Enum].GetName(ApiType("DrawingViewProjectionAngleConstants"), pv)) & "=" & CStr(pv)
            Catch ex As Exception
                projection = "unknown"
            End Try
            notes.Add("projection angle " & projection)
2808: Dim firstAngle As Boolean = projection.ToLowerInvariant().Contains("first")
2809: Dim number As Integer = 0
            For Each s As Object In sheetsData
                number += 1
2812: Dim sd As Dictionary(Of String, Object) = DDict(s)
2813: stepName = "sheet " & CStr(number)
2814: Dim sh As Object
2815: If number = 1 Then
                    sh = dft.ActiveSheet
                Else
                    sh = dft.Sheets.Add("Sheet" & CStr(number), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value)
                    sh.Activate()
                End If
                sh.SheetSetup.SheetSizeOption = DSheetCode(CStr(sd("size")), CStr(sd("orientation")))
2822: Dim w As Double = CDbl(sh.SheetSetup.SheetWidth), h As Double = CDbl(sh.SheetSetup.SheetHeight)
2823: Dim modelName As String = CStr(sd("model"))
2824: Dim model As Dictionary(Of String, Object) = models(modelName)
2825: Dim modelPath As String = Path.Combine(RunFolder, CStr(model("file")))
2826: If Not links.ContainsKey(modelPath) Then links(modelPath) = dft.ModelLinks.Add(modelPath)
2827: Dim ml As Object = links(modelPath)
2828: Dim isAssembly As Boolean = (CStr(model("kind")) = "assembly")
2829: Dim viewObjs As New List(Of Object)()
2830: Dim baseView As Object = Nothing
2831: Dim baseScale As Double = 1.0
2832: Dim bw As Double = 0, bh As Double = 0
2833: Dim bx As Double = 0, by As Double = h * 0.5
                For Each vv As Object In DList(sd("views"))
2835: Dim v As Dictionary(Of String, Object) = DDict(vv)
2836: Dim t As String = CStr(v("type"))
2837: stepName = "sheet " & CStr(number) & " view " & t
2838: Dim scale As Double = If(DHas(v, "scale"), DScale(v("scale")), baseScale)
2839: Dim dv As Object = Nothing
2840: If t = "base" Then
2841: Dim orient As Integer = 4
2842: If DHas(v, "orientation") Then
2843: Dim o As String = CStr(v("orientation"))
2844: If o = "Top" Then orient = 1
2845: If o = "Front" Then orient = 4
                        ElseIf modelName = "D06a" Then
                            orient = 1
                        End If
                        bx = 0.05 + 0.04
2850: If baseView Is Nothing AndAlso viewObjs.Count = 0 Then
                            bx = If(w > 0.25, w * 0.30, w * 0.38)
                        End If
2853: If isAssembly Then
                            dv = sh.DrawingViews.AddAssemblyView(ml, orient, scale, bx, by, 0, "", False, 0)
                        Else
                            dv = sh.DrawingViews.AddPartView(ml, orient, scale, bx, by, 0)
                        End If
2858: If baseView Is Nothing Then
                            baseView = dv
                            baseScale = scale
                        End If
2862: Dim x0, y0, x1, y1 As Double
                        dv.Range(x0, y0, x1, y1)
                        bw = x1 - x0
                        bh = y1 - y0
                    ElseIf t = "projected" Then
2867: If baseView Is Nothing Then Throw New Exception("a projected view needs a base view")
2868: Dim ratio As Double = scale / baseScale
2869: Dim fold As Integer
2870: Dim px As Double, py As Double
2871: Dim dir As String = If(DHas(v, "direction"), CStr(v("direction")), If(CStr(v("orientation")) = "Top", "vertical", If(CStr(v("orientation")) = "Right", "beside", "iso")))
2872: If dir = "iso" Then
                            dv = sh.DrawingViews.AddPartView(ml, 9, scale, w * 0.75, h * 0.62, 0)
                        Else
2875: Dim wantTop As Boolean = (dir = "vertical")
2876: If wantTop Then
                                fold = If(firstAngle AndAlso DHas(v, "orientation"), 2, 1)
                                px = bx
                                py = by + If(fold = 1, 1, -1) * (bh / 2 + Math.Max(bw, bh) * ratio / 2 + 0.02)
                            Else
                                fold = If(firstAngle AndAlso DHas(v, "orientation"), 4, 3)
                                px = bx + If(fold = 3, 1, -1) * (bw / 2 + Math.Max(bw, bh) * ratio / 2 + 0.02)
                                py = by
                            End If
                            dv = sh.DrawingViews.AddByFold(baseView, fold, px, py)
2886: If Math.Abs(ratio - 1.0) > 0.000001 Then
                                dv.ScaleFactor = scale
                            End If
                        End If
                    ElseIf t = "section" Then
2891: Dim cp As Object = baseView.CuttingPlanes.Add()
2892: Dim bx0, by0 As Double
                        baseView.GetOrigin(bx0, by0)
2894: Dim lx As Double = bx0 + DNum(DDict(v("line"))("x")) / 1000 * baseScale
                        cp.Profile.Lines2d.AddBy2Points(lx, by0 - bh / 2 - 0.01, lx, by0 + bh / 2 + 0.01)
                        cp.Caption = "A"
                        dv = cp.CreateView(0)
                        dv.SetOrigin(bx0 + bw / 2 + 0.04 + bw / 2, by0)
                    ElseIf t = "detail" Then
2900: Dim bx0, by0 As Double
                        baseView.GetOrigin(bx0, by0)
2902: Dim radius As Double = DNum(v("diameter")) / 2000 * baseScale
2903: Dim cx As Double = bx0 + bw / 2, cy As Double = by0 + bh / 2
                        dv = sh.DrawingViews.AddDetailView(baseView, cx, cy, radius, scale, bx0 + bw / 2 + 0.05, by0 + bh / 2 + 0.03, False)
                    Else
2906: Throw New Exception("view type " & t)
                    End If
                    viewObjs.Add(dv)
2909: If DHas(v, "labels") AndAlso CBool(v("labels")) Then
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
2924: stepName = "sheet " & CStr(number) & " dimension"
2925: Dim spec As Dictionary(Of String, Object) = DDict(dd)
2926: Dim target As New List(Of Object)()
2927: If DHas(spec, "view") AndAlso viewObjs.Count > 1 Then target.Add(viewObjs(0))
                    target.Add(viewObjs(If(DHas(spec, "view") AndAlso viewObjs.Count > 1, viewObjs.Count - 1, 0)))
2929: If Not DHas(spec, "view") Then
                        target.Clear()
                        For Each vo As Object In viewObjs
                            target.Add(vo)
                        Next
                    End If
                    dimRecords.Add(DMakeDimension(sh, target, spec, modelName))
                Next
                For Each cc As Object In DList(sd("centerlines"))
2938: stepName = "sheet " & CStr(number) & " centerline"
2939: Dim cview As Object = viewObjs(viewObjs.Count - 1)
                    DMakeHoleCenterline(sh, cview)
                Next
2942: If DHas(sd, "note") Then
2943: stepName = "sheet " & CStr(number) & " note"
2944: Dim note As Dictionary(Of String, Object) = DDict(sd("note"))
2945: Dim x0, y0, x1, y1 As Double
                    baseView.Range(x0, y0, x1, y1)
2947: Dim topIdx As Integer = 0
2948: Dim allLines As List(Of Double()) = DLines(baseView)
                    For i As Integer = 0 To allLines.Count - 1
2950: If Math.Abs(allLines(i)(3) - allLines(i)(1)) < 0.0000001 AndAlso (topIdx = 0 OrElse allLines(i)(1) > allLines(topIdx - 1)(1)) Then topIdx = i + 1
                    Next
2952: If topIdx = 0 Then Throw New Exception("the base view has no horizontal top edge")
2953: Dim tl As Object = baseView.DVLines2d.Item(topIdx)
2954: Dim tx, ty As Double
                    tl.GetStartPoint(tx, ty)
                    ' The note: a rectangle balloon whose text is the note and whose leader ends on the top edge. Measured on Solid Edge 2026:
                    ' Leaders.Add leaves the document unsaveable (TabletPC inking error), the rectangle balloon saves, exports to PDF and reads back.
2958: Dim balloonTypes As Type = ApiType("DimBalloonTypeConstants")
2959: Dim calloutType As Object = [Enum].Parse(balloonTypes, "igDimBalloonRectangle")
                    notes.Add("note drawn as a rectangle balloon with a leader to the top edge")
2961: Dim bal As Object = sh.Balloons.AddByTerminator(tl, (x0 + x1) / 2, ty, 0, True)
                    bal.BalloonType = CInt(calloutType)
                    bal.BalloonText = CStr(note("text"))
                    bal.SetFreeSpacePoint(x1 + 0.03, y1 + 0.02, 0)
                End If
2966: If DHas(sd, "parts_list") Then
2967: stepName = "sheet " & CStr(number) & " parts list"
2968: Dim pls As Object = Nothing
2969: Dim last As String = ""
                    For Each holder As Object In New Object() {dft, sh, baseView}
                        Try
                            pls = holder.PartsLists
2973: If pls IsNot Nothing Then Exit For
                        Catch ex As Exception
                            last = ex.Message
                        End Try
                    Next
2978: If pls Is Nothing Then Throw New Exception("no PartsLists collection on the draft document, sheet or view: " & last)
2979: Dim balloons As Integer = If(DList(sd("balloons")).Length > 0, 1, 0)
2980: Dim pl As Object = pls.Add(baseView, "", balloons, 1)
                    pl.SetOrigin(w - 0.12, h - 0.03)
                    pl.Update()
                End If
            Next
2985: If DHas(data, "edit") Then
2986: stepName = "edit the part and update the drawing"
2987: Dim edit As Dictionary(Of String, Object) = DDict(data("edit"))
2988: Dim v1 As Object = dft.Sheets.Item(1).DrawingViews.Item(1)
2989: Dim a0, b0, a1, b1 As Double
                v1.Range(a0, b0, a1, b1)
                extentBefore = CStr(Math.Round((a1 - a0) * 1000, 3)) & " x " & CStr(Math.Round((b1 - b0) * 1000, 3))
2992: Dim partFile As String = Path.Combine(RunFolder, CStr(DDict(DList(data("models"))(0))("file")))
2993: Dim partDoc As Object = app.Documents.Open(partFile)
                Try
2995: Dim ext As Object = partDoc.Models.Item(1).ExtrudedProtrusions.Item(1)
                    Try
                        ext.Depth = DNum(edit("distance")) / 1000
                    Catch ex As Exception
2999: Dim names As New List(Of String)()
                        For Each mi As System.Reflection.MemberInfo In ApiType("ExtrudedProtrusion").GetMembers()
3001: If System.Text.RegularExpressions.Regex.IsMatch(mi.Name, "Depth|Length|Distance|Extent|Dimension|Offset") Then names.Add(mi.Name)
                        Next
3003: Throw New Exception("ExtrudedProtrusion length not settable (" & ex.Message & "); members: " & String.Join(" ", names.ToArray()))
                    End Try
3005: BlankProperties(partDoc)
                    partDoc.Save()
                    ' The part's STEP copy follows the edit, so it stays the reference for the saved part.
3008: BlankProperties(partDoc)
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
3021: Dim extentAfter As String = CStr(Math.Round((a1 - a0) * 1000, 3)) & " x " & CStr(Math.Round((b1 - b0) * 1000, 3))
                notes.Add("view extent before the part edit " & extentBefore & " mm, after " & extentAfter & " mm")
3023: If extentBefore = extentAfter Then Throw New Exception("the drawing view did not change when its part was edited (" & extentBefore & " mm)")
            End If
            ' title block fields: the recipe's own values; author and company are the fixed builder identity
3026: stepName = "title block"
3027: BlankProperties(dft)
            dft.SummaryInfo.Author = "Fixture Builder"
            dft.SummaryInfo.Company = "Fixture Builder"
3030: Dim tb2 As Object = data("title_block")
3031: If TypeOf tb2 Is Dictionary(Of String, Object) Then
3032: Dim t2 As Dictionary(Of String, Object) = DDict(tb2)
3033: If DHas(t2, "title") Then dft.SummaryInfo.Title = CStr(t2("title"))
3034: If DHas(t2, "part_number") Then dft.SummaryInfo.DocumentNumber = CStr(t2("part_number"))
3035: If DHas(t2, "designer") Then dft.SummaryInfo.Manager = CStr(t2("designer"))
            End If
3037: stepName = "SaveAs draft"
            dft.SaveAs(dftPath)
            files.Add(id & ".dft")
3040: stepName = "SaveAs PDF"
            dft.SaveAs(pdfPath)
            files.Add(id & ".pdf")
3043: If DHas(data, "export") Then
3044: stepName = "export DXF"
                files.AddRange(DExportDxf(dft, id, sheetsData.Length))
            End If
        Finally
3048: If dft IsNot Nothing Then dft.Close(False, System.Reflection.Missing.Value, False)
        End Try
3050: stepName = "draft readback"
3051: Dim problems As List(Of String) = DReadback(app, id, dftPath, data, dimRecords, notes, pdfPath)
3052: Dim pdfInfo As New FileInfo(pdfPath)
3053: If Not pdfInfo.Exists OrElse pdfInfo.Length < 600 Then problems.Add("the exported PDF is empty (" & CStr(If(pdfInfo.Exists, pdfInfo.Length, -1)) & " bytes)")
        row("measured") = New Dictionary(Of String, Object) From {{"sheets", sheetsData.Length}, {"views", viewCounts.ToArray()}, {"dimensions", dimRecords.ToArray()}, {"pdf_bytes", pdfInfo.Length}}
        row("observations") = notes.ToArray()
3056: If problems.Count > 0 Then
            row("status") = "fail"
            row("mismatches") = problems
3059: Throw New Exception(String.Join("; ", problems.ToArray()))
        End If
        For Each m As Object In DList(data("models"))
3062: Dim md As Dictionary(Of String, Object) = DDict(m)
            For Each part As Object In DList(md("parts"))
                files.Add(CStr(DDict(part)("id")) & ".par")
3065: If File.Exists(Path.Combine(RunFolder, CStr(DDict(part)("id")) & ".step")) Then files.Add(CStr(DDict(part)("id")) & ".step")
            Next
3067: If CStr(md("kind")) = "assembly" Then
                files.Add(CStr(md("file")))
3069: If File.Exists(Path.Combine(RunFolder, Path.ChangeExtension(CStr(md("file")), ".step"))) Then files.Add(Path.ChangeExtension(CStr(md("file")), ".step"))
            End If
        Next
        row("files") = files.ToArray()
    End Sub
    Private Function DExportDxf(ByVal dft As Object, ByVal id As String, ByVal sheetCount As Integer) As List(Of String)
3075: Dim made As New List(Of String)()
3076: If sheetCount <= 1 Then
            dft.SaveCopyAs(Path.Combine(RunFolder, id & ".dxf"))
            made.Add(id & ".dxf")
        Else
3080: Dim folder As String = Path.Combine(RunFolder, id & "-dxf")
            Directory.CreateDirectory(folder)
            For n As Integer = 1 To sheetCount
                dft.Sheets.Item(n).Activate()
                dft.SaveCopyAs(Path.Combine(folder, id & "-sheet" & CStr(n) & ".dxf"))
            Next
3086: Dim asm As System.Reflection.Assembly = System.Reflection.Assembly.Load("System.IO.Compression.FileSystem, Version=4.0.0.0, Culture=neutral, PublicKeyToken=b77a5c561934e089")
3087: Dim zipType As Type = asm.GetType("System.IO.Compression.ZipFile")
            zipType.GetMethod("CreateFromDirectory", New Type() {GetType(String), GetType(String)}).Invoke(Nothing, New Object() {folder, Path.Combine(RunFolder, id & ".zip")})
            made.Add(id & ".zip")
        End If
        For Each f As String In made
3092: If New FileInfo(Path.Combine(RunFolder, f)).Length = 0 Then Throw New Exception("export " & f & " is empty")
        Next
3094: Return made
    End Function
    Private Function DReadback(ByVal app As Object, ByVal id As String, ByVal path As String, ByVal data As Dictionary(Of String, Object), ByVal dimRecords As List(Of Object), ByVal notes As List(Of String), ByVal pdfPath As String) As List(Of String)
3097: Dim problems As New List(Of String)()
3098: Dim doc As Object = Nothing
        Try
3100: doc = app.Documents.Open(path)
3101: Dim sheetsData As Object() = DList(data("sheets"))
3102: Dim sheetCount As Integer = CInt(doc.Sheets.Count)
3103: Dim workSheets As New List(Of Object)()
            For i As Integer = 1 To sheetCount
3105: Dim sh As Object = doc.Sheets.Item(i)
3106: If CInt(sh.SectionType) = 0 Then workSheets.Add(sh)
            Next
3108: If workSheets.Count <> sheetsData.Length Then problems.Add("sheets: read back " & CStr(workSheets.Count) & ", expected " & CStr(sheetsData.Length))
3109: Dim dimsTotal As Integer = 0
            For i As Integer = 0 To Math.Min(workSheets.Count, sheetsData.Length) - 1
3111: Dim sh As Object = workSheets(i)
3112: Dim sd As Dictionary(Of String, Object) = DDict(sheetsData(i))
3113: Dim expectViews As Integer = DList(sd("views")).Length
3114: Dim gotViews As Integer = CInt(sh.DrawingViews.Count)
3115: If gotViews <> expectViews Then problems.Add("sheet " & CStr(i + 1) & " views: read back " & CStr(gotViews) & ", expected " & CStr(expectViews))
3116: Dim code As Integer = DSheetCode(CStr(sd("size")), CStr(sd("orientation")))
3117: If CInt(sh.SheetSetup.SheetSizeOption) <> code Then problems.Add("sheet " & CStr(i + 1) & " size code: read back " & CStr(sh.SheetSetup.SheetSizeOption) & ", expected " & CStr(code))
3118: Dim types As New List(Of String)()
                For k As Integer = 1 To gotViews
3120: Dim vw As Object = sh.DrawingViews.Item(k)
3121: Dim cap As String = ""
3122: If CInt(vw.DrawingViewType) = 4 Then
                        Try
                            cap = " caption " & CStr(vw.CaptionDisplayedTextPrimary)
                        Catch ex As Exception
                        End Try
                    End If
                    types.Add(CStr(CInt(vw.DrawingViewType)) & "@" & CStr(Math.Round(CDbl(vw.ScaleFactor), 4)) & cap)
                Next
                notes.Add("sheet " & CStr(i + 1) & " " & CStr(sd("size")) & " " & CStr(sd("orientation")) & " " & CStr(Math.Round(CDbl(sh.SheetSetup.SheetWidth) * 1000, 1)) & "x" & CStr(Math.Round(CDbl(sh.SheetSetup.SheetHeight) * 1000, 1)) & " mm, view type@scale: " & String.Join(", ", types.ToArray()))
3131: Dim expectScales As New List(Of Double)()
3132: Dim baseScale As Double = 1.0
                For Each vv As Object In DList(sd("views"))
3134: Dim v As Dictionary(Of String, Object) = DDict(vv)
3135: If DHas(v, "scale") Then
                        expectScales.Add(DScale(v("scale")))
3137: If CStr(v("type")) = "base" Then baseScale = DScale(v("scale"))
                    ElseIf CStr(v("type")) = "projected" OrElse CStr(v("type")) = "section" Then
                        expectScales.Add(baseScale)
                    End If
                Next
3142: Dim expectCenterlines As Integer = DList(sd("centerlines")).Length
3143: If expectCenterlines > 0 AndAlso CInt(sh.CenterLines.Count) <> expectCenterlines Then problems.Add("sheet " & CStr(i + 1) & " centerlines: read back " & CStr(sh.CenterLines.Count) & ", expected " & CStr(expectCenterlines))
3144: Dim gotDims As Integer = CInt(sh.Dimensions.Count)
                dimsTotal += gotDims
3146: Dim expectDims As Integer = DList(sd("dimensions")).Length
3147: If gotDims <> expectDims Then problems.Add("sheet " & CStr(i + 1) & " dimensions: read back " & CStr(gotDims) & ", expected " & CStr(expectDims))
3148: If DHas(sd, "note") Then
3149: Dim found As Boolean = False
                    For k As Integer = 1 To CInt(sh.Balloons.Count)
3151: If CStr(sh.Balloons.Item(k).BalloonText).Contains(CStr(DDict(sd("note"))("text"))) Then found = True
                    Next
3153: If Not found Then problems.Add("note text " & CStr(DDict(sd("note"))("text")) & " not found on the reopened sheet")
                End If
3155: If DHas(sd, "parts_list") Then
3156: Dim plc As Integer = 0
                    For Each holder As Object In New Object() {doc, sh}
                        Try
                            plc = Math.Max(plc, CInt(holder.PartsLists.Count))
                        Catch ex As Exception
                        End Try
                    Next
3163: If plc < 1 Then problems.Add("parts list missing after reopen")
3164: Dim expectBalloons As Integer = DList(sd("balloons")).Length
3165: If expectBalloons > 0 Then
3166: Dim bc As Integer = CInt(sh.Balloons.Count)
3167: If bc < expectBalloons Then problems.Add("balloons: read back " & CStr(bc) & ", expected " & CStr(expectBalloons))
                    End If
                End If
                ' dimension values as stored
3171: Dim stored As New List(Of String)()
                For k As Integer = 1 To gotDims
3173: Dim dm As Object = sh.Dimensions.Item(k)
                    stored.Add(CStr(Math.Round(CDbl(dm.Value) * 1000, 4)))
                Next
                notes.Add("sheet " & CStr(i + 1) & " dimension values as stored (m x 1000; an angle is in radians x 1000): " & String.Join(", ", stored.ToArray()))
3177: Dim recorded As Integer = 0
                For Each rec As Object In dimRecords
                    recorded += 1
                Next
            Next
3182: Dim tbd As Object = data("title_block")
3183: If TypeOf tbd Is Dictionary(Of String, Object) Then
3184: Dim t2 As Dictionary(Of String, Object) = DDict(tbd)
3185: If DHas(t2, "title") AndAlso CStr(doc.SummaryInfo.Title) <> CStr(t2("title")) Then problems.Add("title: read back " & CStr(doc.SummaryInfo.Title) & ", expected " & CStr(t2("title")))
3186: If DHas(t2, "part_number") AndAlso CStr(doc.SummaryInfo.DocumentNumber) <> CStr(t2("part_number")) Then problems.Add("part number: read back " & CStr(doc.SummaryInfo.DocumentNumber) & ", expected " & CStr(t2("part_number")))
3187: If DHas(t2, "designer") AndAlso CStr(doc.SummaryInfo.Manager) <> CStr(t2("designer")) Then problems.Add("designer: read back " & CStr(doc.SummaryInfo.Manager) & ", expected " & CStr(t2("designer")))
            End If
            notes.Add("author/company read back: " & CStr(doc.SummaryInfo.Author) & " / " & CStr(doc.SummaryInfo.Company))
3190: If DHas(data, "edit") Then
                ' Measured on Solid Edge 2026: a PDF saved from the drawing in the session that updated it after a part edit is 16 bytes;
                ' the same export from the reopened drawing is the full page.
                doc.UpdateAll(True)
3194: doc.SaveAs(pdfPath)
            End If
        Finally
3197: If doc IsNot Nothing Then doc.Close(False, System.Reflection.Missing.Value, False)
        End Try
3199: Return problems
    End Function

    Public Sub Run(ByVal output As String, ByVal payload As String)
3203: Dim app As Object = System.Runtime.InteropServices.Marshal.GetActiveObject("SolidEdge.Application")
3204: Dim oldAlerts As Boolean = CBool(app.DisplayAlerts)
3205: Dim serializer As New JavaScriptSerializer()
        serializer.MaxJsonLength = Integer.MaxValue
3207: Dim rows As New List(Of Object)()
        acceptedMeasurements.Clear()
        Try
            app.DisplayAlerts = False
3211: Dim version As String = CStr(app.Version)
3212: Dim parts As String() = version.Split("."c)
3213: If parts.Length <> 4 Then Throw New Exception("Expected Solid Edge aa.bb.cc.dd version")
3214: Dim build As String = parts(2) & "." & parts(3)
            ' Never reuse, empty or overwrite an existing folder: take the first free build_solidedge-<version>[-n].
3216: Dim stem As String = "build_solidedge-SolidEdge-" & BuilderVersion
3217: Dim attempt As Integer = 1
            Do
                RunFolder = Path.Combine(output, If(attempt = 1, stem, stem & "-" & CStr(attempt)))
3220: If Not Directory.Exists(RunFolder) AndAlso Not File.Exists(RunFolder) AndAlso Not File.Exists(RunFolder & ".zip") Then Exit Do
                attempt += 1
            Loop
            Directory.CreateDirectory(RunFolder)
            RunFolder = Path.GetFullPath(RunFolder)
            LogMessage("Output folder: " & RunFolder)
            For Each design As Object In CType(serializer.DeserializeObject(payload), Object())
3227: Dim id As String = CStr(design("id"))
                currentRecipe=id
                cardNotes.Clear()
3230: Dim row As New Dictionary(Of String, Object) From {{"id", id}, {"app", "SolidEdge"}, {"version", version}, {"build", build}, {"output", System.IO.Path.GetFileName(RunFolder)}, {"status", "not_scripted"}, {"error", CStr(design("why_not"))}, {"files", New String() {}}, {"seconds", 0.0}}
3231: Dim nativeSuffix As String = CStr(design("suffix"))
3232: Dim clock As System.Diagnostics.Stopwatch = System.Diagnostics.Stopwatch.StartNew()
3233: Dim doc As Object = Nothing
                Try
3235: If CBool(design("scripted")) AndAlso design.ContainsKey("draft") Then
                        DDraftRun(app, id, CType(design("draft"), Dictionary(Of String, Object)), row)
                        row("status") = "ok"
                        row("error") = ""
                    ElseIf CBool(design("scripted")) Then
3240: stepName = "Documents.Add"
3241: doc = app.Documents.Add(CStr(design("progid")))
3242: stepName = "ModelingMode"
3243: If CStr(design("suffix")) <> ".asm" Then doc.ModelingMode = 2
3244: stepName = "runtime interop"
                        InitializeInterop(app)
3246: If nativeSuffix=".asm" Then
                            stepName="privacy/initial assembly save"
3248: BlankProperties(doc)
3249: doc.SaveAs(Path.Combine(RunFolder,id & nativeSuffix))
                        End If
3251: BuildDesign(doc, id)
3252: If nativeSuffix=".asm" Then row("measured")=New Dictionary(Of String,Object) From {{"components",CInt(doc.Occurrences.Count)},{"relationships",CInt(doc.Relations3d.Count)},{"joints",jointRecords.ToArray()}}
3253: If cardNotes.Count>0 Then row("notes")=cardNotes.ToArray()
3254: stepName = "measure/expect"
3255: If nativeSuffix <> ".asm" Then
3256: Dim measured As Dictionary(Of String, Object) = MeasurePart(doc)
3257: If nativeSuffix=".psm" Then MeasureSheet(doc,measured)
                            row("measured") = measured
3259: Dim misses As List(Of String) = CompareExpected(measured, design("expect"))
                            CompareTwin(id,measured,design("expect"),misses)
                            row("mismatches") = misses
3262: If misses.Count > 0 Then
                                row("status") = "fail"
3264: Throw New Exception(String.Join("; ", misses.ToArray()))
                            End If
                        End If
3267: stepName = "privacy/native"
3268: BlankProperties(doc)
3269: stepName = "SaveAs/native"
3270: doc.SaveAs(Path.Combine(RunFolder, id & nativeSuffix))
3271: stepName = "privacy/STEP"
3272: BlankProperties(doc)
3273: stepName = "SaveAs/STEP"
3274: doc.SaveAs(Path.Combine(RunFolder, id & ".step"))
3275: If nativeSuffix <> ".asm" Then CompleteStepBodies(app, doc, id, row)
                        For Each suffix As String In New String() {nativeSuffix, ".step"}
3277: Dim saved As New FileInfo(Path.Combine(RunFolder, id & suffix))
3278: If Not saved.Exists OrElse saved.Length = 0 Then Throw New Exception("Save did not produce " & id & suffix)
                        Next
                        row("status") = "ok"
                        row("error") = ""
                        row("files") = New String() {id & nativeSuffix, id & ".step"}
3283: If nativeSuffix<>".asm" Then acceptedMeasurements(id)=CType(row("measured"),Dictionary(Of String,Object))
                    End If
                Catch ex As Exception
                    LogDispatchFailure(ex, stepName)
3287: Dim location As Integer = Erl()
3288: If ex.Data.Contains("FixtureLine") Then location = CInt(ex.Data("FixtureLine"))
3289: Dim errorText As String = id & ": " & stepName & ": line " & CStr(location) & ": " & SafeError(ex)
                    File.AppendAllText(Path.Combine(RunFolder, "FixtureBuilder.log"), errorText & Environment.NewLine)
3291: If CStr(row("status")) <> "fail" Then row("status") = If(ex.Data.Contains("ExpectationMismatch"),"fail",If(ex.Data.Contains("NotScripted"),"not_scripted","failed"))
3292: If nativeSuffix=".asm" Then row("joints")=jointRecords.ToArray()
                    row("error") = If(ex.Data.Contains("NotScripted"), SafeError(ex), errorText)
                Finally
3295: If doc IsNot Nothing Then
                        Try
3297: stepName = "Close"
3298: doc.Close(False, System.Reflection.Missing.Value, False)
                        Catch ex As Exception
3300: Dim errorText As String = id & ": Close: line " & CStr(Erl()) & ": " & SafeError(ex)
                            File.AppendAllText(Path.Combine(RunFolder, "FixtureBuilder.log"), errorText & Environment.NewLine)
                            row("status") = "failed"
                            row("error") = If(CStr(row("error")) = "", errorText, CStr(row("error")) & "; " & errorText)
                        End Try
                    End If
3306: If CStr(row("status")) = "ok" AndAlso nativeSuffix <> ".dft" Then
                        Try
                            Readback(app, id, nativeSuffix, row)
                        Catch ex As Exception
3310: Dim location As Integer = Erl()
3311: If ex.Data.Contains("FixtureLine") Then location = CInt(ex.Data("FixtureLine"))
3312: Dim errorText As String = id & ": " & stepName & ": line " & CStr(location) & ": " & SafeError(ex)
                            File.AppendAllText(Path.Combine(RunFolder, "FixtureBuilder.log"), errorText & Environment.NewLine)
                            row("status") = "failed"
                            row("error") = errorText
                        End Try
                    End If
3318: If CStr(row("status")) = "failed" OrElse CStr(row("status")) = "fail" OrElse (CStr(row("status")) = "not_scripted" AndAlso CBool(design("scripted"))) Then
                        ' Close first: Windows may lock a partially saved document.
                        For Each suffix As String In New String() {nativeSuffix, ".step", ".pdf", ".dxf", ".zip"}
                            Try
                                File.Delete(Path.Combine(RunFolder, id & suffix))
                            Catch ex As Exception
3324: Dim errorText As String = id & ": cleanup: line " & CStr(Erl()) & ": " & SafeError(ex)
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
3346: Dim arc10, arc6, arc8, axial18, axial6, axis12, axis7, axisline11, axisline6, bend18, bend21, bend34, chamfer14, chamfer15, chamfer16, circle10, circle14, circle15, circle16, circle4, circle5, componentmodel10, componentmodel12, componentmodel13, componentmodel15, componentmodel16, componentmodel19, componentmodel20, componentmodel22, componentmodel23, componentmodel6, componentmodel7, componentmodel9, corner13, diagnostic13, diagnostic16, dimension11, dimension12, dimension13, dimension14, dimension15, dimension16, dimension17, dimension18, dimension19, dimension20, dimension21, dimension22, dimension24, dimension25, dimension28, dimension29, dimension5, dimension6, dimension7, dimension8, dimension9, edge10, edge12, edge13, edge14, edge15, edge16, edge23, edge26, edge27, edge28, edge29, edge7, extent13, face10, face11, face12, face13, face14, face15, face16, face17, face19, face20, face21, face22, face23, face24, face7, face8, face9, feature10, feature12, feature14, feature16, feature18, feature19, feature20, feature22, feature24, feature25, feature27, feature31, feature7, feature8, feature9, filename1, filename13, filename2, filename4, filename5, flange14, flange17, ground15, ground3, ground4, ground5, ground6, hem17, hole16, hole19, hole20, hole24, hole26, holedata15, holedata18, holedata19, holedata23, holedata25, line10, line11, line12, line13, line14, line15, line16, line17, line18, line19, line20, line21, line22, line23, line24, line25, line26, line27, line4, line5, line6, line7, line8, line9, mirror20, mirror27, mirror28, mirror33, model, occurrence14, occurrence2, occurrence3, occurrence4, occurrence5, occurrence6, path1, pattern19, pattern22, pattern23, plane1, plane10, plane11, plane12, plane13, plane14, plane15, plane16, plane17, plane18, plane19, plane2, plane20, plane21, plane22, plane24, plane25, plane26, plane27, plane3, plane32, plane4, plane5, point13, point16, point17, point21, point23, profile12, profile13, profile14, profile15, profile16, profile17, profile19, profile20, profile22, profile23, profile3, profile4, profile7, ps11, ps12, ps13, ps14, ps15, ps16, ps18, ps19, ps2, ps21, ps22, ps3, ps6, rebend20, rebend33, reference11, reference12, reference14, reference15, reference17, reference18, reference21, reference22, reference24, reference25, reference8, reference9, relation12, relation13, relation14, relation19, relation25, relation26, relation7, round13, round14, round15, round16, round17, round30, spline4, surface21, thinwall13, unbend16, validation10, validation12, validation14, validation16, validation17, validation18, validation20, validation21, validation22, validation23, validation24, validation26, validation30, validation5, validation6, validation7, validation8, vertex14, vertex15, volume11, volume12, volume13, volume14, volume15, volume16, volume17, volume18, volume19, volume20, volume21, volume22, volume23, volume24, volume25, volume26, volume27, volume28, volume29, volume31, volume32, volume34, volume35, volume6, volume7, volume8, volume9, width114, width215 As Object
3347: Dim array1, array10, array100, array101, array102, array103, array104, array105, array106, array107, array108, array109, array11, array110, array111, array112, array113, array114, array115, array116, array117, array118, array119, array12, array120, array121, array122, array123, array124, array125, array126, array127, array128, array129, array13, array130, array131, array132, array133, array134, array135, array136, array137, array138, array139, array14, array140, array141, array142, array143, array144, array145, array146, array147, array148, array149, array15, array150, array151, array152, array153, array154, array155, array156, array157, array158, array159, array16, array160, array161, array162, array163, array164, array165, array166, array167, array168, array169, array17, array170, array171, array172, array173, array174, array175, array176, array177, array178, array179, array18, array180, array181, array182, array183, array184, array185, array186, array187, array188, array189, array19, array190, array191, array192, array193, array194, array195, array196, array197, array198, array199, array2, array20, array200, array201, array202, array203, array204, array205, array206, array207, array208, array209, array21, array210, array211, array212, array213, array214, array215, array216, array217, array218, array219, array22, array220, array221, array222, array223, array224, array225, array226, array227, array228, array229, array23, array230, array231, array232, array233, array234, array235, array236, array237, array238, array239, array24, array240, array241, array242, array243, array244, array245, array246, array247, array248, array249, array25, array250, array251, array252, array253, array254, array255, array256, array257, array258, array259, array26, array260, array261, array262, array263, array264, array265, array266, array267, array268, array269, array27, array270, array271, array272, array273, array274, array275, array276, array277, array278, array279, array28, array280, array281, array282, array283, array284, array285, array286, array287, array288, array289, array29, array290, array291, array292, array293, array294, array295, array296, array297, array298, array299, array3, array30, array300, array301, array302, array303, array304, array305, array306, array307, array308, array309, array31, array310, array311, array312, array313, array314, array315, array316, array317, array318, array319, array32, array320, array321, array322, array323, array324, array325, array326, array327, array328, array329, array33, array330, array331, array332, array333, array334, array335, array34, array35, array36, array37, array38, array39, array4, array40, array41, array42, array43, array44, array45, array46, array47, array48, array49, array5, array50, array51, array52, array53, array54, array55, array56, array57, array58, array59, array6, array60, array61, array62, array63, array64, array65, array66, array67, array68, array69, array7, array70, array71, array72, array73, array74, array75, array76, array77, array78, array79, array8, array80, array81, array82, array83, array84, array85, array86, array87, array88, array89, array9, array90, array91, array92, array93, array94, array95, array96, array97, array98, array99 As Array
        Try
        flangeDiagnosticText = ""
        jointRecords.Clear()
        Select Case id
            Case "P01a"
3353: stepName = "helpers.BasePlane"
3354: plane1 = BasePlane(doc, "XY")
3355: stepName = "doc.ProfileSets.Add"
3356: ps2 = doc.ProfileSets.Add()
3357: stepName = "ps2.Profiles.Add"
3358: profile3 = ps2.Profiles.Add(plane1)
3359: stepName = "profile3.Lines2d.AddBy2Points"
3360: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
3361: stepName = "profile3.Lines2d.AddBy2Points"
3362: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
3363: stepName = "profile3.Lines2d.AddBy2Points"
3364: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
3365: stepName = "profile3.Lines2d.AddBy2Points"
3366: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
3367: stepName = "profile3.Relations2d.AddKeypoint"
3368: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
3369: stepName = "profile3.Relations2d.AddKeypoint"
3370: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
3371: stepName = "profile3.Relations2d.AddKeypoint"
3372: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
3373: stepName = "profile3.Relations2d.AddKeypoint"
3374: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
3375: stepName = "profile3.Relations2d.AddFix"
3376: profile3.Relations2d.AddFix(line4)
3377: stepName = "profile3.Relations2d.AddFix"
3378: profile3.Relations2d.AddFix(line6)
3379: stepName = "profile3.Dimensions.Constraint"
3380: profile3.Dimensions.Constraint = False
3381: stepName = "profile3.Dimensions.AddLength"
3382: dimension8 = profile3.Dimensions.AddLength(line4)
3383: stepName = "profile3.Dimensions.AddLength"
3384: dimension9 = profile3.Dimensions.AddLength(line5)
3385: stepName = "profile3.End"
3386: validation10 = profile3.[End](12)
3387: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
3388: stepName = "profile3.Visible"
3389: profile3.Visible = False
3390: stepName = "helpers.BodyVolume"
3391: volume11 = BodyVolume(doc)
3392: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
3393: array1 = TypedArray("Profile", New Object() {profile3})
3394: model = doc.Models.AddFiniteExtrudedProtrusion(1, array1, PlaneSide(plane1, 2, 2), 0.01)
3395: stepName = "helpers.CheckFeature"
3396: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
3397: stepName = "model.ExtrudedProtrusions.Item"
3398: feature12 = model.ExtrudedProtrusions.Item(1)
            Case "P01b"
3400: stepName = "helpers.BasePlane"
3401: plane1 = BasePlane(doc, "XY")
3402: stepName = "doc.ProfileSets.Add"
3403: ps2 = doc.ProfileSets.Add()
3404: stepName = "ps2.Profiles.Add"
3405: profile3 = ps2.Profiles.Add(plane1)
3406: stepName = "profile3.Lines2d.AddBy2Points"
3407: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
3408: stepName = "profile3.Lines2d.AddBy2Points"
3409: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
3410: stepName = "profile3.Lines2d.AddBy2Points"
3411: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
3412: stepName = "profile3.Lines2d.AddBy2Points"
3413: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
3414: stepName = "profile3.Relations2d.AddKeypoint"
3415: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
3416: stepName = "profile3.Relations2d.AddKeypoint"
3417: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
3418: stepName = "profile3.Relations2d.AddKeypoint"
3419: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
3420: stepName = "profile3.Relations2d.AddKeypoint"
3421: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
3422: stepName = "profile3.Relations2d.AddFix"
3423: profile3.Relations2d.AddFix(line4)
3424: stepName = "profile3.Relations2d.AddFix"
3425: profile3.Relations2d.AddFix(line6)
3426: stepName = "profile3.Dimensions.Constraint"
3427: profile3.Dimensions.Constraint = False
3428: stepName = "profile3.Dimensions.AddLength"
3429: dimension8 = profile3.Dimensions.AddLength(line4)
3430: stepName = "profile3.Dimensions.AddLength"
3431: dimension9 = profile3.Dimensions.AddLength(line5)
3432: stepName = "profile3.End"
3433: validation10 = profile3.[End](12)
3434: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
3435: stepName = "profile3.Visible"
3436: profile3.Visible = False
3437: stepName = "helpers.BodyVolume"
3438: volume11 = BodyVolume(doc)
3439: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
3440: array2 = TypedArray("Profile", New Object() {profile3})
3441: model = doc.Models.AddFiniteExtrudedProtrusion(1, array2, PlaneSide(plane1, 2, 2), 0.012)
3442: stepName = "helpers.CheckFeature"
3443: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
3444: stepName = "model.ExtrudedProtrusions.Item"
3445: feature12 = model.ExtrudedProtrusions.Item(1)
            Case "P02a"
3447: stepName = "helpers.BasePlane"
3448: plane1 = BasePlane(doc, "XZ")
3449: stepName = "doc.ProfileSets.Add"
3450: ps2 = doc.ProfileSets.Add()
3451: stepName = "ps2.Profiles.Add"
3452: profile3 = ps2.Profiles.Add(plane1)
3453: stepName = "profile3.Lines2d.AddBy2Points"
3454: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1))
3455: stepName = "profile3.Lines2d.AddBy2Points"
3456: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.04, 0), Coordinate(profile3, 0.03, 0.0, 0.04, 1))
3457: stepName = "profile3.Lines2d.AddBy2Points"
3458: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.0, 0.04, 0), Coordinate(profile3, 0.03, 0.0, 0.04, 1), Coordinate(profile3, 0.02, 0.0, 0.04, 0), Coordinate(profile3, 0.02, 0.0, 0.04, 1))
3459: stepName = "profile3.Lines2d.AddBy2Points"
3460: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.0, 0.04, 0), Coordinate(profile3, 0.02, 0.0, 0.04, 1), Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1))
3461: stepName = "profile3.Relations2d.AddKeypoint"
3462: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
3463: stepName = "profile3.Relations2d.AddKeypoint"
3464: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
3465: stepName = "profile3.Relations2d.AddKeypoint"
3466: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
3467: stepName = "profile3.Relations2d.AddKeypoint"
3468: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
3469: stepName = "profile3.Relations2d.AddFix"
3470: profile3.Relations2d.AddFix(line4)
3471: stepName = "profile3.Relations2d.AddFix"
3472: profile3.Relations2d.AddFix(line6)
3473: stepName = "profile3.Dimensions.Constraint"
3474: profile3.Dimensions.Constraint = False
3475: stepName = "profile3.Dimensions.AddLength"
3476: dimension8 = profile3.Dimensions.AddLength(line4)
3477: stepName = "profile3.Dimensions.AddLength"
3478: dimension9 = profile3.Dimensions.AddLength(line5)
3479: stepName = "profile3.End"
3480: validation10 = profile3.[End](12)
3481: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
3482: stepName = "profile3.Visible"
3483: profile3.Visible = False
3484: stepName = "profile3.Lines2d.AddBy2Points"
3485: axisline11 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.1, 0), Coordinate(profile3, 0.0, 0.0, 0.1, 1))
3486: stepName = "profile3.SetAxisOfRevolution"
3487: axis12 = profile3.SetAxisOfRevolution(axisline11)
3488: stepName = "helpers.BodyVolume"
3489: volume13 = BodyVolume(doc)
3490: stepName = "doc.Models.AddFiniteRevolvedProtrusion"
3491: array3 = TypedArray("Profile", New Object() {profile3})
3492: model = doc.Models.AddFiniteRevolvedProtrusion(1, array3, axis12, 2, 6.283185307179586)
3493: stepName = "helpers.CheckFeature"
3494: CheckFeature(doc, model, volume13, "add", "doc.Models.AddFiniteRevolvedProtrusion", True)
3495: stepName = "model.RevolvedProtrusions.Item"
3496: feature14 = model.RevolvedProtrusions.Item(1)
            Case "P02b"
3498: stepName = "helpers.BasePlane"
3499: plane1 = BasePlane(doc, "XZ")
3500: stepName = "doc.ProfileSets.Add"
3501: ps2 = doc.ProfileSets.Add()
3502: stepName = "ps2.Profiles.Add"
3503: profile3 = ps2.Profiles.Add(plane1)
3504: stepName = "profile3.Lines2d.AddBy2Points"
3505: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1))
3506: stepName = "profile3.Lines2d.AddBy2Points"
3507: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.04, 0), Coordinate(profile3, 0.03, 0.0, 0.04, 1))
3508: stepName = "profile3.Lines2d.AddBy2Points"
3509: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.0, 0.04, 0), Coordinate(profile3, 0.03, 0.0, 0.04, 1), Coordinate(profile3, 0.02, 0.0, 0.04, 0), Coordinate(profile3, 0.02, 0.0, 0.04, 1))
3510: stepName = "profile3.Lines2d.AddBy2Points"
3511: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.0, 0.04, 0), Coordinate(profile3, 0.02, 0.0, 0.04, 1), Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1))
3512: stepName = "profile3.Relations2d.AddKeypoint"
3513: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
3514: stepName = "profile3.Relations2d.AddKeypoint"
3515: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
3516: stepName = "profile3.Relations2d.AddKeypoint"
3517: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
3518: stepName = "profile3.Relations2d.AddKeypoint"
3519: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
3520: stepName = "profile3.Relations2d.AddFix"
3521: profile3.Relations2d.AddFix(line4)
3522: stepName = "profile3.Relations2d.AddFix"
3523: profile3.Relations2d.AddFix(line6)
3524: stepName = "profile3.Dimensions.Constraint"
3525: profile3.Dimensions.Constraint = False
3526: stepName = "profile3.Dimensions.AddLength"
3527: dimension8 = profile3.Dimensions.AddLength(line4)
3528: stepName = "profile3.Dimensions.AddLength"
3529: dimension9 = profile3.Dimensions.AddLength(line5)
3530: stepName = "profile3.End"
3531: validation10 = profile3.[End](12)
3532: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
3533: stepName = "profile3.Visible"
3534: profile3.Visible = False
3535: stepName = "profile3.Lines2d.AddBy2Points"
3536: axisline11 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.1, 0), Coordinate(profile3, 0.0, 0.0, 0.1, 1))
3537: stepName = "profile3.SetAxisOfRevolution"
3538: axis12 = profile3.SetAxisOfRevolution(axisline11)
3539: stepName = "helpers.BodyVolume"
3540: volume13 = BodyVolume(doc)
3541: stepName = "doc.Models.AddFiniteRevolvedProtrusion"
3542: array4 = TypedArray("Profile", New Object() {profile3})
3543: model = doc.Models.AddFiniteRevolvedProtrusion(1, array4, axis12, 2, 4.71238898038469)
3544: stepName = "helpers.CheckFeature"
3545: CheckFeature(doc, model, volume13, "add", "doc.Models.AddFiniteRevolvedProtrusion", True)
3546: stepName = "model.RevolvedProtrusions.Item"
3547: feature14 = model.RevolvedProtrusions.Item(1)
            Case "P03a"
3549: stepName = "helpers.BasePlane"
3550: plane1 = BasePlane(doc, "XY")
3551: stepName = "doc.ProfileSets.Add"
3552: ps2 = doc.ProfileSets.Add()
3553: stepName = "ps2.Profiles.Add"
3554: profile3 = ps2.Profiles.Add(plane1)
3555: stepName = "profile3.Lines2d.AddBy2Points"
3556: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
3557: stepName = "profile3.Lines2d.AddBy2Points"
3558: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
3559: stepName = "profile3.Lines2d.AddBy2Points"
3560: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
3561: stepName = "profile3.Lines2d.AddBy2Points"
3562: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
3563: stepName = "profile3.Relations2d.AddKeypoint"
3564: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
3565: stepName = "profile3.Relations2d.AddKeypoint"
3566: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
3567: stepName = "profile3.Relations2d.AddKeypoint"
3568: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
3569: stepName = "profile3.Relations2d.AddKeypoint"
3570: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
3571: stepName = "profile3.Relations2d.AddFix"
3572: profile3.Relations2d.AddFix(line4)
3573: stepName = "profile3.Relations2d.AddFix"
3574: profile3.Relations2d.AddFix(line6)
3575: stepName = "profile3.Dimensions.Constraint"
3576: profile3.Dimensions.Constraint = False
3577: stepName = "profile3.Dimensions.AddLength"
3578: dimension8 = profile3.Dimensions.AddLength(line4)
3579: stepName = "profile3.Dimensions.AddLength"
3580: dimension9 = profile3.Dimensions.AddLength(line5)
3581: stepName = "profile3.End"
3582: validation10 = profile3.[End](12)
3583: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
3584: stepName = "profile3.Visible"
3585: profile3.Visible = False
3586: stepName = "helpers.BodyVolume"
3587: volume11 = BodyVolume(doc)
3588: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
3589: array5 = TypedArray("Profile", New Object() {profile3})
3590: model = doc.Models.AddFiniteExtrudedProtrusion(1, array5, PlaneSide(plane1, 2, 2), 0.01)
3591: stepName = "helpers.CheckFeature"
3592: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
3593: stepName = "model.ExtrudedProtrusions.Item"
3594: feature12 = model.ExtrudedProtrusions.Item(1)
3595: stepName = "helpers.FaceAt"
3596: face13 = FaceAt(model, 0.0, 0.0, 0.01, 0, 0, 1)
3597: stepName = "doc.RefPlanes.AddParallelByDistance"
3598: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
3599: stepName = "doc.ProfileSets.Add"
3600: ps15 = doc.ProfileSets.Add()
3601: stepName = "ps15.Profiles.Add"
3602: profile16 = ps15.Profiles.Add(plane14)
3603: stepName = "profile16.Holes2d.Add"
3604: point17 = profile16.Holes2d.Add(Coordinate(profile16, 0.0, 0.0, 0.01, 0), Coordinate(profile16, 0.0, 0.0, 0.01, 1))
3605: stepName = "profile16.End"
3606: validation18 = profile16.[End](1)
3607: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
3608: stepName = "profile16.Visible"
3609: profile16.Visible = False
3610: stepName = "doc.HoleDataCollection.Add"
3611: holedata19 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.005, 0.0, 0.0, 0.0, 0.0, 0)
3612: stepName = "helpers.BodyVolume"
3613: volume21 = BodyVolume(doc)
3614: stepName = "model.Holes.AddThroughAll"
3615: hole20 = model.Holes.AddThroughAll(profile16, 1, holedata19)
3616: stepName = "helpers.CheckFeature"
3617: CheckFeature(doc, hole20, volume21, "change", "model.Holes.AddThroughAll", False)
            Case "P03b"
3619: stepName = "helpers.BasePlane"
3620: plane1 = BasePlane(doc, "XY")
3621: stepName = "doc.ProfileSets.Add"
3622: ps2 = doc.ProfileSets.Add()
3623: stepName = "ps2.Profiles.Add"
3624: profile3 = ps2.Profiles.Add(plane1)
3625: stepName = "profile3.Lines2d.AddBy2Points"
3626: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
3627: stepName = "profile3.Lines2d.AddBy2Points"
3628: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
3629: stepName = "profile3.Lines2d.AddBy2Points"
3630: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
3631: stepName = "profile3.Lines2d.AddBy2Points"
3632: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
3633: stepName = "profile3.Relations2d.AddKeypoint"
3634: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
3635: stepName = "profile3.Relations2d.AddKeypoint"
3636: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
3637: stepName = "profile3.Relations2d.AddKeypoint"
3638: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
3639: stepName = "profile3.Relations2d.AddKeypoint"
3640: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
3641: stepName = "profile3.Relations2d.AddFix"
3642: profile3.Relations2d.AddFix(line4)
3643: stepName = "profile3.Relations2d.AddFix"
3644: profile3.Relations2d.AddFix(line6)
3645: stepName = "profile3.Dimensions.Constraint"
3646: profile3.Dimensions.Constraint = False
3647: stepName = "profile3.Dimensions.AddLength"
3648: dimension8 = profile3.Dimensions.AddLength(line4)
3649: stepName = "profile3.Dimensions.AddLength"
3650: dimension9 = profile3.Dimensions.AddLength(line5)
3651: stepName = "profile3.End"
3652: validation10 = profile3.[End](12)
3653: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
3654: stepName = "profile3.Visible"
3655: profile3.Visible = False
3656: stepName = "helpers.BodyVolume"
3657: volume11 = BodyVolume(doc)
3658: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
3659: array6 = TypedArray("Profile", New Object() {profile3})
3660: model = doc.Models.AddFiniteExtrudedProtrusion(1, array6, PlaneSide(plane1, 2, 2), 0.01)
3661: stepName = "helpers.CheckFeature"
3662: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
3663: stepName = "model.ExtrudedProtrusions.Item"
3664: feature12 = model.ExtrudedProtrusions.Item(1)
3665: stepName = "helpers.FaceAt"
3666: face13 = FaceAt(model, 0.0, 0.0, 0.01, 0, 0, 1)
3667: stepName = "doc.RefPlanes.AddParallelByDistance"
3668: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
3669: stepName = "doc.ProfileSets.Add"
3670: ps15 = doc.ProfileSets.Add()
3671: stepName = "ps15.Profiles.Add"
3672: profile16 = ps15.Profiles.Add(plane14)
3673: stepName = "profile16.Holes2d.Add"
3674: point17 = profile16.Holes2d.Add(Coordinate(profile16, 0.0, 0.0, 0.01, 0), Coordinate(profile16, 0.0, 0.0, 0.01, 1))
3675: stepName = "profile16.End"
3676: validation18 = profile16.[End](1)
3677: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
3678: stepName = "profile16.Visible"
3679: profile16.Visible = False
3680: stepName = "doc.HoleDataCollection.Add"
3681: holedata19 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igCounterboreHole"), 0.005, 0.009, 0.003, 0.0, 0.0, 0)
3682: stepName = "helpers.BodyVolume"
3683: volume21 = BodyVolume(doc)
3684: stepName = "model.Holes.AddThroughAll"
3685: hole20 = model.Holes.AddThroughAll(profile16, 1, holedata19)
3686: stepName = "helpers.CheckFeature"
3687: CheckFeature(doc, hole20, volume21, "change", "model.Holes.AddThroughAll", False)
            Case "P04a"
3689: stepName = "helpers.BasePlane"
3690: plane1 = BasePlane(doc, "XY")
3691: stepName = "doc.ProfileSets.Add"
3692: ps2 = doc.ProfileSets.Add()
3693: stepName = "ps2.Profiles.Add"
3694: profile3 = ps2.Profiles.Add(plane1)
3695: stepName = "profile3.Lines2d.AddBy2Points"
3696: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
3697: stepName = "profile3.Lines2d.AddBy2Points"
3698: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
3699: stepName = "profile3.Lines2d.AddBy2Points"
3700: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
3701: stepName = "profile3.Lines2d.AddBy2Points"
3702: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
3703: stepName = "profile3.Relations2d.AddKeypoint"
3704: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
3705: stepName = "profile3.Relations2d.AddKeypoint"
3706: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
3707: stepName = "profile3.Relations2d.AddKeypoint"
3708: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
3709: stepName = "profile3.Relations2d.AddKeypoint"
3710: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
3711: stepName = "profile3.Relations2d.AddFix"
3712: profile3.Relations2d.AddFix(line4)
3713: stepName = "profile3.Relations2d.AddFix"
3714: profile3.Relations2d.AddFix(line6)
3715: stepName = "profile3.Dimensions.Constraint"
3716: profile3.Dimensions.Constraint = False
3717: stepName = "profile3.Dimensions.AddLength"
3718: dimension8 = profile3.Dimensions.AddLength(line4)
3719: stepName = "profile3.Dimensions.AddLength"
3720: dimension9 = profile3.Dimensions.AddLength(line5)
3721: stepName = "profile3.End"
3722: validation10 = profile3.[End](12)
3723: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
3724: stepName = "profile3.Visible"
3725: profile3.Visible = False
3726: stepName = "helpers.BodyVolume"
3727: volume11 = BodyVolume(doc)
3728: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
3729: array7 = TypedArray("Profile", New Object() {profile3})
3730: model = doc.Models.AddFiniteExtrudedProtrusion(1, array7, PlaneSide(plane1, 2, 2), 0.01)
3731: stepName = "helpers.CheckFeature"
3732: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
3733: stepName = "model.ExtrudedProtrusions.Item"
3734: feature12 = model.ExtrudedProtrusions.Item(1)
3735: stepName = "helpers.EdgeAt"
3736: edge13 = EdgeAt(model, 0.01, 0.015, 0.005, 2)
3737: stepName = "helpers.BodyVolume"
3738: volume15 = BodyVolume(doc)
3739: stepName = "model.Rounds.Add"
3740: array8 = TypedArray("Edge", New Object() {edge13})
3741: array9 = TypedArray("Double", New Object() {0.002})
3742: round14 = model.Rounds.Add(1, array8, array9)
3743: stepName = "helpers.CheckFeature"
3744: CheckFeature(doc, round14, volume15, "change", "model.Rounds.Add", False)
            Case "P04b"
3746: stepName = "helpers.BasePlane"
3747: plane1 = BasePlane(doc, "XY")
3748: stepName = "doc.ProfileSets.Add"
3749: ps2 = doc.ProfileSets.Add()
3750: stepName = "ps2.Profiles.Add"
3751: profile3 = ps2.Profiles.Add(plane1)
3752: stepName = "profile3.Lines2d.AddBy2Points"
3753: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
3754: stepName = "profile3.Lines2d.AddBy2Points"
3755: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
3756: stepName = "profile3.Lines2d.AddBy2Points"
3757: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
3758: stepName = "profile3.Lines2d.AddBy2Points"
3759: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
3760: stepName = "profile3.Relations2d.AddKeypoint"
3761: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
3762: stepName = "profile3.Relations2d.AddKeypoint"
3763: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
3764: stepName = "profile3.Relations2d.AddKeypoint"
3765: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
3766: stepName = "profile3.Relations2d.AddKeypoint"
3767: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
3768: stepName = "profile3.Relations2d.AddFix"
3769: profile3.Relations2d.AddFix(line4)
3770: stepName = "profile3.Relations2d.AddFix"
3771: profile3.Relations2d.AddFix(line6)
3772: stepName = "profile3.Dimensions.Constraint"
3773: profile3.Dimensions.Constraint = False
3774: stepName = "profile3.Dimensions.AddLength"
3775: dimension8 = profile3.Dimensions.AddLength(line4)
3776: stepName = "profile3.Dimensions.AddLength"
3777: dimension9 = profile3.Dimensions.AddLength(line5)
3778: stepName = "profile3.End"
3779: validation10 = profile3.[End](12)
3780: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
3781: stepName = "profile3.Visible"
3782: profile3.Visible = False
3783: stepName = "helpers.BodyVolume"
3784: volume11 = BodyVolume(doc)
3785: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
3786: array10 = TypedArray("Profile", New Object() {profile3})
3787: model = doc.Models.AddFiniteExtrudedProtrusion(1, array10, PlaneSide(plane1, 2, 2), 0.01)
3788: stepName = "helpers.CheckFeature"
3789: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
3790: stepName = "model.ExtrudedProtrusions.Item"
3791: feature12 = model.ExtrudedProtrusions.Item(1)
3792: stepName = "helpers.EdgeAt"
3793: edge13 = EdgeAt(model, 0.01, 0.015, 0.005, 2)
3794: stepName = "helpers.BodyVolume"
3795: volume15 = BodyVolume(doc)
3796: stepName = "model.Rounds.Add"
3797: array11 = TypedArray("Edge", New Object() {edge13})
3798: array12 = TypedArray("Double", New Object() {0.003})
3799: round14 = model.Rounds.Add(1, array11, array12)
3800: stepName = "helpers.CheckFeature"
3801: CheckFeature(doc, round14, volume15, "change", "model.Rounds.Add", False)
            Case "P04c"
3803: stepName = "helpers.BasePlane"
3804: plane1 = BasePlane(doc, "XY")
3805: stepName = "doc.ProfileSets.Add"
3806: ps2 = doc.ProfileSets.Add()
3807: stepName = "ps2.Profiles.Add"
3808: profile3 = ps2.Profiles.Add(plane1)
3809: stepName = "profile3.Lines2d.AddBy2Points"
3810: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
3811: stepName = "profile3.Lines2d.AddBy2Points"
3812: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
3813: stepName = "profile3.Lines2d.AddBy2Points"
3814: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
3815: stepName = "profile3.Lines2d.AddBy2Points"
3816: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
3817: stepName = "profile3.Relations2d.AddKeypoint"
3818: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
3819: stepName = "profile3.Relations2d.AddKeypoint"
3820: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
3821: stepName = "profile3.Relations2d.AddKeypoint"
3822: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
3823: stepName = "profile3.Relations2d.AddKeypoint"
3824: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
3825: stepName = "profile3.Relations2d.AddFix"
3826: profile3.Relations2d.AddFix(line4)
3827: stepName = "profile3.Relations2d.AddFix"
3828: profile3.Relations2d.AddFix(line6)
3829: stepName = "profile3.Dimensions.Constraint"
3830: profile3.Dimensions.Constraint = False
3831: stepName = "profile3.Dimensions.AddLength"
3832: dimension8 = profile3.Dimensions.AddLength(line4)
3833: stepName = "profile3.Dimensions.AddLength"
3834: dimension9 = profile3.Dimensions.AddLength(line5)
3835: stepName = "profile3.End"
3836: validation10 = profile3.[End](12)
3837: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
3838: stepName = "profile3.Visible"
3839: profile3.Visible = False
3840: stepName = "helpers.BodyVolume"
3841: volume11 = BodyVolume(doc)
3842: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
3843: array13 = TypedArray("Profile", New Object() {profile3})
3844: model = doc.Models.AddFiniteExtrudedProtrusion(1, array13, PlaneSide(plane1, 2, 2), 0.01)
3845: stepName = "helpers.CheckFeature"
3846: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
3847: stepName = "model.ExtrudedProtrusions.Item"
3848: feature12 = model.ExtrudedProtrusions.Item(1)
3849: stepName = "helpers.EdgeAt"
3850: edge13 = EdgeAt(model, 0.01, 0.015, 0.005, 2)
3851: stepName = "helpers.EdgeAt"
3852: edge14 = EdgeAt(model, -0.01, 0.015, 0.005, 2)
3853: stepName = "helpers.BodyVolume"
3854: volume16 = BodyVolume(doc)
3855: stepName = "model.Rounds.Add"
3856: array14 = TypedArray("Edge", New Object() {edge13, edge14})
3857: array15 = TypedArray("Double", New Object() {0.002, 0.002})
3858: round15 = model.Rounds.Add(2, array14, array15)
3859: stepName = "helpers.CheckFeature"
3860: CheckFeature(doc, round15, volume16, "change", "model.Rounds.Add", False)
            Case "P04d"
3862: stepName = "helpers.BasePlane"
3863: plane1 = BasePlane(doc, "XY")
3864: stepName = "doc.ProfileSets.Add"
3865: ps2 = doc.ProfileSets.Add()
3866: stepName = "ps2.Profiles.Add"
3867: profile3 = ps2.Profiles.Add(plane1)
3868: stepName = "profile3.Lines2d.AddBy2Points"
3869: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
3870: stepName = "profile3.Lines2d.AddBy2Points"
3871: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
3872: stepName = "profile3.Lines2d.AddBy2Points"
3873: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
3874: stepName = "profile3.Lines2d.AddBy2Points"
3875: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
3876: stepName = "profile3.Relations2d.AddKeypoint"
3877: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
3878: stepName = "profile3.Relations2d.AddKeypoint"
3879: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
3880: stepName = "profile3.Relations2d.AddKeypoint"
3881: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
3882: stepName = "profile3.Relations2d.AddKeypoint"
3883: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
3884: stepName = "profile3.Relations2d.AddFix"
3885: profile3.Relations2d.AddFix(line4)
3886: stepName = "profile3.Relations2d.AddFix"
3887: profile3.Relations2d.AddFix(line6)
3888: stepName = "profile3.Dimensions.Constraint"
3889: profile3.Dimensions.Constraint = False
3890: stepName = "profile3.Dimensions.AddLength"
3891: dimension8 = profile3.Dimensions.AddLength(line4)
3892: stepName = "profile3.Dimensions.AddLength"
3893: dimension9 = profile3.Dimensions.AddLength(line5)
3894: stepName = "profile3.End"
3895: validation10 = profile3.[End](12)
3896: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
3897: stepName = "profile3.Visible"
3898: profile3.Visible = False
3899: stepName = "helpers.BodyVolume"
3900: volume11 = BodyVolume(doc)
3901: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
3902: array16 = TypedArray("Profile", New Object() {profile3})
3903: model = doc.Models.AddFiniteExtrudedProtrusion(1, array16, PlaneSide(plane1, 2, 2), 0.01)
3904: stepName = "helpers.CheckFeature"
3905: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
3906: stepName = "model.ExtrudedProtrusions.Item"
3907: feature12 = model.ExtrudedProtrusions.Item(1)
3908: stepName = "helpers.EdgeAt"
3909: edge13 = EdgeAt(model, 0.01, 0.015, 0.005, 2)
3910: stepName = "helpers.VertexAt"
3911: vertex14 = VertexAt(edge13, 0.01, 0.015, 0.0)
3912: stepName = "helpers.VertexAt"
3913: vertex15 = VertexAt(edge13, 0.01, 0.015, 0.01)
3914: stepName = "helpers.BodyVolume"
3915: volume17 = BodyVolume(doc)
3916: stepName = "model.Rounds.AddVariable"
3917: array17 = TypedArray("Edge", New Object() {edge13})
3918: array18 = TypedArray("Vertex", New Object() {vertex14, vertex15})
3919: array19 = TypedArray("Double", New Object() {0.001, 0.003})
3920: round16 = model.Rounds.AddVariable(1, array17, 2, array18, array19)
3921: stepName = "helpers.CheckFeature"
3922: CheckFeature(doc, round16, volume17, "change", "model.Rounds.AddVariable", False)
            Case "P04e"
3924: stepName = "helpers.BasePlane"
3925: plane1 = BasePlane(doc, "XY")
3926: stepName = "doc.ProfileSets.Add"
3927: ps2 = doc.ProfileSets.Add()
3928: stepName = "ps2.Profiles.Add"
3929: profile3 = ps2.Profiles.Add(plane1)
3930: stepName = "profile3.Lines2d.AddBy2Points"
3931: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
3932: stepName = "profile3.Lines2d.AddBy2Points"
3933: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
3934: stepName = "profile3.Lines2d.AddBy2Points"
3935: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
3936: stepName = "profile3.Lines2d.AddBy2Points"
3937: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
3938: stepName = "profile3.Relations2d.AddKeypoint"
3939: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
3940: stepName = "profile3.Relations2d.AddKeypoint"
3941: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
3942: stepName = "profile3.Relations2d.AddKeypoint"
3943: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
3944: stepName = "profile3.Relations2d.AddKeypoint"
3945: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
3946: stepName = "profile3.Relations2d.AddFix"
3947: profile3.Relations2d.AddFix(line4)
3948: stepName = "profile3.Relations2d.AddFix"
3949: profile3.Relations2d.AddFix(line6)
3950: stepName = "profile3.Dimensions.Constraint"
3951: profile3.Dimensions.Constraint = False
3952: stepName = "profile3.Dimensions.AddLength"
3953: dimension8 = profile3.Dimensions.AddLength(line4)
3954: stepName = "profile3.Dimensions.AddLength"
3955: dimension9 = profile3.Dimensions.AddLength(line5)
3956: stepName = "profile3.End"
3957: validation10 = profile3.[End](12)
3958: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
3959: stepName = "profile3.Visible"
3960: profile3.Visible = False
3961: stepName = "helpers.BodyVolume"
3962: volume11 = BodyVolume(doc)
3963: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
3964: array20 = TypedArray("Profile", New Object() {profile3})
3965: model = doc.Models.AddFiniteExtrudedProtrusion(1, array20, PlaneSide(plane1, 2, 2), 0.01)
3966: stepName = "helpers.CheckFeature"
3967: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
3968: stepName = "model.ExtrudedProtrusions.Item"
3969: feature12 = model.ExtrudedProtrusions.Item(1)
3970: stepName = "helpers.EdgeAt"
3971: edge13 = EdgeAt(model, 0.01, 0.015, 0.005, 2)
3972: stepName = "helpers.VertexAt"
3973: vertex14 = VertexAt(edge13, 0.01, 0.015, 0.0)
3974: stepName = "helpers.VertexAt"
3975: vertex15 = VertexAt(edge13, 0.01, 0.015, 0.01)
3976: stepName = "helpers.BodyVolume"
3977: volume17 = BodyVolume(doc)
3978: stepName = "model.Rounds.AddVariable"
3979: array21 = TypedArray("Edge", New Object() {edge13})
3980: array22 = TypedArray("Vertex", New Object() {vertex14, vertex15})
3981: array23 = TypedArray("Double", New Object() {0.003, 0.001})
3982: round16 = model.Rounds.AddVariable(1, array21, 2, array22, array23)
3983: stepName = "helpers.CheckFeature"
3984: CheckFeature(doc, round16, volume17, "change", "model.Rounds.AddVariable", False)
            Case "P05a"
3986: stepName = "helpers.BasePlane"
3987: plane1 = BasePlane(doc, "XY")
3988: stepName = "doc.ProfileSets.Add"
3989: ps2 = doc.ProfileSets.Add()
3990: stepName = "ps2.Profiles.Add"
3991: profile3 = ps2.Profiles.Add(plane1)
3992: stepName = "profile3.Lines2d.AddBy2Points"
3993: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
3994: stepName = "profile3.Lines2d.AddBy2Points"
3995: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
3996: stepName = "profile3.Lines2d.AddBy2Points"
3997: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
3998: stepName = "profile3.Lines2d.AddBy2Points"
3999: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
4000: stepName = "profile3.Relations2d.AddKeypoint"
4001: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
4002: stepName = "profile3.Relations2d.AddKeypoint"
4003: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
4004: stepName = "profile3.Relations2d.AddKeypoint"
4005: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
4006: stepName = "profile3.Relations2d.AddKeypoint"
4007: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
4008: stepName = "profile3.Relations2d.AddFix"
4009: profile3.Relations2d.AddFix(line4)
4010: stepName = "profile3.Relations2d.AddFix"
4011: profile3.Relations2d.AddFix(line6)
4012: stepName = "profile3.Dimensions.Constraint"
4013: profile3.Dimensions.Constraint = False
4014: stepName = "profile3.Dimensions.AddLength"
4015: dimension8 = profile3.Dimensions.AddLength(line4)
4016: stepName = "profile3.Dimensions.AddLength"
4017: dimension9 = profile3.Dimensions.AddLength(line5)
4018: stepName = "profile3.End"
4019: validation10 = profile3.[End](12)
4020: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
4021: stepName = "profile3.Visible"
4022: profile3.Visible = False
4023: stepName = "helpers.BodyVolume"
4024: volume11 = BodyVolume(doc)
4025: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
4026: array24 = TypedArray("Profile", New Object() {profile3})
4027: model = doc.Models.AddFiniteExtrudedProtrusion(1, array24, PlaneSide(plane1, 2, 2), 0.01)
4028: stepName = "helpers.CheckFeature"
4029: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
4030: stepName = "model.ExtrudedProtrusions.Item"
4031: feature12 = model.ExtrudedProtrusions.Item(1)
4032: stepName = "helpers.EdgeAt"
4033: edge13 = EdgeAt(model, 0.0, 0.015, 0.01, 0)
4034: stepName = "helpers.BodyVolume"
4035: volume15 = BodyVolume(doc)
4036: stepName = "model.Chamfers.AddEqualSetback"
4037: array25 = TypedArray("Edge", New Object() {edge13})
4038: chamfer14 = model.Chamfers.AddEqualSetback(1, array25, 0.001)
4039: stepName = "helpers.CheckFeature"
4040: CheckFeature(doc, chamfer14, volume15, "change", "model.Chamfers.AddEqualSetback", False)
            Case "P05b"
4042: stepName = "helpers.BasePlane"
4043: plane1 = BasePlane(doc, "XY")
4044: stepName = "doc.ProfileSets.Add"
4045: ps2 = doc.ProfileSets.Add()
4046: stepName = "ps2.Profiles.Add"
4047: profile3 = ps2.Profiles.Add(plane1)
4048: stepName = "profile3.Lines2d.AddBy2Points"
4049: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
4050: stepName = "profile3.Lines2d.AddBy2Points"
4051: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
4052: stepName = "profile3.Lines2d.AddBy2Points"
4053: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
4054: stepName = "profile3.Lines2d.AddBy2Points"
4055: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
4056: stepName = "profile3.Relations2d.AddKeypoint"
4057: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
4058: stepName = "profile3.Relations2d.AddKeypoint"
4059: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
4060: stepName = "profile3.Relations2d.AddKeypoint"
4061: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
4062: stepName = "profile3.Relations2d.AddKeypoint"
4063: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
4064: stepName = "profile3.Relations2d.AddFix"
4065: profile3.Relations2d.AddFix(line4)
4066: stepName = "profile3.Relations2d.AddFix"
4067: profile3.Relations2d.AddFix(line6)
4068: stepName = "profile3.Dimensions.Constraint"
4069: profile3.Dimensions.Constraint = False
4070: stepName = "profile3.Dimensions.AddLength"
4071: dimension8 = profile3.Dimensions.AddLength(line4)
4072: stepName = "profile3.Dimensions.AddLength"
4073: dimension9 = profile3.Dimensions.AddLength(line5)
4074: stepName = "profile3.End"
4075: validation10 = profile3.[End](12)
4076: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
4077: stepName = "profile3.Visible"
4078: profile3.Visible = False
4079: stepName = "helpers.BodyVolume"
4080: volume11 = BodyVolume(doc)
4081: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
4082: array26 = TypedArray("Profile", New Object() {profile3})
4083: model = doc.Models.AddFiniteExtrudedProtrusion(1, array26, PlaneSide(plane1, 2, 2), 0.01)
4084: stepName = "helpers.CheckFeature"
4085: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
4086: stepName = "model.ExtrudedProtrusions.Item"
4087: feature12 = model.ExtrudedProtrusions.Item(1)
4088: stepName = "helpers.EdgeAt"
4089: edge13 = EdgeAt(model, 0.0, 0.015, 0.01, 0)
4090: stepName = "helpers.BodyVolume"
4091: volume15 = BodyVolume(doc)
4092: stepName = "model.Chamfers.AddEqualSetback"
4093: array27 = TypedArray("Edge", New Object() {edge13})
4094: chamfer14 = model.Chamfers.AddEqualSetback(1, array27, 0.0015)
4095: stepName = "helpers.CheckFeature"
4096: CheckFeature(doc, chamfer14, volume15, "change", "model.Chamfers.AddEqualSetback", False)
            Case "P05c"
4098: stepName = "helpers.BasePlane"
4099: plane1 = BasePlane(doc, "XY")
4100: stepName = "doc.ProfileSets.Add"
4101: ps2 = doc.ProfileSets.Add()
4102: stepName = "ps2.Profiles.Add"
4103: profile3 = ps2.Profiles.Add(plane1)
4104: stepName = "profile3.Lines2d.AddBy2Points"
4105: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
4106: stepName = "profile3.Lines2d.AddBy2Points"
4107: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
4108: stepName = "profile3.Lines2d.AddBy2Points"
4109: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
4110: stepName = "profile3.Lines2d.AddBy2Points"
4111: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
4112: stepName = "profile3.Relations2d.AddKeypoint"
4113: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
4114: stepName = "profile3.Relations2d.AddKeypoint"
4115: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
4116: stepName = "profile3.Relations2d.AddKeypoint"
4117: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
4118: stepName = "profile3.Relations2d.AddKeypoint"
4119: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
4120: stepName = "profile3.Relations2d.AddFix"
4121: profile3.Relations2d.AddFix(line4)
4122: stepName = "profile3.Relations2d.AddFix"
4123: profile3.Relations2d.AddFix(line6)
4124: stepName = "profile3.Dimensions.Constraint"
4125: profile3.Dimensions.Constraint = False
4126: stepName = "profile3.Dimensions.AddLength"
4127: dimension8 = profile3.Dimensions.AddLength(line4)
4128: stepName = "profile3.Dimensions.AddLength"
4129: dimension9 = profile3.Dimensions.AddLength(line5)
4130: stepName = "profile3.End"
4131: validation10 = profile3.[End](12)
4132: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
4133: stepName = "profile3.Visible"
4134: profile3.Visible = False
4135: stepName = "helpers.BodyVolume"
4136: volume11 = BodyVolume(doc)
4137: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
4138: array28 = TypedArray("Profile", New Object() {profile3})
4139: model = doc.Models.AddFiniteExtrudedProtrusion(1, array28, PlaneSide(plane1, 2, 2), 0.01)
4140: stepName = "helpers.CheckFeature"
4141: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
4142: stepName = "model.ExtrudedProtrusions.Item"
4143: feature12 = model.ExtrudedProtrusions.Item(1)
4144: stepName = "helpers.EdgeAt"
4145: edge13 = EdgeAt(model, 0.0, 0.015, 0.01, 0)
4146: stepName = "helpers.ChamferFace"
4147: face14 = ChamferFace(model, edge13, False)
4148: stepName = "helpers.BodyVolume"
4149: volume16 = BodyVolume(doc)
4150: stepName = "model.Chamfers.AddUnequalSetback"
4151: array29 = TypedArray("Edge", New Object() {edge13})
4152: chamfer15 = model.Chamfers.AddUnequalSetback(face14, 1, array29, 0.001, 0.002)
4153: stepName = "helpers.CheckFeature"
4154: CheckFeature(doc, chamfer15, volume16, "change", "model.Chamfers.AddUnequalSetback", False)
            Case "P05d"
4156: stepName = "helpers.BasePlane"
4157: plane1 = BasePlane(doc, "XY")
4158: stepName = "doc.ProfileSets.Add"
4159: ps2 = doc.ProfileSets.Add()
4160: stepName = "ps2.Profiles.Add"
4161: profile3 = ps2.Profiles.Add(plane1)
4162: stepName = "profile3.Lines2d.AddBy2Points"
4163: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
4164: stepName = "profile3.Lines2d.AddBy2Points"
4165: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
4166: stepName = "profile3.Lines2d.AddBy2Points"
4167: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
4168: stepName = "profile3.Lines2d.AddBy2Points"
4169: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
4170: stepName = "profile3.Relations2d.AddKeypoint"
4171: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
4172: stepName = "profile3.Relations2d.AddKeypoint"
4173: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
4174: stepName = "profile3.Relations2d.AddKeypoint"
4175: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
4176: stepName = "profile3.Relations2d.AddKeypoint"
4177: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
4178: stepName = "profile3.Relations2d.AddFix"
4179: profile3.Relations2d.AddFix(line4)
4180: stepName = "profile3.Relations2d.AddFix"
4181: profile3.Relations2d.AddFix(line6)
4182: stepName = "profile3.Dimensions.Constraint"
4183: profile3.Dimensions.Constraint = False
4184: stepName = "profile3.Dimensions.AddLength"
4185: dimension8 = profile3.Dimensions.AddLength(line4)
4186: stepName = "profile3.Dimensions.AddLength"
4187: dimension9 = profile3.Dimensions.AddLength(line5)
4188: stepName = "profile3.End"
4189: validation10 = profile3.[End](12)
4190: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
4191: stepName = "profile3.Visible"
4192: profile3.Visible = False
4193: stepName = "helpers.BodyVolume"
4194: volume11 = BodyVolume(doc)
4195: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
4196: array30 = TypedArray("Profile", New Object() {profile3})
4197: model = doc.Models.AddFiniteExtrudedProtrusion(1, array30, PlaneSide(plane1, 2, 2), 0.01)
4198: stepName = "helpers.CheckFeature"
4199: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
4200: stepName = "model.ExtrudedProtrusions.Item"
4201: feature12 = model.ExtrudedProtrusions.Item(1)
4202: stepName = "helpers.EdgeAt"
4203: edge13 = EdgeAt(model, 0.0, 0.015, 0.01, 0)
4204: stepName = "helpers.ChamferFace"
4205: face14 = ChamferFace(model, edge13, True)
4206: stepName = "helpers.BodyVolume"
4207: volume16 = BodyVolume(doc)
4208: stepName = "model.Chamfers.AddUnequalSetback"
4209: array31 = TypedArray("Edge", New Object() {edge13})
4210: chamfer15 = model.Chamfers.AddUnequalSetback(face14, 1, array31, 0.001, 0.002)
4211: stepName = "helpers.CheckFeature"
4212: CheckFeature(doc, chamfer15, volume16, "change", "model.Chamfers.AddUnequalSetback", False)
            Case "P05e"
4214: stepName = "helpers.BasePlane"
4215: plane1 = BasePlane(doc, "XY")
4216: stepName = "doc.ProfileSets.Add"
4217: ps2 = doc.ProfileSets.Add()
4218: stepName = "ps2.Profiles.Add"
4219: profile3 = ps2.Profiles.Add(plane1)
4220: stepName = "profile3.Lines2d.AddBy2Points"
4221: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
4222: stepName = "profile3.Lines2d.AddBy2Points"
4223: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
4224: stepName = "profile3.Lines2d.AddBy2Points"
4225: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
4226: stepName = "profile3.Lines2d.AddBy2Points"
4227: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
4228: stepName = "profile3.Relations2d.AddKeypoint"
4229: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
4230: stepName = "profile3.Relations2d.AddKeypoint"
4231: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
4232: stepName = "profile3.Relations2d.AddKeypoint"
4233: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
4234: stepName = "profile3.Relations2d.AddKeypoint"
4235: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
4236: stepName = "profile3.Relations2d.AddFix"
4237: profile3.Relations2d.AddFix(line4)
4238: stepName = "profile3.Relations2d.AddFix"
4239: profile3.Relations2d.AddFix(line6)
4240: stepName = "profile3.Dimensions.Constraint"
4241: profile3.Dimensions.Constraint = False
4242: stepName = "profile3.Dimensions.AddLength"
4243: dimension8 = profile3.Dimensions.AddLength(line4)
4244: stepName = "profile3.Dimensions.AddLength"
4245: dimension9 = profile3.Dimensions.AddLength(line5)
4246: stepName = "profile3.End"
4247: validation10 = profile3.[End](12)
4248: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
4249: stepName = "profile3.Visible"
4250: profile3.Visible = False
4251: stepName = "helpers.BodyVolume"
4252: volume11 = BodyVolume(doc)
4253: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
4254: array32 = TypedArray("Profile", New Object() {profile3})
4255: model = doc.Models.AddFiniteExtrudedProtrusion(1, array32, PlaneSide(plane1, 2, 2), 0.01)
4256: stepName = "helpers.CheckFeature"
4257: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
4258: stepName = "model.ExtrudedProtrusions.Item"
4259: feature12 = model.ExtrudedProtrusions.Item(1)
4260: stepName = "helpers.EdgeAt"
4261: edge13 = EdgeAt(model, 0.0, 0.015, 0.01, 0)
4262: stepName = "helpers.FaceAt"
4263: face14 = FaceAt(model, 0.0, 0.0, 0.01, 0, 0, 1)
4264: stepName = "helpers.BodyVolume"
4265: volume16 = BodyVolume(doc)
4266: stepName = "model.Chamfers.AddSetbackAngle"
4267: array33 = TypedArray("Edge", New Object() {edge13})
4268: chamfer15 = model.Chamfers.AddSetbackAngle(face14, 1, array33, 0.002, 0.5235987755982988)
4269: stepName = "helpers.CheckFeature"
4270: CheckFeature(doc, chamfer15, volume16, "change", "model.Chamfers.AddSetbackAngle", False)
            Case "P05f"
4272: stepName = "helpers.BasePlane"
4273: plane1 = BasePlane(doc, "XY")
4274: stepName = "doc.ProfileSets.Add"
4275: ps2 = doc.ProfileSets.Add()
4276: stepName = "ps2.Profiles.Add"
4277: profile3 = ps2.Profiles.Add(plane1)
4278: stepName = "profile3.Lines2d.AddBy2Points"
4279: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
4280: stepName = "profile3.Lines2d.AddBy2Points"
4281: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
4282: stepName = "profile3.Lines2d.AddBy2Points"
4283: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
4284: stepName = "profile3.Lines2d.AddBy2Points"
4285: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
4286: stepName = "profile3.Relations2d.AddKeypoint"
4287: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
4288: stepName = "profile3.Relations2d.AddKeypoint"
4289: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
4290: stepName = "profile3.Relations2d.AddKeypoint"
4291: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
4292: stepName = "profile3.Relations2d.AddKeypoint"
4293: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
4294: stepName = "profile3.Relations2d.AddFix"
4295: profile3.Relations2d.AddFix(line4)
4296: stepName = "profile3.Relations2d.AddFix"
4297: profile3.Relations2d.AddFix(line6)
4298: stepName = "profile3.Dimensions.Constraint"
4299: profile3.Dimensions.Constraint = False
4300: stepName = "profile3.Dimensions.AddLength"
4301: dimension8 = profile3.Dimensions.AddLength(line4)
4302: stepName = "profile3.Dimensions.AddLength"
4303: dimension9 = profile3.Dimensions.AddLength(line5)
4304: stepName = "profile3.End"
4305: validation10 = profile3.[End](12)
4306: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
4307: stepName = "profile3.Visible"
4308: profile3.Visible = False
4309: stepName = "helpers.BodyVolume"
4310: volume11 = BodyVolume(doc)
4311: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
4312: array34 = TypedArray("Profile", New Object() {profile3})
4313: model = doc.Models.AddFiniteExtrudedProtrusion(1, array34, PlaneSide(plane1, 2, 2), 0.01)
4314: stepName = "helpers.CheckFeature"
4315: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
4316: stepName = "model.ExtrudedProtrusions.Item"
4317: feature12 = model.ExtrudedProtrusions.Item(1)
4318: stepName = "helpers.EdgeAt"
4319: edge13 = EdgeAt(model, 0.0, 0.015, 0.01, 0)
4320: stepName = "helpers.FaceAt"
4321: face14 = FaceAt(model, 0.0, 0.0, 0.01, 0, 0, 1)
4322: stepName = "helpers.OtherFace"
4323: face15 = OtherFace(model, edge13, face14)
4324: stepName = "helpers.BodyVolume"
4325: volume17 = BodyVolume(doc)
4326: stepName = "model.Chamfers.AddSetbackAngle"
4327: array35 = TypedArray("Edge", New Object() {edge13})
4328: chamfer16 = model.Chamfers.AddSetbackAngle(face15, 1, array35, 0.002, 0.5235987755982988)
4329: stepName = "helpers.CheckFeature"
4330: CheckFeature(doc, chamfer16, volume17, "change", "model.Chamfers.AddSetbackAngle", False)
            Case "P06a"
4332: stepName = "helpers.BasePlane"
4333: plane1 = BasePlane(doc, "XY")
4334: stepName = "doc.ProfileSets.Add"
4335: ps2 = doc.ProfileSets.Add()
4336: stepName = "ps2.Profiles.Add"
4337: profile3 = ps2.Profiles.Add(plane1)
4338: stepName = "profile3.Lines2d.AddBy2Points"
4339: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
4340: stepName = "profile3.Lines2d.AddBy2Points"
4341: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
4342: stepName = "profile3.Lines2d.AddBy2Points"
4343: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
4344: stepName = "profile3.Lines2d.AddBy2Points"
4345: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
4346: stepName = "profile3.Relations2d.AddKeypoint"
4347: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
4348: stepName = "profile3.Relations2d.AddKeypoint"
4349: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
4350: stepName = "profile3.Relations2d.AddKeypoint"
4351: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
4352: stepName = "profile3.Relations2d.AddKeypoint"
4353: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
4354: stepName = "profile3.Relations2d.AddFix"
4355: profile3.Relations2d.AddFix(line4)
4356: stepName = "profile3.Relations2d.AddFix"
4357: profile3.Relations2d.AddFix(line6)
4358: stepName = "profile3.Dimensions.Constraint"
4359: profile3.Dimensions.Constraint = False
4360: stepName = "profile3.Dimensions.AddLength"
4361: dimension8 = profile3.Dimensions.AddLength(line4)
4362: stepName = "profile3.Dimensions.AddLength"
4363: dimension9 = profile3.Dimensions.AddLength(line5)
4364: stepName = "profile3.End"
4365: validation10 = profile3.[End](12)
4366: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
4367: stepName = "profile3.Visible"
4368: profile3.Visible = False
4369: stepName = "helpers.BodyVolume"
4370: volume11 = BodyVolume(doc)
4371: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
4372: array36 = TypedArray("Profile", New Object() {profile3})
4373: model = doc.Models.AddFiniteExtrudedProtrusion(1, array36, PlaneSide(plane1, 2, 2), 0.01)
4374: stepName = "helpers.CheckFeature"
4375: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
4376: stepName = "model.ExtrudedProtrusions.Item"
4377: feature12 = model.ExtrudedProtrusions.Item(1)
4378: stepName = "helpers.FaceAt"
4379: face14 = FaceAt(model, 0.0, 0.0, 0.01, 0, 0, 1)
4380: stepName = "helpers.BodyVolume"
4381: volume15 = BodyVolume(doc)
4382: stepName = "model.Thinwalls.Add"
4383: array37 = TypedArray("Face", New Object() {face14})
4384: thinwall13 = model.Thinwalls.Add(ApiConstant("FeaturePropertyConstants", "igInside"), 0.0015, array37)
4385: stepName = "helpers.CheckFeature"
4386: CheckFeature(doc, thinwall13, volume15, "change", "model.Thinwalls.Add", False)
            Case "P06b"
4388: stepName = "helpers.BasePlane"
4389: plane1 = BasePlane(doc, "XY")
4390: stepName = "doc.ProfileSets.Add"
4391: ps2 = doc.ProfileSets.Add()
4392: stepName = "ps2.Profiles.Add"
4393: profile3 = ps2.Profiles.Add(plane1)
4394: stepName = "profile3.Lines2d.AddBy2Points"
4395: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
4396: stepName = "profile3.Lines2d.AddBy2Points"
4397: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
4398: stepName = "profile3.Lines2d.AddBy2Points"
4399: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
4400: stepName = "profile3.Lines2d.AddBy2Points"
4401: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
4402: stepName = "profile3.Relations2d.AddKeypoint"
4403: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
4404: stepName = "profile3.Relations2d.AddKeypoint"
4405: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
4406: stepName = "profile3.Relations2d.AddKeypoint"
4407: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
4408: stepName = "profile3.Relations2d.AddKeypoint"
4409: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
4410: stepName = "profile3.Relations2d.AddFix"
4411: profile3.Relations2d.AddFix(line4)
4412: stepName = "profile3.Relations2d.AddFix"
4413: profile3.Relations2d.AddFix(line6)
4414: stepName = "profile3.Dimensions.Constraint"
4415: profile3.Dimensions.Constraint = False
4416: stepName = "profile3.Dimensions.AddLength"
4417: dimension8 = profile3.Dimensions.AddLength(line4)
4418: stepName = "profile3.Dimensions.AddLength"
4419: dimension9 = profile3.Dimensions.AddLength(line5)
4420: stepName = "profile3.End"
4421: validation10 = profile3.[End](12)
4422: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
4423: stepName = "profile3.Visible"
4424: profile3.Visible = False
4425: stepName = "helpers.BodyVolume"
4426: volume11 = BodyVolume(doc)
4427: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
4428: array38 = TypedArray("Profile", New Object() {profile3})
4429: model = doc.Models.AddFiniteExtrudedProtrusion(1, array38, PlaneSide(plane1, 2, 2), 0.01)
4430: stepName = "helpers.CheckFeature"
4431: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
4432: stepName = "model.ExtrudedProtrusions.Item"
4433: feature12 = model.ExtrudedProtrusions.Item(1)
4434: stepName = "helpers.FaceAt"
4435: face14 = FaceAt(model, 0.0, 0.0, 0.01, 0, 0, 1)
4436: stepName = "helpers.BodyVolume"
4437: volume15 = BodyVolume(doc)
4438: stepName = "model.Thinwalls.Add"
4439: array39 = TypedArray("Face", New Object() {face14})
4440: thinwall13 = model.Thinwalls.Add(ApiConstant("FeaturePropertyConstants", "igInside"), 0.002, array39)
4441: stepName = "helpers.CheckFeature"
4442: CheckFeature(doc, thinwall13, volume15, "change", "model.Thinwalls.Add", False)
            Case "P07a"
4444: stepName = "helpers.BasePlane"
4445: plane1 = BasePlane(doc, "XY")
4446: stepName = "doc.ProfileSets.Add"
4447: ps2 = doc.ProfileSets.Add()
4448: stepName = "ps2.Profiles.Add"
4449: profile3 = ps2.Profiles.Add(plane1)
4450: stepName = "profile3.Lines2d.AddBy2Points"
4451: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.06, 0.0, 0.0, 0), Coordinate(profile3, 0.06, 0.0, 0.0, 1))
4452: stepName = "profile3.Lines2d.AddBy2Points"
4453: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.06, 0.0, 0.0, 0), Coordinate(profile3, 0.06, 0.0, 0.0, 1), Coordinate(profile3, 0.06, 0.04, 0.0, 0), Coordinate(profile3, 0.06, 0.04, 0.0, 1))
4454: stepName = "profile3.Lines2d.AddBy2Points"
4455: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.06, 0.04, 0.0, 0), Coordinate(profile3, 0.06, 0.04, 0.0, 1), Coordinate(profile3, 0.0, 0.04, 0.0, 0), Coordinate(profile3, 0.0, 0.04, 0.0, 1))
4456: stepName = "profile3.Lines2d.AddBy2Points"
4457: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.04, 0.0, 0), Coordinate(profile3, 0.0, 0.04, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
4458: stepName = "profile3.Relations2d.AddKeypoint"
4459: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
4460: stepName = "profile3.Relations2d.AddKeypoint"
4461: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
4462: stepName = "profile3.Relations2d.AddKeypoint"
4463: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
4464: stepName = "profile3.Relations2d.AddKeypoint"
4465: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
4466: stepName = "profile3.Relations2d.AddFix"
4467: profile3.Relations2d.AddFix(line4)
4468: stepName = "profile3.Relations2d.AddFix"
4469: profile3.Relations2d.AddFix(line6)
4470: stepName = "profile3.Dimensions.Constraint"
4471: profile3.Dimensions.Constraint = False
4472: stepName = "profile3.Dimensions.AddLength"
4473: dimension8 = profile3.Dimensions.AddLength(line4)
4474: stepName = "profile3.Dimensions.AddLength"
4475: dimension9 = profile3.Dimensions.AddLength(line5)
4476: stepName = "profile3.End"
4477: validation10 = profile3.[End](12)
4478: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
4479: stepName = "profile3.Visible"
4480: profile3.Visible = False
4481: stepName = "helpers.BodyVolume"
4482: volume11 = BodyVolume(doc)
4483: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
4484: array40 = TypedArray("Profile", New Object() {profile3})
4485: model = doc.Models.AddFiniteExtrudedProtrusion(1, array40, PlaneSide(plane1, 2, 2), 0.005)
4486: stepName = "helpers.CheckFeature"
4487: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
4488: stepName = "model.ExtrudedProtrusions.Item"
4489: feature12 = model.ExtrudedProtrusions.Item(1)
4490: stepName = "helpers.FaceAt"
4491: face13 = FaceAt(model, 0.005, 0.005, 0.005, 0, 0, 1)
4492: stepName = "doc.RefPlanes.AddParallelByDistance"
4493: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
4494: stepName = "doc.ProfileSets.Add"
4495: ps15 = doc.ProfileSets.Add()
4496: stepName = "ps15.Profiles.Add"
4497: profile16 = ps15.Profiles.Add(plane14)
4498: stepName = "profile16.Holes2d.Add"
4499: point17 = profile16.Holes2d.Add(Coordinate(profile16, 0.005, 0.005, 0.005, 0), Coordinate(profile16, 0.005, 0.005, 0.005, 1))
4500: stepName = "profile16.End"
4501: validation18 = profile16.[End](1)
4502: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
4503: stepName = "profile16.Visible"
4504: profile16.Visible = False
4505: stepName = "doc.HoleDataCollection.Add"
4506: holedata19 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.004, 0.0, 0.0, 0.0, 0.0, 0)
4507: stepName = "helpers.BodyVolume"
4508: volume21 = BodyVolume(doc)
4509: stepName = "model.Holes.AddThroughAll"
4510: hole20 = model.Holes.AddThroughAll(profile16, 1, holedata19)
4511: stepName = "helpers.CheckFeature"
4512: CheckFeature(doc, hole20, volume21, "change", "model.Holes.AddThroughAll", False)
4513: stepName = "helpers.BasePlane"
4514: plane22 = BasePlane(doc, "XY")
4515: stepName = "helpers.BodyVolume"
4516: volume24 = BodyVolume(doc)
4517: stepName = "model.Patterns.AddByRectangular"
4518: array41 = TypedArray("Hole", New Object() {hole20})
4519: pattern23 = model.Patterns.AddByRectangular(1, array41, plane22, 3, 2, 0.01, 0.01, 0, ApiConstant("PatternOffsetTypeConstants", "sePatternFixedOffset"), 0)
4520: stepName = "helpers.CheckFeature"
4521: CheckFeature(doc, pattern23, volume24, "change", "model.Patterns.AddByRectangular", False)
            Case "P07b"
4523: stepName = "helpers.BasePlane"
4524: plane1 = BasePlane(doc, "XY")
4525: stepName = "doc.ProfileSets.Add"
4526: ps2 = doc.ProfileSets.Add()
4527: stepName = "ps2.Profiles.Add"
4528: profile3 = ps2.Profiles.Add(plane1)
4529: stepName = "profile3.Lines2d.AddBy2Points"
4530: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.06, 0.0, 0.0, 0), Coordinate(profile3, 0.06, 0.0, 0.0, 1))
4531: stepName = "profile3.Lines2d.AddBy2Points"
4532: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.06, 0.0, 0.0, 0), Coordinate(profile3, 0.06, 0.0, 0.0, 1), Coordinate(profile3, 0.06, 0.04, 0.0, 0), Coordinate(profile3, 0.06, 0.04, 0.0, 1))
4533: stepName = "profile3.Lines2d.AddBy2Points"
4534: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.06, 0.04, 0.0, 0), Coordinate(profile3, 0.06, 0.04, 0.0, 1), Coordinate(profile3, 0.0, 0.04, 0.0, 0), Coordinate(profile3, 0.0, 0.04, 0.0, 1))
4535: stepName = "profile3.Lines2d.AddBy2Points"
4536: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.04, 0.0, 0), Coordinate(profile3, 0.0, 0.04, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
4537: stepName = "profile3.Relations2d.AddKeypoint"
4538: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
4539: stepName = "profile3.Relations2d.AddKeypoint"
4540: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
4541: stepName = "profile3.Relations2d.AddKeypoint"
4542: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
4543: stepName = "profile3.Relations2d.AddKeypoint"
4544: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
4545: stepName = "profile3.Relations2d.AddFix"
4546: profile3.Relations2d.AddFix(line4)
4547: stepName = "profile3.Relations2d.AddFix"
4548: profile3.Relations2d.AddFix(line6)
4549: stepName = "profile3.Dimensions.Constraint"
4550: profile3.Dimensions.Constraint = False
4551: stepName = "profile3.Dimensions.AddLength"
4552: dimension8 = profile3.Dimensions.AddLength(line4)
4553: stepName = "profile3.Dimensions.AddLength"
4554: dimension9 = profile3.Dimensions.AddLength(line5)
4555: stepName = "profile3.End"
4556: validation10 = profile3.[End](12)
4557: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
4558: stepName = "profile3.Visible"
4559: profile3.Visible = False
4560: stepName = "helpers.BodyVolume"
4561: volume11 = BodyVolume(doc)
4562: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
4563: array42 = TypedArray("Profile", New Object() {profile3})
4564: model = doc.Models.AddFiniteExtrudedProtrusion(1, array42, PlaneSide(plane1, 2, 2), 0.005)
4565: stepName = "helpers.CheckFeature"
4566: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
4567: stepName = "model.ExtrudedProtrusions.Item"
4568: feature12 = model.ExtrudedProtrusions.Item(1)
4569: stepName = "helpers.FaceAt"
4570: face13 = FaceAt(model, 0.005, 0.005, 0.005, 0, 0, 1)
4571: stepName = "doc.RefPlanes.AddParallelByDistance"
4572: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
4573: stepName = "doc.ProfileSets.Add"
4574: ps15 = doc.ProfileSets.Add()
4575: stepName = "ps15.Profiles.Add"
4576: profile16 = ps15.Profiles.Add(plane14)
4577: stepName = "profile16.Holes2d.Add"
4578: point17 = profile16.Holes2d.Add(Coordinate(profile16, 0.005, 0.005, 0.005, 0), Coordinate(profile16, 0.005, 0.005, 0.005, 1))
4579: stepName = "profile16.End"
4580: validation18 = profile16.[End](1)
4581: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
4582: stepName = "profile16.Visible"
4583: profile16.Visible = False
4584: stepName = "doc.HoleDataCollection.Add"
4585: holedata19 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.004, 0.0, 0.0, 0.0, 0.0, 0)
4586: stepName = "helpers.BodyVolume"
4587: volume21 = BodyVolume(doc)
4588: stepName = "model.Holes.AddThroughAll"
4589: hole20 = model.Holes.AddThroughAll(profile16, 1, holedata19)
4590: stepName = "helpers.CheckFeature"
4591: CheckFeature(doc, hole20, volume21, "change", "model.Holes.AddThroughAll", False)
4592: stepName = "helpers.BasePlane"
4593: plane22 = BasePlane(doc, "XY")
4594: stepName = "helpers.BodyVolume"
4595: volume24 = BodyVolume(doc)
4596: stepName = "model.Patterns.AddByRectangular"
4597: array43 = TypedArray("Hole", New Object() {hole20})
4598: pattern23 = model.Patterns.AddByRectangular(1, array43, plane22, 4, 2, 0.01, 0.01, 0, ApiConstant("PatternOffsetTypeConstants", "sePatternFixedOffset"), 0)
4599: stepName = "helpers.CheckFeature"
4600: CheckFeature(doc, pattern23, volume24, "change", "model.Patterns.AddByRectangular", False)
            Case "P08a"
4602: stepName = "helpers.BasePlane"
4603: plane1 = BasePlane(doc, "XY")
4604: stepName = "doc.ProfileSets.Add"
4605: ps2 = doc.ProfileSets.Add()
4606: stepName = "ps2.Profiles.Add"
4607: profile3 = ps2.Profiles.Add(plane1)
4608: stepName = "profile3.Circles2d.AddByCenterRadius"
4609: circle4 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), 0.03)
4610: stepName = "profile3.Relations2d.AddFix"
4611: profile3.Relations2d.AddFix(circle4)
4612: stepName = "profile3.Dimensions.Constraint"
4613: profile3.Dimensions.Constraint = False
4614: stepName = "profile3.Dimensions.AddCircularDiameter"
4615: dimension5 = profile3.Dimensions.AddCircularDiameter(circle4)
4616: stepName = "profile3.End"
4617: validation6 = profile3.[End](12)
4618: If CInt(validation6) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation6))
4619: stepName = "profile3.Visible"
4620: profile3.Visible = False
4621: stepName = "helpers.BodyVolume"
4622: volume7 = BodyVolume(doc)
4623: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
4624: array44 = TypedArray("Profile", New Object() {profile3})
4625: model = doc.Models.AddFiniteExtrudedProtrusion(1, array44, PlaneSide(plane1, 2, 2), 0.005)
4626: stepName = "helpers.CheckFeature"
4627: CheckFeature(doc, model, volume7, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
4628: stepName = "model.ExtrudedProtrusions.Item"
4629: feature8 = model.ExtrudedProtrusions.Item(1)
4630: stepName = "helpers.FaceAt"
4631: face9 = FaceAt(model, 0.02, 0.0, 0.005, 0, 0, 1)
4632: stepName = "doc.RefPlanes.AddParallelByDistance"
4633: plane10 = doc.RefPlanes.AddParallelByDistance(face9, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
4634: stepName = "doc.ProfileSets.Add"
4635: ps11 = doc.ProfileSets.Add()
4636: stepName = "ps11.Profiles.Add"
4637: profile12 = ps11.Profiles.Add(plane10)
4638: stepName = "profile12.Holes2d.Add"
4639: point13 = profile12.Holes2d.Add(Coordinate(profile12, 0.02, 0.0, 0.005, 0), Coordinate(profile12, 0.02, 0.0, 0.005, 1))
4640: stepName = "profile12.End"
4641: validation14 = profile12.[End](1)
4642: If CInt(validation14) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation14))
4643: stepName = "profile12.Visible"
4644: profile12.Visible = False
4645: stepName = "doc.HoleDataCollection.Add"
4646: holedata15 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.006, 0.0, 0.0, 0.0, 0.0, 0)
4647: stepName = "helpers.BodyVolume"
4648: volume17 = BodyVolume(doc)
4649: stepName = "model.Holes.AddThroughAll"
4650: hole16 = model.Holes.AddThroughAll(profile12, 1, holedata15)
4651: stepName = "helpers.CheckFeature"
4652: CheckFeature(doc, hole16, volume17, "change", "model.Holes.AddThroughAll", False)
4653: stepName = "helpers.BasePlane"
4654: plane18 = BasePlane(doc, "XY")
4655: stepName = "helpers.BodyVolume"
4656: volume20 = BodyVolume(doc)
4657: stepName = "model.Patterns.AddByCircular"
4658: array45 = TypedArray("Hole", New Object() {hole16})
4659: array46 = TypedArray("Double", New Object() {0, 0, 0})
4660: pattern19 = model.Patterns.AddByCircular(1, array45, plane18, 6, 1.0471975511965976, array46, ApiConstant("PatternOffsetTypeConstants", "sePatternFixedOffset"), ApiConstant("PatternCurveAnchorSideConstants", "sePatternCurveLeftSide"), False)
4661: stepName = "helpers.CheckFeature"
4662: CheckFeature(doc, pattern19, volume20, "change", "model.Patterns.AddByCircular", False)
            Case "P08b"
4664: stepName = "helpers.BasePlane"
4665: plane1 = BasePlane(doc, "XY")
4666: stepName = "doc.ProfileSets.Add"
4667: ps2 = doc.ProfileSets.Add()
4668: stepName = "ps2.Profiles.Add"
4669: profile3 = ps2.Profiles.Add(plane1)
4670: stepName = "profile3.Circles2d.AddByCenterRadius"
4671: circle4 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), 0.03)
4672: stepName = "profile3.Relations2d.AddFix"
4673: profile3.Relations2d.AddFix(circle4)
4674: stepName = "profile3.Dimensions.Constraint"
4675: profile3.Dimensions.Constraint = False
4676: stepName = "profile3.Dimensions.AddCircularDiameter"
4677: dimension5 = profile3.Dimensions.AddCircularDiameter(circle4)
4678: stepName = "profile3.End"
4679: validation6 = profile3.[End](12)
4680: If CInt(validation6) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation6))
4681: stepName = "profile3.Visible"
4682: profile3.Visible = False
4683: stepName = "helpers.BodyVolume"
4684: volume7 = BodyVolume(doc)
4685: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
4686: array47 = TypedArray("Profile", New Object() {profile3})
4687: model = doc.Models.AddFiniteExtrudedProtrusion(1, array47, PlaneSide(plane1, 2, 2), 0.005)
4688: stepName = "helpers.CheckFeature"
4689: CheckFeature(doc, model, volume7, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
4690: stepName = "model.ExtrudedProtrusions.Item"
4691: feature8 = model.ExtrudedProtrusions.Item(1)
4692: stepName = "helpers.FaceAt"
4693: face9 = FaceAt(model, 0.02, 0.0, 0.005, 0, 0, 1)
4694: stepName = "doc.RefPlanes.AddParallelByDistance"
4695: plane10 = doc.RefPlanes.AddParallelByDistance(face9, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
4696: stepName = "doc.ProfileSets.Add"
4697: ps11 = doc.ProfileSets.Add()
4698: stepName = "ps11.Profiles.Add"
4699: profile12 = ps11.Profiles.Add(plane10)
4700: stepName = "profile12.Holes2d.Add"
4701: point13 = profile12.Holes2d.Add(Coordinate(profile12, 0.02, 0.0, 0.005, 0), Coordinate(profile12, 0.02, 0.0, 0.005, 1))
4702: stepName = "profile12.End"
4703: validation14 = profile12.[End](1)
4704: If CInt(validation14) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation14))
4705: stepName = "profile12.Visible"
4706: profile12.Visible = False
4707: stepName = "doc.HoleDataCollection.Add"
4708: holedata15 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.006, 0.0, 0.0, 0.0, 0.0, 0)
4709: stepName = "helpers.BodyVolume"
4710: volume17 = BodyVolume(doc)
4711: stepName = "model.Holes.AddThroughAll"
4712: hole16 = model.Holes.AddThroughAll(profile12, 1, holedata15)
4713: stepName = "helpers.CheckFeature"
4714: CheckFeature(doc, hole16, volume17, "change", "model.Holes.AddThroughAll", False)
4715: stepName = "helpers.BasePlane"
4716: plane18 = BasePlane(doc, "XY")
4717: stepName = "helpers.BodyVolume"
4718: volume20 = BodyVolume(doc)
4719: stepName = "model.Patterns.AddByCircular"
4720: array48 = TypedArray("Hole", New Object() {hole16})
4721: array49 = TypedArray("Double", New Object() {0, 0, 0})
4722: pattern19 = model.Patterns.AddByCircular(1, array48, plane18, 8, 0.7853981633974483, array49, ApiConstant("PatternOffsetTypeConstants", "sePatternFixedOffset"), ApiConstant("PatternCurveAnchorSideConstants", "sePatternCurveLeftSide"), False)
4723: stepName = "helpers.CheckFeature"
4724: CheckFeature(doc, pattern19, volume20, "change", "model.Patterns.AddByCircular", False)
            Case "P09a"
4726: stepName = "helpers.BasePlane"
4727: plane1 = BasePlane(doc, "XY")
4728: stepName = "doc.ProfileSets.Add"
4729: ps2 = doc.ProfileSets.Add()
4730: stepName = "ps2.Profiles.Add"
4731: profile3 = ps2.Profiles.Add(plane1)
4732: stepName = "profile3.Lines2d.AddBy2Points"
4733: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
4734: stepName = "profile3.Lines2d.AddBy2Points"
4735: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
4736: stepName = "profile3.Lines2d.AddBy2Points"
4737: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
4738: stepName = "profile3.Lines2d.AddBy2Points"
4739: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
4740: stepName = "profile3.Relations2d.AddKeypoint"
4741: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
4742: stepName = "profile3.Relations2d.AddKeypoint"
4743: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
4744: stepName = "profile3.Relations2d.AddKeypoint"
4745: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
4746: stepName = "profile3.Relations2d.AddKeypoint"
4747: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
4748: stepName = "profile3.Relations2d.AddFix"
4749: profile3.Relations2d.AddFix(line4)
4750: stepName = "profile3.Relations2d.AddFix"
4751: profile3.Relations2d.AddFix(line6)
4752: stepName = "profile3.Dimensions.Constraint"
4753: profile3.Dimensions.Constraint = False
4754: stepName = "profile3.Dimensions.AddLength"
4755: dimension8 = profile3.Dimensions.AddLength(line4)
4756: stepName = "profile3.Dimensions.AddLength"
4757: dimension9 = profile3.Dimensions.AddLength(line5)
4758: stepName = "profile3.End"
4759: validation10 = profile3.[End](12)
4760: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
4761: stepName = "profile3.Visible"
4762: profile3.Visible = False
4763: stepName = "helpers.BodyVolume"
4764: volume11 = BodyVolume(doc)
4765: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
4766: array50 = TypedArray("Profile", New Object() {profile3})
4767: model = doc.Models.AddFiniteExtrudedProtrusion(1, array50, PlaneSide(plane1, 2, 2), 0.01)
4768: stepName = "helpers.CheckFeature"
4769: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
4770: stepName = "model.ExtrudedProtrusions.Item"
4771: feature12 = model.ExtrudedProtrusions.Item(1)
4772: stepName = "helpers.FaceAt"
4773: face13 = FaceAt(model, 0.0, 0.015, 0.005, 0, 1, 0)
4774: stepName = "doc.RefPlanes.AddParallelByDistance"
4775: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
4776: stepName = "doc.ProfileSets.Add"
4777: ps15 = doc.ProfileSets.Add()
4778: stepName = "ps15.Profiles.Add"
4779: profile16 = ps15.Profiles.Add(plane14)
4780: stepName = "profile16.Lines2d.AddBy2Points"
4781: line17 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, -0.0025, 0.015, 0.0025, 0), Coordinate(profile16, -0.0025, 0.015, 0.0025, 1), Coordinate(profile16, 0.0025, 0.015, 0.0025, 0), Coordinate(profile16, 0.0025, 0.015, 0.0025, 1))
4782: stepName = "profile16.Lines2d.AddBy2Points"
4783: line18 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, 0.0025, 0.015, 0.0025, 0), Coordinate(profile16, 0.0025, 0.015, 0.0025, 1), Coordinate(profile16, 0.0025, 0.015, 0.0075, 0), Coordinate(profile16, 0.0025, 0.015, 0.0075, 1))
4784: stepName = "profile16.Lines2d.AddBy2Points"
4785: line19 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, 0.0025, 0.015, 0.0075, 0), Coordinate(profile16, 0.0025, 0.015, 0.0075, 1), Coordinate(profile16, -0.0025, 0.015, 0.0075, 0), Coordinate(profile16, -0.0025, 0.015, 0.0075, 1))
4786: stepName = "profile16.Lines2d.AddBy2Points"
4787: line20 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, -0.0025, 0.015, 0.0075, 0), Coordinate(profile16, -0.0025, 0.015, 0.0075, 1), Coordinate(profile16, -0.0025, 0.015, 0.0025, 0), Coordinate(profile16, -0.0025, 0.015, 0.0025, 1))
4788: stepName = "profile16.Relations2d.AddKeypoint"
4789: profile16.Relations2d.AddKeypoint(line17, 1, line18, 0)
4790: stepName = "profile16.Relations2d.AddKeypoint"
4791: profile16.Relations2d.AddKeypoint(line18, 1, line19, 0)
4792: stepName = "profile16.Relations2d.AddKeypoint"
4793: profile16.Relations2d.AddKeypoint(line19, 1, line20, 0)
4794: stepName = "profile16.Relations2d.AddKeypoint"
4795: profile16.Relations2d.AddKeypoint(line20, 1, line17, 0)
4796: stepName = "profile16.Relations2d.AddFix"
4797: profile16.Relations2d.AddFix(line17)
4798: stepName = "profile16.Relations2d.AddFix"
4799: profile16.Relations2d.AddFix(line19)
4800: stepName = "profile16.Dimensions.Constraint"
4801: profile16.Dimensions.Constraint = False
4802: stepName = "profile16.Dimensions.AddLength"
4803: dimension21 = profile16.Dimensions.AddLength(line17)
4804: stepName = "profile16.Dimensions.AddLength"
4805: dimension22 = profile16.Dimensions.AddLength(line18)
4806: stepName = "profile16.End"
4807: validation23 = profile16.[End](1)
4808: If CInt(validation23) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation23))
4809: stepName = "profile16.Visible"
4810: profile16.Visible = False
4811: stepName = "helpers.BodyVolume"
4812: volume25 = BodyVolume(doc)
4813: stepName = "model.ExtrudedProtrusions.AddFinite"
4814: feature24 = model.ExtrudedProtrusions.AddFinite(profile16, 1, PlaneSide(plane14, 1, 2), 0.005)
4815: stepName = "helpers.CheckFeature"
4816: CheckFeature(doc, feature24, volume25, "add", "model.ExtrudedProtrusions.AddFinite", False)
4817: stepName = "helpers.BasePlane"
4818: plane26 = BasePlane(doc, "XZ")
4819: stepName = "helpers.BodyVolume"
4820: volume28 = BodyVolume(doc)
4821: stepName = "model.MirrorCopies.Add"
4822: array51 = TypedArray("ExtrudedProtrusion", New Object() {feature24})
4823: mirror27 = model.MirrorCopies.Add(plane26, 1, array51)
4824: stepName = "helpers.CheckFeature"
4825: CheckFeature(doc, mirror27, volume28, "add", "model.MirrorCopies.Add", False)
            Case "P09b"
4827: stepName = "helpers.BasePlane"
4828: plane1 = BasePlane(doc, "XY")
4829: stepName = "doc.ProfileSets.Add"
4830: ps2 = doc.ProfileSets.Add()
4831: stepName = "ps2.Profiles.Add"
4832: profile3 = ps2.Profiles.Add(plane1)
4833: stepName = "profile3.Lines2d.AddBy2Points"
4834: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
4835: stepName = "profile3.Lines2d.AddBy2Points"
4836: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
4837: stepName = "profile3.Lines2d.AddBy2Points"
4838: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
4839: stepName = "profile3.Lines2d.AddBy2Points"
4840: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
4841: stepName = "profile3.Relations2d.AddKeypoint"
4842: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
4843: stepName = "profile3.Relations2d.AddKeypoint"
4844: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
4845: stepName = "profile3.Relations2d.AddKeypoint"
4846: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
4847: stepName = "profile3.Relations2d.AddKeypoint"
4848: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
4849: stepName = "profile3.Relations2d.AddFix"
4850: profile3.Relations2d.AddFix(line4)
4851: stepName = "profile3.Relations2d.AddFix"
4852: profile3.Relations2d.AddFix(line6)
4853: stepName = "profile3.Dimensions.Constraint"
4854: profile3.Dimensions.Constraint = False
4855: stepName = "profile3.Dimensions.AddLength"
4856: dimension8 = profile3.Dimensions.AddLength(line4)
4857: stepName = "profile3.Dimensions.AddLength"
4858: dimension9 = profile3.Dimensions.AddLength(line5)
4859: stepName = "profile3.End"
4860: validation10 = profile3.[End](12)
4861: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
4862: stepName = "profile3.Visible"
4863: profile3.Visible = False
4864: stepName = "helpers.BodyVolume"
4865: volume11 = BodyVolume(doc)
4866: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
4867: array52 = TypedArray("Profile", New Object() {profile3})
4868: model = doc.Models.AddFiniteExtrudedProtrusion(1, array52, PlaneSide(plane1, 2, 2), 0.01)
4869: stepName = "helpers.CheckFeature"
4870: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
4871: stepName = "model.ExtrudedProtrusions.Item"
4872: feature12 = model.ExtrudedProtrusions.Item(1)
4873: stepName = "helpers.FaceAt"
4874: face13 = FaceAt(model, 0.0, 0.015, 0.005, 0, 1, 0)
4875: stepName = "doc.RefPlanes.AddParallelByDistance"
4876: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
4877: stepName = "doc.ProfileSets.Add"
4878: ps15 = doc.ProfileSets.Add()
4879: stepName = "ps15.Profiles.Add"
4880: profile16 = ps15.Profiles.Add(plane14)
4881: stepName = "profile16.Lines2d.AddBy2Points"
4882: line17 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, -0.003, 0.015, 0.0025, 0), Coordinate(profile16, -0.003, 0.015, 0.0025, 1), Coordinate(profile16, 0.003, 0.015, 0.0025, 0), Coordinate(profile16, 0.003, 0.015, 0.0025, 1))
4883: stepName = "profile16.Lines2d.AddBy2Points"
4884: line18 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, 0.003, 0.015, 0.0025, 0), Coordinate(profile16, 0.003, 0.015, 0.0025, 1), Coordinate(profile16, 0.003, 0.015, 0.0075, 0), Coordinate(profile16, 0.003, 0.015, 0.0075, 1))
4885: stepName = "profile16.Lines2d.AddBy2Points"
4886: line19 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, 0.003, 0.015, 0.0075, 0), Coordinate(profile16, 0.003, 0.015, 0.0075, 1), Coordinate(profile16, -0.003, 0.015, 0.0075, 0), Coordinate(profile16, -0.003, 0.015, 0.0075, 1))
4887: stepName = "profile16.Lines2d.AddBy2Points"
4888: line20 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, -0.003, 0.015, 0.0075, 0), Coordinate(profile16, -0.003, 0.015, 0.0075, 1), Coordinate(profile16, -0.003, 0.015, 0.0025, 0), Coordinate(profile16, -0.003, 0.015, 0.0025, 1))
4889: stepName = "profile16.Relations2d.AddKeypoint"
4890: profile16.Relations2d.AddKeypoint(line17, 1, line18, 0)
4891: stepName = "profile16.Relations2d.AddKeypoint"
4892: profile16.Relations2d.AddKeypoint(line18, 1, line19, 0)
4893: stepName = "profile16.Relations2d.AddKeypoint"
4894: profile16.Relations2d.AddKeypoint(line19, 1, line20, 0)
4895: stepName = "profile16.Relations2d.AddKeypoint"
4896: profile16.Relations2d.AddKeypoint(line20, 1, line17, 0)
4897: stepName = "profile16.Relations2d.AddFix"
4898: profile16.Relations2d.AddFix(line17)
4899: stepName = "profile16.Relations2d.AddFix"
4900: profile16.Relations2d.AddFix(line19)
4901: stepName = "profile16.Dimensions.Constraint"
4902: profile16.Dimensions.Constraint = False
4903: stepName = "profile16.Dimensions.AddLength"
4904: dimension21 = profile16.Dimensions.AddLength(line17)
4905: stepName = "profile16.Dimensions.AddLength"
4906: dimension22 = profile16.Dimensions.AddLength(line18)
4907: stepName = "profile16.End"
4908: validation23 = profile16.[End](1)
4909: If CInt(validation23) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation23))
4910: stepName = "profile16.Visible"
4911: profile16.Visible = False
4912: stepName = "helpers.BodyVolume"
4913: volume25 = BodyVolume(doc)
4914: stepName = "model.ExtrudedProtrusions.AddFinite"
4915: feature24 = model.ExtrudedProtrusions.AddFinite(profile16, 1, PlaneSide(plane14, 1, 2), 0.005)
4916: stepName = "helpers.CheckFeature"
4917: CheckFeature(doc, feature24, volume25, "add", "model.ExtrudedProtrusions.AddFinite", False)
4918: stepName = "helpers.BasePlane"
4919: plane26 = BasePlane(doc, "XZ")
4920: stepName = "helpers.BodyVolume"
4921: volume28 = BodyVolume(doc)
4922: stepName = "model.MirrorCopies.Add"
4923: array53 = TypedArray("ExtrudedProtrusion", New Object() {feature24})
4924: mirror27 = model.MirrorCopies.Add(plane26, 1, array53)
4925: stepName = "helpers.CheckFeature"
4926: CheckFeature(doc, mirror27, volume28, "add", "model.MirrorCopies.Add", False)
            Case "P10a"
4928: stepName = "helpers.BasePlane"
4929: plane1 = BasePlane(doc, "XY")
4930: stepName = "doc.ProfileSets.Add"
4931: ps2 = doc.ProfileSets.Add()
4932: stepName = "ps2.Profiles.Add"
4933: profile3 = ps2.Profiles.Add(plane1)
4934: stepName = "profile3.Lines2d.AddBy2Points"
4935: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1))
4936: stepName = "profile3.Dimensions.Constraint"
4937: profile3.Dimensions.Constraint = False
4938: stepName = "profile3.Dimensions.AddLength"
4939: dimension5 = profile3.Dimensions.AddLength(line4)
4940: stepName = "profile3.Arcs2d.AddByCenterStartEnd"
4941: arc6 = profile3.Arcs2d.AddByCenterStartEnd(Coordinate(profile3, 0.03, 0.01, 0.0, 0), Coordinate(profile3, 0.03, 0.01, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1), Coordinate(profile3, 0.04, 0.01, 0.0, 0), Coordinate(profile3, 0.04, 0.01, 0.0, 1))
4942: stepName = "profile3.Dimensions.Constraint"
4943: profile3.Dimensions.Constraint = False
4944: stepName = "profile3.Dimensions.AddCircularDiameter"
4945: dimension7 = profile3.Dimensions.AddCircularDiameter(arc6)
4946: stepName = "profile3.Lines2d.AddBy2Points"
4947: line8 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.04, 0.01, 0.0, 0), Coordinate(profile3, 0.04, 0.01, 0.0, 1), Coordinate(profile3, 0.04, 0.03, 0.0, 0), Coordinate(profile3, 0.04, 0.03, 0.0, 1))
4948: stepName = "profile3.Dimensions.Constraint"
4949: profile3.Dimensions.Constraint = False
4950: stepName = "profile3.Dimensions.AddLength"
4951: dimension9 = profile3.Dimensions.AddLength(line8)
4952: stepName = "profile3.Relations2d.AddKeypoint"
4953: profile3.Relations2d.AddKeypoint(line4, 1, arc6, 1)
4954: stepName = "profile3.Relations2d.AddKeypoint"
4955: profile3.Relations2d.AddKeypoint(arc6, 2, line8, 0)
4956: stepName = "profile3.Relations2d.AddFix"
4957: profile3.Relations2d.AddFix(line4)
4958: stepName = "profile3.End"
4959: validation10 = profile3.[End](12)
4960: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
4961: stepName = "profile3.Visible"
4962: profile3.Visible = False
4963: stepName = "helpers.BasePlane"
4964: plane11 = BasePlane(doc, "YZ")
4965: stepName = "doc.ProfileSets.Add"
4966: ps12 = doc.ProfileSets.Add()
4967: stepName = "ps12.Profiles.Add"
4968: profile13 = ps12.Profiles.Add(plane11)
4969: stepName = "profile13.Circles2d.AddByCenterRadius"
4970: circle14 = profile13.Circles2d.AddByCenterRadius(Coordinate(profile13, 0.0, 0.0, 0.0, 0), Coordinate(profile13, 0.0, 0.0, 0.0, 1), 0.002)
4971: stepName = "profile13.Relations2d.AddFix"
4972: profile13.Relations2d.AddFix(circle14)
4973: stepName = "profile13.Dimensions.Constraint"
4974: profile13.Dimensions.Constraint = False
4975: stepName = "profile13.Dimensions.AddCircularDiameter"
4976: dimension15 = profile13.Dimensions.AddCircularDiameter(circle14)
4977: stepName = "profile13.End"
4978: validation16 = profile13.[End](1)
4979: If CInt(validation16) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation16))
4980: stepName = "profile13.Visible"
4981: profile13.Visible = False
4982: stepName = "helpers.BodyVolume"
4983: volume17 = BodyVolume(doc)
4984: stepName = "doc.Models.AddSweptProtrusion"
4985: array54 = TypedArray("Profile", New Object() {profile3})
4986: array55 = TypedArray("Int32", New Object() {ApiConstant("FeaturePropertyConstants", "igProfileBasedCrossSection")})
4987: array56 = TypedArray("Profile", New Object() {profile13})
4988: array57 = TypedArray("Int32", New Object() {ApiConstant("FeaturePropertyConstants", "igProfileBasedCrossSection")})
4989: array58 = TypedArray("Object", New Object() {TypedArray("Double", New Object() {0, 0})})
4990: model = TrySectionShapes(doc.Models, "AddSweptProtrusion", New Object() {1, array54, array55, 1, array56, array57, array58, Nothing, ApiConstant("FeaturePropertyConstants", "igLeft"), ApiConstant("FeaturePropertyConstants", "igNone"), 0, Nothing, ApiConstant("FeaturePropertyConstants", "igNone"), 0, Nothing})
4991: stepName = "helpers.CheckFeature"
4992: CheckFeature(doc, model, volume17, "add", "doc.Models.AddSweptProtrusion", True)
4993: stepName = "model.SweptProtrusions.Item"
4994: feature18 = model.SweptProtrusions.Item(1)
            Case "P10b"
4996: stepName = "helpers.BasePlane"
4997: plane1 = BasePlane(doc, "XY")
4998: stepName = "doc.ProfileSets.Add"
4999: ps2 = doc.ProfileSets.Add()
5000: stepName = "ps2.Profiles.Add"
5001: profile3 = ps2.Profiles.Add(plane1)
5002: stepName = "profile3.Lines2d.AddBy2Points"
5003: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1))
5004: stepName = "profile3.Dimensions.Constraint"
5005: profile3.Dimensions.Constraint = False
5006: stepName = "profile3.Dimensions.AddLength"
5007: dimension5 = profile3.Dimensions.AddLength(line4)
5008: stepName = "profile3.Arcs2d.AddByCenterStartEnd"
5009: arc6 = profile3.Arcs2d.AddByCenterStartEnd(Coordinate(profile3, 0.03, 0.01, 0.0, 0), Coordinate(profile3, 0.03, 0.01, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1), Coordinate(profile3, 0.04, 0.01, 0.0, 0), Coordinate(profile3, 0.04, 0.01, 0.0, 1))
5010: stepName = "profile3.Dimensions.Constraint"
5011: profile3.Dimensions.Constraint = False
5012: stepName = "profile3.Dimensions.AddCircularDiameter"
5013: dimension7 = profile3.Dimensions.AddCircularDiameter(arc6)
5014: stepName = "profile3.Lines2d.AddBy2Points"
5015: line8 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.04, 0.01, 0.0, 0), Coordinate(profile3, 0.04, 0.01, 0.0, 1), Coordinate(profile3, 0.04, 0.03, 0.0, 0), Coordinate(profile3, 0.04, 0.03, 0.0, 1))
5016: stepName = "profile3.Dimensions.Constraint"
5017: profile3.Dimensions.Constraint = False
5018: stepName = "profile3.Dimensions.AddLength"
5019: dimension9 = profile3.Dimensions.AddLength(line8)
5020: stepName = "profile3.Relations2d.AddKeypoint"
5021: profile3.Relations2d.AddKeypoint(line4, 1, arc6, 1)
5022: stepName = "profile3.Relations2d.AddKeypoint"
5023: profile3.Relations2d.AddKeypoint(arc6, 2, line8, 0)
5024: stepName = "profile3.Relations2d.AddFix"
5025: profile3.Relations2d.AddFix(line4)
5026: stepName = "profile3.End"
5027: validation10 = profile3.[End](12)
5028: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
5029: stepName = "profile3.Visible"
5030: profile3.Visible = False
5031: stepName = "helpers.BasePlane"
5032: plane11 = BasePlane(doc, "YZ")
5033: stepName = "doc.ProfileSets.Add"
5034: ps12 = doc.ProfileSets.Add()
5035: stepName = "ps12.Profiles.Add"
5036: profile13 = ps12.Profiles.Add(plane11)
5037: stepName = "profile13.Circles2d.AddByCenterRadius"
5038: circle14 = profile13.Circles2d.AddByCenterRadius(Coordinate(profile13, 0.0, 0.0, 0.0, 0), Coordinate(profile13, 0.0, 0.0, 0.0, 1), 0.0025)
5039: stepName = "profile13.Relations2d.AddFix"
5040: profile13.Relations2d.AddFix(circle14)
5041: stepName = "profile13.Dimensions.Constraint"
5042: profile13.Dimensions.Constraint = False
5043: stepName = "profile13.Dimensions.AddCircularDiameter"
5044: dimension15 = profile13.Dimensions.AddCircularDiameter(circle14)
5045: stepName = "profile13.End"
5046: validation16 = profile13.[End](1)
5047: If CInt(validation16) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation16))
5048: stepName = "profile13.Visible"
5049: profile13.Visible = False
5050: stepName = "helpers.BodyVolume"
5051: volume17 = BodyVolume(doc)
5052: stepName = "doc.Models.AddSweptProtrusion"
5053: array59 = TypedArray("Profile", New Object() {profile3})
5054: array60 = TypedArray("Int32", New Object() {ApiConstant("FeaturePropertyConstants", "igProfileBasedCrossSection")})
5055: array61 = TypedArray("Profile", New Object() {profile13})
5056: array62 = TypedArray("Int32", New Object() {ApiConstant("FeaturePropertyConstants", "igProfileBasedCrossSection")})
5057: array63 = TypedArray("Object", New Object() {TypedArray("Double", New Object() {0, 0})})
5058: model = TrySectionShapes(doc.Models, "AddSweptProtrusion", New Object() {1, array59, array60, 1, array61, array62, array63, Nothing, ApiConstant("FeaturePropertyConstants", "igLeft"), ApiConstant("FeaturePropertyConstants", "igNone"), 0, Nothing, ApiConstant("FeaturePropertyConstants", "igNone"), 0, Nothing})
5059: stepName = "helpers.CheckFeature"
5060: CheckFeature(doc, model, volume17, "add", "doc.Models.AddSweptProtrusion", True)
5061: stepName = "model.SweptProtrusions.Item"
5062: feature18 = model.SweptProtrusions.Item(1)
            Case "P11a"
5064: stepName = "helpers.BasePlane"
5065: plane1 = BasePlane(doc, "XY")
5066: stepName = "doc.ProfileSets.Add"
5067: ps2 = doc.ProfileSets.Add()
5068: stepName = "ps2.Profiles.Add"
5069: profile3 = ps2.Profiles.Add(plane1)
5070: stepName = "profile3.Lines2d.AddBy2Points"
5071: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.01, 0.0, 0), Coordinate(profile3, -0.01, -0.01, 0.0, 1), Coordinate(profile3, 0.01, -0.01, 0.0, 0), Coordinate(profile3, 0.01, -0.01, 0.0, 1))
5072: stepName = "profile3.Lines2d.AddBy2Points"
5073: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.01, 0.0, 0), Coordinate(profile3, 0.01, -0.01, 0.0, 1), Coordinate(profile3, 0.01, 0.01, 0.0, 0), Coordinate(profile3, 0.01, 0.01, 0.0, 1))
5074: stepName = "profile3.Lines2d.AddBy2Points"
5075: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.01, 0.0, 0), Coordinate(profile3, 0.01, 0.01, 0.0, 1), Coordinate(profile3, -0.01, 0.01, 0.0, 0), Coordinate(profile3, -0.01, 0.01, 0.0, 1))
5076: stepName = "profile3.Lines2d.AddBy2Points"
5077: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.01, 0.0, 0), Coordinate(profile3, -0.01, 0.01, 0.0, 1), Coordinate(profile3, -0.01, -0.01, 0.0, 0), Coordinate(profile3, -0.01, -0.01, 0.0, 1))
5078: stepName = "profile3.Relations2d.AddKeypoint"
5079: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
5080: stepName = "profile3.Relations2d.AddKeypoint"
5081: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
5082: stepName = "profile3.Relations2d.AddKeypoint"
5083: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
5084: stepName = "profile3.Relations2d.AddKeypoint"
5085: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
5086: stepName = "profile3.Relations2d.AddFix"
5087: profile3.Relations2d.AddFix(line4)
5088: stepName = "profile3.Relations2d.AddFix"
5089: profile3.Relations2d.AddFix(line6)
5090: stepName = "profile3.Dimensions.Constraint"
5091: profile3.Dimensions.Constraint = False
5092: stepName = "profile3.Dimensions.AddLength"
5093: dimension8 = profile3.Dimensions.AddLength(line4)
5094: stepName = "profile3.Dimensions.AddLength"
5095: dimension9 = profile3.Dimensions.AddLength(line5)
5096: stepName = "profile3.End"
5097: validation10 = profile3.[End](1)
5098: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
5099: stepName = "profile3.Visible"
5100: profile3.Visible = False
5101: stepName = "helpers.BasePlane"
5102: plane11 = BasePlane(doc, "XY")
5103: stepName = "doc.RefPlanes.AddParallelByDistance"
5104: plane12 = doc.RefPlanes.AddParallelByDistance(plane11, 0.03, PlaneSide(plane11, 2, 2))
5105: stepName = "doc.ProfileSets.Add"
5106: ps13 = doc.ProfileSets.Add()
5107: stepName = "ps13.Profiles.Add"
5108: profile14 = ps13.Profiles.Add(plane12)
5109: stepName = "profile14.Circles2d.AddByCenterRadius"
5110: circle15 = profile14.Circles2d.AddByCenterRadius(Coordinate(profile14, 0.0, 0.0, 0.03, 0), Coordinate(profile14, 0.0, 0.0, 0.03, 1), 0.005)
5111: stepName = "profile14.Relations2d.AddFix"
5112: profile14.Relations2d.AddFix(circle15)
5113: stepName = "profile14.Dimensions.Constraint"
5114: profile14.Dimensions.Constraint = False
5115: stepName = "profile14.Dimensions.AddCircularDiameter"
5116: dimension16 = profile14.Dimensions.AddCircularDiameter(circle15)
5117: stepName = "profile14.End"
5118: validation17 = profile14.[End](1)
5119: If CInt(validation17) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation17))
5120: stepName = "profile14.Visible"
5121: profile14.Visible = False
5122: stepName = "helpers.ValidateLoftSections"
5123: array64 = TypedArray("Profile", New Object() {profile3, profile14})
5124: array65 = TypedArray("Object", New Object() {plane1, plane12})
5125: ValidateLoftSections(array64, array65)
5126: stepName = "helpers.BodyVolume"
5127: volume18 = BodyVolume(doc)
5128: stepName = "doc.Models.AddLoftedProtrusion"
5129: array66 = TypedArray("Profile", New Object() {profile3, profile14})
5130: array67 = TypedArray("Int32", New Object() {ApiConstant("FeaturePropertyConstants", "igProfileBasedCrossSection"), ApiConstant("FeaturePropertyConstants", "igProfileBasedCrossSection")})
5131: array68 = TypedArray("Object", New Object() {TypedArray("Double", New Object() {Coordinate(profile3, -0.01, -0.01, 0.0, 0), Coordinate(profile3, -0.01, -0.01, 0.0, 1)}), TypedArray("Double", New Object() {0, 0})})
5132: model = TrySectionShapes(doc.Models, "AddLoftedProtrusion", New Object() {2, array66, array67, array68, Nothing, ApiConstant("FeaturePropertyConstants", "igLeft"), ApiConstant("FeaturePropertyConstants", "igNone"), 0, Nothing, ApiConstant("FeaturePropertyConstants", "igNone"), 0, Nothing, ApiConstant("FeaturePropertyConstants", "igNone"), 0, ApiConstant("FeaturePropertyConstants", "igNone"), 0})
5133: stepName = "helpers.CheckFeature"
5134: CheckFeature(doc, model, volume18, "add", "doc.Models.AddLoftedProtrusion", True)
5135: stepName = "model.LoftedProtrusions.Item"
5136: feature19 = model.LoftedProtrusions.Item(1)
            Case "P11b"
5138: stepName = "helpers.BasePlane"
5139: plane1 = BasePlane(doc, "XY")
5140: stepName = "doc.ProfileSets.Add"
5141: ps2 = doc.ProfileSets.Add()
5142: stepName = "ps2.Profiles.Add"
5143: profile3 = ps2.Profiles.Add(plane1)
5144: stepName = "profile3.Lines2d.AddBy2Points"
5145: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.01, 0.0, 0), Coordinate(profile3, -0.01, -0.01, 0.0, 1), Coordinate(profile3, 0.01, -0.01, 0.0, 0), Coordinate(profile3, 0.01, -0.01, 0.0, 1))
5146: stepName = "profile3.Lines2d.AddBy2Points"
5147: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.01, 0.0, 0), Coordinate(profile3, 0.01, -0.01, 0.0, 1), Coordinate(profile3, 0.01, 0.01, 0.0, 0), Coordinate(profile3, 0.01, 0.01, 0.0, 1))
5148: stepName = "profile3.Lines2d.AddBy2Points"
5149: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.01, 0.0, 0), Coordinate(profile3, 0.01, 0.01, 0.0, 1), Coordinate(profile3, -0.01, 0.01, 0.0, 0), Coordinate(profile3, -0.01, 0.01, 0.0, 1))
5150: stepName = "profile3.Lines2d.AddBy2Points"
5151: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.01, 0.0, 0), Coordinate(profile3, -0.01, 0.01, 0.0, 1), Coordinate(profile3, -0.01, -0.01, 0.0, 0), Coordinate(profile3, -0.01, -0.01, 0.0, 1))
5152: stepName = "profile3.Relations2d.AddKeypoint"
5153: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
5154: stepName = "profile3.Relations2d.AddKeypoint"
5155: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
5156: stepName = "profile3.Relations2d.AddKeypoint"
5157: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
5158: stepName = "profile3.Relations2d.AddKeypoint"
5159: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
5160: stepName = "profile3.Relations2d.AddFix"
5161: profile3.Relations2d.AddFix(line4)
5162: stepName = "profile3.Relations2d.AddFix"
5163: profile3.Relations2d.AddFix(line6)
5164: stepName = "profile3.Dimensions.Constraint"
5165: profile3.Dimensions.Constraint = False
5166: stepName = "profile3.Dimensions.AddLength"
5167: dimension8 = profile3.Dimensions.AddLength(line4)
5168: stepName = "profile3.Dimensions.AddLength"
5169: dimension9 = profile3.Dimensions.AddLength(line5)
5170: stepName = "profile3.End"
5171: validation10 = profile3.[End](1)
5172: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
5173: stepName = "profile3.Visible"
5174: profile3.Visible = False
5175: stepName = "helpers.BasePlane"
5176: plane11 = BasePlane(doc, "XY")
5177: stepName = "doc.RefPlanes.AddParallelByDistance"
5178: plane12 = doc.RefPlanes.AddParallelByDistance(plane11, 0.04, PlaneSide(plane11, 2, 2))
5179: stepName = "doc.ProfileSets.Add"
5180: ps13 = doc.ProfileSets.Add()
5181: stepName = "ps13.Profiles.Add"
5182: profile14 = ps13.Profiles.Add(plane12)
5183: stepName = "profile14.Circles2d.AddByCenterRadius"
5184: circle15 = profile14.Circles2d.AddByCenterRadius(Coordinate(profile14, 0.0, 0.0, 0.04, 0), Coordinate(profile14, 0.0, 0.0, 0.04, 1), 0.005)
5185: stepName = "profile14.Relations2d.AddFix"
5186: profile14.Relations2d.AddFix(circle15)
5187: stepName = "profile14.Dimensions.Constraint"
5188: profile14.Dimensions.Constraint = False
5189: stepName = "profile14.Dimensions.AddCircularDiameter"
5190: dimension16 = profile14.Dimensions.AddCircularDiameter(circle15)
5191: stepName = "profile14.End"
5192: validation17 = profile14.[End](1)
5193: If CInt(validation17) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation17))
5194: stepName = "profile14.Visible"
5195: profile14.Visible = False
5196: stepName = "helpers.ValidateLoftSections"
5197: array69 = TypedArray("Profile", New Object() {profile3, profile14})
5198: array70 = TypedArray("Object", New Object() {plane1, plane12})
5199: ValidateLoftSections(array69, array70)
5200: stepName = "helpers.BodyVolume"
5201: volume18 = BodyVolume(doc)
5202: stepName = "doc.Models.AddLoftedProtrusion"
5203: array71 = TypedArray("Profile", New Object() {profile3, profile14})
5204: array72 = TypedArray("Int32", New Object() {ApiConstant("FeaturePropertyConstants", "igProfileBasedCrossSection"), ApiConstant("FeaturePropertyConstants", "igProfileBasedCrossSection")})
5205: array73 = TypedArray("Object", New Object() {TypedArray("Double", New Object() {Coordinate(profile3, -0.01, -0.01, 0.0, 0), Coordinate(profile3, -0.01, -0.01, 0.0, 1)}), TypedArray("Double", New Object() {0, 0})})
5206: model = TrySectionShapes(doc.Models, "AddLoftedProtrusion", New Object() {2, array71, array72, array73, Nothing, ApiConstant("FeaturePropertyConstants", "igLeft"), ApiConstant("FeaturePropertyConstants", "igNone"), 0, Nothing, ApiConstant("FeaturePropertyConstants", "igNone"), 0, Nothing, ApiConstant("FeaturePropertyConstants", "igNone"), 0, ApiConstant("FeaturePropertyConstants", "igNone"), 0})
5207: stepName = "helpers.CheckFeature"
5208: CheckFeature(doc, model, volume18, "add", "doc.Models.AddLoftedProtrusion", True)
5209: stepName = "model.LoftedProtrusions.Item"
5210: feature19 = model.LoftedProtrusions.Item(1)
            Case "P12a"
5212: stepName = "helpers.ParametricPlate"
5213: model = ParametricPlate(doc, "plate_w", 20, 30, 10, "plate_w/2")
5214: stepName = "helpers.CheckFeature"
5215: CheckFeature(doc, model, 0.0, "add", "parametric plate", True)
            Case "P12b"
5217: stepName = "helpers.ParametricPlate"
5218: model = ParametricPlate(doc, "plate_w", 25, 30, 12.5, "plate_w/2")
5219: stepName = "helpers.CheckFeature"
5220: CheckFeature(doc, model, 0.0, "add", "parametric plate", True)
            Case "P13a"
5222: stepName = "helpers.BasePlane"
5223: plane1 = BasePlane(doc, "XY")
5224: stepName = "doc.RefPlanes.AddParallelByDistance"
5225: plane2 = doc.RefPlanes.AddParallelByDistance(plane1, 0.015, PlaneSide(plane1, 2, 2))
5226: stepName = "doc.ProfileSets.Add"
5227: ps3 = doc.ProfileSets.Add()
5228: stepName = "ps3.Profiles.Add"
5229: profile4 = ps3.Profiles.Add(plane2)
5230: stepName = "profile4.Circles2d.AddByCenterRadius"
5231: circle5 = profile4.Circles2d.AddByCenterRadius(Coordinate(profile4, 0.0, 0.0, 0.015, 0), Coordinate(profile4, 0.0, 0.0, 0.015, 1), 0.005)
5232: stepName = "profile4.Relations2d.AddFix"
5233: profile4.Relations2d.AddFix(circle5)
5234: stepName = "profile4.Dimensions.Constraint"
5235: profile4.Dimensions.Constraint = False
5236: stepName = "profile4.Dimensions.AddCircularDiameter"
5237: dimension6 = profile4.Dimensions.AddCircularDiameter(circle5)
5238: stepName = "profile4.End"
5239: validation7 = profile4.[End](12)
5240: If CInt(validation7) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation7))
5241: stepName = "profile4.Visible"
5242: profile4.Visible = False
5243: stepName = "helpers.BodyVolume"
5244: volume8 = BodyVolume(doc)
5245: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
5246: array74 = TypedArray("Profile", New Object() {profile4})
5247: model = doc.Models.AddFiniteExtrudedProtrusion(1, array74, PlaneSide(plane2, 2, 2), 0.005)
5248: stepName = "helpers.CheckFeature"
5249: CheckFeature(doc, model, volume8, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
5250: stepName = "model.ExtrudedProtrusions.Item"
5251: feature9 = model.ExtrudedProtrusions.Item(1)
            Case "P13b"
5253: stepName = "helpers.BasePlane"
5254: plane1 = BasePlane(doc, "XY")
5255: stepName = "doc.RefPlanes.AddParallelByDistance"
5256: plane2 = doc.RefPlanes.AddParallelByDistance(plane1, 0.02, PlaneSide(plane1, 2, 2))
5257: stepName = "doc.ProfileSets.Add"
5258: ps3 = doc.ProfileSets.Add()
5259: stepName = "ps3.Profiles.Add"
5260: profile4 = ps3.Profiles.Add(plane2)
5261: stepName = "profile4.Circles2d.AddByCenterRadius"
5262: circle5 = profile4.Circles2d.AddByCenterRadius(Coordinate(profile4, 0.0, 0.0, 0.02, 0), Coordinate(profile4, 0.0, 0.0, 0.02, 1), 0.005)
5263: stepName = "profile4.Relations2d.AddFix"
5264: profile4.Relations2d.AddFix(circle5)
5265: stepName = "profile4.Dimensions.Constraint"
5266: profile4.Dimensions.Constraint = False
5267: stepName = "profile4.Dimensions.AddCircularDiameter"
5268: dimension6 = profile4.Dimensions.AddCircularDiameter(circle5)
5269: stepName = "profile4.End"
5270: validation7 = profile4.[End](12)
5271: If CInt(validation7) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation7))
5272: stepName = "profile4.Visible"
5273: profile4.Visible = False
5274: stepName = "helpers.BodyVolume"
5275: volume8 = BodyVolume(doc)
5276: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
5277: array75 = TypedArray("Profile", New Object() {profile4})
5278: model = doc.Models.AddFiniteExtrudedProtrusion(1, array75, PlaneSide(plane2, 2, 2), 0.005)
5279: stepName = "helpers.CheckFeature"
5280: CheckFeature(doc, model, volume8, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
5281: stepName = "model.ExtrudedProtrusions.Item"
5282: feature9 = model.ExtrudedProtrusions.Item(1)
            Case "P14a"
5284: stepName = "helpers.Path3D"
5285: array76 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 0.02, 0.0, 0.0, 0.02, 0.02, 0.01})
5286: path1 = Path3D(doc, array76)
5287: stepName = "helpers.BasePlane"
5288: plane2 = BasePlane(doc, "YZ")
5289: stepName = "doc.ProfileSets.Add"
5290: ps3 = doc.ProfileSets.Add()
5291: stepName = "ps3.Profiles.Add"
5292: profile4 = ps3.Profiles.Add(plane2)
5293: stepName = "profile4.Circles2d.AddByCenterRadius"
5294: circle5 = profile4.Circles2d.AddByCenterRadius(Coordinate(profile4, 0.0, 0.0, 0.0, 0), Coordinate(profile4, 0.0, 0.0, 0.0, 1), 0.0015)
5295: stepName = "profile4.Relations2d.AddFix"
5296: profile4.Relations2d.AddFix(circle5)
5297: stepName = "profile4.Dimensions.Constraint"
5298: profile4.Dimensions.Constraint = False
5299: stepName = "profile4.Dimensions.AddCircularDiameter"
5300: dimension6 = profile4.Dimensions.AddCircularDiameter(circle5)
5301: stepName = "profile4.End"
5302: validation7 = profile4.[End](1)
5303: If CInt(validation7) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation7))
5304: stepName = "profile4.Visible"
5305: profile4.Visible = False
5306: stepName = "helpers.BodyVolume"
5307: volume8 = BodyVolume(doc)
5308: stepName = "helpers.Sweep3D"
5309: model = Sweep3D(doc, path1, profile4)
5310: stepName = "helpers.CheckFeature"
5311: CheckFeature(doc, model, volume8, "add", "doc.Models.AddSweptProtrusion", True)
5312: stepName = "model.SweptProtrusions.Item"
5313: feature9 = model.SweptProtrusions.Item(1)
            Case "P14b"
5315: stepName = "helpers.Path3D"
5316: array77 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 0.02, 0.0, 0.0, 0.02, 0.02, 0.015})
5317: path1 = Path3D(doc, array77)
5318: stepName = "helpers.BasePlane"
5319: plane2 = BasePlane(doc, "YZ")
5320: stepName = "doc.ProfileSets.Add"
5321: ps3 = doc.ProfileSets.Add()
5322: stepName = "ps3.Profiles.Add"
5323: profile4 = ps3.Profiles.Add(plane2)
5324: stepName = "profile4.Circles2d.AddByCenterRadius"
5325: circle5 = profile4.Circles2d.AddByCenterRadius(Coordinate(profile4, 0.0, 0.0, 0.0, 0), Coordinate(profile4, 0.0, 0.0, 0.0, 1), 0.0015)
5326: stepName = "profile4.Relations2d.AddFix"
5327: profile4.Relations2d.AddFix(circle5)
5328: stepName = "profile4.Dimensions.Constraint"
5329: profile4.Dimensions.Constraint = False
5330: stepName = "profile4.Dimensions.AddCircularDiameter"
5331: dimension6 = profile4.Dimensions.AddCircularDiameter(circle5)
5332: stepName = "profile4.End"
5333: validation7 = profile4.[End](1)
5334: If CInt(validation7) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation7))
5335: stepName = "profile4.Visible"
5336: profile4.Visible = False
5337: stepName = "helpers.BodyVolume"
5338: volume8 = BodyVolume(doc)
5339: stepName = "helpers.Sweep3D"
5340: model = Sweep3D(doc, path1, profile4)
5341: stepName = "helpers.CheckFeature"
5342: CheckFeature(doc, model, volume8, "add", "doc.Models.AddSweptProtrusion", True)
5343: stepName = "model.SweptProtrusions.Item"
5344: feature9 = model.SweptProtrusions.Item(1)
            Case "P15a"
5346: stepName = "helpers.BasePlane"
5347: plane1 = BasePlane(doc, "XY")
5348: stepName = "doc.ProfileSets.Add"
5349: ps2 = doc.ProfileSets.Add()
5350: stepName = "ps2.Profiles.Add"
5351: profile3 = ps2.Profiles.Add(plane1)
5352: stepName = "profile3.Lines2d.AddBy2Points"
5353: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
5354: stepName = "profile3.Lines2d.AddBy2Points"
5355: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
5356: stepName = "profile3.Lines2d.AddBy2Points"
5357: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
5358: stepName = "profile3.Lines2d.AddBy2Points"
5359: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
5360: stepName = "profile3.Relations2d.AddKeypoint"
5361: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
5362: stepName = "profile3.Relations2d.AddKeypoint"
5363: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
5364: stepName = "profile3.Relations2d.AddKeypoint"
5365: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
5366: stepName = "profile3.Relations2d.AddKeypoint"
5367: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
5368: stepName = "profile3.Relations2d.AddFix"
5369: profile3.Relations2d.AddFix(line4)
5370: stepName = "profile3.Relations2d.AddFix"
5371: profile3.Relations2d.AddFix(line6)
5372: stepName = "profile3.Dimensions.Constraint"
5373: profile3.Dimensions.Constraint = False
5374: stepName = "profile3.Dimensions.AddLength"
5375: dimension8 = profile3.Dimensions.AddLength(line4)
5376: stepName = "profile3.Dimensions.AddLength"
5377: dimension9 = profile3.Dimensions.AddLength(line5)
5378: stepName = "profile3.End"
5379: validation10 = profile3.[End](12)
5380: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
5381: stepName = "profile3.Visible"
5382: profile3.Visible = False
5383: stepName = "helpers.BodyVolume"
5384: volume11 = BodyVolume(doc)
5385: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
5386: array78 = TypedArray("Profile", New Object() {profile3})
5387: model = doc.Models.AddFiniteExtrudedProtrusion(1, array78, PlaneSide(plane1, 2, 2), 0.01)
5388: stepName = "helpers.CheckFeature"
5389: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
5390: stepName = "model.ExtrudedProtrusions.Item"
5391: feature12 = model.ExtrudedProtrusions.Item(1)
5392: stepName = "helpers.ApplyAppearance"
5393: ApplyAppearance(doc, model, "red", "model")
            Case "P15b"
5395: stepName = "helpers.BasePlane"
5396: plane1 = BasePlane(doc, "XY")
5397: stepName = "doc.ProfileSets.Add"
5398: ps2 = doc.ProfileSets.Add()
5399: stepName = "ps2.Profiles.Add"
5400: profile3 = ps2.Profiles.Add(plane1)
5401: stepName = "profile3.Lines2d.AddBy2Points"
5402: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
5403: stepName = "profile3.Lines2d.AddBy2Points"
5404: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
5405: stepName = "profile3.Lines2d.AddBy2Points"
5406: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
5407: stepName = "profile3.Lines2d.AddBy2Points"
5408: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
5409: stepName = "profile3.Relations2d.AddKeypoint"
5410: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
5411: stepName = "profile3.Relations2d.AddKeypoint"
5412: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
5413: stepName = "profile3.Relations2d.AddKeypoint"
5414: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
5415: stepName = "profile3.Relations2d.AddKeypoint"
5416: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
5417: stepName = "profile3.Relations2d.AddFix"
5418: profile3.Relations2d.AddFix(line4)
5419: stepName = "profile3.Relations2d.AddFix"
5420: profile3.Relations2d.AddFix(line6)
5421: stepName = "profile3.Dimensions.Constraint"
5422: profile3.Dimensions.Constraint = False
5423: stepName = "profile3.Dimensions.AddLength"
5424: dimension8 = profile3.Dimensions.AddLength(line4)
5425: stepName = "profile3.Dimensions.AddLength"
5426: dimension9 = profile3.Dimensions.AddLength(line5)
5427: stepName = "profile3.End"
5428: validation10 = profile3.[End](12)
5429: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
5430: stepName = "profile3.Visible"
5431: profile3.Visible = False
5432: stepName = "helpers.BodyVolume"
5433: volume11 = BodyVolume(doc)
5434: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
5435: array79 = TypedArray("Profile", New Object() {profile3})
5436: model = doc.Models.AddFiniteExtrudedProtrusion(1, array79, PlaneSide(plane1, 2, 2), 0.01)
5437: stepName = "helpers.CheckFeature"
5438: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
5439: stepName = "model.ExtrudedProtrusions.Item"
5440: feature12 = model.ExtrudedProtrusions.Item(1)
5441: stepName = "helpers.ApplyAppearance"
5442: ApplyAppearance(doc, model, "red", "model")
5443: stepName = "helpers.ApplyAppearance"
5444: ApplyAppearance(doc, model, "red", "model")
5445: stepName = "helpers.FaceAt"
5446: face13 = FaceAt(model, 0.0, 0.0, 0.01, 0, 0, 1)
5447: stepName = "helpers.ApplyAppearance"
5448: ApplyAppearance(doc, face13, "blue", "face")
            Case "P16a"
5450: stepName = "helpers.BasePlane"
5451: plane1 = BasePlane(doc, "XY")
5452: stepName = "doc.ProfileSets.Add"
5453: ps2 = doc.ProfileSets.Add()
5454: stepName = "ps2.Profiles.Add"
5455: profile3 = ps2.Profiles.Add(plane1)
5456: stepName = "profile3.Circles2d.AddByCenterRadius"
5457: circle4 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), 0.0025)
5458: stepName = "profile3.Relations2d.AddFix"
5459: profile3.Relations2d.AddFix(circle4)
5460: stepName = "profile3.Dimensions.Constraint"
5461: profile3.Dimensions.Constraint = False
5462: stepName = "profile3.Dimensions.AddCircularDiameter"
5463: dimension5 = profile3.Dimensions.AddCircularDiameter(circle4)
5464: stepName = "profile3.End"
5465: validation6 = profile3.[End](12)
5466: If CInt(validation6) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation6))
5467: stepName = "profile3.Visible"
5468: profile3.Visible = False
5469: stepName = "helpers.BodyVolume"
5470: volume7 = BodyVolume(doc)
5471: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
5472: array80 = TypedArray("Profile", New Object() {profile3})
5473: model = doc.Models.AddFiniteExtrudedProtrusion(1, array80, PlaneSide(plane1, 2, 2), 0.02)
5474: stepName = "helpers.CheckFeature"
5475: CheckFeature(doc, model, volume7, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
5476: stepName = "model.ExtrudedProtrusions.Item"
5477: feature8 = model.ExtrudedProtrusions.Item(1)
            Case "S01a"
5479: stepName = "helpers.BasePlane"
5480: plane1 = BasePlane(doc, "XY")
5481: stepName = "doc.ProfileSets.Add"
5482: ps2 = doc.ProfileSets.Add()
5483: stepName = "ps2.Profiles.Add"
5484: profile3 = ps2.Profiles.Add(plane1)
5485: stepName = "profile3.Lines2d.AddBy2Points"
5486: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
5487: stepName = "profile3.Lines2d.AddBy2Points"
5488: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
5489: stepName = "profile3.Lines2d.AddBy2Points"
5490: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
5491: stepName = "profile3.Lines2d.AddBy2Points"
5492: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
5493: stepName = "profile3.Relations2d.AddKeypoint"
5494: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
5495: stepName = "profile3.Relations2d.AddKeypoint"
5496: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
5497: stepName = "profile3.Relations2d.AddKeypoint"
5498: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
5499: stepName = "profile3.Relations2d.AddKeypoint"
5500: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
5501: stepName = "profile3.Relations2d.AddFix"
5502: profile3.Relations2d.AddFix(line4)
5503: stepName = "profile3.Relations2d.AddFix"
5504: profile3.Relations2d.AddFix(line6)
5505: stepName = "profile3.Dimensions.Constraint"
5506: profile3.Dimensions.Constraint = False
5507: stepName = "profile3.Dimensions.AddLength"
5508: dimension8 = profile3.Dimensions.AddLength(line4)
5509: stepName = "profile3.Dimensions.AddLength"
5510: dimension9 = profile3.Dimensions.AddLength(line5)
5511: stepName = "profile3.End"
5512: validation10 = profile3.[End](12)
5513: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
5514: stepName = "profile3.Visible"
5515: profile3.Visible = False
5516: stepName = "doc.SetGlobalParameter"
5517: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
5518: stepName = "doc.SetGlobalParameter"
5519: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
5520: stepName = "doc.SetGlobalParameter"
5521: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
5522: stepName = "helpers.BodyVolume"
5523: volume11 = BodyVolume(doc)
5524: stepName = "doc.Models.AddBaseTab"
5525: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
5526: stepName = "helpers.CheckFeature"
5527: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
            Case "S01b"
5529: stepName = "helpers.BasePlane"
5530: plane1 = BasePlane(doc, "XY")
5531: stepName = "doc.ProfileSets.Add"
5532: ps2 = doc.ProfileSets.Add()
5533: stepName = "ps2.Profiles.Add"
5534: profile3 = ps2.Profiles.Add(plane1)
5535: stepName = "profile3.Lines2d.AddBy2Points"
5536: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
5537: stepName = "profile3.Lines2d.AddBy2Points"
5538: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
5539: stepName = "profile3.Lines2d.AddBy2Points"
5540: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
5541: stepName = "profile3.Lines2d.AddBy2Points"
5542: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
5543: stepName = "profile3.Relations2d.AddKeypoint"
5544: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
5545: stepName = "profile3.Relations2d.AddKeypoint"
5546: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
5547: stepName = "profile3.Relations2d.AddKeypoint"
5548: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
5549: stepName = "profile3.Relations2d.AddKeypoint"
5550: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
5551: stepName = "profile3.Relations2d.AddFix"
5552: profile3.Relations2d.AddFix(line4)
5553: stepName = "profile3.Relations2d.AddFix"
5554: profile3.Relations2d.AddFix(line6)
5555: stepName = "profile3.Dimensions.Constraint"
5556: profile3.Dimensions.Constraint = False
5557: stepName = "profile3.Dimensions.AddLength"
5558: dimension8 = profile3.Dimensions.AddLength(line4)
5559: stepName = "profile3.Dimensions.AddLength"
5560: dimension9 = profile3.Dimensions.AddLength(line5)
5561: stepName = "profile3.End"
5562: validation10 = profile3.[End](12)
5563: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
5564: stepName = "profile3.Visible"
5565: profile3.Visible = False
5566: stepName = "doc.SetGlobalParameter"
5567: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.0025)
5568: stepName = "doc.SetGlobalParameter"
5569: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
5570: stepName = "doc.SetGlobalParameter"
5571: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
5572: stepName = "helpers.BodyVolume"
5573: volume11 = BodyVolume(doc)
5574: stepName = "doc.Models.AddBaseTab"
5575: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
5576: stepName = "helpers.CheckFeature"
5577: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
            Case "S02a"
5579: stepName = "helpers.BasePlane"
5580: plane1 = BasePlane(doc, "XY")
5581: stepName = "doc.ProfileSets.Add"
5582: ps2 = doc.ProfileSets.Add()
5583: stepName = "ps2.Profiles.Add"
5584: profile3 = ps2.Profiles.Add(plane1)
5585: stepName = "profile3.Lines2d.AddBy2Points"
5586: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
5587: stepName = "profile3.Lines2d.AddBy2Points"
5588: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
5589: stepName = "profile3.Lines2d.AddBy2Points"
5590: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
5591: stepName = "profile3.Lines2d.AddBy2Points"
5592: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
5593: stepName = "profile3.Relations2d.AddKeypoint"
5594: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
5595: stepName = "profile3.Relations2d.AddKeypoint"
5596: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
5597: stepName = "profile3.Relations2d.AddKeypoint"
5598: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
5599: stepName = "profile3.Relations2d.AddKeypoint"
5600: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
5601: stepName = "profile3.Relations2d.AddFix"
5602: profile3.Relations2d.AddFix(line4)
5603: stepName = "profile3.Relations2d.AddFix"
5604: profile3.Relations2d.AddFix(line6)
5605: stepName = "profile3.Dimensions.Constraint"
5606: profile3.Dimensions.Constraint = False
5607: stepName = "profile3.Dimensions.AddLength"
5608: dimension8 = profile3.Dimensions.AddLength(line4)
5609: stepName = "profile3.Dimensions.AddLength"
5610: dimension9 = profile3.Dimensions.AddLength(line5)
5611: stepName = "profile3.End"
5612: validation10 = profile3.[End](12)
5613: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
5614: stepName = "profile3.Visible"
5615: profile3.Visible = False
5616: stepName = "doc.SetGlobalParameter"
5617: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
5618: stepName = "doc.SetGlobalParameter"
5619: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
5620: stepName = "doc.SetGlobalParameter"
5621: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
5622: stepName = "helpers.BodyVolume"
5623: volume11 = BodyVolume(doc)
5624: stepName = "doc.Models.AddBaseTab"
5625: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
5626: stepName = "helpers.CheckFeature"
5627: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
5628: stepName = "helpers.EdgeAt"
5629: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
5630: stepName = "helpers.FlangeDiagnostic"
5631: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
5632: stepName = "helpers.BodyVolume"
5633: volume15 = BodyVolume(doc)
5634: stepName = "model.MultiEdgeFlanges.Add"
5635: array81 = TypedArray("Object", New Object() {edge12})
5636: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array81, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
5637: stepName = "helpers.CheckFeature"
5638: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
            Case "S02b"
5640: stepName = "helpers.BasePlane"
5641: plane1 = BasePlane(doc, "XY")
5642: stepName = "doc.ProfileSets.Add"
5643: ps2 = doc.ProfileSets.Add()
5644: stepName = "ps2.Profiles.Add"
5645: profile3 = ps2.Profiles.Add(plane1)
5646: stepName = "profile3.Lines2d.AddBy2Points"
5647: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
5648: stepName = "profile3.Lines2d.AddBy2Points"
5649: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
5650: stepName = "profile3.Lines2d.AddBy2Points"
5651: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
5652: stepName = "profile3.Lines2d.AddBy2Points"
5653: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
5654: stepName = "profile3.Relations2d.AddKeypoint"
5655: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
5656: stepName = "profile3.Relations2d.AddKeypoint"
5657: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
5658: stepName = "profile3.Relations2d.AddKeypoint"
5659: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
5660: stepName = "profile3.Relations2d.AddKeypoint"
5661: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
5662: stepName = "profile3.Relations2d.AddFix"
5663: profile3.Relations2d.AddFix(line4)
5664: stepName = "profile3.Relations2d.AddFix"
5665: profile3.Relations2d.AddFix(line6)
5666: stepName = "profile3.Dimensions.Constraint"
5667: profile3.Dimensions.Constraint = False
5668: stepName = "profile3.Dimensions.AddLength"
5669: dimension8 = profile3.Dimensions.AddLength(line4)
5670: stepName = "profile3.Dimensions.AddLength"
5671: dimension9 = profile3.Dimensions.AddLength(line5)
5672: stepName = "profile3.End"
5673: validation10 = profile3.[End](12)
5674: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
5675: stepName = "profile3.Visible"
5676: profile3.Visible = False
5677: stepName = "doc.SetGlobalParameter"
5678: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
5679: stepName = "doc.SetGlobalParameter"
5680: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
5681: stepName = "doc.SetGlobalParameter"
5682: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
5683: stepName = "helpers.BodyVolume"
5684: volume11 = BodyVolume(doc)
5685: stepName = "doc.Models.AddBaseTab"
5686: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
5687: stepName = "helpers.CheckFeature"
5688: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
5689: stepName = "helpers.EdgeAt"
5690: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
5691: stepName = "helpers.FlangeDiagnostic"
5692: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.025, 0.001, 0.44, 1.5707963267948966)
5693: stepName = "helpers.BodyVolume"
5694: volume15 = BodyVolume(doc)
5695: stepName = "model.MultiEdgeFlanges.Add"
5696: array82 = TypedArray("Object", New Object() {edge12})
5697: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array82, 2, 0.025, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
5698: stepName = "helpers.CheckFeature"
5699: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
            Case "S02c"
5701: stepName = "helpers.BasePlane"
5702: plane1 = BasePlane(doc, "XY")
5703: stepName = "doc.ProfileSets.Add"
5704: ps2 = doc.ProfileSets.Add()
5705: stepName = "ps2.Profiles.Add"
5706: profile3 = ps2.Profiles.Add(plane1)
5707: stepName = "profile3.Lines2d.AddBy2Points"
5708: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
5709: stepName = "profile3.Lines2d.AddBy2Points"
5710: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
5711: stepName = "profile3.Lines2d.AddBy2Points"
5712: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
5713: stepName = "profile3.Lines2d.AddBy2Points"
5714: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
5715: stepName = "profile3.Relations2d.AddKeypoint"
5716: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
5717: stepName = "profile3.Relations2d.AddKeypoint"
5718: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
5719: stepName = "profile3.Relations2d.AddKeypoint"
5720: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
5721: stepName = "profile3.Relations2d.AddKeypoint"
5722: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
5723: stepName = "profile3.Relations2d.AddFix"
5724: profile3.Relations2d.AddFix(line4)
5725: stepName = "profile3.Relations2d.AddFix"
5726: profile3.Relations2d.AddFix(line6)
5727: stepName = "profile3.Dimensions.Constraint"
5728: profile3.Dimensions.Constraint = False
5729: stepName = "profile3.Dimensions.AddLength"
5730: dimension8 = profile3.Dimensions.AddLength(line4)
5731: stepName = "profile3.Dimensions.AddLength"
5732: dimension9 = profile3.Dimensions.AddLength(line5)
5733: stepName = "profile3.End"
5734: validation10 = profile3.[End](12)
5735: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
5736: stepName = "profile3.Visible"
5737: profile3.Visible = False
5738: stepName = "doc.SetGlobalParameter"
5739: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
5740: stepName = "doc.SetGlobalParameter"
5741: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
5742: stepName = "doc.SetGlobalParameter"
5743: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
5744: stepName = "helpers.BodyVolume"
5745: volume11 = BodyVolume(doc)
5746: stepName = "doc.Models.AddBaseTab"
5747: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
5748: stepName = "helpers.CheckFeature"
5749: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
5750: stepName = "helpers.EdgeAt"
5751: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
5752: stepName = "helpers.FlangeDiagnostic"
5753: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.0471975511965976)
5754: stepName = "helpers.BodyVolume"
5755: volume15 = BodyVolume(doc)
5756: stepName = "model.MultiEdgeFlanges.Add"
5757: array83 = TypedArray("Object", New Object() {edge12})
5758: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array83, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.0471975511965976, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
5759: stepName = "helpers.CheckFeature"
5760: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
            Case "S02d"
5762: stepName = "helpers.BasePlane"
5763: plane1 = BasePlane(doc, "XY")
5764: stepName = "doc.ProfileSets.Add"
5765: ps2 = doc.ProfileSets.Add()
5766: stepName = "ps2.Profiles.Add"
5767: profile3 = ps2.Profiles.Add(plane1)
5768: stepName = "profile3.Lines2d.AddBy2Points"
5769: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
5770: stepName = "profile3.Lines2d.AddBy2Points"
5771: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
5772: stepName = "profile3.Lines2d.AddBy2Points"
5773: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
5774: stepName = "profile3.Lines2d.AddBy2Points"
5775: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
5776: stepName = "profile3.Relations2d.AddKeypoint"
5777: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
5778: stepName = "profile3.Relations2d.AddKeypoint"
5779: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
5780: stepName = "profile3.Relations2d.AddKeypoint"
5781: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
5782: stepName = "profile3.Relations2d.AddKeypoint"
5783: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
5784: stepName = "profile3.Relations2d.AddFix"
5785: profile3.Relations2d.AddFix(line4)
5786: stepName = "profile3.Relations2d.AddFix"
5787: profile3.Relations2d.AddFix(line6)
5788: stepName = "profile3.Dimensions.Constraint"
5789: profile3.Dimensions.Constraint = False
5790: stepName = "profile3.Dimensions.AddLength"
5791: dimension8 = profile3.Dimensions.AddLength(line4)
5792: stepName = "profile3.Dimensions.AddLength"
5793: dimension9 = profile3.Dimensions.AddLength(line5)
5794: stepName = "profile3.End"
5795: validation10 = profile3.[End](12)
5796: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
5797: stepName = "profile3.Visible"
5798: profile3.Visible = False
5799: stepName = "doc.SetGlobalParameter"
5800: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
5801: stepName = "doc.SetGlobalParameter"
5802: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
5803: stepName = "doc.SetGlobalParameter"
5804: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
5805: stepName = "helpers.BodyVolume"
5806: volume11 = BodyVolume(doc)
5807: stepName = "doc.Models.AddBaseTab"
5808: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
5809: stepName = "helpers.CheckFeature"
5810: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
5811: stepName = "helpers.EdgeAt"
5812: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
5813: stepName = "helpers.FlangeDiagnostic"
5814: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
5815: stepName = "helpers.BodyVolume"
5816: volume15 = BodyVolume(doc)
5817: stepName = "model.MultiEdgeFlanges.Add"
5818: array84 = TypedArray("Object", New Object() {edge12})
5819: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array84, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igInsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
5820: stepName = "helpers.CheckFeature"
5821: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
            Case "S02e"
5823: stepName = "helpers.BasePlane"
5824: plane1 = BasePlane(doc, "XY")
5825: stepName = "doc.ProfileSets.Add"
5826: ps2 = doc.ProfileSets.Add()
5827: stepName = "ps2.Profiles.Add"
5828: profile3 = ps2.Profiles.Add(plane1)
5829: stepName = "profile3.Lines2d.AddBy2Points"
5830: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
5831: stepName = "profile3.Lines2d.AddBy2Points"
5832: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
5833: stepName = "profile3.Lines2d.AddBy2Points"
5834: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
5835: stepName = "profile3.Lines2d.AddBy2Points"
5836: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
5837: stepName = "profile3.Relations2d.AddKeypoint"
5838: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
5839: stepName = "profile3.Relations2d.AddKeypoint"
5840: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
5841: stepName = "profile3.Relations2d.AddKeypoint"
5842: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
5843: stepName = "profile3.Relations2d.AddKeypoint"
5844: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
5845: stepName = "profile3.Relations2d.AddFix"
5846: profile3.Relations2d.AddFix(line4)
5847: stepName = "profile3.Relations2d.AddFix"
5848: profile3.Relations2d.AddFix(line6)
5849: stepName = "profile3.Dimensions.Constraint"
5850: profile3.Dimensions.Constraint = False
5851: stepName = "profile3.Dimensions.AddLength"
5852: dimension8 = profile3.Dimensions.AddLength(line4)
5853: stepName = "profile3.Dimensions.AddLength"
5854: dimension9 = profile3.Dimensions.AddLength(line5)
5855: stepName = "profile3.End"
5856: validation10 = profile3.[End](12)
5857: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
5858: stepName = "profile3.Visible"
5859: profile3.Visible = False
5860: stepName = "doc.SetGlobalParameter"
5861: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
5862: stepName = "doc.SetGlobalParameter"
5863: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
5864: stepName = "doc.SetGlobalParameter"
5865: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
5866: stepName = "helpers.BodyVolume"
5867: volume11 = BodyVolume(doc)
5868: stepName = "doc.Models.AddBaseTab"
5869: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
5870: stepName = "helpers.CheckFeature"
5871: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
5872: stepName = "helpers.EdgeAt"
5873: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
5874: stepName = "helpers.FlangeDiagnostic"
5875: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
5876: stepName = "helpers.BodyVolume"
5877: volume15 = BodyVolume(doc)
5878: stepName = "model.MultiEdgeFlanges.Add"
5879: array85 = TypedArray("Object", New Object() {edge12})
5880: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array85, 2, 0.02, ApiConstant("FeaturePropertyConstants", "igOutside"), System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
5881: stepName = "helpers.CheckFeature"
5882: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
            Case "S02f"
5884: stepName = "helpers.BasePlane"
5885: plane1 = BasePlane(doc, "XY")
5886: stepName = "doc.ProfileSets.Add"
5887: ps2 = doc.ProfileSets.Add()
5888: stepName = "ps2.Profiles.Add"
5889: profile3 = ps2.Profiles.Add(plane1)
5890: stepName = "profile3.Lines2d.AddBy2Points"
5891: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
5892: stepName = "profile3.Lines2d.AddBy2Points"
5893: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
5894: stepName = "profile3.Lines2d.AddBy2Points"
5895: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
5896: stepName = "profile3.Lines2d.AddBy2Points"
5897: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
5898: stepName = "profile3.Relations2d.AddKeypoint"
5899: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
5900: stepName = "profile3.Relations2d.AddKeypoint"
5901: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
5902: stepName = "profile3.Relations2d.AddKeypoint"
5903: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
5904: stepName = "profile3.Relations2d.AddKeypoint"
5905: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
5906: stepName = "profile3.Relations2d.AddFix"
5907: profile3.Relations2d.AddFix(line4)
5908: stepName = "profile3.Relations2d.AddFix"
5909: profile3.Relations2d.AddFix(line6)
5910: stepName = "profile3.Dimensions.Constraint"
5911: profile3.Dimensions.Constraint = False
5912: stepName = "profile3.Dimensions.AddLength"
5913: dimension8 = profile3.Dimensions.AddLength(line4)
5914: stepName = "profile3.Dimensions.AddLength"
5915: dimension9 = profile3.Dimensions.AddLength(line5)
5916: stepName = "profile3.End"
5917: validation10 = profile3.[End](12)
5918: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
5919: stepName = "profile3.Visible"
5920: profile3.Visible = False
5921: stepName = "doc.SetGlobalParameter"
5922: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
5923: stepName = "doc.SetGlobalParameter"
5924: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
5925: stepName = "doc.SetGlobalParameter"
5926: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
5927: stepName = "helpers.BodyVolume"
5928: volume11 = BodyVolume(doc)
5929: stepName = "doc.Models.AddBaseTab"
5930: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
5931: stepName = "helpers.CheckFeature"
5932: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
5933: stepName = "helpers.EdgeAt"
5934: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
5935: stepName = "helpers.FlangeExtent"
5936: extent13 = FlangeExtent(edge12, "width")
5937: stepName = "helpers.FlangeWidth1"
5938: width114 = FlangeWidth1(edge12, "width", 0.02, 0.05)
5939: stepName = "helpers.FlangeWidth2"
5940: width215 = FlangeWidth2(edge12, "width", 0.02, 0.05)
5941: stepName = "helpers.FlangeDiagnostic"
5942: diagnostic16 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
5943: stepName = "helpers.BodyVolume"
5944: volume18 = BodyVolume(doc)
5945: stepName = "model.MultiEdgeFlanges.Add"
5946: array86 = TypedArray("Object", New Object() {edge12})
5947: flange17 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array86, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, extent13, width114, width215, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
5948: stepName = "helpers.CheckFeature"
5949: CheckFeature(doc, flange17, volume18, "add", "model.MultiEdgeFlanges.Add", False)
5950: stepName = "helpers.PartialFlange"
5951: PartialFlange(doc, model, 0.02, 0.05, -1.0)
            Case "S02g"
5953: stepName = "helpers.BasePlane"
5954: plane1 = BasePlane(doc, "XY")
5955: stepName = "doc.ProfileSets.Add"
5956: ps2 = doc.ProfileSets.Add()
5957: stepName = "ps2.Profiles.Add"
5958: profile3 = ps2.Profiles.Add(plane1)
5959: stepName = "profile3.Lines2d.AddBy2Points"
5960: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
5961: stepName = "profile3.Lines2d.AddBy2Points"
5962: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
5963: stepName = "profile3.Lines2d.AddBy2Points"
5964: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
5965: stepName = "profile3.Lines2d.AddBy2Points"
5966: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
5967: stepName = "profile3.Relations2d.AddKeypoint"
5968: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
5969: stepName = "profile3.Relations2d.AddKeypoint"
5970: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
5971: stepName = "profile3.Relations2d.AddKeypoint"
5972: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
5973: stepName = "profile3.Relations2d.AddKeypoint"
5974: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
5975: stepName = "profile3.Relations2d.AddFix"
5976: profile3.Relations2d.AddFix(line4)
5977: stepName = "profile3.Relations2d.AddFix"
5978: profile3.Relations2d.AddFix(line6)
5979: stepName = "profile3.Dimensions.Constraint"
5980: profile3.Dimensions.Constraint = False
5981: stepName = "profile3.Dimensions.AddLength"
5982: dimension8 = profile3.Dimensions.AddLength(line4)
5983: stepName = "profile3.Dimensions.AddLength"
5984: dimension9 = profile3.Dimensions.AddLength(line5)
5985: stepName = "profile3.End"
5986: validation10 = profile3.[End](12)
5987: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
5988: stepName = "profile3.Visible"
5989: profile3.Visible = False
5990: stepName = "doc.SetGlobalParameter"
5991: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
5992: stepName = "doc.SetGlobalParameter"
5993: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
5994: stepName = "doc.SetGlobalParameter"
5995: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
5996: stepName = "helpers.BodyVolume"
5997: volume11 = BodyVolume(doc)
5998: stepName = "doc.Models.AddBaseTab"
5999: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
6000: stepName = "helpers.CheckFeature"
6001: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
6002: stepName = "helpers.EdgeAt"
6003: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
6004: stepName = "helpers.FlangeExtent"
6005: extent13 = FlangeExtent(edge12, "offset")
6006: stepName = "helpers.FlangeWidth1"
6007: width114 = FlangeWidth1(edge12, "offset", 0.01, 0.03)
6008: stepName = "helpers.FlangeWidth2"
6009: width215 = FlangeWidth2(edge12, "offset", 0.01, 0.03)
6010: stepName = "helpers.FlangeDiagnostic"
6011: diagnostic16 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
6012: stepName = "helpers.BodyVolume"
6013: volume18 = BodyVolume(doc)
6014: stepName = "model.MultiEdgeFlanges.Add"
6015: array87 = TypedArray("Object", New Object() {edge12})
6016: flange17 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array87, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, extent13, width114, width215, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
6017: stepName = "helpers.CheckFeature"
6018: CheckFeature(doc, flange17, volume18, "add", "model.MultiEdgeFlanges.Add", False)
6019: stepName = "helpers.PartialFlange"
6020: PartialFlange(doc, model, 0.01, -1.0, 0.03)
            Case "S02h"
6022: stepName = "helpers.BasePlane"
6023: plane1 = BasePlane(doc, "XY")
6024: stepName = "doc.ProfileSets.Add"
6025: ps2 = doc.ProfileSets.Add()
6026: stepName = "ps2.Profiles.Add"
6027: profile3 = ps2.Profiles.Add(plane1)
6028: stepName = "profile3.Lines2d.AddBy2Points"
6029: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
6030: stepName = "profile3.Lines2d.AddBy2Points"
6031: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
6032: stepName = "profile3.Lines2d.AddBy2Points"
6033: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
6034: stepName = "profile3.Lines2d.AddBy2Points"
6035: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
6036: stepName = "profile3.Relations2d.AddKeypoint"
6037: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
6038: stepName = "profile3.Relations2d.AddKeypoint"
6039: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
6040: stepName = "profile3.Relations2d.AddKeypoint"
6041: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
6042: stepName = "profile3.Relations2d.AddKeypoint"
6043: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
6044: stepName = "profile3.Relations2d.AddFix"
6045: profile3.Relations2d.AddFix(line4)
6046: stepName = "profile3.Relations2d.AddFix"
6047: profile3.Relations2d.AddFix(line6)
6048: stepName = "profile3.Dimensions.Constraint"
6049: profile3.Dimensions.Constraint = False
6050: stepName = "profile3.Dimensions.AddLength"
6051: dimension8 = profile3.Dimensions.AddLength(line4)
6052: stepName = "profile3.Dimensions.AddLength"
6053: dimension9 = profile3.Dimensions.AddLength(line5)
6054: stepName = "profile3.End"
6055: validation10 = profile3.[End](12)
6056: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
6057: stepName = "profile3.Visible"
6058: profile3.Visible = False
6059: stepName = "doc.SetGlobalParameter"
6060: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
6061: stepName = "doc.SetGlobalParameter"
6062: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
6063: stepName = "doc.SetGlobalParameter"
6064: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
6065: stepName = "helpers.BodyVolume"
6066: volume11 = BodyVolume(doc)
6067: stepName = "doc.Models.AddBaseTab"
6068: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
6069: stepName = "helpers.CheckFeature"
6070: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
6071: stepName = "helpers.EdgeAt"
6072: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
6073: stepName = "helpers.FlangeDiagnostic"
6074: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
6075: stepName = "helpers.BodyVolume"
6076: volume15 = BodyVolume(doc)
6077: stepName = "model.MultiEdgeFlanges.Add"
6078: array88 = TypedArray("Object", New Object() {edge12})
6079: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array88, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
6080: stepName = "helpers.CheckFeature"
6081: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
6082: stepName = "helpers.FlangeRelief"
6083: FlangeRelief(flange14, "default", -1.0, 0.001)
            Case "S03a"
6085: stepName = "helpers.BasePlane"
6086: plane1 = BasePlane(doc, "XY")
6087: stepName = "doc.ProfileSets.Add"
6088: ps2 = doc.ProfileSets.Add()
6089: stepName = "ps2.Profiles.Add"
6090: profile3 = ps2.Profiles.Add(plane1)
6091: stepName = "profile3.Lines2d.AddBy2Points"
6092: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
6093: stepName = "profile3.Lines2d.AddBy2Points"
6094: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
6095: stepName = "profile3.Lines2d.AddBy2Points"
6096: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
6097: stepName = "profile3.Lines2d.AddBy2Points"
6098: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
6099: stepName = "profile3.Relations2d.AddKeypoint"
6100: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
6101: stepName = "profile3.Relations2d.AddKeypoint"
6102: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
6103: stepName = "profile3.Relations2d.AddKeypoint"
6104: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
6105: stepName = "profile3.Relations2d.AddKeypoint"
6106: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
6107: stepName = "profile3.Relations2d.AddFix"
6108: profile3.Relations2d.AddFix(line4)
6109: stepName = "profile3.Relations2d.AddFix"
6110: profile3.Relations2d.AddFix(line6)
6111: stepName = "profile3.Dimensions.Constraint"
6112: profile3.Dimensions.Constraint = False
6113: stepName = "profile3.Dimensions.AddLength"
6114: dimension8 = profile3.Dimensions.AddLength(line4)
6115: stepName = "profile3.Dimensions.AddLength"
6116: dimension9 = profile3.Dimensions.AddLength(line5)
6117: stepName = "profile3.End"
6118: validation10 = profile3.[End](12)
6119: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
6120: stepName = "profile3.Visible"
6121: profile3.Visible = False
6122: stepName = "doc.SetGlobalParameter"
6123: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
6124: stepName = "doc.SetGlobalParameter"
6125: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
6126: stepName = "doc.SetGlobalParameter"
6127: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
6128: stepName = "helpers.BodyVolume"
6129: volume11 = BodyVolume(doc)
6130: stepName = "doc.Models.AddBaseTab"
6131: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
6132: stepName = "helpers.CheckFeature"
6133: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
6134: stepName = "helpers.BodyVolume"
6135: volume12 = BodyVolume(doc)
6136: stepName = "helpers.MultiFlange"
6137: corner13 = MultiFlange(doc, model, "{""edges"":[{""edge"":{""through"":[50,60,2],""dir"":""X""}},{""edge"":{""through"":[100,30,2],""dir"":""Y""}}],""height"":20,""angle"":90,""direction"":""+Z"",""height_datum"":""default"",""bend_position"":""default"",""bend_radius"":1,""corner_relief"":""round"",""corner_relief_size"":4,""corner_gap"":0.5}", 0.002, 0.001, 0.44)
6138: stepName = "helpers.CheckFeature"
6139: CheckFeature(doc, corner13, volume12, "add", "multi-edge flange", False)
            Case "S03b"
6141: stepName = "helpers.BasePlane"
6142: plane1 = BasePlane(doc, "XY")
6143: stepName = "doc.ProfileSets.Add"
6144: ps2 = doc.ProfileSets.Add()
6145: stepName = "ps2.Profiles.Add"
6146: profile3 = ps2.Profiles.Add(plane1)
6147: stepName = "profile3.Lines2d.AddBy2Points"
6148: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
6149: stepName = "profile3.Lines2d.AddBy2Points"
6150: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
6151: stepName = "profile3.Lines2d.AddBy2Points"
6152: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
6153: stepName = "profile3.Lines2d.AddBy2Points"
6154: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
6155: stepName = "profile3.Relations2d.AddKeypoint"
6156: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
6157: stepName = "profile3.Relations2d.AddKeypoint"
6158: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
6159: stepName = "profile3.Relations2d.AddKeypoint"
6160: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
6161: stepName = "profile3.Relations2d.AddKeypoint"
6162: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
6163: stepName = "profile3.Relations2d.AddFix"
6164: profile3.Relations2d.AddFix(line4)
6165: stepName = "profile3.Relations2d.AddFix"
6166: profile3.Relations2d.AddFix(line6)
6167: stepName = "profile3.Dimensions.Constraint"
6168: profile3.Dimensions.Constraint = False
6169: stepName = "profile3.Dimensions.AddLength"
6170: dimension8 = profile3.Dimensions.AddLength(line4)
6171: stepName = "profile3.Dimensions.AddLength"
6172: dimension9 = profile3.Dimensions.AddLength(line5)
6173: stepName = "profile3.End"
6174: validation10 = profile3.[End](12)
6175: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
6176: stepName = "profile3.Visible"
6177: profile3.Visible = False
6178: stepName = "doc.SetGlobalParameter"
6179: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
6180: stepName = "doc.SetGlobalParameter"
6181: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
6182: stepName = "doc.SetGlobalParameter"
6183: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
6184: stepName = "helpers.BodyVolume"
6185: volume11 = BodyVolume(doc)
6186: stepName = "doc.Models.AddBaseTab"
6187: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
6188: stepName = "helpers.CheckFeature"
6189: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
6190: stepName = "helpers.BodyVolume"
6191: volume12 = BodyVolume(doc)
6192: stepName = "helpers.MultiFlange"
6193: corner13 = MultiFlange(doc, model, "{""edges"":[{""edge"":{""through"":[50,60,2],""dir"":""X""}},{""edge"":{""through"":[100,30,2],""dir"":""Y""}}],""height"":20,""angle"":90,""direction"":""+Z"",""height_datum"":""default"",""bend_position"":""default"",""bend_radius"":1,""corner_relief"":""square"",""corner_relief_size"":4,""corner_gap"":0.5}", 0.002, 0.001, 0.44)
6194: stepName = "helpers.CheckFeature"
6195: CheckFeature(doc, corner13, volume12, "add", "multi-edge flange", False)
            Case "S03c"
6197: stepName = "helpers.BasePlane"
6198: plane1 = BasePlane(doc, "XY")
6199: stepName = "doc.ProfileSets.Add"
6200: ps2 = doc.ProfileSets.Add()
6201: stepName = "ps2.Profiles.Add"
6202: profile3 = ps2.Profiles.Add(plane1)
6203: stepName = "profile3.Lines2d.AddBy2Points"
6204: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
6205: stepName = "profile3.Lines2d.AddBy2Points"
6206: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
6207: stepName = "profile3.Lines2d.AddBy2Points"
6208: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
6209: stepName = "profile3.Lines2d.AddBy2Points"
6210: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
6211: stepName = "profile3.Relations2d.AddKeypoint"
6212: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
6213: stepName = "profile3.Relations2d.AddKeypoint"
6214: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
6215: stepName = "profile3.Relations2d.AddKeypoint"
6216: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
6217: stepName = "profile3.Relations2d.AddKeypoint"
6218: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
6219: stepName = "profile3.Relations2d.AddFix"
6220: profile3.Relations2d.AddFix(line4)
6221: stepName = "profile3.Relations2d.AddFix"
6222: profile3.Relations2d.AddFix(line6)
6223: stepName = "profile3.Dimensions.Constraint"
6224: profile3.Dimensions.Constraint = False
6225: stepName = "profile3.Dimensions.AddLength"
6226: dimension8 = profile3.Dimensions.AddLength(line4)
6227: stepName = "profile3.Dimensions.AddLength"
6228: dimension9 = profile3.Dimensions.AddLength(line5)
6229: stepName = "profile3.End"
6230: validation10 = profile3.[End](12)
6231: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
6232: stepName = "profile3.Visible"
6233: profile3.Visible = False
6234: stepName = "doc.SetGlobalParameter"
6235: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
6236: stepName = "doc.SetGlobalParameter"
6237: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
6238: stepName = "doc.SetGlobalParameter"
6239: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
6240: stepName = "helpers.BodyVolume"
6241: volume11 = BodyVolume(doc)
6242: stepName = "doc.Models.AddBaseTab"
6243: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
6244: stepName = "helpers.CheckFeature"
6245: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
6246: stepName = "helpers.BodyVolume"
6247: volume12 = BodyVolume(doc)
6248: stepName = "helpers.MultiFlange"
6249: corner13 = MultiFlange(doc, model, "{""edges"":[{""edge"":{""through"":[50,60,2],""dir"":""X""}},{""edge"":{""through"":[100,30,2],""dir"":""Y""}}],""height"":20,""angle"":90,""direction"":""+Z"",""height_datum"":""default"",""bend_position"":""default"",""bend_radius"":1,""corner_relief"":""tear"",""corner_relief_size"":4,""corner_gap"":0.5}", 0.002, 0.001, 0.44)
6250: stepName = "helpers.CheckFeature"
6251: CheckFeature(doc, corner13, volume12, "add", "multi-edge flange", False)
            Case "S03d"
6253: stepName = "helpers.BasePlane"
6254: plane1 = BasePlane(doc, "XY")
6255: stepName = "doc.ProfileSets.Add"
6256: ps2 = doc.ProfileSets.Add()
6257: stepName = "ps2.Profiles.Add"
6258: profile3 = ps2.Profiles.Add(plane1)
6259: stepName = "profile3.Lines2d.AddBy2Points"
6260: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
6261: stepName = "profile3.Lines2d.AddBy2Points"
6262: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
6263: stepName = "profile3.Lines2d.AddBy2Points"
6264: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
6265: stepName = "profile3.Lines2d.AddBy2Points"
6266: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
6267: stepName = "profile3.Relations2d.AddKeypoint"
6268: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
6269: stepName = "profile3.Relations2d.AddKeypoint"
6270: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
6271: stepName = "profile3.Relations2d.AddKeypoint"
6272: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
6273: stepName = "profile3.Relations2d.AddKeypoint"
6274: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
6275: stepName = "profile3.Relations2d.AddFix"
6276: profile3.Relations2d.AddFix(line4)
6277: stepName = "profile3.Relations2d.AddFix"
6278: profile3.Relations2d.AddFix(line6)
6279: stepName = "profile3.Dimensions.Constraint"
6280: profile3.Dimensions.Constraint = False
6281: stepName = "profile3.Dimensions.AddLength"
6282: dimension8 = profile3.Dimensions.AddLength(line4)
6283: stepName = "profile3.Dimensions.AddLength"
6284: dimension9 = profile3.Dimensions.AddLength(line5)
6285: stepName = "profile3.End"
6286: validation10 = profile3.[End](12)
6287: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
6288: stepName = "profile3.Visible"
6289: profile3.Visible = False
6290: stepName = "doc.SetGlobalParameter"
6291: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
6292: stepName = "doc.SetGlobalParameter"
6293: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
6294: stepName = "doc.SetGlobalParameter"
6295: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
6296: stepName = "helpers.BodyVolume"
6297: volume11 = BodyVolume(doc)
6298: stepName = "doc.Models.AddBaseTab"
6299: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
6300: stepName = "helpers.CheckFeature"
6301: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
6302: stepName = "helpers.BodyVolume"
6303: volume12 = BodyVolume(doc)
6304: stepName = "helpers.MultiFlange"
6305: corner13 = MultiFlange(doc, model, "{""edges"":[{""edge"":{""through"":[50,60,2],""dir"":""X""}},{""edge"":{""through"":[100,30,2],""dir"":""Y""}}],""height"":20,""angle"":90,""direction"":""+Z"",""height_datum"":""default"",""bend_position"":""default"",""bend_radius"":1,""corner_relief"":""round"",""corner_relief_size"":5,""corner_gap"":0.5}", 0.002, 0.001, 0.44)
6306: stepName = "helpers.CheckFeature"
6307: CheckFeature(doc, corner13, volume12, "add", "multi-edge flange", False)
            Case "S03e"
6309: stepName = "helpers.BasePlane"
6310: plane1 = BasePlane(doc, "XY")
6311: stepName = "doc.ProfileSets.Add"
6312: ps2 = doc.ProfileSets.Add()
6313: stepName = "ps2.Profiles.Add"
6314: profile3 = ps2.Profiles.Add(plane1)
6315: stepName = "profile3.Lines2d.AddBy2Points"
6316: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
6317: stepName = "profile3.Lines2d.AddBy2Points"
6318: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
6319: stepName = "profile3.Lines2d.AddBy2Points"
6320: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
6321: stepName = "profile3.Lines2d.AddBy2Points"
6322: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
6323: stepName = "profile3.Relations2d.AddKeypoint"
6324: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
6325: stepName = "profile3.Relations2d.AddKeypoint"
6326: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
6327: stepName = "profile3.Relations2d.AddKeypoint"
6328: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
6329: stepName = "profile3.Relations2d.AddKeypoint"
6330: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
6331: stepName = "profile3.Relations2d.AddFix"
6332: profile3.Relations2d.AddFix(line4)
6333: stepName = "profile3.Relations2d.AddFix"
6334: profile3.Relations2d.AddFix(line6)
6335: stepName = "profile3.Dimensions.Constraint"
6336: profile3.Dimensions.Constraint = False
6337: stepName = "profile3.Dimensions.AddLength"
6338: dimension8 = profile3.Dimensions.AddLength(line4)
6339: stepName = "profile3.Dimensions.AddLength"
6340: dimension9 = profile3.Dimensions.AddLength(line5)
6341: stepName = "profile3.End"
6342: validation10 = profile3.[End](12)
6343: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
6344: stepName = "profile3.Visible"
6345: profile3.Visible = False
6346: stepName = "doc.SetGlobalParameter"
6347: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
6348: stepName = "doc.SetGlobalParameter"
6349: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
6350: stepName = "doc.SetGlobalParameter"
6351: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
6352: stepName = "helpers.BodyVolume"
6353: volume11 = BodyVolume(doc)
6354: stepName = "doc.Models.AddBaseTab"
6355: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
6356: stepName = "helpers.CheckFeature"
6357: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
6358: stepName = "helpers.BodyVolume"
6359: volume12 = BodyVolume(doc)
6360: stepName = "helpers.MultiFlange"
6361: corner13 = MultiFlange(doc, model, "{""edges"":[{""edge"":{""through"":[50,60,2],""dir"":""X""}},{""edge"":{""through"":[100,30,2],""dir"":""Y""}}],""height"":20,""angle"":90,""direction"":""+Z"",""height_datum"":""default"",""bend_position"":""default"",""bend_radius"":1,""corner_relief"":""round"",""corner_relief_size"":4,""corner_gap"":0.8}", 0.002, 0.001, 0.44)
6362: stepName = "helpers.CheckFeature"
6363: CheckFeature(doc, corner13, volume12, "add", "multi-edge flange", False)
            Case "S04a"
6365: stepName = "helpers.BasePlane"
6366: plane1 = BasePlane(doc, "XY")
6367: stepName = "doc.ProfileSets.Add"
6368: ps2 = doc.ProfileSets.Add()
6369: stepName = "ps2.Profiles.Add"
6370: profile3 = ps2.Profiles.Add(plane1)
6371: stepName = "profile3.Lines2d.AddBy2Points"
6372: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
6373: stepName = "profile3.Lines2d.AddBy2Points"
6374: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
6375: stepName = "profile3.Lines2d.AddBy2Points"
6376: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
6377: stepName = "profile3.Lines2d.AddBy2Points"
6378: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
6379: stepName = "profile3.Relations2d.AddKeypoint"
6380: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
6381: stepName = "profile3.Relations2d.AddKeypoint"
6382: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
6383: stepName = "profile3.Relations2d.AddKeypoint"
6384: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
6385: stepName = "profile3.Relations2d.AddKeypoint"
6386: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
6387: stepName = "profile3.Relations2d.AddFix"
6388: profile3.Relations2d.AddFix(line4)
6389: stepName = "profile3.Relations2d.AddFix"
6390: profile3.Relations2d.AddFix(line6)
6391: stepName = "profile3.Dimensions.Constraint"
6392: profile3.Dimensions.Constraint = False
6393: stepName = "profile3.Dimensions.AddLength"
6394: dimension8 = profile3.Dimensions.AddLength(line4)
6395: stepName = "profile3.Dimensions.AddLength"
6396: dimension9 = profile3.Dimensions.AddLength(line5)
6397: stepName = "profile3.End"
6398: validation10 = profile3.[End](12)
6399: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
6400: stepName = "profile3.Visible"
6401: profile3.Visible = False
6402: stepName = "doc.SetGlobalParameter"
6403: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
6404: stepName = "doc.SetGlobalParameter"
6405: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
6406: stepName = "doc.SetGlobalParameter"
6407: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
6408: stepName = "helpers.BodyVolume"
6409: volume11 = BodyVolume(doc)
6410: stepName = "doc.Models.AddBaseTab"
6411: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
6412: stepName = "helpers.CheckFeature"
6413: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
6414: stepName = "helpers.EdgeAt"
6415: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
6416: stepName = "helpers.FlangeDiagnostic"
6417: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
6418: stepName = "helpers.BodyVolume"
6419: volume15 = BodyVolume(doc)
6420: stepName = "model.MultiEdgeFlanges.Add"
6421: array89 = TypedArray("Object", New Object() {edge12})
6422: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array89, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
6423: stepName = "helpers.CheckFeature"
6424: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
6425: stepName = "helpers.BodyVolume"
6426: volume16 = BodyVolume(doc)
6427: stepName = "helpers.MakeHem"
6428: hem17 = MakeHem(doc, model, "single", "-Y", 0.001, 0.008, 0.002, 0.44)
6429: stepName = "helpers.CheckFeature"
6430: CheckFeature(doc, hem17, volume16, "add", "hem", False)
            Case "S04b"
6432: stepName = "helpers.BasePlane"
6433: plane1 = BasePlane(doc, "XY")
6434: stepName = "doc.ProfileSets.Add"
6435: ps2 = doc.ProfileSets.Add()
6436: stepName = "ps2.Profiles.Add"
6437: profile3 = ps2.Profiles.Add(plane1)
6438: stepName = "profile3.Lines2d.AddBy2Points"
6439: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
6440: stepName = "profile3.Lines2d.AddBy2Points"
6441: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
6442: stepName = "profile3.Lines2d.AddBy2Points"
6443: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
6444: stepName = "profile3.Lines2d.AddBy2Points"
6445: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
6446: stepName = "profile3.Relations2d.AddKeypoint"
6447: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
6448: stepName = "profile3.Relations2d.AddKeypoint"
6449: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
6450: stepName = "profile3.Relations2d.AddKeypoint"
6451: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
6452: stepName = "profile3.Relations2d.AddKeypoint"
6453: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
6454: stepName = "profile3.Relations2d.AddFix"
6455: profile3.Relations2d.AddFix(line4)
6456: stepName = "profile3.Relations2d.AddFix"
6457: profile3.Relations2d.AddFix(line6)
6458: stepName = "profile3.Dimensions.Constraint"
6459: profile3.Dimensions.Constraint = False
6460: stepName = "profile3.Dimensions.AddLength"
6461: dimension8 = profile3.Dimensions.AddLength(line4)
6462: stepName = "profile3.Dimensions.AddLength"
6463: dimension9 = profile3.Dimensions.AddLength(line5)
6464: stepName = "profile3.End"
6465: validation10 = profile3.[End](12)
6466: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
6467: stepName = "profile3.Visible"
6468: profile3.Visible = False
6469: stepName = "doc.SetGlobalParameter"
6470: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
6471: stepName = "doc.SetGlobalParameter"
6472: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
6473: stepName = "doc.SetGlobalParameter"
6474: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
6475: stepName = "helpers.BodyVolume"
6476: volume11 = BodyVolume(doc)
6477: stepName = "doc.Models.AddBaseTab"
6478: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
6479: stepName = "helpers.CheckFeature"
6480: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
6481: stepName = "helpers.EdgeAt"
6482: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
6483: stepName = "helpers.FlangeDiagnostic"
6484: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
6485: stepName = "helpers.BodyVolume"
6486: volume15 = BodyVolume(doc)
6487: stepName = "model.MultiEdgeFlanges.Add"
6488: array90 = TypedArray("Object", New Object() {edge12})
6489: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array90, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
6490: stepName = "helpers.CheckFeature"
6491: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
6492: stepName = "helpers.BodyVolume"
6493: volume16 = BodyVolume(doc)
6494: stepName = "helpers.MakeHem"
6495: hem17 = MakeHem(doc, model, "single", "-Y", 0.0015, 0.008, 0.002, 0.44)
6496: stepName = "helpers.CheckFeature"
6497: CheckFeature(doc, hem17, volume16, "add", "hem", False)
            Case "S04c"
6499: stepName = "helpers.BasePlane"
6500: plane1 = BasePlane(doc, "XY")
6501: stepName = "doc.ProfileSets.Add"
6502: ps2 = doc.ProfileSets.Add()
6503: stepName = "ps2.Profiles.Add"
6504: profile3 = ps2.Profiles.Add(plane1)
6505: stepName = "profile3.Lines2d.AddBy2Points"
6506: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
6507: stepName = "profile3.Lines2d.AddBy2Points"
6508: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
6509: stepName = "profile3.Lines2d.AddBy2Points"
6510: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
6511: stepName = "profile3.Lines2d.AddBy2Points"
6512: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
6513: stepName = "profile3.Relations2d.AddKeypoint"
6514: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
6515: stepName = "profile3.Relations2d.AddKeypoint"
6516: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
6517: stepName = "profile3.Relations2d.AddKeypoint"
6518: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
6519: stepName = "profile3.Relations2d.AddKeypoint"
6520: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
6521: stepName = "profile3.Relations2d.AddFix"
6522: profile3.Relations2d.AddFix(line4)
6523: stepName = "profile3.Relations2d.AddFix"
6524: profile3.Relations2d.AddFix(line6)
6525: stepName = "profile3.Dimensions.Constraint"
6526: profile3.Dimensions.Constraint = False
6527: stepName = "profile3.Dimensions.AddLength"
6528: dimension8 = profile3.Dimensions.AddLength(line4)
6529: stepName = "profile3.Dimensions.AddLength"
6530: dimension9 = profile3.Dimensions.AddLength(line5)
6531: stepName = "profile3.End"
6532: validation10 = profile3.[End](12)
6533: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
6534: stepName = "profile3.Visible"
6535: profile3.Visible = False
6536: stepName = "doc.SetGlobalParameter"
6537: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
6538: stepName = "doc.SetGlobalParameter"
6539: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
6540: stepName = "doc.SetGlobalParameter"
6541: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
6542: stepName = "helpers.BodyVolume"
6543: volume11 = BodyVolume(doc)
6544: stepName = "doc.Models.AddBaseTab"
6545: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
6546: stepName = "helpers.CheckFeature"
6547: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
6548: stepName = "helpers.EdgeAt"
6549: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
6550: stepName = "helpers.FlangeDiagnostic"
6551: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
6552: stepName = "helpers.BodyVolume"
6553: volume15 = BodyVolume(doc)
6554: stepName = "model.MultiEdgeFlanges.Add"
6555: array91 = TypedArray("Object", New Object() {edge12})
6556: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array91, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
6557: stepName = "helpers.CheckFeature"
6558: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
6559: stepName = "helpers.BodyVolume"
6560: volume16 = BodyVolume(doc)
6561: stepName = "helpers.MakeHem"
6562: hem17 = MakeHem(doc, model, "double", "-Y", -1.0, -1.0, 0.002, 0.44)
6563: stepName = "helpers.CheckFeature"
6564: CheckFeature(doc, hem17, volume16, "add", "hem", False)
            Case "S04d"
6566: stepName = "helpers.BasePlane"
6567: plane1 = BasePlane(doc, "XY")
6568: stepName = "doc.ProfileSets.Add"
6569: ps2 = doc.ProfileSets.Add()
6570: stepName = "ps2.Profiles.Add"
6571: profile3 = ps2.Profiles.Add(plane1)
6572: stepName = "profile3.Lines2d.AddBy2Points"
6573: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
6574: stepName = "profile3.Lines2d.AddBy2Points"
6575: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
6576: stepName = "profile3.Lines2d.AddBy2Points"
6577: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
6578: stepName = "profile3.Lines2d.AddBy2Points"
6579: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
6580: stepName = "profile3.Relations2d.AddKeypoint"
6581: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
6582: stepName = "profile3.Relations2d.AddKeypoint"
6583: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
6584: stepName = "profile3.Relations2d.AddKeypoint"
6585: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
6586: stepName = "profile3.Relations2d.AddKeypoint"
6587: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
6588: stepName = "profile3.Relations2d.AddFix"
6589: profile3.Relations2d.AddFix(line4)
6590: stepName = "profile3.Relations2d.AddFix"
6591: profile3.Relations2d.AddFix(line6)
6592: stepName = "profile3.Dimensions.Constraint"
6593: profile3.Dimensions.Constraint = False
6594: stepName = "profile3.Dimensions.AddLength"
6595: dimension8 = profile3.Dimensions.AddLength(line4)
6596: stepName = "profile3.Dimensions.AddLength"
6597: dimension9 = profile3.Dimensions.AddLength(line5)
6598: stepName = "profile3.End"
6599: validation10 = profile3.[End](12)
6600: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
6601: stepName = "profile3.Visible"
6602: profile3.Visible = False
6603: stepName = "doc.SetGlobalParameter"
6604: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
6605: stepName = "doc.SetGlobalParameter"
6606: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
6607: stepName = "doc.SetGlobalParameter"
6608: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
6609: stepName = "helpers.BodyVolume"
6610: volume11 = BodyVolume(doc)
6611: stepName = "doc.Models.AddBaseTab"
6612: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
6613: stepName = "helpers.CheckFeature"
6614: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
6615: stepName = "helpers.EdgeAt"
6616: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
6617: stepName = "helpers.FlangeDiagnostic"
6618: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
6619: stepName = "helpers.BodyVolume"
6620: volume15 = BodyVolume(doc)
6621: stepName = "model.MultiEdgeFlanges.Add"
6622: array92 = TypedArray("Object", New Object() {edge12})
6623: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array92, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
6624: stepName = "helpers.CheckFeature"
6625: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
6626: stepName = "helpers.BodyVolume"
6627: volume16 = BodyVolume(doc)
6628: stepName = "helpers.MakeHem"
6629: hem17 = MakeHem(doc, model, "teardrop", "-Y", -1.0, -1.0, 0.002, 0.44)
6630: stepName = "helpers.CheckFeature"
6631: CheckFeature(doc, hem17, volume16, "add", "hem", False)
            Case "S04e"
6633: stepName = "helpers.BasePlane"
6634: plane1 = BasePlane(doc, "XY")
6635: stepName = "doc.ProfileSets.Add"
6636: ps2 = doc.ProfileSets.Add()
6637: stepName = "ps2.Profiles.Add"
6638: profile3 = ps2.Profiles.Add(plane1)
6639: stepName = "profile3.Lines2d.AddBy2Points"
6640: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
6641: stepName = "profile3.Lines2d.AddBy2Points"
6642: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
6643: stepName = "profile3.Lines2d.AddBy2Points"
6644: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
6645: stepName = "profile3.Lines2d.AddBy2Points"
6646: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
6647: stepName = "profile3.Relations2d.AddKeypoint"
6648: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
6649: stepName = "profile3.Relations2d.AddKeypoint"
6650: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
6651: stepName = "profile3.Relations2d.AddKeypoint"
6652: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
6653: stepName = "profile3.Relations2d.AddKeypoint"
6654: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
6655: stepName = "profile3.Relations2d.AddFix"
6656: profile3.Relations2d.AddFix(line4)
6657: stepName = "profile3.Relations2d.AddFix"
6658: profile3.Relations2d.AddFix(line6)
6659: stepName = "profile3.Dimensions.Constraint"
6660: profile3.Dimensions.Constraint = False
6661: stepName = "profile3.Dimensions.AddLength"
6662: dimension8 = profile3.Dimensions.AddLength(line4)
6663: stepName = "profile3.Dimensions.AddLength"
6664: dimension9 = profile3.Dimensions.AddLength(line5)
6665: stepName = "profile3.End"
6666: validation10 = profile3.[End](12)
6667: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
6668: stepName = "profile3.Visible"
6669: profile3.Visible = False
6670: stepName = "doc.SetGlobalParameter"
6671: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
6672: stepName = "doc.SetGlobalParameter"
6673: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
6674: stepName = "doc.SetGlobalParameter"
6675: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
6676: stepName = "helpers.BodyVolume"
6677: volume11 = BodyVolume(doc)
6678: stepName = "doc.Models.AddBaseTab"
6679: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
6680: stepName = "helpers.CheckFeature"
6681: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
6682: stepName = "helpers.EdgeAt"
6683: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
6684: stepName = "helpers.FlangeDiagnostic"
6685: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
6686: stepName = "helpers.BodyVolume"
6687: volume15 = BodyVolume(doc)
6688: stepName = "model.MultiEdgeFlanges.Add"
6689: array93 = TypedArray("Object", New Object() {edge12})
6690: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array93, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
6691: stepName = "helpers.CheckFeature"
6692: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
6693: stepName = "helpers.BodyVolume"
6694: volume16 = BodyVolume(doc)
6695: stepName = "helpers.MakeHem"
6696: hem17 = MakeHem(doc, model, "rolled", "-Y", -1.0, -1.0, 0.002, 0.44)
6697: stepName = "helpers.CheckFeature"
6698: CheckFeature(doc, hem17, volume16, "add", "hem", False)
            Case "S04f"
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
6756: array94 = TypedArray("Object", New Object() {edge12})
6757: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array94, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
6758: stepName = "helpers.CheckFeature"
6759: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
6760: stepName = "helpers.BodyVolume"
6761: volume16 = BodyVolume(doc)
6762: stepName = "helpers.MakeHem"
6763: hem17 = MakeHem(doc, model, "single", "+Y", 0.001, 0.008, 0.002, 0.44)
6764: stepName = "helpers.CheckFeature"
6765: CheckFeature(doc, hem17, volume16, "add", "hem", False)
            Case "S04g"
6767: stepName = "helpers.BasePlane"
6768: plane1 = BasePlane(doc, "XY")
6769: stepName = "doc.ProfileSets.Add"
6770: ps2 = doc.ProfileSets.Add()
6771: stepName = "ps2.Profiles.Add"
6772: profile3 = ps2.Profiles.Add(plane1)
6773: stepName = "profile3.Lines2d.AddBy2Points"
6774: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
6775: stepName = "profile3.Lines2d.AddBy2Points"
6776: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
6777: stepName = "profile3.Lines2d.AddBy2Points"
6778: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
6779: stepName = "profile3.Lines2d.AddBy2Points"
6780: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
6781: stepName = "profile3.Relations2d.AddKeypoint"
6782: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
6783: stepName = "profile3.Relations2d.AddKeypoint"
6784: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
6785: stepName = "profile3.Relations2d.AddKeypoint"
6786: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
6787: stepName = "profile3.Relations2d.AddKeypoint"
6788: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
6789: stepName = "profile3.Relations2d.AddFix"
6790: profile3.Relations2d.AddFix(line4)
6791: stepName = "profile3.Relations2d.AddFix"
6792: profile3.Relations2d.AddFix(line6)
6793: stepName = "profile3.Dimensions.Constraint"
6794: profile3.Dimensions.Constraint = False
6795: stepName = "profile3.Dimensions.AddLength"
6796: dimension8 = profile3.Dimensions.AddLength(line4)
6797: stepName = "profile3.Dimensions.AddLength"
6798: dimension9 = profile3.Dimensions.AddLength(line5)
6799: stepName = "profile3.End"
6800: validation10 = profile3.[End](12)
6801: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
6802: stepName = "profile3.Visible"
6803: profile3.Visible = False
6804: stepName = "doc.SetGlobalParameter"
6805: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
6806: stepName = "doc.SetGlobalParameter"
6807: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
6808: stepName = "doc.SetGlobalParameter"
6809: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
6810: stepName = "helpers.BodyVolume"
6811: volume11 = BodyVolume(doc)
6812: stepName = "doc.Models.AddBaseTab"
6813: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
6814: stepName = "helpers.CheckFeature"
6815: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
6816: stepName = "helpers.EdgeAt"
6817: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
6818: stepName = "helpers.FlangeDiagnostic"
6819: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
6820: stepName = "helpers.BodyVolume"
6821: volume15 = BodyVolume(doc)
6822: stepName = "model.MultiEdgeFlanges.Add"
6823: array95 = TypedArray("Object", New Object() {edge12})
6824: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array95, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
6825: stepName = "helpers.CheckFeature"
6826: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
6827: stepName = "helpers.BodyVolume"
6828: volume16 = BodyVolume(doc)
6829: stepName = "helpers.MakeHem"
6830: hem17 = MakeHem(doc, model, "single", "-Y", 0.001, 0.012, 0.002, 0.44)
6831: stepName = "helpers.CheckFeature"
6832: CheckFeature(doc, hem17, volume16, "add", "hem", False)
            Case "S05a"
6834: stepName = "helpers.BasePlane"
6835: plane1 = BasePlane(doc, "XY")
6836: stepName = "doc.ProfileSets.Add"
6837: ps2 = doc.ProfileSets.Add()
6838: stepName = "ps2.Profiles.Add"
6839: profile3 = ps2.Profiles.Add(plane1)
6840: stepName = "profile3.Lines2d.AddBy2Points"
6841: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
6842: stepName = "profile3.Lines2d.AddBy2Points"
6843: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
6844: stepName = "profile3.Lines2d.AddBy2Points"
6845: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
6846: stepName = "profile3.Lines2d.AddBy2Points"
6847: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
6848: stepName = "profile3.Relations2d.AddKeypoint"
6849: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
6850: stepName = "profile3.Relations2d.AddKeypoint"
6851: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
6852: stepName = "profile3.Relations2d.AddKeypoint"
6853: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
6854: stepName = "profile3.Relations2d.AddKeypoint"
6855: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
6856: stepName = "profile3.Relations2d.AddFix"
6857: profile3.Relations2d.AddFix(line4)
6858: stepName = "profile3.Relations2d.AddFix"
6859: profile3.Relations2d.AddFix(line6)
6860: stepName = "profile3.Dimensions.Constraint"
6861: profile3.Dimensions.Constraint = False
6862: stepName = "profile3.Dimensions.AddLength"
6863: dimension8 = profile3.Dimensions.AddLength(line4)
6864: stepName = "profile3.Dimensions.AddLength"
6865: dimension9 = profile3.Dimensions.AddLength(line5)
6866: stepName = "profile3.End"
6867: validation10 = profile3.[End](12)
6868: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
6869: stepName = "profile3.Visible"
6870: profile3.Visible = False
6871: stepName = "doc.SetGlobalParameter"
6872: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
6873: stepName = "doc.SetGlobalParameter"
6874: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
6875: stepName = "doc.SetGlobalParameter"
6876: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
6877: stepName = "helpers.BodyVolume"
6878: volume11 = BodyVolume(doc)
6879: stepName = "doc.Models.AddBaseTab"
6880: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
6881: stepName = "helpers.CheckFeature"
6882: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
6883: stepName = "helpers.BodyVolume"
6884: volume12 = BodyVolume(doc)
6885: stepName = "helpers.MultiFlange"
6886: corner13 = MultiFlange(doc, model, "{""edges"":[{""edge"":{""through"":[50,60,2],""dir"":""X""}},{""edge"":{""through"":[100,30,2],""dir"":""Y""}}],""height"":20,""angle"":90,""direction"":""+Z"",""height_datum"":""default"",""bend_position"":""default"",""bend_radius"":1,""corner_relief"":""round"",""corner_relief_size"":4,""corner_gap"":0.5}", 0.002, 0.001, 0.44)
6887: stepName = "helpers.CheckFeature"
6888: CheckFeature(doc, corner13, volume12, "add", "multi-edge flange", False)
6889: stepName = "helpers.MakeFlatPattern"
6890: MakeFlatPattern(doc, model)
            Case "S06a"
6892: stepName = "helpers.BasePlane"
6893: plane1 = BasePlane(doc, "XY")
6894: stepName = "doc.ProfileSets.Add"
6895: ps2 = doc.ProfileSets.Add()
6896: stepName = "ps2.Profiles.Add"
6897: profile3 = ps2.Profiles.Add(plane1)
6898: stepName = "profile3.Lines2d.AddBy2Points"
6899: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
6900: stepName = "profile3.Lines2d.AddBy2Points"
6901: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
6902: stepName = "profile3.Lines2d.AddBy2Points"
6903: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
6904: stepName = "profile3.Lines2d.AddBy2Points"
6905: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
6906: stepName = "profile3.Relations2d.AddKeypoint"
6907: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
6908: stepName = "profile3.Relations2d.AddKeypoint"
6909: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
6910: stepName = "profile3.Relations2d.AddKeypoint"
6911: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
6912: stepName = "profile3.Relations2d.AddKeypoint"
6913: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
6914: stepName = "profile3.Relations2d.AddFix"
6915: profile3.Relations2d.AddFix(line4)
6916: stepName = "profile3.Relations2d.AddFix"
6917: profile3.Relations2d.AddFix(line6)
6918: stepName = "profile3.Dimensions.Constraint"
6919: profile3.Dimensions.Constraint = False
6920: stepName = "profile3.Dimensions.AddLength"
6921: dimension8 = profile3.Dimensions.AddLength(line4)
6922: stepName = "profile3.Dimensions.AddLength"
6923: dimension9 = profile3.Dimensions.AddLength(line5)
6924: stepName = "profile3.End"
6925: validation10 = profile3.[End](12)
6926: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
6927: stepName = "profile3.Visible"
6928: profile3.Visible = False
6929: stepName = "doc.SetGlobalParameter"
6930: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
6931: stepName = "doc.SetGlobalParameter"
6932: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
6933: stepName = "doc.SetGlobalParameter"
6934: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
6935: stepName = "helpers.BodyVolume"
6936: volume11 = BodyVolume(doc)
6937: stepName = "doc.Models.AddBaseTab"
6938: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
6939: stepName = "helpers.CheckFeature"
6940: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
6941: stepName = "helpers.EdgeAt"
6942: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
6943: stepName = "helpers.FlangeDiagnostic"
6944: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
6945: stepName = "helpers.BodyVolume"
6946: volume15 = BodyVolume(doc)
6947: stepName = "model.MultiEdgeFlanges.Add"
6948: array96 = TypedArray("Object", New Object() {edge12})
6949: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array96, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), ApiConstant("FlangeFeatureConstants", "seFlangeBendReliefRound"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
6950: stepName = "helpers.CheckFeature"
6951: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
6952: stepName = "helpers.FlangeRelief"
6953: FlangeRelief(flange14, "round", 0.003, -1.0)
            Case "S06b"
6955: stepName = "helpers.BasePlane"
6956: plane1 = BasePlane(doc, "XY")
6957: stepName = "doc.ProfileSets.Add"
6958: ps2 = doc.ProfileSets.Add()
6959: stepName = "ps2.Profiles.Add"
6960: profile3 = ps2.Profiles.Add(plane1)
6961: stepName = "profile3.Lines2d.AddBy2Points"
6962: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
6963: stepName = "profile3.Lines2d.AddBy2Points"
6964: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
6965: stepName = "profile3.Lines2d.AddBy2Points"
6966: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
6967: stepName = "profile3.Lines2d.AddBy2Points"
6968: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
6969: stepName = "profile3.Relations2d.AddKeypoint"
6970: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
6971: stepName = "profile3.Relations2d.AddKeypoint"
6972: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
6973: stepName = "profile3.Relations2d.AddKeypoint"
6974: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
6975: stepName = "profile3.Relations2d.AddKeypoint"
6976: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
6977: stepName = "profile3.Relations2d.AddFix"
6978: profile3.Relations2d.AddFix(line4)
6979: stepName = "profile3.Relations2d.AddFix"
6980: profile3.Relations2d.AddFix(line6)
6981: stepName = "profile3.Dimensions.Constraint"
6982: profile3.Dimensions.Constraint = False
6983: stepName = "profile3.Dimensions.AddLength"
6984: dimension8 = profile3.Dimensions.AddLength(line4)
6985: stepName = "profile3.Dimensions.AddLength"
6986: dimension9 = profile3.Dimensions.AddLength(line5)
6987: stepName = "profile3.End"
6988: validation10 = profile3.[End](12)
6989: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
6990: stepName = "profile3.Visible"
6991: profile3.Visible = False
6992: stepName = "doc.SetGlobalParameter"
6993: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
6994: stepName = "doc.SetGlobalParameter"
6995: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
6996: stepName = "doc.SetGlobalParameter"
6997: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
6998: stepName = "helpers.BodyVolume"
6999: volume11 = BodyVolume(doc)
7000: stepName = "doc.Models.AddBaseTab"
7001: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
7002: stepName = "helpers.CheckFeature"
7003: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
7004: stepName = "helpers.EdgeAt"
7005: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
7006: stepName = "helpers.FlangeDiagnostic"
7007: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
7008: stepName = "helpers.BodyVolume"
7009: volume15 = BodyVolume(doc)
7010: stepName = "model.MultiEdgeFlanges.Add"
7011: array97 = TypedArray("Object", New Object() {edge12})
7012: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array97, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
7013: stepName = "helpers.CheckFeature"
7014: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
7015: stepName = "helpers.FlangeRelief"
7016: FlangeRelief(flange14, "straight", 0.003, -1.0)
            Case "S06c"
7018: stepName = "helpers.BasePlane"
7019: plane1 = BasePlane(doc, "XY")
7020: stepName = "doc.ProfileSets.Add"
7021: ps2 = doc.ProfileSets.Add()
7022: stepName = "ps2.Profiles.Add"
7023: profile3 = ps2.Profiles.Add(plane1)
7024: stepName = "profile3.Lines2d.AddBy2Points"
7025: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
7026: stepName = "profile3.Lines2d.AddBy2Points"
7027: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
7028: stepName = "profile3.Lines2d.AddBy2Points"
7029: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
7030: stepName = "profile3.Lines2d.AddBy2Points"
7031: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
7032: stepName = "profile3.Relations2d.AddKeypoint"
7033: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
7034: stepName = "profile3.Relations2d.AddKeypoint"
7035: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
7036: stepName = "profile3.Relations2d.AddKeypoint"
7037: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
7038: stepName = "profile3.Relations2d.AddKeypoint"
7039: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
7040: stepName = "profile3.Relations2d.AddFix"
7041: profile3.Relations2d.AddFix(line4)
7042: stepName = "profile3.Relations2d.AddFix"
7043: profile3.Relations2d.AddFix(line6)
7044: stepName = "profile3.Dimensions.Constraint"
7045: profile3.Dimensions.Constraint = False
7046: stepName = "profile3.Dimensions.AddLength"
7047: dimension8 = profile3.Dimensions.AddLength(line4)
7048: stepName = "profile3.Dimensions.AddLength"
7049: dimension9 = profile3.Dimensions.AddLength(line5)
7050: stepName = "profile3.End"
7051: validation10 = profile3.[End](12)
7052: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
7053: stepName = "profile3.Visible"
7054: profile3.Visible = False
7055: stepName = "doc.SetGlobalParameter"
7056: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
7057: stepName = "doc.SetGlobalParameter"
7058: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
7059: stepName = "doc.SetGlobalParameter"
7060: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
7061: stepName = "helpers.BodyVolume"
7062: volume11 = BodyVolume(doc)
7063: stepName = "doc.Models.AddBaseTab"
7064: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
7065: stepName = "helpers.CheckFeature"
7066: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
7067: stepName = "helpers.EdgeAt"
7068: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
7069: stepName = "helpers.FlangeDiagnostic"
7070: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
7071: stepName = "helpers.BodyVolume"
7072: volume15 = BodyVolume(doc)
7073: stepName = "model.MultiEdgeFlanges.Add"
7074: array98 = TypedArray("Object", New Object() {edge12})
7075: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array98, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
7076: stepName = "helpers.CheckFeature"
7077: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
7078: stepName = "helpers.FlangeRelief"
7079: FlangeRelief(flange14, "default", 0.003, -1.0)
            Case "S06d"
7081: stepName = "helpers.BasePlane"
7082: plane1 = BasePlane(doc, "XY")
7083: stepName = "doc.ProfileSets.Add"
7084: ps2 = doc.ProfileSets.Add()
7085: stepName = "ps2.Profiles.Add"
7086: profile3 = ps2.Profiles.Add(plane1)
7087: stepName = "profile3.Lines2d.AddBy2Points"
7088: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
7089: stepName = "profile3.Lines2d.AddBy2Points"
7090: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
7091: stepName = "profile3.Lines2d.AddBy2Points"
7092: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
7093: stepName = "profile3.Lines2d.AddBy2Points"
7094: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
7095: stepName = "profile3.Relations2d.AddKeypoint"
7096: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
7097: stepName = "profile3.Relations2d.AddKeypoint"
7098: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
7099: stepName = "profile3.Relations2d.AddKeypoint"
7100: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
7101: stepName = "profile3.Relations2d.AddKeypoint"
7102: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
7103: stepName = "profile3.Relations2d.AddFix"
7104: profile3.Relations2d.AddFix(line4)
7105: stepName = "profile3.Relations2d.AddFix"
7106: profile3.Relations2d.AddFix(line6)
7107: stepName = "profile3.Dimensions.Constraint"
7108: profile3.Dimensions.Constraint = False
7109: stepName = "profile3.Dimensions.AddLength"
7110: dimension8 = profile3.Dimensions.AddLength(line4)
7111: stepName = "profile3.Dimensions.AddLength"
7112: dimension9 = profile3.Dimensions.AddLength(line5)
7113: stepName = "profile3.End"
7114: validation10 = profile3.[End](12)
7115: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
7116: stepName = "profile3.Visible"
7117: profile3.Visible = False
7118: stepName = "doc.SetGlobalParameter"
7119: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
7120: stepName = "doc.SetGlobalParameter"
7121: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
7122: stepName = "doc.SetGlobalParameter"
7123: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
7124: stepName = "helpers.BodyVolume"
7125: volume11 = BodyVolume(doc)
7126: stepName = "doc.Models.AddBaseTab"
7127: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
7128: stepName = "helpers.CheckFeature"
7129: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
7130: stepName = "helpers.EdgeAt"
7131: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
7132: stepName = "helpers.FlangeDiagnostic"
7133: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
7134: stepName = "helpers.BodyVolume"
7135: volume15 = BodyVolume(doc)
7136: stepName = "model.MultiEdgeFlanges.Add"
7137: array99 = TypedArray("Object", New Object() {edge12})
7138: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array99, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), ApiConstant("FlangeFeatureConstants", "seFlangeBendReliefRound"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
7139: stepName = "helpers.CheckFeature"
7140: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
7141: stepName = "helpers.FlangeRelief"
7142: FlangeRelief(flange14, "round", -1.0, -1.0)
            Case "S07a"
7144: stepName = "helpers.BasePlane"
7145: plane1 = BasePlane(doc, "XY")
7146: stepName = "doc.ProfileSets.Add"
7147: ps2 = doc.ProfileSets.Add()
7148: stepName = "ps2.Profiles.Add"
7149: profile3 = ps2.Profiles.Add(plane1)
7150: stepName = "profile3.Lines2d.AddBy2Points"
7151: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
7152: stepName = "profile3.Lines2d.AddBy2Points"
7153: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
7154: stepName = "profile3.Lines2d.AddBy2Points"
7155: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
7156: stepName = "profile3.Lines2d.AddBy2Points"
7157: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
7158: stepName = "profile3.Relations2d.AddKeypoint"
7159: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
7160: stepName = "profile3.Relations2d.AddKeypoint"
7161: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
7162: stepName = "profile3.Relations2d.AddKeypoint"
7163: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
7164: stepName = "profile3.Relations2d.AddKeypoint"
7165: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
7166: stepName = "profile3.Relations2d.AddFix"
7167: profile3.Relations2d.AddFix(line4)
7168: stepName = "profile3.Relations2d.AddFix"
7169: profile3.Relations2d.AddFix(line6)
7170: stepName = "profile3.Dimensions.Constraint"
7171: profile3.Dimensions.Constraint = False
7172: stepName = "profile3.Dimensions.AddLength"
7173: dimension8 = profile3.Dimensions.AddLength(line4)
7174: stepName = "profile3.Dimensions.AddLength"
7175: dimension9 = profile3.Dimensions.AddLength(line5)
7176: stepName = "profile3.End"
7177: validation10 = profile3.[End](12)
7178: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
7179: stepName = "profile3.Visible"
7180: profile3.Visible = False
7181: stepName = "doc.SetGlobalParameter"
7182: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
7183: stepName = "doc.SetGlobalParameter"
7184: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
7185: stepName = "doc.SetGlobalParameter"
7186: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
7187: stepName = "helpers.BodyVolume"
7188: volume11 = BodyVolume(doc)
7189: stepName = "doc.Models.AddBaseTab"
7190: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
7191: stepName = "helpers.CheckFeature"
7192: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
7193: stepName = "helpers.EdgeAt"
7194: edge12 = EdgeAt(model, 0.1, 0.06, 0.001, 2)
7195: stepName = "helpers.BodyVolume"
7196: volume14 = BodyVolume(doc)
7197: stepName = "model.Rounds.Add"
7198: array100 = TypedArray("Edge", New Object() {edge12})
7199: array101 = TypedArray("Double", New Object() {0.003})
7200: round13 = model.Rounds.Add(1, array100, array101)
7201: stepName = "helpers.CheckFeature"
7202: CheckFeature(doc, round13, volume14, "change", "model.Rounds.Add", False)
            Case "S07b"
7204: stepName = "helpers.BasePlane"
7205: plane1 = BasePlane(doc, "XY")
7206: stepName = "doc.ProfileSets.Add"
7207: ps2 = doc.ProfileSets.Add()
7208: stepName = "ps2.Profiles.Add"
7209: profile3 = ps2.Profiles.Add(plane1)
7210: stepName = "profile3.Lines2d.AddBy2Points"
7211: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
7212: stepName = "profile3.Lines2d.AddBy2Points"
7213: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
7214: stepName = "profile3.Lines2d.AddBy2Points"
7215: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
7216: stepName = "profile3.Lines2d.AddBy2Points"
7217: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
7218: stepName = "profile3.Relations2d.AddKeypoint"
7219: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
7220: stepName = "profile3.Relations2d.AddKeypoint"
7221: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
7222: stepName = "profile3.Relations2d.AddKeypoint"
7223: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
7224: stepName = "profile3.Relations2d.AddKeypoint"
7225: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
7226: stepName = "profile3.Relations2d.AddFix"
7227: profile3.Relations2d.AddFix(line4)
7228: stepName = "profile3.Relations2d.AddFix"
7229: profile3.Relations2d.AddFix(line6)
7230: stepName = "profile3.Dimensions.Constraint"
7231: profile3.Dimensions.Constraint = False
7232: stepName = "profile3.Dimensions.AddLength"
7233: dimension8 = profile3.Dimensions.AddLength(line4)
7234: stepName = "profile3.Dimensions.AddLength"
7235: dimension9 = profile3.Dimensions.AddLength(line5)
7236: stepName = "profile3.End"
7237: validation10 = profile3.[End](12)
7238: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
7239: stepName = "profile3.Visible"
7240: profile3.Visible = False
7241: stepName = "doc.SetGlobalParameter"
7242: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
7243: stepName = "doc.SetGlobalParameter"
7244: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
7245: stepName = "doc.SetGlobalParameter"
7246: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
7247: stepName = "helpers.BodyVolume"
7248: volume11 = BodyVolume(doc)
7249: stepName = "doc.Models.AddBaseTab"
7250: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
7251: stepName = "helpers.CheckFeature"
7252: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
7253: stepName = "helpers.EdgeAt"
7254: edge12 = EdgeAt(model, 0.1, 0.06, 0.001, 2)
7255: stepName = "helpers.BodyVolume"
7256: volume14 = BodyVolume(doc)
7257: stepName = "model.Rounds.Add"
7258: array102 = TypedArray("Edge", New Object() {edge12})
7259: array103 = TypedArray("Double", New Object() {0.005})
7260: round13 = model.Rounds.Add(1, array102, array103)
7261: stepName = "helpers.CheckFeature"
7262: CheckFeature(doc, round13, volume14, "change", "model.Rounds.Add", False)
            Case "S07c"
7264: stepName = "helpers.BasePlane"
7265: plane1 = BasePlane(doc, "XY")
7266: stepName = "doc.ProfileSets.Add"
7267: ps2 = doc.ProfileSets.Add()
7268: stepName = "ps2.Profiles.Add"
7269: profile3 = ps2.Profiles.Add(plane1)
7270: stepName = "profile3.Lines2d.AddBy2Points"
7271: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
7272: stepName = "profile3.Lines2d.AddBy2Points"
7273: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
7274: stepName = "profile3.Lines2d.AddBy2Points"
7275: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
7276: stepName = "profile3.Lines2d.AddBy2Points"
7277: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
7278: stepName = "profile3.Relations2d.AddKeypoint"
7279: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
7280: stepName = "profile3.Relations2d.AddKeypoint"
7281: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
7282: stepName = "profile3.Relations2d.AddKeypoint"
7283: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
7284: stepName = "profile3.Relations2d.AddKeypoint"
7285: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
7286: stepName = "profile3.Relations2d.AddFix"
7287: profile3.Relations2d.AddFix(line4)
7288: stepName = "profile3.Relations2d.AddFix"
7289: profile3.Relations2d.AddFix(line6)
7290: stepName = "profile3.Dimensions.Constraint"
7291: profile3.Dimensions.Constraint = False
7292: stepName = "profile3.Dimensions.AddLength"
7293: dimension8 = profile3.Dimensions.AddLength(line4)
7294: stepName = "profile3.Dimensions.AddLength"
7295: dimension9 = profile3.Dimensions.AddLength(line5)
7296: stepName = "profile3.End"
7297: validation10 = profile3.[End](12)
7298: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
7299: stepName = "profile3.Visible"
7300: profile3.Visible = False
7301: stepName = "doc.SetGlobalParameter"
7302: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
7303: stepName = "doc.SetGlobalParameter"
7304: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
7305: stepName = "doc.SetGlobalParameter"
7306: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
7307: stepName = "helpers.BodyVolume"
7308: volume11 = BodyVolume(doc)
7309: stepName = "doc.Models.AddBaseTab"
7310: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
7311: stepName = "helpers.CheckFeature"
7312: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
7313: stepName = "helpers.EdgeAt"
7314: edge12 = EdgeAt(model, 0.0, 0.0, 0.001, 2)
7315: stepName = "helpers.EdgeAt"
7316: edge13 = EdgeAt(model, 0.1, 0.0, 0.001, 2)
7317: stepName = "helpers.EdgeAt"
7318: edge14 = EdgeAt(model, 0.1, 0.06, 0.001, 2)
7319: stepName = "helpers.EdgeAt"
7320: edge15 = EdgeAt(model, 0.0, 0.06, 0.001, 2)
7321: stepName = "helpers.BodyVolume"
7322: volume17 = BodyVolume(doc)
7323: stepName = "model.Rounds.Add"
7324: array104 = TypedArray("Edge", New Object() {edge12, edge13, edge14, edge15})
7325: array105 = TypedArray("Double", New Object() {0.003, 0.003, 0.003, 0.003})
7326: round16 = model.Rounds.Add(4, array104, array105)
7327: stepName = "helpers.CheckFeature"
7328: CheckFeature(doc, round16, volume17, "change", "model.Rounds.Add", False)
            Case "S13a"
7330: stepName = "helpers.BasePlane"
7331: plane1 = BasePlane(doc, "XY")
7332: stepName = "doc.ProfileSets.Add"
7333: ps2 = doc.ProfileSets.Add()
7334: stepName = "ps2.Profiles.Add"
7335: profile3 = ps2.Profiles.Add(plane1)
7336: stepName = "profile3.Lines2d.AddBy2Points"
7337: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
7338: stepName = "profile3.Lines2d.AddBy2Points"
7339: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
7340: stepName = "profile3.Lines2d.AddBy2Points"
7341: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
7342: stepName = "profile3.Lines2d.AddBy2Points"
7343: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
7344: stepName = "profile3.Relations2d.AddKeypoint"
7345: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
7346: stepName = "profile3.Relations2d.AddKeypoint"
7347: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
7348: stepName = "profile3.Relations2d.AddKeypoint"
7349: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
7350: stepName = "profile3.Relations2d.AddKeypoint"
7351: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
7352: stepName = "profile3.Relations2d.AddFix"
7353: profile3.Relations2d.AddFix(line4)
7354: stepName = "profile3.Relations2d.AddFix"
7355: profile3.Relations2d.AddFix(line6)
7356: stepName = "profile3.Dimensions.Constraint"
7357: profile3.Dimensions.Constraint = False
7358: stepName = "profile3.Dimensions.AddLength"
7359: dimension8 = profile3.Dimensions.AddLength(line4)
7360: stepName = "profile3.Dimensions.AddLength"
7361: dimension9 = profile3.Dimensions.AddLength(line5)
7362: stepName = "profile3.End"
7363: validation10 = profile3.[End](12)
7364: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
7365: stepName = "profile3.Visible"
7366: profile3.Visible = False
7367: stepName = "doc.SetGlobalParameter"
7368: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
7369: stepName = "doc.SetGlobalParameter"
7370: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
7371: stepName = "doc.SetGlobalParameter"
7372: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
7373: stepName = "helpers.BodyVolume"
7374: volume11 = BodyVolume(doc)
7375: stepName = "doc.Models.AddBaseTab"
7376: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
7377: stepName = "helpers.CheckFeature"
7378: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
7379: stepName = "helpers.FaceAt"
7380: face12 = FaceAt(model, 0.01, 0.01, 0.002, 0, 0, 1)
7381: stepName = "doc.RefPlanes.AddParallelByDistance"
7382: plane13 = doc.RefPlanes.AddParallelByDistance(face12, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
7383: stepName = "doc.ProfileSets.Add"
7384: ps14 = doc.ProfileSets.Add()
7385: stepName = "ps14.Profiles.Add"
7386: profile15 = ps14.Profiles.Add(plane13)
7387: stepName = "profile15.Holes2d.Add"
7388: point16 = profile15.Holes2d.Add(Coordinate(profile15, 0.01, 0.01, 0.002, 0), Coordinate(profile15, 0.01, 0.01, 0.002, 1))
7389: stepName = "profile15.End"
7390: validation17 = profile15.[End](1)
7391: If CInt(validation17) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation17))
7392: stepName = "profile15.Visible"
7393: profile15.Visible = False
7394: stepName = "doc.HoleDataCollection.Add"
7395: holedata18 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.006, 0.0, 0.0, 0.0, 0.0, 0)
7396: stepName = "helpers.BodyVolume"
7397: volume20 = BodyVolume(doc)
7398: stepName = "model.Holes.AddThroughAll"
7399: hole19 = model.Holes.AddThroughAll(profile15, 1, holedata18)
7400: stepName = "helpers.CheckFeature"
7401: CheckFeature(doc, hole19, volume20, "change", "model.Holes.AddThroughAll", False)
            Case "S13b"
7403: stepName = "helpers.BasePlane"
7404: plane1 = BasePlane(doc, "XY")
7405: stepName = "doc.ProfileSets.Add"
7406: ps2 = doc.ProfileSets.Add()
7407: stepName = "ps2.Profiles.Add"
7408: profile3 = ps2.Profiles.Add(plane1)
7409: stepName = "profile3.Lines2d.AddBy2Points"
7410: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
7411: stepName = "profile3.Lines2d.AddBy2Points"
7412: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
7413: stepName = "profile3.Lines2d.AddBy2Points"
7414: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
7415: stepName = "profile3.Lines2d.AddBy2Points"
7416: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
7417: stepName = "profile3.Relations2d.AddKeypoint"
7418: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
7419: stepName = "profile3.Relations2d.AddKeypoint"
7420: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
7421: stepName = "profile3.Relations2d.AddKeypoint"
7422: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
7423: stepName = "profile3.Relations2d.AddKeypoint"
7424: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
7425: stepName = "profile3.Relations2d.AddFix"
7426: profile3.Relations2d.AddFix(line4)
7427: stepName = "profile3.Relations2d.AddFix"
7428: profile3.Relations2d.AddFix(line6)
7429: stepName = "profile3.Dimensions.Constraint"
7430: profile3.Dimensions.Constraint = False
7431: stepName = "profile3.Dimensions.AddLength"
7432: dimension8 = profile3.Dimensions.AddLength(line4)
7433: stepName = "profile3.Dimensions.AddLength"
7434: dimension9 = profile3.Dimensions.AddLength(line5)
7435: stepName = "profile3.End"
7436: validation10 = profile3.[End](12)
7437: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
7438: stepName = "profile3.Visible"
7439: profile3.Visible = False
7440: stepName = "doc.SetGlobalParameter"
7441: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
7442: stepName = "doc.SetGlobalParameter"
7443: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
7444: stepName = "doc.SetGlobalParameter"
7445: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
7446: stepName = "helpers.BodyVolume"
7447: volume11 = BodyVolume(doc)
7448: stepName = "doc.Models.AddBaseTab"
7449: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
7450: stepName = "helpers.CheckFeature"
7451: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
7452: stepName = "helpers.FaceAt"
7453: face12 = FaceAt(model, 0.01, 0.01, 0.002, 0, 0, 1)
7454: stepName = "doc.RefPlanes.AddParallelByDistance"
7455: plane13 = doc.RefPlanes.AddParallelByDistance(face12, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
7456: stepName = "doc.ProfileSets.Add"
7457: ps14 = doc.ProfileSets.Add()
7458: stepName = "ps14.Profiles.Add"
7459: profile15 = ps14.Profiles.Add(plane13)
7460: stepName = "profile15.Holes2d.Add"
7461: point16 = profile15.Holes2d.Add(Coordinate(profile15, 0.01, 0.01, 0.002, 0), Coordinate(profile15, 0.01, 0.01, 0.002, 1))
7462: stepName = "profile15.End"
7463: validation17 = profile15.[End](1)
7464: If CInt(validation17) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation17))
7465: stepName = "profile15.Visible"
7466: profile15.Visible = False
7467: stepName = "doc.HoleDataCollection.Add"
7468: holedata18 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.006, 0.0, 0.0, 0.0, 0.0, 0)
7469: stepName = "helpers.BodyVolume"
7470: volume20 = BodyVolume(doc)
7471: stepName = "model.Holes.AddThroughAll"
7472: hole19 = model.Holes.AddThroughAll(profile15, 1, holedata18)
7473: stepName = "helpers.CheckFeature"
7474: CheckFeature(doc, hole19, volume20, "change", "model.Holes.AddThroughAll", False)
7475: stepName = "helpers.BasePlane"
7476: plane21 = BasePlane(doc, "XY")
7477: stepName = "helpers.BodyVolume"
7478: volume23 = BodyVolume(doc)
7479: stepName = "model.Patterns.AddByRectangular"
7480: array106 = TypedArray("Hole", New Object() {hole19})
7481: pattern22 = model.Patterns.AddByRectangular(1, array106, plane21, 3, 1, 0.015, 0.015, 0, ApiConstant("PatternOffsetTypeConstants", "sePatternFixedOffset"), 0)
7482: stepName = "helpers.CheckFeature"
7483: CheckFeature(doc, pattern22, volume23, "change", "model.Patterns.AddByRectangular", False)
            Case "S13c"
7485: stepName = "helpers.BasePlane"
7486: plane1 = BasePlane(doc, "XY")
7487: stepName = "doc.ProfileSets.Add"
7488: ps2 = doc.ProfileSets.Add()
7489: stepName = "ps2.Profiles.Add"
7490: profile3 = ps2.Profiles.Add(plane1)
7491: stepName = "profile3.Lines2d.AddBy2Points"
7492: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
7493: stepName = "profile3.Lines2d.AddBy2Points"
7494: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
7495: stepName = "profile3.Lines2d.AddBy2Points"
7496: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
7497: stepName = "profile3.Lines2d.AddBy2Points"
7498: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
7499: stepName = "profile3.Relations2d.AddKeypoint"
7500: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
7501: stepName = "profile3.Relations2d.AddKeypoint"
7502: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
7503: stepName = "profile3.Relations2d.AddKeypoint"
7504: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
7505: stepName = "profile3.Relations2d.AddKeypoint"
7506: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
7507: stepName = "profile3.Relations2d.AddFix"
7508: profile3.Relations2d.AddFix(line4)
7509: stepName = "profile3.Relations2d.AddFix"
7510: profile3.Relations2d.AddFix(line6)
7511: stepName = "profile3.Dimensions.Constraint"
7512: profile3.Dimensions.Constraint = False
7513: stepName = "profile3.Dimensions.AddLength"
7514: dimension8 = profile3.Dimensions.AddLength(line4)
7515: stepName = "profile3.Dimensions.AddLength"
7516: dimension9 = profile3.Dimensions.AddLength(line5)
7517: stepName = "profile3.End"
7518: validation10 = profile3.[End](12)
7519: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
7520: stepName = "profile3.Visible"
7521: profile3.Visible = False
7522: stepName = "doc.SetGlobalParameter"
7523: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
7524: stepName = "doc.SetGlobalParameter"
7525: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
7526: stepName = "doc.SetGlobalParameter"
7527: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
7528: stepName = "helpers.BodyVolume"
7529: volume11 = BodyVolume(doc)
7530: stepName = "doc.Models.AddBaseTab"
7531: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
7532: stepName = "helpers.CheckFeature"
7533: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
7534: stepName = "helpers.FaceAt"
7535: face12 = FaceAt(model, 0.01, 0.01, 0.002, 0, 0, 1)
7536: stepName = "doc.RefPlanes.AddParallelByDistance"
7537: plane13 = doc.RefPlanes.AddParallelByDistance(face12, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
7538: stepName = "doc.ProfileSets.Add"
7539: ps14 = doc.ProfileSets.Add()
7540: stepName = "ps14.Profiles.Add"
7541: profile15 = ps14.Profiles.Add(plane13)
7542: stepName = "profile15.Holes2d.Add"
7543: point16 = profile15.Holes2d.Add(Coordinate(profile15, 0.01, 0.01, 0.002, 0), Coordinate(profile15, 0.01, 0.01, 0.002, 1))
7544: stepName = "profile15.End"
7545: validation17 = profile15.[End](1)
7546: If CInt(validation17) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation17))
7547: stepName = "profile15.Visible"
7548: profile15.Visible = False
7549: stepName = "doc.HoleDataCollection.Add"
7550: holedata18 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.006, 0.0, 0.0, 0.0, 0.0, 0)
7551: stepName = "helpers.BodyVolume"
7552: volume20 = BodyVolume(doc)
7553: stepName = "model.Holes.AddThroughAll"
7554: hole19 = model.Holes.AddThroughAll(profile15, 1, holedata18)
7555: stepName = "helpers.CheckFeature"
7556: CheckFeature(doc, hole19, volume20, "change", "model.Holes.AddThroughAll", False)
7557: stepName = "helpers.BasePlane"
7558: plane21 = BasePlane(doc, "XY")
7559: stepName = "helpers.BodyVolume"
7560: volume23 = BodyVolume(doc)
7561: stepName = "model.Patterns.AddByRectangular"
7562: array107 = TypedArray("Hole", New Object() {hole19})
7563: pattern22 = model.Patterns.AddByRectangular(1, array107, plane21, 3, 1, 0.015, 0.015, 0, ApiConstant("PatternOffsetTypeConstants", "sePatternFixedOffset"), 0)
7564: stepName = "helpers.CheckFeature"
7565: CheckFeature(doc, pattern22, volume23, "change", "model.Patterns.AddByRectangular", False)
7566: stepName = "helpers.BasePlane"
7567: plane24 = BasePlane(doc, "YZ")
7568: stepName = "doc.RefPlanes.AddParallelByDistance"
7569: plane25 = doc.RefPlanes.AddParallelByDistance(plane24, 0.05, PlaneSide(plane24, 0, 2))
7570: stepName = "helpers.BasePlane"
7571: plane26 = BasePlane(doc, "YZ")
7572: stepName = "doc.RefPlanes.AddParallelByDistance"
7573: plane27 = doc.RefPlanes.AddParallelByDistance(plane26, 0.05, PlaneSide(plane26, 0, 2))
7574: stepName = "helpers.BodyVolume"
7575: volume29 = BodyVolume(doc)
7576: stepName = "model.MirrorCopies.Add"
7577: array108 = TypedArray("Object", New Object() {hole19, pattern22})
7578: mirror28 = model.MirrorCopies.Add(plane27, 2, array108)
7579: stepName = "helpers.CheckFeature"
7580: CheckFeature(doc, mirror28, volume29, "change", "model.MirrorCopies.Add", False)
            Case "S13d"
7582: stepName = "helpers.BasePlane"
7583: plane1 = BasePlane(doc, "XY")
7584: stepName = "doc.ProfileSets.Add"
7585: ps2 = doc.ProfileSets.Add()
7586: stepName = "ps2.Profiles.Add"
7587: profile3 = ps2.Profiles.Add(plane1)
7588: stepName = "profile3.Lines2d.AddBy2Points"
7589: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
7590: stepName = "profile3.Lines2d.AddBy2Points"
7591: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
7592: stepName = "profile3.Lines2d.AddBy2Points"
7593: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
7594: stepName = "profile3.Lines2d.AddBy2Points"
7595: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
7596: stepName = "profile3.Relations2d.AddKeypoint"
7597: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
7598: stepName = "profile3.Relations2d.AddKeypoint"
7599: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
7600: stepName = "profile3.Relations2d.AddKeypoint"
7601: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
7602: stepName = "profile3.Relations2d.AddKeypoint"
7603: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
7604: stepName = "profile3.Relations2d.AddFix"
7605: profile3.Relations2d.AddFix(line4)
7606: stepName = "profile3.Relations2d.AddFix"
7607: profile3.Relations2d.AddFix(line6)
7608: stepName = "profile3.Dimensions.Constraint"
7609: profile3.Dimensions.Constraint = False
7610: stepName = "profile3.Dimensions.AddLength"
7611: dimension8 = profile3.Dimensions.AddLength(line4)
7612: stepName = "profile3.Dimensions.AddLength"
7613: dimension9 = profile3.Dimensions.AddLength(line5)
7614: stepName = "profile3.End"
7615: validation10 = profile3.[End](12)
7616: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
7617: stepName = "profile3.Visible"
7618: profile3.Visible = False
7619: stepName = "doc.SetGlobalParameter"
7620: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
7621: stepName = "doc.SetGlobalParameter"
7622: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
7623: stepName = "doc.SetGlobalParameter"
7624: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
7625: stepName = "helpers.BodyVolume"
7626: volume11 = BodyVolume(doc)
7627: stepName = "doc.Models.AddBaseTab"
7628: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
7629: stepName = "helpers.CheckFeature"
7630: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
7631: stepName = "helpers.FaceAt"
7632: face12 = FaceAt(model, 0.01, 0.01, 0.002, 0, 0, 1)
7633: stepName = "doc.RefPlanes.AddParallelByDistance"
7634: plane13 = doc.RefPlanes.AddParallelByDistance(face12, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
7635: stepName = "doc.ProfileSets.Add"
7636: ps14 = doc.ProfileSets.Add()
7637: stepName = "ps14.Profiles.Add"
7638: profile15 = ps14.Profiles.Add(plane13)
7639: stepName = "profile15.Holes2d.Add"
7640: point16 = profile15.Holes2d.Add(Coordinate(profile15, 0.01, 0.01, 0.002, 0), Coordinate(profile15, 0.01, 0.01, 0.002, 1))
7641: stepName = "profile15.End"
7642: validation17 = profile15.[End](1)
7643: If CInt(validation17) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation17))
7644: stepName = "profile15.Visible"
7645: profile15.Visible = False
7646: stepName = "doc.HoleDataCollection.Add"
7647: holedata18 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.006, 0.0, 0.0, 0.0, 0.0, 0)
7648: stepName = "helpers.BodyVolume"
7649: volume20 = BodyVolume(doc)
7650: stepName = "model.Holes.AddThroughAll"
7651: hole19 = model.Holes.AddThroughAll(profile15, 1, holedata18)
7652: stepName = "helpers.CheckFeature"
7653: CheckFeature(doc, hole19, volume20, "change", "model.Holes.AddThroughAll", False)
7654: stepName = "helpers.BasePlane"
7655: plane21 = BasePlane(doc, "XY")
7656: stepName = "helpers.BodyVolume"
7657: volume23 = BodyVolume(doc)
7658: stepName = "model.Patterns.AddByRectangular"
7659: array109 = TypedArray("Hole", New Object() {hole19})
7660: pattern22 = model.Patterns.AddByRectangular(1, array109, plane21, 3, 1, 0.015, 0.015, 0, ApiConstant("PatternOffsetTypeConstants", "sePatternFixedOffset"), 0)
7661: stepName = "helpers.CheckFeature"
7662: CheckFeature(doc, pattern22, volume23, "change", "model.Patterns.AddByRectangular", False)
7663: stepName = "helpers.BasePlane"
7664: plane24 = BasePlane(doc, "YZ")
7665: stepName = "doc.RefPlanes.AddParallelByDistance"
7666: plane25 = doc.RefPlanes.AddParallelByDistance(plane24, 0.05, PlaneSide(plane24, 0, 2))
7667: stepName = "helpers.BasePlane"
7668: plane26 = BasePlane(doc, "YZ")
7669: stepName = "doc.RefPlanes.AddParallelByDistance"
7670: plane27 = doc.RefPlanes.AddParallelByDistance(plane26, 0.05, PlaneSide(plane26, 0, 2))
7671: stepName = "helpers.BodyVolume"
7672: volume29 = BodyVolume(doc)
7673: stepName = "model.MirrorCopies.Add"
7674: array110 = TypedArray("Object", New Object() {hole19, pattern22})
7675: mirror28 = model.MirrorCopies.Add(plane27, 2, array110)
7676: stepName = "helpers.CheckFeature"
7677: CheckFeature(doc, mirror28, volume29, "change", "model.MirrorCopies.Add", False)
7678: stepName = "helpers.MakeFlatPattern"
7679: MakeFlatPattern(doc, model)
            Case "A01a"
7681: stepName = "helpers.Dependency"
7682: filename1 = Dependency("P01a")
7683: stepName = "doc.Occurrences.AddByFilename"
7684: occurrence2 = doc.Occurrences.AddByFilename(filename1)
7685: stepName = "helpers.ClearInitialRelations"
7686: ClearInitialRelations(occurrence2)
7687: stepName = "occurrence2.PutTransform"
7688: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
7689: stepName = "doc.Relations3d.AddGround"
7690: ground3 = doc.Relations3d.AddGround(occurrence2)
7691: stepName = "helpers.Dependency"
7692: filename4 = Dependency("P02a")
7693: stepName = "doc.Occurrences.AddByFilename"
7694: occurrence5 = doc.Occurrences.AddByFilename(filename4)
7695: stepName = "helpers.ClearInitialRelations"
7696: ClearInitialRelations(occurrence5)
7697: stepName = "occurrence5.PutTransform"
7698: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
7699: stepName = "helpers.CheckAssembly"
7700: CheckAssembly(doc, 2, 1, 0)
            Case "A01b"
7702: stepName = "helpers.Dependency"
7703: filename1 = Dependency("P01a")
7704: stepName = "doc.Occurrences.AddByFilename"
7705: occurrence2 = doc.Occurrences.AddByFilename(filename1)
7706: stepName = "helpers.ClearInitialRelations"
7707: ClearInitialRelations(occurrence2)
7708: stepName = "occurrence2.PutTransform"
7709: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
7710: stepName = "doc.Relations3d.AddGround"
7711: ground3 = doc.Relations3d.AddGround(occurrence2)
7712: stepName = "helpers.Dependency"
7713: filename4 = Dependency("P02a")
7714: stepName = "doc.Occurrences.AddByFilename"
7715: occurrence5 = doc.Occurrences.AddByFilename(filename4)
7716: stepName = "helpers.ClearInitialRelations"
7717: ClearInitialRelations(occurrence5)
7718: stepName = "occurrence5.PutTransform"
7719: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
7720: stepName = "ground3.Delete"
7721: ground3.Delete()
7722: stepName = "helpers.CheckAssembly"
7723: CheckAssembly(doc, 2, 0, 0)
            Case "A01c"
7725: stepName = "helpers.Dependency"
7726: filename1 = Dependency("P01a")
7727: stepName = "doc.Occurrences.AddByFilename"
7728: occurrence2 = doc.Occurrences.AddByFilename(filename1)
7729: stepName = "helpers.ClearInitialRelations"
7730: ClearInitialRelations(occurrence2)
7731: stepName = "occurrence2.PutTransform"
7732: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
7733: stepName = "doc.Relations3d.AddGround"
7734: ground3 = doc.Relations3d.AddGround(occurrence2)
7735: stepName = "helpers.Dependency"
7736: filename4 = Dependency("P02a")
7737: stepName = "doc.Occurrences.AddByFilename"
7738: occurrence5 = doc.Occurrences.AddByFilename(filename4)
7739: stepName = "helpers.ClearInitialRelations"
7740: ClearInitialRelations(occurrence5)
7741: stepName = "occurrence5.PutTransform"
7742: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
7743: stepName = "doc.Relations3d.AddGround"
7744: ground6 = doc.Relations3d.AddGround(occurrence5)
7745: stepName = "helpers.CheckAssembly"
7746: CheckAssembly(doc, 2, 2, 0)
            Case "A01d"
7748: stepName = "helpers.Dependency"
7749: filename1 = Dependency("P01a")
7750: stepName = "doc.Occurrences.AddByFilename"
7751: occurrence2 = doc.Occurrences.AddByFilename(filename1)
7752: stepName = "helpers.ClearInitialRelations"
7753: ClearInitialRelations(occurrence2)
7754: stepName = "occurrence2.PutTransform"
7755: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
7756: stepName = "doc.Relations3d.AddGround"
7757: ground3 = doc.Relations3d.AddGround(occurrence2)
7758: stepName = "helpers.Dependency"
7759: filename4 = Dependency("P02a")
7760: stepName = "doc.Occurrences.AddByFilename"
7761: occurrence5 = doc.Occurrences.AddByFilename(filename4)
7762: stepName = "helpers.ClearInitialRelations"
7763: ClearInitialRelations(occurrence5)
7764: stepName = "occurrence5.PutTransform"
7765: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
7766: stepName = "occurrence5.Visible"
7767: occurrence5.Visible = False
7768: stepName = "helpers.CheckAssembly"
7769: CheckAssembly(doc, 2, 1, 0)
            Case "A01e"
7771: stepName = "helpers.Dependency"
7772: filename1 = Dependency("P01a")
7773: stepName = "doc.Occurrences.AddByFilename"
7774: occurrence2 = doc.Occurrences.AddByFilename(filename1)
7775: stepName = "helpers.ClearInitialRelations"
7776: ClearInitialRelations(occurrence2)
7777: stepName = "occurrence2.PutTransform"
7778: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
7779: stepName = "doc.Relations3d.AddGround"
7780: ground3 = doc.Relations3d.AddGround(occurrence2)
7781: stepName = "helpers.Dependency"
7782: filename4 = Dependency("P02a")
7783: stepName = "doc.Occurrences.AddByFilename"
7784: occurrence5 = doc.Occurrences.AddByFilename(filename4)
7785: stepName = "helpers.ClearInitialRelations"
7786: ClearInitialRelations(occurrence5)
7787: stepName = "occurrence5.PutTransform"
7788: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
7789: stepName = "helpers.SuppressOccurrence"
7790: SuppressOccurrence(occurrence5, True)
7791: stepName = "helpers.CheckAssembly"
7792: CheckAssembly(doc, 1, 1, 0)
            Case "A02a"
7794: stepName = "helpers.Dependency"
7795: filename1 = Dependency("P01a")
7796: stepName = "doc.Occurrences.AddByFilename"
7797: occurrence2 = doc.Occurrences.AddByFilename(filename1)
7798: stepName = "helpers.ClearInitialRelations"
7799: ClearInitialRelations(occurrence2)
7800: stepName = "occurrence2.PutTransform"
7801: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
7802: stepName = "doc.Relations3d.AddGround"
7803: ground3 = doc.Relations3d.AddGround(occurrence2)
7804: stepName = "helpers.Dependency"
7805: filename4 = Dependency("P02a")
7806: stepName = "doc.Occurrences.AddByFilename"
7807: occurrence5 = doc.Occurrences.AddByFilename(filename4)
7808: stepName = "helpers.ClearInitialRelations"
7809: ClearInitialRelations(occurrence5)
7810: stepName = "occurrence5.PutTransform"
7811: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
7812: stepName = "occurrence5.OccurrenceDocument.Models.Item"
7813: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
7814: stepName = "helpers.FaceAt"
7815: face7 = FaceAt(componentmodel6, 0.025, 0.0, 0.0, 0, 0, -1)
7816: stepName = "doc.CreateReference"
7817: reference8 = doc.CreateReference(occurrence5, face7)
7818: stepName = "occurrence2.OccurrenceDocument.Models.Item"
7819: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
7820: stepName = "helpers.FaceAt"
7821: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.01, 0, 0, 1)
7822: stepName = "doc.CreateReference"
7823: reference11 = doc.CreateReference(occurrence2, face10)
7824: stepName = "doc.Relations3d.AddPlanar"
7825: array111 = TypedArray("Double", New Object() {0.025, 0.0, 0.0})
7826: array112 = TypedArray("Double", New Object() {0.0, 0.0, 0.01})
7827: relation12 = doc.Relations3d.AddPlanar(reference8, reference11, False, array111, array112)
7828: stepName = "relation12.FixedOffset"
7829: relation12.FixedOffset = True
7830: stepName = "relation12.Offset"
7831: relation12.Offset = 0.0
7832: stepName = "relation12.NormalsAligned"
7833: relation12.NormalsAligned = False
7834: stepName = "helpers.CheckJoint"
7835: CheckJoint(relation12, "planar", 0.0, 0.0, False)
7836: stepName = "helpers.CheckAssembly"
7837: CheckAssembly(doc, 2, 2, 1)
            Case "A02b"
7839: stepName = "helpers.Dependency"
7840: filename1 = Dependency("P01a")
7841: stepName = "doc.Occurrences.AddByFilename"
7842: occurrence2 = doc.Occurrences.AddByFilename(filename1)
7843: stepName = "helpers.ClearInitialRelations"
7844: ClearInitialRelations(occurrence2)
7845: stepName = "occurrence2.PutTransform"
7846: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
7847: stepName = "doc.Relations3d.AddGround"
7848: ground3 = doc.Relations3d.AddGround(occurrence2)
7849: stepName = "helpers.Dependency"
7850: filename4 = Dependency("P02a")
7851: stepName = "doc.Occurrences.AddByFilename"
7852: occurrence5 = doc.Occurrences.AddByFilename(filename4)
7853: stepName = "helpers.ClearInitialRelations"
7854: ClearInitialRelations(occurrence5)
7855: stepName = "occurrence5.PutTransform"
7856: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
7857: stepName = "occurrence5.OccurrenceDocument.Models.Item"
7858: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
7859: stepName = "helpers.FaceAt"
7860: face7 = FaceAt(componentmodel6, 0.025, 0.0, 0.0, 0, 0, -1)
7861: stepName = "doc.CreateReference"
7862: reference8 = doc.CreateReference(occurrence5, face7)
7863: stepName = "occurrence2.OccurrenceDocument.Models.Item"
7864: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
7865: stepName = "helpers.FaceAt"
7866: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.01, 0, 0, 1)
7867: stepName = "doc.CreateReference"
7868: reference11 = doc.CreateReference(occurrence2, face10)
7869: stepName = "doc.Relations3d.AddPlanar"
7870: array113 = TypedArray("Double", New Object() {0.025, 0.0, 0.0})
7871: array114 = TypedArray("Double", New Object() {0.0, 0.0, 0.01})
7872: relation12 = doc.Relations3d.AddPlanar(reference8, reference11, False, array113, array114)
7873: stepName = "relation12.FixedOffset"
7874: relation12.FixedOffset = True
7875: stepName = "relation12.Offset"
7876: relation12.Offset = 0.005
7877: stepName = "relation12.NormalsAligned"
7878: relation12.NormalsAligned = False
7879: stepName = "helpers.CheckJoint"
7880: CheckJoint(relation12, "planar", 0.005, 0.0, False)
7881: stepName = "helpers.CheckAssembly"
7882: CheckAssembly(doc, 2, 2, 1)
            Case "A03a"
7884: stepName = "helpers.Dependency"
7885: filename1 = Dependency("P01a")
7886: stepName = "doc.Occurrences.AddByFilename"
7887: occurrence2 = doc.Occurrences.AddByFilename(filename1)
7888: stepName = "helpers.ClearInitialRelations"
7889: ClearInitialRelations(occurrence2)
7890: stepName = "occurrence2.PutTransform"
7891: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
7892: stepName = "doc.Relations3d.AddGround"
7893: ground3 = doc.Relations3d.AddGround(occurrence2)
7894: stepName = "helpers.Dependency"
7895: filename4 = Dependency("P02a")
7896: stepName = "doc.Occurrences.AddByFilename"
7897: occurrence5 = doc.Occurrences.AddByFilename(filename4)
7898: stepName = "helpers.ClearInitialRelations"
7899: ClearInitialRelations(occurrence5)
7900: stepName = "occurrence5.PutTransform"
7901: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
7902: stepName = "occurrence5.OccurrenceDocument.Models.Item"
7903: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
7904: stepName = "helpers.FaceAt"
7905: face7 = FaceAt(componentmodel6, 0.025, 0.0, 0.0, 0, 0, -1)
7906: stepName = "doc.CreateReference"
7907: reference8 = doc.CreateReference(occurrence5, face7)
7908: stepName = "occurrence2.OccurrenceDocument.Models.Item"
7909: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
7910: stepName = "helpers.FaceAt"
7911: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.0, 0, 0, -1)
7912: stepName = "doc.CreateReference"
7913: reference11 = doc.CreateReference(occurrence2, face10)
7914: stepName = "doc.Relations3d.AddPlanar"
7915: array115 = TypedArray("Double", New Object() {0.025, 0.0, 0.0})
7916: array116 = TypedArray("Double", New Object() {0.0, 0.0, 0.0})
7917: relation12 = doc.Relations3d.AddPlanar(reference8, reference11, True, array115, array116)
7918: stepName = "relation12.FixedOffset"
7919: relation12.FixedOffset = True
7920: stepName = "relation12.Offset"
7921: relation12.Offset = 0.0
7922: stepName = "relation12.NormalsAligned"
7923: relation12.NormalsAligned = True
7924: stepName = "helpers.CheckJoint"
7925: CheckJoint(relation12, "planar", 0.0, 0.0, True)
7926: stepName = "helpers.CheckAssembly"
7927: CheckAssembly(doc, 2, 2, 1)
            Case "A03b"
7929: stepName = "helpers.Dependency"
7930: filename1 = Dependency("P01a")
7931: stepName = "doc.Occurrences.AddByFilename"
7932: occurrence2 = doc.Occurrences.AddByFilename(filename1)
7933: stepName = "helpers.ClearInitialRelations"
7934: ClearInitialRelations(occurrence2)
7935: stepName = "occurrence2.PutTransform"
7936: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
7937: stepName = "doc.Relations3d.AddGround"
7938: ground3 = doc.Relations3d.AddGround(occurrence2)
7939: stepName = "helpers.Dependency"
7940: filename4 = Dependency("P02a")
7941: stepName = "doc.Occurrences.AddByFilename"
7942: occurrence5 = doc.Occurrences.AddByFilename(filename4)
7943: stepName = "helpers.ClearInitialRelations"
7944: ClearInitialRelations(occurrence5)
7945: stepName = "occurrence5.PutTransform"
7946: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
7947: stepName = "occurrence5.OccurrenceDocument.Models.Item"
7948: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
7949: stepName = "helpers.FaceAt"
7950: face7 = FaceAt(componentmodel6, 0.025, 0.0, 0.0, 0, 0, -1)
7951: stepName = "doc.CreateReference"
7952: reference8 = doc.CreateReference(occurrence5, face7)
7953: stepName = "occurrence2.OccurrenceDocument.Models.Item"
7954: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
7955: stepName = "helpers.FaceAt"
7956: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.0, 0, 0, -1)
7957: stepName = "doc.CreateReference"
7958: reference11 = doc.CreateReference(occurrence2, face10)
7959: stepName = "doc.Relations3d.AddPlanar"
7960: array117 = TypedArray("Double", New Object() {0.025, 0.0, 0.0})
7961: array118 = TypedArray("Double", New Object() {0.0, 0.0, 0.0})
7962: relation12 = doc.Relations3d.AddPlanar(reference8, reference11, True, array117, array118)
7963: stepName = "relation12.FixedOffset"
7964: relation12.FixedOffset = True
7965: stepName = "relation12.Offset"
7966: relation12.Offset = 0.005
7967: stepName = "relation12.NormalsAligned"
7968: relation12.NormalsAligned = True
7969: stepName = "helpers.CheckJoint"
7970: CheckJoint(relation12, "planar", 0.005, 0.0, True)
7971: stepName = "helpers.CheckAssembly"
7972: CheckAssembly(doc, 2, 2, 1)
            Case "A04a"
7974: stepName = "helpers.Dependency"
7975: filename1 = Dependency("P01a")
7976: stepName = "doc.Occurrences.AddByFilename"
7977: occurrence2 = doc.Occurrences.AddByFilename(filename1)
7978: stepName = "helpers.ClearInitialRelations"
7979: ClearInitialRelations(occurrence2)
7980: stepName = "occurrence2.PutTransform"
7981: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
7982: stepName = "doc.Relations3d.AddGround"
7983: ground3 = doc.Relations3d.AddGround(occurrence2)
7984: stepName = "helpers.Dependency"
7985: filename4 = Dependency("P02a")
7986: stepName = "doc.Occurrences.AddByFilename"
7987: occurrence5 = doc.Occurrences.AddByFilename(filename4)
7988: stepName = "helpers.ClearInitialRelations"
7989: ClearInitialRelations(occurrence5)
7990: stepName = "occurrence5.PutTransform"
7991: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
7992: stepName = "occurrence2.OccurrenceDocument.Models.Item"
7993: componentmodel6 = occurrence2.OccurrenceDocument.Models.Item(1)
7994: stepName = "helpers.FaceAt"
7995: face7 = FaceAt(componentmodel6, 0.0, 0.0, 0.01, 0, 0, 1)
7996: stepName = "doc.CreateReference"
7997: reference8 = doc.CreateReference(occurrence2, face7)
7998: stepName = "occurrence5.OccurrenceDocument.Models.Item"
7999: componentmodel9 = occurrence5.OccurrenceDocument.Models.Item(1)
8000: stepName = "helpers.FaceAt"
8001: face10 = FaceAt(componentmodel9, 0.025, 0.0, 0.04, 0, 0, 1)
8002: stepName = "doc.CreateReference"
8003: reference11 = doc.CreateReference(occurrence5, face10)
8004: stepName = "doc.Relations3d.AddAngular"
8005: relation12 = doc.Relations3d.AddAngular(reference8, reference11, False, False, occurrence2, occurrence5, 0.5235987755982988, True, True, True)
8006: stepName = "helpers.CheckJoint"
8007: CheckJoint(relation12, "angular", 0.0, 0.5235987755982988, False)
8008: stepName = "helpers.CheckAssembly"
8009: CheckAssembly(doc, 2, 2, 1)
            Case "A04b"
8011: stepName = "helpers.Dependency"
8012: filename1 = Dependency("P01a")
8013: stepName = "doc.Occurrences.AddByFilename"
8014: occurrence2 = doc.Occurrences.AddByFilename(filename1)
8015: stepName = "helpers.ClearInitialRelations"
8016: ClearInitialRelations(occurrence2)
8017: stepName = "occurrence2.PutTransform"
8018: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
8019: stepName = "doc.Relations3d.AddGround"
8020: ground3 = doc.Relations3d.AddGround(occurrence2)
8021: stepName = "helpers.Dependency"
8022: filename4 = Dependency("P02a")
8023: stepName = "doc.Occurrences.AddByFilename"
8024: occurrence5 = doc.Occurrences.AddByFilename(filename4)
8025: stepName = "helpers.ClearInitialRelations"
8026: ClearInitialRelations(occurrence5)
8027: stepName = "occurrence5.PutTransform"
8028: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
8029: stepName = "occurrence2.OccurrenceDocument.Models.Item"
8030: componentmodel6 = occurrence2.OccurrenceDocument.Models.Item(1)
8031: stepName = "helpers.FaceAt"
8032: face7 = FaceAt(componentmodel6, 0.0, 0.0, 0.01, 0, 0, 1)
8033: stepName = "doc.CreateReference"
8034: reference8 = doc.CreateReference(occurrence2, face7)
8035: stepName = "occurrence5.OccurrenceDocument.Models.Item"
8036: componentmodel9 = occurrence5.OccurrenceDocument.Models.Item(1)
8037: stepName = "helpers.FaceAt"
8038: face10 = FaceAt(componentmodel9, 0.025, 0.0, 0.04, 0, 0, 1)
8039: stepName = "doc.CreateReference"
8040: reference11 = doc.CreateReference(occurrence5, face10)
8041: stepName = "doc.Relations3d.AddAngular"
8042: relation12 = doc.Relations3d.AddAngular(reference8, reference11, False, False, occurrence2, occurrence5, 0.7853981633974483, True, True, True)
8043: stepName = "helpers.CheckJoint"
8044: CheckJoint(relation12, "angular", 0.0, 0.7853981633974483, False)
8045: stepName = "helpers.CheckAssembly"
8046: CheckAssembly(doc, 2, 2, 1)
            Case "A05a"
8048: stepName = "helpers.Dependency"
8049: filename1 = Dependency("P03a")
8050: stepName = "doc.Occurrences.AddByFilename"
8051: occurrence2 = doc.Occurrences.AddByFilename(filename1)
8052: stepName = "helpers.ClearInitialRelations"
8053: ClearInitialRelations(occurrence2)
8054: stepName = "occurrence2.PutTransform"
8055: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
8056: stepName = "doc.Relations3d.AddGround"
8057: ground3 = doc.Relations3d.AddGround(occurrence2)
8058: stepName = "helpers.Dependency"
8059: filename4 = Dependency("P16a")
8060: stepName = "doc.Occurrences.AddByFilename"
8061: occurrence5 = doc.Occurrences.AddByFilename(filename4)
8062: stepName = "helpers.ClearInitialRelations"
8063: ClearInitialRelations(occurrence5)
8064: stepName = "occurrence5.PutTransform"
8065: occurrence5.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
8066: stepName = "occurrence5.OccurrenceDocument.Models.Item"
8067: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
8068: stepName = "helpers.CurvedEdgeAt"
8069: edge7 = CurvedEdgeAt(componentmodel6, 0.0025, 0.0, 0.0, 0, 1, 0)
8070: stepName = "doc.CreateReference"
8071: reference8 = doc.CreateReference(occurrence5, edge7)
8072: stepName = "occurrence2.OccurrenceDocument.Models.Item"
8073: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
8074: stepName = "helpers.CurvedEdgeAt"
8075: edge10 = CurvedEdgeAt(componentmodel9, 0.0025, 0.0, 0.01, 0, 1, 0)
8076: stepName = "doc.CreateReference"
8077: reference11 = doc.CreateReference(occurrence2, edge10)
8078: stepName = "occurrence5.OccurrenceDocument.Models.Item"
8079: componentmodel12 = occurrence5.OccurrenceDocument.Models.Item(1)
8080: stepName = "helpers.FaceAt"
8081: face13 = FaceAt(componentmodel12, 0.0025, 0.0, 0.0, 1, 0, 0)
8082: stepName = "doc.CreateReference"
8083: reference14 = doc.CreateReference(occurrence5, face13)
8084: stepName = "occurrence2.OccurrenceDocument.Models.Item"
8085: componentmodel15 = occurrence2.OccurrenceDocument.Models.Item(1)
8086: stepName = "helpers.FaceAt"
8087: face16 = FaceAt(componentmodel15, 0.0025, 0.0, 0.01, -1, 0, 0)
8088: stepName = "doc.CreateReference"
8089: reference17 = doc.CreateReference(occurrence2, face16)
8090: stepName = "doc.Relations3d.AddAxial"
8091: axial18 = doc.Relations3d.AddAxial(reference14, reference17, False)
8092: stepName = "occurrence5.OccurrenceDocument.Models.Item"
8093: componentmodel19 = occurrence5.OccurrenceDocument.Models.Item(1)
8094: stepName = "helpers.FaceAt"
8095: face20 = FaceAt(componentmodel19, 0.0025, 0.0, 0.0, 0, 0, -1)
8096: stepName = "doc.CreateReference"
8097: reference21 = doc.CreateReference(occurrence5, face20)
8098: stepName = "occurrence2.OccurrenceDocument.Models.Item"
8099: componentmodel22 = occurrence2.OccurrenceDocument.Models.Item(1)
8100: stepName = "helpers.FaceAt"
8101: face23 = FaceAt(componentmodel22, 0.0025, 0.0, 0.01, 0, 0, 1)
8102: stepName = "doc.CreateReference"
8103: reference24 = doc.CreateReference(occurrence2, face23)
8104: stepName = "doc.Relations3d.AddPlanar"
8105: array119 = TypedArray("Double", New Object() {0.0025, 0.0, 0.0})
8106: array120 = TypedArray("Double", New Object() {0.0025, 0.0, 0.01})
8107: relation25 = doc.Relations3d.AddPlanar(reference21, reference24, False, array119, array120)
8108: stepName = "relation25.FixedOffset"
8109: relation25.FixedOffset = True
8110: stepName = "relation25.Offset"
8111: relation25.Offset = 0.0
8112: stepName = "relation25.NormalsAligned"
8113: relation25.NormalsAligned = False
8114: stepName = "helpers.CheckJoint"
8115: CheckJoint(axial18, "axial", 0.0, 0.0, False)
8116: stepName = "helpers.CheckJoint"
8117: CheckJoint(relation25, "planar", 0.0, 0.0, False)
8118: stepName = "helpers.CheckAssembly"
8119: CheckAssembly(doc, 2, 3, 2)
            Case "A05b"
8121: stepName = "helpers.Dependency"
8122: filename1 = Dependency("P03a")
8123: stepName = "doc.Occurrences.AddByFilename"
8124: occurrence2 = doc.Occurrences.AddByFilename(filename1)
8125: stepName = "helpers.ClearInitialRelations"
8126: ClearInitialRelations(occurrence2)
8127: stepName = "occurrence2.PutTransform"
8128: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
8129: stepName = "doc.Relations3d.AddGround"
8130: ground3 = doc.Relations3d.AddGround(occurrence2)
8131: stepName = "helpers.Dependency"
8132: filename4 = Dependency("P16a")
8133: stepName = "doc.Occurrences.AddByFilename"
8134: occurrence5 = doc.Occurrences.AddByFilename(filename4)
8135: stepName = "helpers.ClearInitialRelations"
8136: ClearInitialRelations(occurrence5)
8137: stepName = "occurrence5.PutTransform"
8138: occurrence5.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
8139: stepName = "occurrence5.OccurrenceDocument.Models.Item"
8140: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
8141: stepName = "helpers.CurvedEdgeAt"
8142: edge7 = CurvedEdgeAt(componentmodel6, 0.0025, 0.0, 0.0, 0, 1, 0)
8143: stepName = "doc.CreateReference"
8144: reference8 = doc.CreateReference(occurrence5, edge7)
8145: stepName = "occurrence2.OccurrenceDocument.Models.Item"
8146: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
8147: stepName = "helpers.CurvedEdgeAt"
8148: edge10 = CurvedEdgeAt(componentmodel9, 0.0025, 0.0, 0.01, 0, 1, 0)
8149: stepName = "doc.CreateReference"
8150: reference11 = doc.CreateReference(occurrence2, edge10)
8151: stepName = "occurrence5.OccurrenceDocument.Models.Item"
8152: componentmodel12 = occurrence5.OccurrenceDocument.Models.Item(1)
8153: stepName = "helpers.FaceAt"
8154: face13 = FaceAt(componentmodel12, 0.0025, 0.0, 0.0, 1, 0, 0)
8155: stepName = "doc.CreateReference"
8156: reference14 = doc.CreateReference(occurrence5, face13)
8157: stepName = "occurrence2.OccurrenceDocument.Models.Item"
8158: componentmodel15 = occurrence2.OccurrenceDocument.Models.Item(1)
8159: stepName = "helpers.FaceAt"
8160: face16 = FaceAt(componentmodel15, 0.0025, 0.0, 0.01, -1, 0, 0)
8161: stepName = "doc.CreateReference"
8162: reference17 = doc.CreateReference(occurrence2, face16)
8163: stepName = "doc.Relations3d.AddAxial"
8164: axial18 = doc.Relations3d.AddAxial(reference14, reference17, False)
8165: stepName = "occurrence5.OccurrenceDocument.Models.Item"
8166: componentmodel19 = occurrence5.OccurrenceDocument.Models.Item(1)
8167: stepName = "helpers.FaceAt"
8168: face20 = FaceAt(componentmodel19, 0.0025, 0.0, 0.0, 0, 0, -1)
8169: stepName = "doc.CreateReference"
8170: reference21 = doc.CreateReference(occurrence5, face20)
8171: stepName = "occurrence2.OccurrenceDocument.Models.Item"
8172: componentmodel22 = occurrence2.OccurrenceDocument.Models.Item(1)
8173: stepName = "helpers.FaceAt"
8174: face23 = FaceAt(componentmodel22, 0.0025, 0.0, 0.01, 0, 0, 1)
8175: stepName = "doc.CreateReference"
8176: reference24 = doc.CreateReference(occurrence2, face23)
8177: stepName = "doc.Relations3d.AddPlanar"
8178: array121 = TypedArray("Double", New Object() {0.0025, 0.0, 0.0})
8179: array122 = TypedArray("Double", New Object() {0.0025, 0.0, 0.01})
8180: relation25 = doc.Relations3d.AddPlanar(reference21, reference24, False, array121, array122)
8181: stepName = "relation25.FixedOffset"
8182: relation25.FixedOffset = True
8183: stepName = "relation25.Offset"
8184: relation25.Offset = 0.002
8185: stepName = "relation25.NormalsAligned"
8186: relation25.NormalsAligned = False
8187: stepName = "helpers.CheckJoint"
8188: CheckJoint(axial18, "axial", 0.0, 0.0, False)
8189: stepName = "helpers.CheckJoint"
8190: CheckJoint(relation25, "planar", 0.002, 0.0, False)
8191: stepName = "helpers.CheckAssembly"
8192: CheckAssembly(doc, 2, 3, 2)
            Case "A06a"
8194: stepName = "helpers.Dependency"
8195: filename1 = Dependency("P01a")
8196: stepName = "doc.Occurrences.AddByFilename"
8197: occurrence2 = doc.Occurrences.AddByFilename(filename1)
8198: stepName = "helpers.ClearInitialRelations"
8199: ClearInitialRelations(occurrence2)
8200: stepName = "occurrence2.PutTransform"
8201: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
8202: stepName = "doc.Relations3d.AddGround"
8203: ground3 = doc.Relations3d.AddGround(occurrence2)
8204: stepName = "helpers.Dependency"
8205: filename4 = Dependency("P16a")
8206: stepName = "doc.Occurrences.AddByFilename"
8207: occurrence5 = doc.Occurrences.AddByFilename(filename4)
8208: stepName = "helpers.ClearInitialRelations"
8209: ClearInitialRelations(occurrence5)
8210: stepName = "occurrence5.PutTransform"
8211: occurrence5.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
8212: stepName = "occurrence5.OccurrenceDocument.Models.Item"
8213: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
8214: stepName = "helpers.FaceAt"
8215: face7 = FaceAt(componentmodel6, 0.0025, 0.0, 0.01, 1, 0, 0)
8216: stepName = "doc.CreateReference"
8217: reference8 = doc.CreateReference(occurrence5, face7)
8218: stepName = "occurrence2.OccurrenceDocument.Models.Item"
8219: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
8220: stepName = "helpers.FaceAt"
8221: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.01, 0, 0, 1)
8222: stepName = "doc.CreateReference"
8223: reference11 = doc.CreateReference(occurrence2, face10)
8224: stepName = "doc.Relations3d.AddTangent"
8225: array123 = TypedArray("Double", New Object() {0.0025, 0.0, 0.01})
8226: array124 = TypedArray("Double", New Object() {0.0, 0.0, 0.01})
8227: relation12 = doc.Relations3d.AddTangent(reference8, reference11, array123, array124, 0.0, True)
8228: stepName = "helpers.CheckJoint"
8229: CheckJoint(relation12, "tangent", 0.0, 0.0, False)
8230: stepName = "helpers.CheckAssembly"
8231: CheckAssembly(doc, 2, 2, 1)
            Case "A06b"
8233: stepName = "helpers.Dependency"
8234: filename1 = Dependency("P01a")
8235: stepName = "doc.Occurrences.AddByFilename"
8236: occurrence2 = doc.Occurrences.AddByFilename(filename1)
8237: stepName = "helpers.ClearInitialRelations"
8238: ClearInitialRelations(occurrence2)
8239: stepName = "occurrence2.PutTransform"
8240: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
8241: stepName = "doc.Relations3d.AddGround"
8242: ground3 = doc.Relations3d.AddGround(occurrence2)
8243: stepName = "helpers.Dependency"
8244: filename4 = Dependency("P16a")
8245: stepName = "doc.Occurrences.AddByFilename"
8246: occurrence5 = doc.Occurrences.AddByFilename(filename4)
8247: stepName = "helpers.ClearInitialRelations"
8248: ClearInitialRelations(occurrence5)
8249: stepName = "occurrence5.PutTransform"
8250: occurrence5.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
8251: stepName = "occurrence5.OccurrenceDocument.Models.Item"
8252: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
8253: stepName = "helpers.FaceAt"
8254: face7 = FaceAt(componentmodel6, 0.0025, 0.0, 0.01, 1, 0, 0)
8255: stepName = "doc.CreateReference"
8256: reference8 = doc.CreateReference(occurrence5, face7)
8257: stepName = "occurrence2.OccurrenceDocument.Models.Item"
8258: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
8259: stepName = "helpers.FaceAt"
8260: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.01, 0, 0, 1)
8261: stepName = "doc.CreateReference"
8262: reference11 = doc.CreateReference(occurrence2, face10)
8263: stepName = "doc.Relations3d.AddTangent"
8264: array125 = TypedArray("Double", New Object() {0.0025, 0.0, 0.01})
8265: array126 = TypedArray("Double", New Object() {0.0, 0.0, 0.01})
8266: relation12 = doc.Relations3d.AddTangent(reference8, reference11, array125, array126, 0.0, False)
8267: stepName = "helpers.CheckJoint"
8268: CheckJoint(relation12, "tangent", 0.0, 0.0, False)
8269: stepName = "helpers.CheckAssembly"
8270: CheckAssembly(doc, 2, 2, 1)
            Case "A07a"
8272: stepName = "helpers.Dependency"
8273: filename1 = Dependency("P01a")
8274: stepName = "doc.Occurrences.AddByFilename"
8275: occurrence2 = doc.Occurrences.AddByFilename(filename1)
8276: stepName = "helpers.ClearInitialRelations"
8277: ClearInitialRelations(occurrence2)
8278: stepName = "occurrence2.PutTransform"
8279: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
8280: stepName = "doc.Relations3d.AddGround"
8281: ground3 = doc.Relations3d.AddGround(occurrence2)
8282: stepName = "helpers.Dependency"
8283: filename4 = Dependency("P02a")
8284: stepName = "doc.Occurrences.AddByFilename"
8285: occurrence5 = doc.Occurrences.AddByFilename(filename4)
8286: stepName = "helpers.ClearInitialRelations"
8287: ClearInitialRelations(occurrence5)
8288: stepName = "occurrence5.PutTransform"
8289: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
8290: stepName = "helpers.PatternOccurrence"
8291: PatternOccurrence(doc, occurrence5, "linear", 3, 0.07, "X")
8292: stepName = "helpers.CheckPlacements"
8293: array127 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 70.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 140.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 210.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0})
8294: CheckPlacements(doc, array127)
8295: stepName = "helpers.CheckDistinctOccurrences"
8296: CheckDistinctOccurrences(doc, 4)
8297: stepName = "helpers.CheckAssembly"
8298: CheckAssembly(doc, -1, 1, 0)
            Case "A07b"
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
8311: filename4 = Dependency("P02a")
8312: stepName = "doc.Occurrences.AddByFilename"
8313: occurrence5 = doc.Occurrences.AddByFilename(filename4)
8314: stepName = "helpers.ClearInitialRelations"
8315: ClearInitialRelations(occurrence5)
8316: stepName = "occurrence5.PutTransform"
8317: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
8318: stepName = "helpers.PatternOccurrence"
8319: PatternOccurrence(doc, occurrence5, "linear", 4, 0.07, "X")
8320: stepName = "helpers.CheckPlacements"
8321: array128 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 70.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 140.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 210.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 280.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0})
8322: CheckPlacements(doc, array128)
8323: stepName = "helpers.CheckDistinctOccurrences"
8324: CheckDistinctOccurrences(doc, 5)
8325: stepName = "helpers.CheckAssembly"
8326: CheckAssembly(doc, -1, 1, 0)
            Case "A08a"
8328: stepName = "helpers.Dependency"
8329: filename1 = Dependency("P01a")
8330: stepName = "doc.Occurrences.AddByFilename"
8331: occurrence2 = doc.Occurrences.AddByFilename(filename1)
8332: stepName = "helpers.ClearInitialRelations"
8333: ClearInitialRelations(occurrence2)
8334: stepName = "occurrence2.PutTransform"
8335: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
8336: stepName = "doc.Relations3d.AddGround"
8337: ground3 = doc.Relations3d.AddGround(occurrence2)
8338: stepName = "helpers.Dependency"
8339: filename4 = Dependency("P02a")
8340: stepName = "doc.Occurrences.AddByFilename"
8341: occurrence5 = doc.Occurrences.AddByFilename(filename4)
8342: stepName = "helpers.ClearInitialRelations"
8343: ClearInitialRelations(occurrence5)
8344: stepName = "occurrence5.PutTransform"
8345: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
8346: stepName = "helpers.AssemblyState"
8347: array129 = TypedArray("Occurrence", New Object() {occurrence5})
8348: AssemblyState(doc, array129, "second", "master", True)
8349: stepName = "helpers.CheckAssembly"
8350: CheckAssembly(doc, 2, 1, 0)
            Case "A08b"
8352: stepName = "helpers.Dependency"
8353: filename1 = Dependency("P01a")
8354: stepName = "doc.Occurrences.AddByFilename"
8355: occurrence2 = doc.Occurrences.AddByFilename(filename1)
8356: stepName = "helpers.ClearInitialRelations"
8357: ClearInitialRelations(occurrence2)
8358: stepName = "occurrence2.PutTransform"
8359: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
8360: stepName = "doc.Relations3d.AddGround"
8361: ground3 = doc.Relations3d.AddGround(occurrence2)
8362: stepName = "helpers.Dependency"
8363: filename4 = Dependency("P02a")
8364: stepName = "doc.Occurrences.AddByFilename"
8365: occurrence5 = doc.Occurrences.AddByFilename(filename4)
8366: stepName = "helpers.ClearInitialRelations"
8367: ClearInitialRelations(occurrence5)
8368: stepName = "occurrence5.PutTransform"
8369: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
8370: stepName = "helpers.AssemblyState"
8371: array130 = TypedArray("Occurrence", New Object() {occurrence5})
8372: AssemblyState(doc, array130, "second", "second", True)
8373: stepName = "helpers.CheckAssembly"
8374: CheckAssembly(doc, 1, 1, 0)
            Case "A09a"
8376: stepName = "helpers.Dependency"
8377: filename1 = Dependency("P01a")
8378: stepName = "doc.Occurrences.AddByFilename"
8379: occurrence2 = doc.Occurrences.AddByFilename(filename1)
8380: stepName = "helpers.ClearInitialRelations"
8381: ClearInitialRelations(occurrence2)
8382: stepName = "occurrence2.PutTransform"
8383: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
8384: stepName = "doc.Relations3d.AddGround"
8385: ground3 = doc.Relations3d.AddGround(occurrence2)
8386: stepName = "helpers.Dependency"
8387: filename4 = Dependency("P02a")
8388: stepName = "doc.Occurrences.AddByFilename"
8389: occurrence5 = doc.Occurrences.AddByFilename(filename4)
8390: stepName = "helpers.ClearInitialRelations"
8391: ClearInitialRelations(occurrence5)
8392: stepName = "occurrence5.PutTransform"
8393: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
8394: stepName = "helpers.AssemblyState"
8395: array131 = TypedArray("Occurrence", New Object() {occurrence5})
8396: AssemblyState(doc, array131, "View1", "Default", False)
8397: stepName = "helpers.CheckAssembly"
8398: CheckAssembly(doc, 2, 1, 0)
            Case "A09b"
8400: stepName = "helpers.Dependency"
8401: filename1 = Dependency("P01a")
8402: stepName = "doc.Occurrences.AddByFilename"
8403: occurrence2 = doc.Occurrences.AddByFilename(filename1)
8404: stepName = "helpers.ClearInitialRelations"
8405: ClearInitialRelations(occurrence2)
8406: stepName = "occurrence2.PutTransform"
8407: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
8408: stepName = "doc.Relations3d.AddGround"
8409: ground3 = doc.Relations3d.AddGround(occurrence2)
8410: stepName = "helpers.Dependency"
8411: filename4 = Dependency("P02a")
8412: stepName = "doc.Occurrences.AddByFilename"
8413: occurrence5 = doc.Occurrences.AddByFilename(filename4)
8414: stepName = "helpers.ClearInitialRelations"
8415: ClearInitialRelations(occurrence5)
8416: stepName = "occurrence5.PutTransform"
8417: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
8418: stepName = "helpers.AssemblyState"
8419: array132 = TypedArray("Occurrence", New Object() {occurrence5})
8420: AssemblyState(doc, array132, "View1", "View1", False)
8421: stepName = "helpers.CheckAssembly"
8422: CheckAssembly(doc, 2, 1, 0)
            Case "A10a"
8424: stepName = "helpers.Dependency"
8425: filename1 = Dependency("P01a")
8426: stepName = "doc.Occurrences.AddByFilename"
8427: occurrence2 = doc.Occurrences.AddByFilename(filename1)
8428: stepName = "helpers.ClearInitialRelations"
8429: ClearInitialRelations(occurrence2)
8430: stepName = "occurrence2.PutTransform"
8431: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
8432: stepName = "doc.Relations3d.AddGround"
8433: ground3 = doc.Relations3d.AddGround(occurrence2)
8434: stepName = "helpers.Dependency"
8435: filename4 = Dependency("P02a")
8436: stepName = "doc.Occurrences.AddByFilename"
8437: occurrence5 = doc.Occurrences.AddByFilename(filename4)
8438: stepName = "helpers.ClearInitialRelations"
8439: ClearInitialRelations(occurrence5)
8440: stepName = "occurrence5.PutTransform"
8441: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
8442: stepName = "helpers.ApplyAppearance"
8443: ApplyAppearance(doc, occurrence2, "blue", "occurrence")
8444: stepName = "helpers.CheckAssembly"
8445: CheckAssembly(doc, 2, 1, 0)
            Case "A10b"
8447: stepName = "helpers.Dependency"
8448: filename1 = Dependency("P01a")
8449: stepName = "doc.Occurrences.AddByFilename"
8450: occurrence2 = doc.Occurrences.AddByFilename(filename1)
8451: stepName = "helpers.ClearInitialRelations"
8452: ClearInitialRelations(occurrence2)
8453: stepName = "occurrence2.PutTransform"
8454: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
8455: stepName = "doc.Relations3d.AddGround"
8456: ground3 = doc.Relations3d.AddGround(occurrence2)
8457: stepName = "helpers.Dependency"
8458: filename4 = Dependency("P02a")
8459: stepName = "doc.Occurrences.AddByFilename"
8460: occurrence5 = doc.Occurrences.AddByFilename(filename4)
8461: stepName = "helpers.ClearInitialRelations"
8462: ClearInitialRelations(occurrence5)
8463: stepName = "occurrence5.PutTransform"
8464: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
8465: stepName = "helpers.ApplyAppearance"
8466: ApplyAppearance(doc, occurrence2, "green", "occurrence")
8467: stepName = "helpers.CheckAssembly"
8468: CheckAssembly(doc, 2, 1, 0)
            Case "A11a"
8470: stepName = "helpers.Dependency"
8471: filename1 = Dependency("P01a")
8472: stepName = "doc.Occurrences.AddByFilename"
8473: occurrence2 = doc.Occurrences.AddByFilename(filename1)
8474: stepName = "helpers.ClearInitialRelations"
8475: ClearInitialRelations(occurrence2)
8476: stepName = "occurrence2.PutTransform"
8477: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
8478: stepName = "doc.Relations3d.AddGround"
8479: ground3 = doc.Relations3d.AddGround(occurrence2)
8480: stepName = "helpers.Dependency"
8481: filename4 = Dependency("P01a")
8482: stepName = "doc.Occurrences.AddByFilename"
8483: occurrence5 = doc.Occurrences.AddByFilename(filename4)
8484: stepName = "helpers.ClearInitialRelations"
8485: ClearInitialRelations(occurrence5)
8486: stepName = "occurrence5.PutTransform"
8487: occurrence5.PutTransform(0.04, 0.0, 0.0, 0, 0, 1.5707963267948966)
8488: stepName = "helpers.CheckFree"
8489: CheckFree(occurrence5, "block2", "XYZ", "XYZ")
8490: stepName = "helpers.CheckPlacements"
8491: array133 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 40.0, 0.0, 0.0, 0.0, -1.0, 0.0, 1.0, 0.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0})
8492: CheckPlacements(doc, array133)
8493: stepName = "helpers.CheckAssembly"
8494: CheckAssembly(doc, 2, 1, 0)
            Case "A11b"
8496: stepName = "helpers.Dependency"
8497: filename1 = Dependency("P01a")
8498: stepName = "doc.Occurrences.AddByFilename"
8499: occurrence2 = doc.Occurrences.AddByFilename(filename1)
8500: stepName = "helpers.ClearInitialRelations"
8501: ClearInitialRelations(occurrence2)
8502: stepName = "occurrence2.PutTransform"
8503: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
8504: stepName = "doc.Relations3d.AddGround"
8505: ground3 = doc.Relations3d.AddGround(occurrence2)
8506: stepName = "helpers.Dependency"
8507: filename4 = Dependency("P01a")
8508: stepName = "doc.Occurrences.AddByFilename"
8509: occurrence5 = doc.Occurrences.AddByFilename(filename4)
8510: stepName = "helpers.ClearInitialRelations"
8511: ClearInitialRelations(occurrence5)
8512: stepName = "occurrence5.PutTransform"
8513: occurrence5.PutTransform(0.04, 0.0, 0.02, 3.141592653589793, 0, 0)
8514: stepName = "helpers.CheckFree"
8515: CheckFree(occurrence5, "block2", "XYZ", "XYZ")
8516: stepName = "helpers.CheckPlacements"
8517: array134 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 40.0, 0.0, 20.0, 1.0, 0.0, 0.0, 0.0, -1.0, 0.0, 0.0, 0.0, -1.0, 1.0, 1.0})
8518: CheckPlacements(doc, array134)
8519: stepName = "helpers.CheckAssembly"
8520: CheckAssembly(doc, 2, 1, 0)
            Case "A11c"
8522: stepName = "helpers.Dependency"
8523: filename1 = Dependency("P01a")
8524: stepName = "doc.Occurrences.AddByFilename"
8525: occurrence2 = doc.Occurrences.AddByFilename(filename1)
8526: stepName = "helpers.ClearInitialRelations"
8527: ClearInitialRelations(occurrence2)
8528: stepName = "occurrence2.PutTransform"
8529: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
8530: stepName = "doc.Relations3d.AddGround"
8531: ground3 = doc.Relations3d.AddGround(occurrence2)
8532: stepName = "helpers.Dependency"
8533: filename4 = Dependency("P01a")
8534: stepName = "doc.Occurrences.AddByFilename"
8535: occurrence5 = doc.Occurrences.AddByFilename(filename4)
8536: stepName = "helpers.ClearInitialRelations"
8537: ClearInitialRelations(occurrence5)
8538: stepName = "occurrence5.PutTransform"
8539: occurrence5.PutTransform(0.04, 0.0, 0.0, 0, 1.5707963267948966, 0)
8540: stepName = "helpers.CheckFree"
8541: CheckFree(occurrence5, "block2", "XYZ", "XYZ")
8542: stepName = "helpers.CheckPlacements"
8543: array135 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 40.0, 0.0, 0.0, 0.0, 0.0, 1.0, 0.0, 1.0, 0.0, -1.0, 0.0, 0.0, 1.0, 1.0})
8544: CheckPlacements(doc, array135)
8545: stepName = "helpers.CheckAssembly"
8546: CheckAssembly(doc, 2, 1, 0)
            Case "A12a"
8548: stepName = "helpers.SubAssemblyFile"
8549: filename1 = SubAssemblyFile(doc, "A12a/A12-sub", "A12-sub")
8550: stepName = "helpers.Dependency"
8551: filename2 = Dependency("P02a")
8552: stepName = "doc.Occurrences.AddByFilename"
8553: occurrence3 = doc.Occurrences.AddByFilename(filename2)
8554: stepName = "helpers.ClearInitialRelations"
8555: ClearInitialRelations(occurrence3)
8556: stepName = "occurrence3.PutTransform"
8557: occurrence3.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
8558: stepName = "doc.Relations3d.AddGround"
8559: ground4 = doc.Relations3d.AddGround(occurrence3)
8560: stepName = "doc.Occurrences.AddByFilename"
8561: occurrence5 = doc.Occurrences.AddByFilename(filename1)
8562: stepName = "helpers.ClearInitialRelations"
8563: ClearInitialRelations(occurrence5)
8564: stepName = "occurrence5.PutTransform"
8565: occurrence5.PutTransform(0.06, 0.0, 0.0, 0, 0, 0)
8566: stepName = "helpers.CheckFree"
8567: CheckFree(occurrence5, "sub", "XYZ", "XYZ")
8568: stepName = "helpers.CheckPlacements"
8569: array136 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0, 60.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 60.0, 0.0, 10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0})
8570: CheckPlacements(doc, array136)
8571: stepName = "helpers.CheckAssembly"
8572: CheckAssembly(doc, 2, 1, 0)
            Case "A12b"
8574: stepName = "helpers.SubAssemblyFile"
8575: filename1 = SubAssemblyFile(doc, "A12b/A12-sub", "A12-sub")
8576: stepName = "helpers.Dependency"
8577: filename2 = Dependency("P02a")
8578: stepName = "doc.Occurrences.AddByFilename"
8579: occurrence3 = doc.Occurrences.AddByFilename(filename2)
8580: stepName = "helpers.ClearInitialRelations"
8581: ClearInitialRelations(occurrence3)
8582: stepName = "occurrence3.PutTransform"
8583: occurrence3.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
8584: stepName = "doc.Relations3d.AddGround"
8585: ground4 = doc.Relations3d.AddGround(occurrence3)
8586: stepName = "doc.Occurrences.AddByFilename"
8587: occurrence5 = doc.Occurrences.AddByFilename(filename1)
8588: stepName = "helpers.ClearInitialRelations"
8589: ClearInitialRelations(occurrence5)
8590: stepName = "occurrence5.PutTransform"
8591: occurrence5.PutTransform(0.06, 0.0, 0.0, 0, 0, 0)
8592: stepName = "doc.Relations3d.AddGround"
8593: ground6 = doc.Relations3d.AddGround(occurrence5)
8594: stepName = "helpers.CheckPlacements"
8595: array137 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0, 60.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 60.0, 0.0, 10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0})
8596: CheckPlacements(doc, array137)
8597: stepName = "helpers.CheckAssembly"
8598: CheckAssembly(doc, 2, 2, 0)
            Case "A12c"
8600: stepName = "helpers.SubAssemblyFile"
8601: filename1 = SubAssemblyFile(doc, "A12c/A12-sub", "A12-sub")
8602: stepName = "helpers.Dependency"
8603: filename2 = Dependency("P02a")
8604: stepName = "doc.Occurrences.AddByFilename"
8605: occurrence3 = doc.Occurrences.AddByFilename(filename2)
8606: stepName = "helpers.ClearInitialRelations"
8607: ClearInitialRelations(occurrence3)
8608: stepName = "occurrence3.PutTransform"
8609: occurrence3.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
8610: stepName = "doc.Relations3d.AddGround"
8611: ground4 = doc.Relations3d.AddGround(occurrence3)
8612: stepName = "doc.Occurrences.AddByFilename"
8613: occurrence5 = doc.Occurrences.AddByFilename(filename1)
8614: stepName = "helpers.ClearInitialRelations"
8615: ClearInitialRelations(occurrence5)
8616: stepName = "occurrence5.PutTransform"
8617: occurrence5.PutTransform(0.06, 0.0, 0.0, 0, 0, 1.5707963267948966)
8618: stepName = "helpers.CheckFree"
8619: CheckFree(occurrence5, "sub", "XYZ", "XYZ")
8620: stepName = "helpers.CheckPlacements"
8621: array138 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0, 60.0, 0.0, 0.0, 0.0, -1.0, 0.0, 1.0, 0.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 60.0, 0.0, 10.0, 0.0, -1.0, 0.0, 1.0, 0.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0})
8622: CheckPlacements(doc, array138)
8623: stepName = "helpers.CheckAssembly"
8624: CheckAssembly(doc, 2, 1, 0)
            Case "A13a"
8626: stepName = "helpers.SubAssemblyFile"
8627: filename1 = SubAssemblyFile(doc, "A13a/A13-pair", "A13-pair")
8628: stepName = "helpers.SubAssemblyFile"
8629: filename2 = SubAssemblyFile(doc, "A13a/A13-mid", "A13-mid")
8630: stepName = "doc.Occurrences.AddByFilename"
8631: occurrence3 = doc.Occurrences.AddByFilename(filename2)
8632: stepName = "helpers.ClearInitialRelations"
8633: ClearInitialRelations(occurrence3)
8634: stepName = "occurrence3.PutTransform"
8635: occurrence3.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
8636: stepName = "doc.Relations3d.AddGround"
8637: ground4 = doc.Relations3d.AddGround(occurrence3)
8638: stepName = "helpers.CheckPlacements"
8639: array139 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 0.0, 0.0, 10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0})
8640: CheckPlacements(doc, array139)
8641: stepName = "helpers.CheckAssembly"
8642: CheckAssembly(doc, 1, 1, 0)
            Case "A13b"
8644: stepName = "helpers.SubAssemblyFile"
8645: filename1 = SubAssemblyFile(doc, "A13b/A13-pair", "A13-pair")
8646: stepName = "helpers.SubAssemblyFile"
8647: filename2 = SubAssemblyFile(doc, "A13b/A13-mid", "A13-mid")
8648: stepName = "doc.Occurrences.AddByFilename"
8649: occurrence3 = doc.Occurrences.AddByFilename(filename2)
8650: stepName = "helpers.ClearInitialRelations"
8651: ClearInitialRelations(occurrence3)
8652: stepName = "occurrence3.PutTransform"
8653: occurrence3.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
8654: stepName = "doc.Relations3d.AddGround"
8655: ground4 = doc.Relations3d.AddGround(occurrence3)
8656: stepName = "doc.Occurrences.AddByFilename"
8657: occurrence5 = doc.Occurrences.AddByFilename(filename2)
8658: stepName = "helpers.ClearInitialRelations"
8659: ClearInitialRelations(occurrence5)
8660: stepName = "occurrence5.PutTransform"
8661: occurrence5.PutTransform(0.08, 0.0, 0.0, 0, 0, 1.5707963267948966)
8662: stepName = "helpers.CheckFree"
8663: CheckFree(occurrence5, "mid2", "XYZ", "XYZ")
8664: stepName = "helpers.CheckPlacements"
8665: array140 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 0.0, 0.0, 10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0, 80.0, 0.0, 0.0, 0.0, -1.0, 0.0, 1.0, 0.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0, 80.0, 0.0, 0.0, 0.0, -1.0, 0.0, 1.0, 0.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 80.0, 0.0, 10.0, 0.0, -1.0, 0.0, 1.0, 0.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0})
8666: CheckPlacements(doc, array140)
8667: stepName = "helpers.CheckAssembly"
8668: CheckAssembly(doc, 2, 1, 0)
            Case "A14a"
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
8687: occurrence5.PutTransform(0.0, 0.0, 0.01, 0, 0, 0)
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
8701: array141 = TypedArray("Double", New Object() {0.0, 0.0, 0.0})
8702: array142 = TypedArray("Double", New Object() {0.0, 0.0, 0.01})
8703: relation12 = doc.Relations3d.AddPlanar(reference8, reference11, False, array141, array142)
8704: stepName = "relation12.FixedOffset"
8705: relation12.FixedOffset = True
8706: stepName = "relation12.Offset"
8707: relation12.Offset = 0.0
8708: stepName = "relation12.NormalsAligned"
8709: relation12.NormalsAligned = False
8710: stepName = "occurrence5.OccurrenceDocument.Models.Item"
8711: componentmodel13 = occurrence5.OccurrenceDocument.Models.Item(1)
8712: stepName = "helpers.FaceAt"
8713: face14 = FaceAt(componentmodel13, 0.01, 0.0, 0.005, 1, 0, 0)
8714: stepName = "doc.CreateReference"
8715: reference15 = doc.CreateReference(occurrence5, face14)
8716: stepName = "occurrence2.OccurrenceDocument.Models.Item"
8717: componentmodel16 = occurrence2.OccurrenceDocument.Models.Item(1)
8718: stepName = "helpers.FaceAt"
8719: face17 = FaceAt(componentmodel16, 0.01, 0.0, 0.005, 1, 0, 0)
8720: stepName = "doc.CreateReference"
8721: reference18 = doc.CreateReference(occurrence2, face17)
8722: stepName = "doc.Relations3d.AddPlanar"
8723: array143 = TypedArray("Double", New Object() {0.01, 0.0, 0.005})
8724: array144 = TypedArray("Double", New Object() {0.01, 0.0, 0.005})
8725: relation19 = doc.Relations3d.AddPlanar(reference15, reference18, True, array143, array144)
8726: stepName = "relation19.FixedOffset"
8727: relation19.FixedOffset = True
8728: stepName = "relation19.Offset"
8729: relation19.Offset = 0.0
8730: stepName = "relation19.NormalsAligned"
8731: relation19.NormalsAligned = True
8732: stepName = "occurrence5.OccurrenceDocument.Models.Item"
8733: componentmodel20 = occurrence5.OccurrenceDocument.Models.Item(1)
8734: stepName = "helpers.FaceAt"
8735: face21 = FaceAt(componentmodel20, 0.0, 0.015, 0.005, 0, 1, 0)
8736: stepName = "doc.CreateReference"
8737: reference22 = doc.CreateReference(occurrence5, face21)
8738: stepName = "occurrence2.OccurrenceDocument.Models.Item"
8739: componentmodel23 = occurrence2.OccurrenceDocument.Models.Item(1)
8740: stepName = "helpers.FaceAt"
8741: face24 = FaceAt(componentmodel23, 0.0, 0.015, 0.005, 0, 1, 0)
8742: stepName = "doc.CreateReference"
8743: reference25 = doc.CreateReference(occurrence2, face24)
8744: stepName = "doc.Relations3d.AddPlanar"
8745: array145 = TypedArray("Double", New Object() {0.0, 0.015, 0.005})
8746: array146 = TypedArray("Double", New Object() {0.0, 0.015, 0.005})
8747: relation26 = doc.Relations3d.AddPlanar(reference22, reference25, True, array145, array146)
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
8763: array147 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 0.0, 0.0, 10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0})
8764: CheckPlacements(doc, array147)
8765: stepName = "helpers.CheckAssembly"
8766: CheckAssembly(doc, 2, 4, 3)
            Case "A14b"
8768: stepName = "helpers.Dependency"
8769: filename1 = Dependency("P01a")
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
8785: occurrence5.PutTransform(0.005, 0.0, 0.01, 0, 0, 0)
8786: stepName = "occurrence5.OccurrenceDocument.Models.Item"
8787: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
8788: stepName = "helpers.FaceAt"
8789: face7 = FaceAt(componentmodel6, 0.0, 0.0, 0.0, 0, 0, -1)
8790: stepName = "doc.CreateReference"
8791: reference8 = doc.CreateReference(occurrence5, face7)
8792: stepName = "occurrence2.OccurrenceDocument.Models.Item"
8793: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
8794: stepName = "helpers.FaceAt"
8795: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.01, 0, 0, 1)
8796: stepName = "doc.CreateReference"
8797: reference11 = doc.CreateReference(occurrence2, face10)
8798: stepName = "doc.Relations3d.AddPlanar"
8799: array148 = TypedArray("Double", New Object() {0.0, 0.0, 0.0})
8800: array149 = TypedArray("Double", New Object() {0.0, 0.0, 0.01})
8801: relation12 = doc.Relations3d.AddPlanar(reference8, reference11, False, array148, array149)
8802: stepName = "relation12.FixedOffset"
8803: relation12.FixedOffset = True
8804: stepName = "relation12.Offset"
8805: relation12.Offset = 0.0
8806: stepName = "relation12.NormalsAligned"
8807: relation12.NormalsAligned = False
8808: stepName = "occurrence5.OccurrenceDocument.Models.Item"
8809: componentmodel13 = occurrence5.OccurrenceDocument.Models.Item(1)
8810: stepName = "helpers.FaceAt"
8811: face14 = FaceAt(componentmodel13, 0.01, 0.0, 0.005, 1, 0, 0)
8812: stepName = "doc.CreateReference"
8813: reference15 = doc.CreateReference(occurrence5, face14)
8814: stepName = "occurrence2.OccurrenceDocument.Models.Item"
8815: componentmodel16 = occurrence2.OccurrenceDocument.Models.Item(1)
8816: stepName = "helpers.FaceAt"
8817: face17 = FaceAt(componentmodel16, 0.01, 0.0, 0.005, 1, 0, 0)
8818: stepName = "doc.CreateReference"
8819: reference18 = doc.CreateReference(occurrence2, face17)
8820: stepName = "doc.Relations3d.AddPlanar"
8821: array150 = TypedArray("Double", New Object() {0.01, 0.0, 0.005})
8822: array151 = TypedArray("Double", New Object() {0.01, 0.0, 0.005})
8823: relation19 = doc.Relations3d.AddPlanar(reference15, reference18, True, array150, array151)
8824: stepName = "relation19.FixedOffset"
8825: relation19.FixedOffset = True
8826: stepName = "relation19.Offset"
8827: relation19.Offset = -0.005
8828: stepName = "relation19.NormalsAligned"
8829: relation19.NormalsAligned = True
8830: stepName = "occurrence5.OccurrenceDocument.Models.Item"
8831: componentmodel20 = occurrence5.OccurrenceDocument.Models.Item(1)
8832: stepName = "helpers.FaceAt"
8833: face21 = FaceAt(componentmodel20, 0.0, 0.015, 0.005, 0, 1, 0)
8834: stepName = "doc.CreateReference"
8835: reference22 = doc.CreateReference(occurrence5, face21)
8836: stepName = "occurrence2.OccurrenceDocument.Models.Item"
8837: componentmodel23 = occurrence2.OccurrenceDocument.Models.Item(1)
8838: stepName = "helpers.FaceAt"
8839: face24 = FaceAt(componentmodel23, 0.0, 0.015, 0.005, 0, 1, 0)
8840: stepName = "doc.CreateReference"
8841: reference25 = doc.CreateReference(occurrence2, face24)
8842: stepName = "doc.Relations3d.AddPlanar"
8843: array152 = TypedArray("Double", New Object() {0.0, 0.015, 0.005})
8844: array153 = TypedArray("Double", New Object() {0.0, 0.015, 0.005})
8845: relation26 = doc.Relations3d.AddPlanar(reference22, reference25, True, array152, array153)
8846: stepName = "relation26.FixedOffset"
8847: relation26.FixedOffset = True
8848: stepName = "relation26.Offset"
8849: relation26.Offset = 0.0
8850: stepName = "relation26.NormalsAligned"
8851: relation26.NormalsAligned = True
8852: stepName = "helpers.CheckJoint"
8853: CheckJoint(relation12, "planar", 0.0, 0.0, False)
8854: stepName = "helpers.CheckJoint"
8855: CheckJoint(relation19, "planar", -0.005, 0.0, True)
8856: stepName = "helpers.CheckJoint"
8857: CheckJoint(relation26, "planar", 0.0, 0.0, True)
8858: stepName = "helpers.CheckFree"
8859: CheckFree(occurrence5, "block2", "", "")
8860: stepName = "helpers.CheckPlacements"
8861: array154 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 5.0, 0.0, 10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0})
8862: CheckPlacements(doc, array154)
8863: stepName = "helpers.CheckAssembly"
8864: CheckAssembly(doc, 2, 4, 3)
            Case "A14c"
8866: stepName = "helpers.Dependency"
8867: filename1 = Dependency("P01a")
8868: stepName = "doc.Occurrences.AddByFilename"
8869: occurrence2 = doc.Occurrences.AddByFilename(filename1)
8870: stepName = "helpers.ClearInitialRelations"
8871: ClearInitialRelations(occurrence2)
8872: stepName = "occurrence2.PutTransform"
8873: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
8874: stepName = "doc.Relations3d.AddGround"
8875: ground3 = doc.Relations3d.AddGround(occurrence2)
8876: stepName = "helpers.Dependency"
8877: filename4 = Dependency("P01a")
8878: stepName = "doc.Occurrences.AddByFilename"
8879: occurrence5 = doc.Occurrences.AddByFilename(filename4)
8880: stepName = "helpers.ClearInitialRelations"
8881: ClearInitialRelations(occurrence5)
8882: stepName = "occurrence5.PutTransform"
8883: occurrence5.PutTransform(0.0, 0.0, 0.01, 0, 0, 3.141592653589793)
8884: stepName = "occurrence5.OccurrenceDocument.Models.Item"
8885: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
8886: stepName = "helpers.FaceAt"
8887: face7 = FaceAt(componentmodel6, 0.0, 0.0, 0.0, 0, 0, -1)
8888: stepName = "doc.CreateReference"
8889: reference8 = doc.CreateReference(occurrence5, face7)
8890: stepName = "occurrence2.OccurrenceDocument.Models.Item"
8891: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
8892: stepName = "helpers.FaceAt"
8893: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.01, 0, 0, 1)
8894: stepName = "doc.CreateReference"
8895: reference11 = doc.CreateReference(occurrence2, face10)
8896: stepName = "doc.Relations3d.AddPlanar"
8897: array155 = TypedArray("Double", New Object() {0.0, 0.0, 0.0})
8898: array156 = TypedArray("Double", New Object() {0.0, 0.0, 0.01})
8899: relation12 = doc.Relations3d.AddPlanar(reference8, reference11, False, array155, array156)
8900: stepName = "relation12.FixedOffset"
8901: relation12.FixedOffset = True
8902: stepName = "relation12.Offset"
8903: relation12.Offset = 0.0
8904: stepName = "relation12.NormalsAligned"
8905: relation12.NormalsAligned = False
8906: stepName = "occurrence5.OccurrenceDocument.Models.Item"
8907: componentmodel13 = occurrence5.OccurrenceDocument.Models.Item(1)
8908: stepName = "helpers.FaceAt"
8909: face14 = FaceAt(componentmodel13, -0.01, 0.0, 0.005, -1, 0, 0)
8910: stepName = "doc.CreateReference"
8911: reference15 = doc.CreateReference(occurrence5, face14)
8912: stepName = "occurrence2.OccurrenceDocument.Models.Item"
8913: componentmodel16 = occurrence2.OccurrenceDocument.Models.Item(1)
8914: stepName = "helpers.FaceAt"
8915: face17 = FaceAt(componentmodel16, 0.01, 0.0, 0.005, 1, 0, 0)
8916: stepName = "doc.CreateReference"
8917: reference18 = doc.CreateReference(occurrence2, face17)
8918: stepName = "doc.Relations3d.AddPlanar"
8919: array157 = TypedArray("Double", New Object() {-0.01, 0.0, 0.005})
8920: array158 = TypedArray("Double", New Object() {0.01, 0.0, 0.005})
8921: relation19 = doc.Relations3d.AddPlanar(reference15, reference18, True, array157, array158)
8922: stepName = "relation19.FixedOffset"
8923: relation19.FixedOffset = True
8924: stepName = "relation19.Offset"
8925: relation19.Offset = 0.0
8926: stepName = "relation19.NormalsAligned"
8927: relation19.NormalsAligned = True
8928: stepName = "occurrence5.OccurrenceDocument.Models.Item"
8929: componentmodel20 = occurrence5.OccurrenceDocument.Models.Item(1)
8930: stepName = "helpers.FaceAt"
8931: face21 = FaceAt(componentmodel20, 0.0, -0.015, 0.005, 0, -1, 0)
8932: stepName = "doc.CreateReference"
8933: reference22 = doc.CreateReference(occurrence5, face21)
8934: stepName = "occurrence2.OccurrenceDocument.Models.Item"
8935: componentmodel23 = occurrence2.OccurrenceDocument.Models.Item(1)
8936: stepName = "helpers.FaceAt"
8937: face24 = FaceAt(componentmodel23, 0.0, 0.015, 0.005, 0, 1, 0)
8938: stepName = "doc.CreateReference"
8939: reference25 = doc.CreateReference(occurrence2, face24)
8940: stepName = "doc.Relations3d.AddPlanar"
8941: array159 = TypedArray("Double", New Object() {0.0, -0.015, 0.005})
8942: array160 = TypedArray("Double", New Object() {0.0, 0.015, 0.005})
8943: relation26 = doc.Relations3d.AddPlanar(reference22, reference25, True, array159, array160)
8944: stepName = "relation26.FixedOffset"
8945: relation26.FixedOffset = True
8946: stepName = "relation26.Offset"
8947: relation26.Offset = 0.0
8948: stepName = "relation26.NormalsAligned"
8949: relation26.NormalsAligned = True
8950: stepName = "helpers.CheckJoint"
8951: CheckJoint(relation12, "planar", 0.0, 0.0, False)
8952: stepName = "helpers.CheckJoint"
8953: CheckJoint(relation19, "planar", 0.0, 0.0, True)
8954: stepName = "helpers.CheckJoint"
8955: CheckJoint(relation26, "planar", 0.0, 0.0, True)
8956: stepName = "helpers.CheckFree"
8957: CheckFree(occurrence5, "block2", "", "")
8958: stepName = "helpers.CheckPlacements"
8959: array161 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 0.0, 0.0, 10.0, -1.0, 0.0, 0.0, 0.0, -1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0})
8960: CheckPlacements(doc, array161)
8961: stepName = "helpers.CheckAssembly"
8962: CheckAssembly(doc, 2, 4, 3)
            Case "A15a"
8964: stepName = "helpers.Dependency"
8965: filename1 = Dependency("P02a")
8966: stepName = "doc.Occurrences.AddByFilename"
8967: occurrence2 = doc.Occurrences.AddByFilename(filename1)
8968: stepName = "helpers.ClearInitialRelations"
8969: ClearInitialRelations(occurrence2)
8970: stepName = "occurrence2.PutTransform"
8971: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
8972: stepName = "doc.Relations3d.AddGround"
8973: ground3 = doc.Relations3d.AddGround(occurrence2)
8974: stepName = "helpers.Dependency"
8975: filename4 = Dependency("P01a")
8976: stepName = "doc.Occurrences.AddByFilename"
8977: occurrence5 = doc.Occurrences.AddByFilename(filename4)
8978: stepName = "helpers.ClearInitialRelations"
8979: ClearInitialRelations(occurrence5)
8980: stepName = "occurrence5.PutTransform"
8981: occurrence5.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
8982: stepName = "helpers.AxialZ"
8983: axial6 = AxialZ(doc, occurrence5, occurrence2, True)
8984: stepName = "occurrence5.OccurrenceDocument.Models.Item"
8985: componentmodel7 = occurrence5.OccurrenceDocument.Models.Item(1)
8986: stepName = "helpers.FaceAt"
8987: face8 = FaceAt(componentmodel7, 0.0, 0.0, 0.0, 0, 0, -1)
8988: stepName = "doc.CreateReference"
8989: reference9 = doc.CreateReference(occurrence5, face8)
8990: stepName = "occurrence2.OccurrenceDocument.Models.Item"
8991: componentmodel10 = occurrence2.OccurrenceDocument.Models.Item(1)
8992: stepName = "helpers.FaceAt"
8993: face11 = FaceAt(componentmodel10, 0.025, 0.0, 0.0, 0, 0, -1)
8994: stepName = "doc.CreateReference"
8995: reference12 = doc.CreateReference(occurrence2, face11)
8996: stepName = "doc.Relations3d.AddPlanar"
8997: array162 = TypedArray("Double", New Object() {0.0, 0.0, 0.0})
8998: array163 = TypedArray("Double", New Object() {0.025, 0.0, 0.0})
8999: relation13 = doc.Relations3d.AddPlanar(reference9, reference12, True, array162, array163)
9000: stepName = "relation13.FixedOffset"
9001: relation13.FixedOffset = True
9002: stepName = "relation13.Offset"
9003: relation13.Offset = 0.0
9004: stepName = "relation13.NormalsAligned"
9005: relation13.NormalsAligned = True
9006: stepName = "helpers.CardNote"
9007: CardNote("no limit stored: Solid Edge stores no rotation, cone or in-plane limit through its API")
9008: stepName = "occurrence5.PutTransform"
9009: occurrence5.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
9010: stepName = "helpers.CheckJoint"
9011: CheckJoint(axial6, "axialz", 0.0, 0.0, True)
9012: stepName = "helpers.CheckJoint"
9013: CheckJoint(relation13, "planar", 0.0, 0.0, True)
9014: stepName = "helpers.CheckFree"
9015: CheckFree(occurrence5, "block", "Z", "")
9016: stepName = "helpers.CheckPlacements"
9017: array164 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0})
9018: CheckPlacements(doc, array164)
9019: stepName = "helpers.CheckAssembly"
9020: CheckAssembly(doc, 2, 3, 2)
            Case "A15b"
9022: stepName = "helpers.Dependency"
9023: filename1 = Dependency("P02a")
9024: stepName = "doc.Occurrences.AddByFilename"
9025: occurrence2 = doc.Occurrences.AddByFilename(filename1)
9026: stepName = "helpers.ClearInitialRelations"
9027: ClearInitialRelations(occurrence2)
9028: stepName = "occurrence2.PutTransform"
9029: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
9030: stepName = "doc.Relations3d.AddGround"
9031: ground3 = doc.Relations3d.AddGround(occurrence2)
9032: stepName = "helpers.Dependency"
9033: filename4 = Dependency("P01a")
9034: stepName = "doc.Occurrences.AddByFilename"
9035: occurrence5 = doc.Occurrences.AddByFilename(filename4)
9036: stepName = "helpers.ClearInitialRelations"
9037: ClearInitialRelations(occurrence5)
9038: stepName = "occurrence5.PutTransform"
9039: occurrence5.PutTransform(0.0, 0.0, 0.0, 0, 0, 0.5235987755982988)
9040: stepName = "helpers.AxialZ"
9041: axial6 = AxialZ(doc, occurrence5, occurrence2, True)
9042: stepName = "occurrence5.OccurrenceDocument.Models.Item"
9043: componentmodel7 = occurrence5.OccurrenceDocument.Models.Item(1)
9044: stepName = "helpers.FaceAt"
9045: face8 = FaceAt(componentmodel7, 0.0, 0.0, 0.0, 0, 0, -1)
9046: stepName = "doc.CreateReference"
9047: reference9 = doc.CreateReference(occurrence5, face8)
9048: stepName = "occurrence2.OccurrenceDocument.Models.Item"
9049: componentmodel10 = occurrence2.OccurrenceDocument.Models.Item(1)
9050: stepName = "helpers.FaceAt"
9051: face11 = FaceAt(componentmodel10, 0.025, 0.0, 0.0, 0, 0, -1)
9052: stepName = "doc.CreateReference"
9053: reference12 = doc.CreateReference(occurrence2, face11)
9054: stepName = "doc.Relations3d.AddPlanar"
9055: array165 = TypedArray("Double", New Object() {0.0, 0.0, 0.0})
9056: array166 = TypedArray("Double", New Object() {0.025, 0.0, 0.0})
9057: relation13 = doc.Relations3d.AddPlanar(reference9, reference12, True, array165, array166)
9058: stepName = "relation13.FixedOffset"
9059: relation13.FixedOffset = True
9060: stepName = "relation13.Offset"
9061: relation13.Offset = 0.0
9062: stepName = "relation13.NormalsAligned"
9063: relation13.NormalsAligned = True
9064: stepName = "helpers.CardNote"
9065: CardNote("no limit stored: Solid Edge stores no rotation, cone or in-plane limit through its API")
9066: stepName = "occurrence5.PutTransform"
9067: occurrence5.PutTransform(0.0, 0.0, 0.0, 0, 0, 0.5235987755982988)
9068: stepName = "helpers.CheckJoint"
9069: CheckJoint(axial6, "axialz", 0.0, 0.0, True)
9070: stepName = "helpers.CheckJoint"
9071: CheckJoint(relation13, "planar", 0.0, 0.0, True)
9072: stepName = "helpers.CheckFree"
9073: CheckFree(occurrence5, "block", "Z", "")
9074: stepName = "helpers.CheckPlacements"
9075: array167 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0, 0.0, 0.0, 0.0, 0.866025, -0.5, 0.0, 0.5, 0.866025, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0})
9076: CheckPlacements(doc, array167)
9077: stepName = "helpers.CheckAssembly"
9078: CheckAssembly(doc, 2, 3, 2)
            Case "A15c"
9080: stepName = "helpers.Dependency"
9081: filename1 = Dependency("P02a")
9082: stepName = "doc.Occurrences.AddByFilename"
9083: occurrence2 = doc.Occurrences.AddByFilename(filename1)
9084: stepName = "helpers.ClearInitialRelations"
9085: ClearInitialRelations(occurrence2)
9086: stepName = "occurrence2.PutTransform"
9087: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
9088: stepName = "doc.Relations3d.AddGround"
9089: ground3 = doc.Relations3d.AddGround(occurrence2)
9090: stepName = "helpers.Dependency"
9091: filename4 = Dependency("P01a")
9092: stepName = "doc.Occurrences.AddByFilename"
9093: occurrence5 = doc.Occurrences.AddByFilename(filename4)
9094: stepName = "helpers.ClearInitialRelations"
9095: ClearInitialRelations(occurrence5)
9096: stepName = "occurrence5.PutTransform"
9097: occurrence5.PutTransform(0.0, 0.0, 0.0, 0, 0, 1.5707963267948966)
9098: stepName = "helpers.AxialZ"
9099: axial6 = AxialZ(doc, occurrence5, occurrence2, True)
9100: stepName = "occurrence5.OccurrenceDocument.Models.Item"
9101: componentmodel7 = occurrence5.OccurrenceDocument.Models.Item(1)
9102: stepName = "helpers.FaceAt"
9103: face8 = FaceAt(componentmodel7, 0.0, 0.0, 0.0, 0, 0, -1)
9104: stepName = "doc.CreateReference"
9105: reference9 = doc.CreateReference(occurrence5, face8)
9106: stepName = "occurrence2.OccurrenceDocument.Models.Item"
9107: componentmodel10 = occurrence2.OccurrenceDocument.Models.Item(1)
9108: stepName = "helpers.FaceAt"
9109: face11 = FaceAt(componentmodel10, 0.025, 0.0, 0.0, 0, 0, -1)
9110: stepName = "doc.CreateReference"
9111: reference12 = doc.CreateReference(occurrence2, face11)
9112: stepName = "doc.Relations3d.AddPlanar"
9113: array168 = TypedArray("Double", New Object() {0.0, 0.0, 0.0})
9114: array169 = TypedArray("Double", New Object() {0.025, 0.0, 0.0})
9115: relation13 = doc.Relations3d.AddPlanar(reference9, reference12, True, array168, array169)
9116: stepName = "relation13.FixedOffset"
9117: relation13.FixedOffset = True
9118: stepName = "relation13.Offset"
9119: relation13.Offset = 0.0
9120: stepName = "relation13.NormalsAligned"
9121: relation13.NormalsAligned = True
9122: stepName = "helpers.CardNote"
9123: CardNote("no limit stored: Solid Edge stores no rotation, cone or in-plane limit through its API")
9124: stepName = "occurrence5.PutTransform"
9125: occurrence5.PutTransform(0.0, 0.0, 0.0, 0, 0, 1.5707963267948966)
9126: stepName = "helpers.CheckJoint"
9127: CheckJoint(axial6, "axialz", 0.0, 0.0, True)
9128: stepName = "helpers.CheckJoint"
9129: CheckJoint(relation13, "planar", 0.0, 0.0, True)
9130: stepName = "helpers.CheckFree"
9131: CheckFree(occurrence5, "block", "Z", "")
9132: stepName = "helpers.CheckPlacements"
9133: array170 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0, 0.0, 0.0, 0.0, 0.0, -1.0, 0.0, 1.0, 0.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0})
9134: CheckPlacements(doc, array170)
9135: stepName = "helpers.CheckAssembly"
9136: CheckAssembly(doc, 2, 3, 2)
            Case "A16a"
9138: stepName = "helpers.Dependency"
9139: filename1 = Dependency("P01a")
9140: stepName = "doc.Occurrences.AddByFilename"
9141: occurrence2 = doc.Occurrences.AddByFilename(filename1)
9142: stepName = "helpers.ClearInitialRelations"
9143: ClearInitialRelations(occurrence2)
9144: stepName = "occurrence2.PutTransform"
9145: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
9146: stepName = "doc.Relations3d.AddGround"
9147: ground3 = doc.Relations3d.AddGround(occurrence2)
9148: stepName = "helpers.Dependency"
9149: filename4 = Dependency("P01a")
9150: stepName = "doc.Occurrences.AddByFilename"
9151: occurrence5 = doc.Occurrences.AddByFilename(filename4)
9152: stepName = "helpers.ClearInitialRelations"
9153: ClearInitialRelations(occurrence5)
9154: stepName = "occurrence5.PutTransform"
9155: occurrence5.PutTransform(0.0, 0.0, 0.01, 0, 0, 0)
9156: stepName = "occurrence5.OccurrenceDocument.Models.Item"
9157: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
9158: stepName = "helpers.FaceAt"
9159: face7 = FaceAt(componentmodel6, 0.0, 0.0, 0.0, 0, 0, -1)
9160: stepName = "doc.CreateReference"
9161: reference8 = doc.CreateReference(occurrence5, face7)
9162: stepName = "occurrence2.OccurrenceDocument.Models.Item"
9163: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
9164: stepName = "helpers.FaceAt"
9165: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.01, 0, 0, 1)
9166: stepName = "doc.CreateReference"
9167: reference11 = doc.CreateReference(occurrence2, face10)
9168: stepName = "doc.Relations3d.AddPlanar"
9169: array171 = TypedArray("Double", New Object() {0.0, 0.0, 0.0})
9170: array172 = TypedArray("Double", New Object() {0.0, 0.0, 0.01})
9171: relation12 = doc.Relations3d.AddPlanar(reference8, reference11, False, array171, array172)
9172: stepName = "relation12.FixedOffset"
9173: relation12.FixedOffset = True
9174: stepName = "relation12.Offset"
9175: relation12.Offset = 0.0
9176: stepName = "relation12.NormalsAligned"
9177: relation12.NormalsAligned = False
9178: stepName = "helpers.PlaneAlign"
9179: relation13 = PlaneAlign(doc, occurrence5, "XZ", occurrence2, "XZ", True, 0.0, 0.0, 0.0, False)
9180: stepName = "helpers.PlaneAlign"
9181: relation14 = PlaneAlign(doc, occurrence5, "YZ", occurrence2, "YZ", True, 0.0, -0.02, 0.02, True)
9182: stepName = "occurrence5.PutTransform"
9183: occurrence5.PutTransform(0.0, 0.0, 0.01, 0, 0, 0)
9184: stepName = "helpers.CheckJoint"
9185: CheckJoint(relation12, "planar", 0.0, 0.0, False)
9186: stepName = "helpers.CheckJoint"
9187: CheckJoint(relation13, "planar", 0.0, 0.0, True)
9188: stepName = "helpers.CheckJoint"
9189: CheckJoint(relation14, "ranged", -0.02, 0.02, True)
9190: stepName = "helpers.CheckFree"
9191: CheckFree(occurrence5, "block2", "", "X")
9192: stepName = "helpers.CheckPlacements"
9193: array173 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 0.0, 0.0, 10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0})
9194: CheckPlacements(doc, array173)
9195: stepName = "helpers.CheckAssembly"
9196: CheckAssembly(doc, 2, 4, 3)
            Case "A16b"
9198: stepName = "helpers.Dependency"
9199: filename1 = Dependency("P01a")
9200: stepName = "doc.Occurrences.AddByFilename"
9201: occurrence2 = doc.Occurrences.AddByFilename(filename1)
9202: stepName = "helpers.ClearInitialRelations"
9203: ClearInitialRelations(occurrence2)
9204: stepName = "occurrence2.PutTransform"
9205: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
9206: stepName = "doc.Relations3d.AddGround"
9207: ground3 = doc.Relations3d.AddGround(occurrence2)
9208: stepName = "helpers.Dependency"
9209: filename4 = Dependency("P01a")
9210: stepName = "doc.Occurrences.AddByFilename"
9211: occurrence5 = doc.Occurrences.AddByFilename(filename4)
9212: stepName = "helpers.ClearInitialRelations"
9213: ClearInitialRelations(occurrence5)
9214: stepName = "occurrence5.PutTransform"
9215: occurrence5.PutTransform(0.02, 0.0, 0.01, 0, 0, 0)
9216: stepName = "occurrence5.OccurrenceDocument.Models.Item"
9217: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
9218: stepName = "helpers.FaceAt"
9219: face7 = FaceAt(componentmodel6, 0.0, 0.0, 0.0, 0, 0, -1)
9220: stepName = "doc.CreateReference"
9221: reference8 = doc.CreateReference(occurrence5, face7)
9222: stepName = "occurrence2.OccurrenceDocument.Models.Item"
9223: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
9224: stepName = "helpers.FaceAt"
9225: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.01, 0, 0, 1)
9226: stepName = "doc.CreateReference"
9227: reference11 = doc.CreateReference(occurrence2, face10)
9228: stepName = "doc.Relations3d.AddPlanar"
9229: array174 = TypedArray("Double", New Object() {0.0, 0.0, 0.0})
9230: array175 = TypedArray("Double", New Object() {0.0, 0.0, 0.01})
9231: relation12 = doc.Relations3d.AddPlanar(reference8, reference11, False, array174, array175)
9232: stepName = "relation12.FixedOffset"
9233: relation12.FixedOffset = True
9234: stepName = "relation12.Offset"
9235: relation12.Offset = 0.0
9236: stepName = "relation12.NormalsAligned"
9237: relation12.NormalsAligned = False
9238: stepName = "helpers.PlaneAlign"
9239: relation13 = PlaneAlign(doc, occurrence5, "XZ", occurrence2, "XZ", True, 0.0, 0.0, 0.0, False)
9240: stepName = "helpers.PlaneAlign"
9241: relation14 = PlaneAlign(doc, occurrence5, "YZ", occurrence2, "YZ", True, 0.02, -0.02, 0.02, True)
9242: stepName = "occurrence5.PutTransform"
9243: occurrence5.PutTransform(0.02, 0.0, 0.01, 0, 0, 0)
9244: stepName = "helpers.CheckJoint"
9245: CheckJoint(relation12, "planar", 0.0, 0.0, False)
9246: stepName = "helpers.CheckJoint"
9247: CheckJoint(relation13, "planar", 0.0, 0.0, True)
9248: stepName = "helpers.CheckJoint"
9249: CheckJoint(relation14, "ranged", -0.02, 0.02, True)
9250: stepName = "helpers.CheckFree"
9251: CheckFree(occurrence5, "block2", "", "X")
9252: stepName = "helpers.CheckPlacements"
9253: array176 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 20.0, 0.0, 10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0})
9254: CheckPlacements(doc, array176)
9255: stepName = "helpers.CheckAssembly"
9256: CheckAssembly(doc, 2, 4, 3)
            Case "A16c"
9258: stepName = "helpers.Dependency"
9259: filename1 = Dependency("P01a")
9260: stepName = "doc.Occurrences.AddByFilename"
9261: occurrence2 = doc.Occurrences.AddByFilename(filename1)
9262: stepName = "helpers.ClearInitialRelations"
9263: ClearInitialRelations(occurrence2)
9264: stepName = "occurrence2.PutTransform"
9265: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
9266: stepName = "doc.Relations3d.AddGround"
9267: ground3 = doc.Relations3d.AddGround(occurrence2)
9268: stepName = "helpers.Dependency"
9269: filename4 = Dependency("P01a")
9270: stepName = "doc.Occurrences.AddByFilename"
9271: occurrence5 = doc.Occurrences.AddByFilename(filename4)
9272: stepName = "helpers.ClearInitialRelations"
9273: ClearInitialRelations(occurrence5)
9274: stepName = "occurrence5.PutTransform"
9275: occurrence5.PutTransform(0.04, 0.0, 0.01, 0, 0, 0)
9276: stepName = "occurrence5.OccurrenceDocument.Models.Item"
9277: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
9278: stepName = "helpers.FaceAt"
9279: face7 = FaceAt(componentmodel6, 0.0, 0.0, 0.0, 0, 0, -1)
9280: stepName = "doc.CreateReference"
9281: reference8 = doc.CreateReference(occurrence5, face7)
9282: stepName = "occurrence2.OccurrenceDocument.Models.Item"
9283: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
9284: stepName = "helpers.FaceAt"
9285: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.01, 0, 0, 1)
9286: stepName = "doc.CreateReference"
9287: reference11 = doc.CreateReference(occurrence2, face10)
9288: stepName = "doc.Relations3d.AddPlanar"
9289: array177 = TypedArray("Double", New Object() {0.0, 0.0, 0.0})
9290: array178 = TypedArray("Double", New Object() {0.0, 0.0, 0.01})
9291: relation12 = doc.Relations3d.AddPlanar(reference8, reference11, False, array177, array178)
9292: stepName = "relation12.FixedOffset"
9293: relation12.FixedOffset = True
9294: stepName = "relation12.Offset"
9295: relation12.Offset = 0.0
9296: stepName = "relation12.NormalsAligned"
9297: relation12.NormalsAligned = False
9298: stepName = "helpers.PlaneAlign"
9299: relation13 = PlaneAlign(doc, occurrence5, "XZ", occurrence2, "XZ", True, 0.0, 0.0, 0.0, False)
9300: stepName = "helpers.PlaneAlign"
9301: relation14 = PlaneAlign(doc, occurrence5, "YZ", occurrence2, "YZ", True, 0.04, -0.04, 0.0, True)
9302: stepName = "occurrence5.PutTransform"
9303: occurrence5.PutTransform(0.04, 0.0, 0.01, 0, 0, 0)
9304: stepName = "helpers.CheckJoint"
9305: CheckJoint(relation12, "planar", 0.0, 0.0, False)
9306: stepName = "helpers.CheckJoint"
9307: CheckJoint(relation13, "planar", 0.0, 0.0, True)
9308: stepName = "helpers.CheckJoint"
9309: CheckJoint(relation14, "ranged", -0.04, 0.0, True)
9310: stepName = "helpers.CheckFree"
9311: CheckFree(occurrence5, "block2", "", "X")
9312: stepName = "helpers.CheckPlacements"
9313: array179 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 40.0, 0.0, 10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0})
9314: CheckPlacements(doc, array179)
9315: stepName = "helpers.CheckAssembly"
9316: CheckAssembly(doc, 2, 4, 3)
            Case "A17a"
9318: stepName = "helpers.Dependency"
9319: filename1 = Dependency("P02a")
9320: stepName = "doc.Occurrences.AddByFilename"
9321: occurrence2 = doc.Occurrences.AddByFilename(filename1)
9322: stepName = "helpers.ClearInitialRelations"
9323: ClearInitialRelations(occurrence2)
9324: stepName = "occurrence2.PutTransform"
9325: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
9326: stepName = "doc.Relations3d.AddGround"
9327: ground3 = doc.Relations3d.AddGround(occurrence2)
9328: stepName = "helpers.Dependency"
9329: filename4 = Dependency("P01a")
9330: stepName = "doc.Occurrences.AddByFilename"
9331: occurrence5 = doc.Occurrences.AddByFilename(filename4)
9332: stepName = "helpers.ClearInitialRelations"
9333: ClearInitialRelations(occurrence5)
9334: stepName = "occurrence5.PutTransform"
9335: occurrence5.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
9336: stepName = "helpers.AxialZ"
9337: axial6 = AxialZ(doc, occurrence5, occurrence2, True)
9338: stepName = "helpers.PlaneAlign"
9339: relation7 = PlaneAlign(doc, occurrence5, "XY", occurrence2, "XY", True, 0.0, -0.04, 0.0, True)
9340: stepName = "occurrence5.PutTransform"
9341: occurrence5.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
9342: stepName = "helpers.CheckJoint"
9343: CheckJoint(axial6, "axialz", 0.0, 0.0, True)
9344: stepName = "helpers.CheckJoint"
9345: CheckJoint(relation7, "ranged", -0.04, 0.0, True)
9346: stepName = "helpers.CheckFree"
9347: CheckFree(occurrence5, "block", "Z", "Z")
9348: stepName = "helpers.CheckPlacements"
9349: array180 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0})
9350: CheckPlacements(doc, array180)
9351: stepName = "helpers.CheckAssembly"
9352: CheckAssembly(doc, 2, 3, 2)
            Case "A17b"
9354: stepName = "helpers.Dependency"
9355: filename1 = Dependency("P02a")
9356: stepName = "doc.Occurrences.AddByFilename"
9357: occurrence2 = doc.Occurrences.AddByFilename(filename1)
9358: stepName = "helpers.ClearInitialRelations"
9359: ClearInitialRelations(occurrence2)
9360: stepName = "occurrence2.PutTransform"
9361: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
9362: stepName = "doc.Relations3d.AddGround"
9363: ground3 = doc.Relations3d.AddGround(occurrence2)
9364: stepName = "helpers.Dependency"
9365: filename4 = Dependency("P01a")
9366: stepName = "doc.Occurrences.AddByFilename"
9367: occurrence5 = doc.Occurrences.AddByFilename(filename4)
9368: stepName = "helpers.ClearInitialRelations"
9369: ClearInitialRelations(occurrence5)
9370: stepName = "occurrence5.PutTransform"
9371: occurrence5.PutTransform(0.0, 0.0, 0.035, 0, 0, 0.7853981633974483)
9372: stepName = "helpers.AxialZ"
9373: axial6 = AxialZ(doc, occurrence5, occurrence2, True)
9374: stepName = "helpers.PlaneAlign"
9375: relation7 = PlaneAlign(doc, occurrence5, "XY", occurrence2, "XY", True, 0.035, -0.04, 0.0, True)
9376: stepName = "occurrence5.PutTransform"
9377: occurrence5.PutTransform(0.0, 0.0, 0.035, 0, 0, 0.7853981633974483)
9378: stepName = "helpers.CheckJoint"
9379: CheckJoint(axial6, "axialz", 0.0, 0.0, True)
9380: stepName = "helpers.CheckJoint"
9381: CheckJoint(relation7, "ranged", -0.04, 0.0, True)
9382: stepName = "helpers.CheckFree"
9383: CheckFree(occurrence5, "block", "Z", "Z")
9384: stepName = "helpers.CheckPlacements"
9385: array181 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0, 0.0, 0.0, 35.0, 0.707107, -0.707107, 0.0, 0.707107, 0.707107, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0})
9386: CheckPlacements(doc, array181)
9387: stepName = "helpers.CheckAssembly"
9388: CheckAssembly(doc, 2, 3, 2)
            Case "A18a"
9390: stepName = "helpers.Dependency"
9391: filename1 = Dependency("P01a")
9392: stepName = "doc.Occurrences.AddByFilename"
9393: occurrence2 = doc.Occurrences.AddByFilename(filename1)
9394: stepName = "helpers.ClearInitialRelations"
9395: ClearInitialRelations(occurrence2)
9396: stepName = "occurrence2.PutTransform"
9397: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
9398: stepName = "doc.Relations3d.AddGround"
9399: ground3 = doc.Relations3d.AddGround(occurrence2)
9400: stepName = "helpers.Dependency"
9401: filename4 = Dependency("P01a")
9402: stepName = "doc.Occurrences.AddByFilename"
9403: occurrence5 = doc.Occurrences.AddByFilename(filename4)
9404: stepName = "helpers.ClearInitialRelations"
9405: ClearInitialRelations(occurrence5)
9406: stepName = "occurrence5.PutTransform"
9407: occurrence5.PutTransform(0.0, 0.0, 0.01, 0, 0, 0)
9408: stepName = "occurrence5.OccurrenceDocument.Models.Item"
9409: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
9410: stepName = "helpers.FaceAt"
9411: face7 = FaceAt(componentmodel6, 0.0, 0.0, 0.0, 0, 0, -1)
9412: stepName = "doc.CreateReference"
9413: reference8 = doc.CreateReference(occurrence5, face7)
9414: stepName = "occurrence2.OccurrenceDocument.Models.Item"
9415: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
9416: stepName = "helpers.FaceAt"
9417: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.01, 0, 0, 1)
9418: stepName = "doc.CreateReference"
9419: reference11 = doc.CreateReference(occurrence2, face10)
9420: stepName = "doc.Relations3d.AddPlanar"
9421: array182 = TypedArray("Double", New Object() {0.0, 0.0, 0.0})
9422: array183 = TypedArray("Double", New Object() {0.0, 0.0, 0.01})
9423: relation12 = doc.Relations3d.AddPlanar(reference8, reference11, False, array182, array183)
9424: stepName = "relation12.FixedOffset"
9425: relation12.FixedOffset = True
9426: stepName = "relation12.Offset"
9427: relation12.Offset = 0.0
9428: stepName = "relation12.NormalsAligned"
9429: relation12.NormalsAligned = False
9430: stepName = "helpers.CardNote"
9431: CardNote("no limit stored: Solid Edge stores no rotation, cone or in-plane limit through its API")
9432: stepName = "occurrence5.PutTransform"
9433: occurrence5.PutTransform(0.0, 0.0, 0.01, 0, 0, 0)
9434: stepName = "helpers.CheckJoint"
9435: CheckJoint(relation12, "planar", 0.0, 0.0, False)
9436: stepName = "helpers.CheckFree"
9437: CheckFree(occurrence5, "block2", "Z", "XY")
9438: stepName = "helpers.CheckPlacements"
9439: array184 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 0.0, 0.0, 10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0})
9440: CheckPlacements(doc, array184)
9441: stepName = "helpers.CheckAssembly"
9442: CheckAssembly(doc, 2, 2, 1)
            Case "A18b"
9444: stepName = "helpers.Dependency"
9445: filename1 = Dependency("P01a")
9446: stepName = "doc.Occurrences.AddByFilename"
9447: occurrence2 = doc.Occurrences.AddByFilename(filename1)
9448: stepName = "helpers.ClearInitialRelations"
9449: ClearInitialRelations(occurrence2)
9450: stepName = "occurrence2.PutTransform"
9451: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
9452: stepName = "doc.Relations3d.AddGround"
9453: ground3 = doc.Relations3d.AddGround(occurrence2)
9454: stepName = "helpers.Dependency"
9455: filename4 = Dependency("P01a")
9456: stepName = "doc.Occurrences.AddByFilename"
9457: occurrence5 = doc.Occurrences.AddByFilename(filename4)
9458: stepName = "helpers.ClearInitialRelations"
9459: ClearInitialRelations(occurrence5)
9460: stepName = "occurrence5.PutTransform"
9461: occurrence5.PutTransform(0.015, 0.005, 0.01, 0, 0, 0.5235987755982988)
9462: stepName = "occurrence5.OccurrenceDocument.Models.Item"
9463: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
9464: stepName = "helpers.FaceAt"
9465: face7 = FaceAt(componentmodel6, 0.0, 0.0, 0.0, 0, 0, -1)
9466: stepName = "doc.CreateReference"
9467: reference8 = doc.CreateReference(occurrence5, face7)
9468: stepName = "occurrence2.OccurrenceDocument.Models.Item"
9469: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
9470: stepName = "helpers.FaceAt"
9471: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.01, 0, 0, 1)
9472: stepName = "doc.CreateReference"
9473: reference11 = doc.CreateReference(occurrence2, face10)
9474: stepName = "doc.Relations3d.AddPlanar"
9475: array185 = TypedArray("Double", New Object() {0.0, 0.0, 0.0})
9476: array186 = TypedArray("Double", New Object() {0.0, 0.0, 0.01})
9477: relation12 = doc.Relations3d.AddPlanar(reference8, reference11, False, array185, array186)
9478: stepName = "relation12.FixedOffset"
9479: relation12.FixedOffset = True
9480: stepName = "relation12.Offset"
9481: relation12.Offset = 0.0
9482: stepName = "relation12.NormalsAligned"
9483: relation12.NormalsAligned = False
9484: stepName = "helpers.CardNote"
9485: CardNote("no limit stored: Solid Edge stores no rotation, cone or in-plane limit through its API")
9486: stepName = "occurrence5.PutTransform"
9487: occurrence5.PutTransform(0.015, 0.005, 0.01, 0, 0, 0.5235987755982988)
9488: stepName = "helpers.CheckJoint"
9489: CheckJoint(relation12, "planar", 0.0, 0.0, False)
9490: stepName = "helpers.CheckFree"
9491: CheckFree(occurrence5, "block2", "Z", "XY")
9492: stepName = "helpers.CheckPlacements"
9493: array187 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 15.0, 5.0, 10.0, 0.866025, -0.5, 0.0, 0.5, 0.866025, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0})
9494: CheckPlacements(doc, array187)
9495: stepName = "helpers.CheckAssembly"
9496: CheckAssembly(doc, 2, 2, 1)
            Case "A18c"
9498: stepName = "helpers.Dependency"
9499: filename1 = Dependency("P01a")
9500: stepName = "doc.Occurrences.AddByFilename"
9501: occurrence2 = doc.Occurrences.AddByFilename(filename1)
9502: stepName = "helpers.ClearInitialRelations"
9503: ClearInitialRelations(occurrence2)
9504: stepName = "occurrence2.PutTransform"
9505: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
9506: stepName = "doc.Relations3d.AddGround"
9507: ground3 = doc.Relations3d.AddGround(occurrence2)
9508: stepName = "helpers.Dependency"
9509: filename4 = Dependency("P01a")
9510: stepName = "doc.Occurrences.AddByFilename"
9511: occurrence5 = doc.Occurrences.AddByFilename(filename4)
9512: stepName = "helpers.ClearInitialRelations"
9513: ClearInitialRelations(occurrence5)
9514: stepName = "occurrence5.PutTransform"
9515: occurrence5.PutTransform(0.02, -0.02, 0.01, 0, 0, 1.5707963267948966)
9516: stepName = "occurrence5.OccurrenceDocument.Models.Item"
9517: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
9518: stepName = "helpers.FaceAt"
9519: face7 = FaceAt(componentmodel6, 0.0, 0.0, 0.0, 0, 0, -1)
9520: stepName = "doc.CreateReference"
9521: reference8 = doc.CreateReference(occurrence5, face7)
9522: stepName = "occurrence2.OccurrenceDocument.Models.Item"
9523: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
9524: stepName = "helpers.FaceAt"
9525: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.01, 0, 0, 1)
9526: stepName = "doc.CreateReference"
9527: reference11 = doc.CreateReference(occurrence2, face10)
9528: stepName = "doc.Relations3d.AddPlanar"
9529: array188 = TypedArray("Double", New Object() {0.0, 0.0, 0.0})
9530: array189 = TypedArray("Double", New Object() {0.0, 0.0, 0.01})
9531: relation12 = doc.Relations3d.AddPlanar(reference8, reference11, False, array188, array189)
9532: stepName = "relation12.FixedOffset"
9533: relation12.FixedOffset = True
9534: stepName = "relation12.Offset"
9535: relation12.Offset = 0.0
9536: stepName = "relation12.NormalsAligned"
9537: relation12.NormalsAligned = False
9538: stepName = "helpers.CardNote"
9539: CardNote("no limit stored: Solid Edge stores no rotation, cone or in-plane limit through its API")
9540: stepName = "occurrence5.PutTransform"
9541: occurrence5.PutTransform(0.02, -0.02, 0.01, 0, 0, 1.5707963267948966)
9542: stepName = "helpers.CheckJoint"
9543: CheckJoint(relation12, "planar", 0.0, 0.0, False)
9544: stepName = "helpers.CheckFree"
9545: CheckFree(occurrence5, "block2", "Z", "XY")
9546: stepName = "helpers.CheckPlacements"
9547: array190 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 20.0, -20.0, 10.0, 0.0, -1.0, 0.0, 1.0, 0.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0})
9548: CheckPlacements(doc, array190)
9549: stepName = "helpers.CheckAssembly"
9550: CheckAssembly(doc, 2, 2, 1)
            Case "A19a"
9552: stepName = "helpers.Dependency"
9553: filename1 = Dependency("P01a")
9554: stepName = "doc.Occurrences.AddByFilename"
9555: occurrence2 = doc.Occurrences.AddByFilename(filename1)
9556: stepName = "helpers.ClearInitialRelations"
9557: ClearInitialRelations(occurrence2)
9558: stepName = "occurrence2.PutTransform"
9559: occurrence2.PutTransform(0.0, 0.0, -0.01, 0, 0, 0)
9560: stepName = "doc.Relations3d.AddGround"
9561: ground3 = doc.Relations3d.AddGround(occurrence2)
9562: stepName = "helpers.Dependency"
9563: filename4 = Dependency("P16a")
9564: stepName = "doc.Occurrences.AddByFilename"
9565: occurrence5 = doc.Occurrences.AddByFilename(filename4)
9566: stepName = "helpers.ClearInitialRelations"
9567: ClearInitialRelations(occurrence5)
9568: stepName = "occurrence5.PutTransform"
9569: occurrence5.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
9570: stepName = "helpers.BallJoint"
9571: BallJoint(doc, occurrence5, occurrence2, 0.0025, 0.0, 0.0, 0.0, 0.0, 0.01)
9572: stepName = "occurrence5.PutTransform"
9573: occurrence5.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
9574: stepName = "helpers.CheckFree"
9575: CheckFree(occurrence5, "pin", "XYZ", "")
9576: stepName = "helpers.CheckPlacements"
9577: array191 = TypedArray("Double", New Object() {0.0, 0.0, -10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0})
9578: CheckPlacements(doc, array191)
9579: stepName = "helpers.CheckAssembly"
9580: CheckAssembly(doc, 2, 4, 3)
            Case "A19b"
9582: stepName = "helpers.Dependency"
9583: filename1 = Dependency("P01a")
9584: stepName = "doc.Occurrences.AddByFilename"
9585: occurrence2 = doc.Occurrences.AddByFilename(filename1)
9586: stepName = "helpers.ClearInitialRelations"
9587: ClearInitialRelations(occurrence2)
9588: stepName = "occurrence2.PutTransform"
9589: occurrence2.PutTransform(0.0, 0.0, -0.01, 0, 0, 0)
9590: stepName = "doc.Relations3d.AddGround"
9591: ground3 = doc.Relations3d.AddGround(occurrence2)
9592: stepName = "helpers.Dependency"
9593: filename4 = Dependency("P16a")
9594: stepName = "doc.Occurrences.AddByFilename"
9595: occurrence5 = doc.Occurrences.AddByFilename(filename4)
9596: stepName = "helpers.ClearInitialRelations"
9597: ClearInitialRelations(occurrence5)
9598: stepName = "occurrence5.PutTransform"
9599: occurrence5.PutTransform(0.0, 0.0, 0.0, 0.5235987755982988, 0, 0)
9600: stepName = "helpers.BallJoint"
9601: BallJoint(doc, occurrence5, occurrence2, 0.0025, 0.0, 0.0, 0.0, 0.0, 0.01)
9602: stepName = "occurrence5.PutTransform"
9603: occurrence5.PutTransform(0.0, 0.0, 0.0, 0.5235987755982988, 0, 0)
9604: stepName = "helpers.CheckFree"
9605: CheckFree(occurrence5, "pin", "XYZ", "")
9606: stepName = "helpers.CheckPlacements"
9607: array192 = TypedArray("Double", New Object() {0.0, 0.0, -10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 0.866025, -0.5, 0.0, 0.5, 0.866025, 1.0, 0.0})
9608: CheckPlacements(doc, array192)
9609: stepName = "helpers.CheckAssembly"
9610: CheckAssembly(doc, 2, 4, 3)
            Case "A19c"
9612: stepName = "helpers.Dependency"
9613: filename1 = Dependency("P01a")
9614: stepName = "doc.Occurrences.AddByFilename"
9615: occurrence2 = doc.Occurrences.AddByFilename(filename1)
9616: stepName = "helpers.ClearInitialRelations"
9617: ClearInitialRelations(occurrence2)
9618: stepName = "occurrence2.PutTransform"
9619: occurrence2.PutTransform(0.0, 0.0, -0.01, 0, 0, 0)
9620: stepName = "doc.Relations3d.AddGround"
9621: ground3 = doc.Relations3d.AddGround(occurrence2)
9622: stepName = "helpers.Dependency"
9623: filename4 = Dependency("P16a")
9624: stepName = "doc.Occurrences.AddByFilename"
9625: occurrence5 = doc.Occurrences.AddByFilename(filename4)
9626: stepName = "helpers.ClearInitialRelations"
9627: ClearInitialRelations(occurrence5)
9628: stepName = "occurrence5.PutTransform"
9629: occurrence5.PutTransform(0.0, 0.0, 0.0, 0, 0.7853981633974483, 0)
9630: stepName = "helpers.BallJoint"
9631: BallJoint(doc, occurrence5, occurrence2, 0.0025, 0.0, 0.0, 0.0, 0.0, 0.01)
9632: stepName = "helpers.CardNote"
9633: CardNote("no limit stored: Solid Edge stores no rotation, cone or in-plane limit through its API")
9634: stepName = "occurrence5.PutTransform"
9635: occurrence5.PutTransform(0.0, 0.0, 0.0, 0, 0.7853981633974483, 0)
9636: stepName = "helpers.CheckFree"
9637: CheckFree(occurrence5, "pin", "XYZ", "")
9638: stepName = "helpers.CheckPlacements"
9639: array193 = TypedArray("Double", New Object() {0.0, 0.0, -10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 0.0, 0.0, 0.0, 0.707107, 0.0, 0.707107, 0.0, 1.0, 0.0, -0.707107, 0.0, 0.707107, 1.0, 0.0})
9640: CheckPlacements(doc, array193)
9641: stepName = "helpers.CheckAssembly"
9642: CheckAssembly(doc, 2, 4, 3)
            Case "A20a"
9644: stepName = "helpers.Dependency"
9645: filename1 = Dependency("P04a")
9646: stepName = "doc.Occurrences.AddByFilename"
9647: occurrence2 = doc.Occurrences.AddByFilename(filename1)
9648: stepName = "helpers.ClearInitialRelations"
9649: ClearInitialRelations(occurrence2)
9650: stepName = "occurrence2.PutTransform"
9651: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
9652: stepName = "doc.Relations3d.AddGround"
9653: ground3 = doc.Relations3d.AddGround(occurrence2)
9654: stepName = "helpers.MirrorOccurrence"
9655: occurrence4 = MirrorOccurrence(doc, occurrence2, "X", 0.02)
9656: stepName = "helpers.CheckPlacements"
9657: array194 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 40.0, 0.0, 0.0, -1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0})
9658: CheckPlacements(doc, array194)
9659: stepName = "helpers.CheckProbes"
9660: array195 = TypedArray("Double", New Object() {9.9, 14.9, 5.0, 0.0, 30.1, 14.9, 5.0, 0.0, 49.9, 14.9, 5.0, 1.0})
9661: CheckProbes(doc, array195)
9662: stepName = "helpers.CheckAssembly"
9663: CheckAssembly(doc, 2, 1, 0)
            Case "A20b"
9665: stepName = "helpers.Dependency"
9666: filename1 = Dependency("P04a")
9667: stepName = "doc.Occurrences.AddByFilename"
9668: occurrence2 = doc.Occurrences.AddByFilename(filename1)
9669: stepName = "helpers.ClearInitialRelations"
9670: ClearInitialRelations(occurrence2)
9671: stepName = "occurrence2.PutTransform"
9672: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
9673: stepName = "doc.Relations3d.AddGround"
9674: ground3 = doc.Relations3d.AddGround(occurrence2)
9675: stepName = "helpers.MirrorOccurrence"
9676: occurrence4 = MirrorOccurrence(doc, occurrence2, "Y", 0.04)
9677: stepName = "helpers.CheckPlacements"
9678: array196 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 80.0, 0.0, 1.0, 0.0, 0.0, 0.0, -1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0})
9679: CheckPlacements(doc, array196)
9680: stepName = "helpers.CheckProbes"
9681: array197 = TypedArray("Double", New Object() {9.9, 14.9, 5.0, 0.0, 9.9, 65.1, 5.0, 0.0, 9.9, 94.9, 5.0, 1.0})
9682: CheckProbes(doc, array197)
9683: stepName = "helpers.CheckAssembly"
9684: CheckAssembly(doc, 2, 1, 0)
            Case "A20c"
9686: stepName = "helpers.Dependency"
9687: filename1 = Dependency("P04a")
9688: stepName = "doc.Occurrences.AddByFilename"
9689: occurrence2 = doc.Occurrences.AddByFilename(filename1)
9690: stepName = "helpers.ClearInitialRelations"
9691: ClearInitialRelations(occurrence2)
9692: stepName = "occurrence2.PutTransform"
9693: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
9694: stepName = "doc.Relations3d.AddGround"
9695: ground3 = doc.Relations3d.AddGround(occurrence2)
9696: stepName = "helpers.MirroredPartFile"
9697: filename4 = MirroredPartFile(doc, "P04a", "P04a-mirrored", "YZ")
9698: stepName = "doc.Occurrences.AddByFilename"
9699: occurrence5 = doc.Occurrences.AddByFilename(filename4)
9700: stepName = "helpers.ClearInitialRelations"
9701: ClearInitialRelations(occurrence5)
9702: stepName = "occurrence5.PutTransform"
9703: occurrence5.PutTransform(0.04, 0.0, 0.0, 0, 0, 0)
9704: stepName = "helpers.CheckPlacements"
9705: array198 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 40.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0})
9706: CheckPlacements(doc, array198)
9707: stepName = "helpers.CheckProbes"
9708: array199 = TypedArray("Double", New Object() {9.9, 14.9, 5.0, 0.0, 30.1, 14.9, 5.0, 0.0, 49.9, 14.9, 5.0, 1.0})
9709: CheckProbes(doc, array199)
9710: stepName = "helpers.CheckAssembly"
9711: CheckAssembly(doc, 2, 1, 0)
            Case "A21a"
9713: stepName = "helpers.SubAssemblyFile"
9714: filename1 = SubAssemblyFile(doc, "A21a/A21-pair", "A21-pair")
9715: stepName = "doc.Occurrences.AddByFilename"
9716: occurrence2 = doc.Occurrences.AddByFilename(filename1)
9717: stepName = "helpers.ClearInitialRelations"
9718: ClearInitialRelations(occurrence2)
9719: stepName = "occurrence2.PutTransform"
9720: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
9721: stepName = "doc.Relations3d.AddGround"
9722: ground3 = doc.Relations3d.AddGround(occurrence2)
9723: stepName = "helpers.PatternOccurrence"
9724: PatternOccurrence(doc, occurrence2, "linear", 3, 0.04, "X")
9725: stepName = "helpers.CheckPlacements"
9726: array200 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 0.0, 0.0, 10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0, 40.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 40.0, 0.0, 10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0, 80.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 80.0, 0.0, 10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0})
9727: CheckPlacements(doc, array200)
9728: stepName = "helpers.CheckDistinctOccurrences"
9729: CheckDistinctOccurrences(doc, 3)
9730: stepName = "helpers.CheckAssembly"
9731: CheckAssembly(doc, -1, 1, 0)
            Case "A21b"
9733: stepName = "helpers.SubAssemblyFile"
9734: filename1 = SubAssemblyFile(doc, "A21b/A21-pair", "A21-pair")
9735: stepName = "doc.Occurrences.AddByFilename"
9736: occurrence2 = doc.Occurrences.AddByFilename(filename1)
9737: stepName = "helpers.ClearInitialRelations"
9738: ClearInitialRelations(occurrence2)
9739: stepName = "occurrence2.PutTransform"
9740: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
9741: stepName = "doc.Relations3d.AddGround"
9742: ground3 = doc.Relations3d.AddGround(occurrence2)
9743: stepName = "helpers.PatternOccurrence"
9744: PatternOccurrence(doc, occurrence2, "linear", 2, 0.025, "X")
9745: stepName = "helpers.CheckPlacements"
9746: array201 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 0.0, 0.0, 10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0, 25.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 25.0, 0.0, 10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0})
9747: CheckPlacements(doc, array201)
9748: stepName = "helpers.CheckDistinctOccurrences"
9749: CheckDistinctOccurrences(doc, 2)
9750: stepName = "helpers.CheckAssembly"
9751: CheckAssembly(doc, -1, 1, 0)
            Case "A21c"
9753: stepName = "helpers.SubAssemblyFile"
9754: filename1 = SubAssemblyFile(doc, "A21c/A21-pair", "A21-pair")
9755: stepName = "doc.Occurrences.AddByFilename"
9756: occurrence2 = doc.Occurrences.AddByFilename(filename1)
9757: stepName = "helpers.ClearInitialRelations"
9758: ClearInitialRelations(occurrence2)
9759: stepName = "occurrence2.PutTransform"
9760: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
9761: stepName = "doc.Relations3d.AddGround"
9762: ground3 = doc.Relations3d.AddGround(occurrence2)
9763: stepName = "helpers.PatternOccurrence"
9764: PatternOccurrence(doc, occurrence2, "linear", 3, 0.04, "Y")
9765: stepName = "helpers.CheckPlacements"
9766: array202 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 0.0, 0.0, 10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0, 0.0, 40.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 0.0, 40.0, 10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0, 0.0, 80.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 0.0, 80.0, 10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0})
9767: CheckPlacements(doc, array202)
9768: stepName = "helpers.CheckDistinctOccurrences"
9769: CheckDistinctOccurrences(doc, 3)
9770: stepName = "helpers.CheckAssembly"
9771: CheckAssembly(doc, -1, 1, 0)
            Case "A22a"
9773: stepName = "helpers.SubAssemblyFile"
9774: filename1 = SubAssemblyFile(doc, "A22a/A21-pair", "A21-pair")
9775: stepName = "doc.Occurrences.AddByFilename"
9776: occurrence2 = doc.Occurrences.AddByFilename(filename1)
9777: stepName = "helpers.ClearInitialRelations"
9778: ClearInitialRelations(occurrence2)
9779: stepName = "occurrence2.PutTransform"
9780: occurrence2.PutTransform(0.04, 0.0, 0.0, 0, 0, 0)
9781: stepName = "doc.Relations3d.AddGround"
9782: ground3 = doc.Relations3d.AddGround(occurrence2)
9783: stepName = "helpers.PatternOccurrence"
9784: PatternOccurrence(doc, occurrence2, "circular", 3, 2.0943951023931953, "Z")
9785: stepName = "helpers.CheckPlacements"
9786: array203 = TypedArray("Double", New Object() {40.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 40.0, 0.0, 10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0, -20.0, 34.641016, 0.0, -0.5, -0.866025, 0.0, 0.866025, -0.5, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, -20.0, 34.641016, 10.0, -0.5, -0.866025, 0.0, 0.866025, -0.5, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0, -20.0, -34.641016, 0.0, -0.5, 0.866025, 0.0, -0.866025, -0.5, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, -20.0, -34.641016, 10.0, -0.5, 0.866025, 0.0, -0.866025, -0.5, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0})
9787: CheckPlacements(doc, array203)
9788: stepName = "helpers.CheckDistinctOccurrences"
9789: CheckDistinctOccurrences(doc, 3)
9790: stepName = "helpers.CheckAssembly"
9791: CheckAssembly(doc, -1, 1, 0)
            Case "A22b"
9793: stepName = "helpers.SubAssemblyFile"
9794: filename1 = SubAssemblyFile(doc, "A22b/A21-pair", "A21-pair")
9795: stepName = "doc.Occurrences.AddByFilename"
9796: occurrence2 = doc.Occurrences.AddByFilename(filename1)
9797: stepName = "helpers.ClearInitialRelations"
9798: ClearInitialRelations(occurrence2)
9799: stepName = "occurrence2.PutTransform"
9800: occurrence2.PutTransform(0.04, 0.0, 0.0, 0, 0, 0)
9801: stepName = "doc.Relations3d.AddGround"
9802: ground3 = doc.Relations3d.AddGround(occurrence2)
9803: stepName = "helpers.PatternOccurrence"
9804: PatternOccurrence(doc, occurrence2, "circular", 2, 3.141592653589793, "Z")
9805: stepName = "helpers.CheckPlacements"
9806: array204 = TypedArray("Double", New Object() {40.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 40.0, 0.0, 10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0, -40.0, 0.0, 0.0, -1.0, 0.0, 0.0, 0.0, -1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, -40.0, 0.0, 10.0, -1.0, 0.0, 0.0, 0.0, -1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0})
9807: CheckPlacements(doc, array204)
9808: stepName = "helpers.CheckDistinctOccurrences"
9809: CheckDistinctOccurrences(doc, 2)
9810: stepName = "helpers.CheckAssembly"
9811: CheckAssembly(doc, -1, 1, 0)
            Case "A23a"
9813: stepName = "helpers.Dependency"
9814: filename1 = Dependency("P01a")
9815: stepName = "doc.Occurrences.AddByFilename"
9816: occurrence2 = doc.Occurrences.AddByFilename(filename1)
9817: stepName = "helpers.ClearInitialRelations"
9818: ClearInitialRelations(occurrence2)
9819: stepName = "occurrence2.PutTransform"
9820: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
9821: stepName = "doc.Relations3d.AddGround"
9822: ground3 = doc.Relations3d.AddGround(occurrence2)
9823: stepName = "helpers.Dependency"
9824: filename4 = Dependency("P16a")
9825: stepName = "doc.Occurrences.AddByFilename"
9826: occurrence5 = doc.Occurrences.AddByFilename(filename4)
9827: stepName = "helpers.ClearInitialRelations"
9828: ClearInitialRelations(occurrence5)
9829: stepName = "occurrence5.PutTransform"
9830: occurrence5.PutTransform(0.04, 0.0, 0.0, 0, 0, 0)
9831: stepName = "helpers.CardNote"
9832: CardNote("every part is already its own file link: placed from P01a.par and P16a.par")
9833: stepName = "helpers.CheckFree"
9834: CheckFree(occurrence5, "pin", "XYZ", "XYZ")
9835: stepName = "helpers.CheckPlacements"
9836: array205 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 40.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0})
9837: CheckPlacements(doc, array205)
9838: stepName = "helpers.CheckAssembly"
9839: CheckAssembly(doc, 2, 1, 0)
            Case "A23c"
9841: stepName = "helpers.Dependency"
9842: filename2 = Dependency("P01a")
9843: stepName = "helpers.CopyPartFile"
9844: filename1 = CopyPartFile(filename2, "A23c-P01a")
9845: stepName = "doc.Occurrences.AddByFilename"
9846: occurrence3 = doc.Occurrences.AddByFilename(filename1)
9847: stepName = "helpers.ClearInitialRelations"
9848: ClearInitialRelations(occurrence3)
9849: stepName = "occurrence3.PutTransform"
9850: occurrence3.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
9851: stepName = "doc.Relations3d.AddGround"
9852: ground4 = doc.Relations3d.AddGround(occurrence3)
9853: stepName = "helpers.Dependency"
9854: filename5 = Dependency("P16a")
9855: stepName = "doc.Occurrences.AddByFilename"
9856: occurrence6 = doc.Occurrences.AddByFilename(filename5)
9857: stepName = "helpers.ClearInitialRelations"
9858: ClearInitialRelations(occurrence6)
9859: stepName = "occurrence6.PutTransform"
9860: occurrence6.PutTransform(0.04, 0.0, 0.0, 0, 0, 0)
9861: stepName = "helpers.EditPartHeight"
9862: EditPartHeight(doc, occurrence3, 0.012)
9863: stepName = "helpers.CardNote"
9864: CardNote("every part is already its own file link: placed from A23c-P01a.par and P16a.par")
9865: stepName = "helpers.CheckFree"
9866: CheckFree(occurrence6, "pin", "XYZ", "XYZ")
9867: stepName = "helpers.CheckPlacements"
9868: array206 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 40.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0})
9869: CheckPlacements(doc, array206)
9870: stepName = "helpers.CheckProbes"
9871: array207 = TypedArray("Double", New Object() {0.0, 0.0, 11.0, 1.0, 0.0, 0.0, 13.0, 0.0})
9872: CheckProbes(doc, array207)
9873: stepName = "helpers.CheckAssembly"
9874: CheckAssembly(doc, 2, 1, 0)
            Case "A24a"
9876: stepName = "helpers.SubAssemblyFile"
9877: filename1 = SubAssemblyFile(doc, "A24a/A24-pair", "A24-pair")
9878: stepName = "doc.Occurrences.AddByFilename"
9879: occurrence2 = doc.Occurrences.AddByFilename(filename1)
9880: stepName = "helpers.ClearInitialRelations"
9881: ClearInitialRelations(occurrence2)
9882: stepName = "occurrence2.PutTransform"
9883: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
9884: stepName = "doc.Relations3d.AddGround"
9885: ground3 = doc.Relations3d.AddGround(occurrence2)
9886: stepName = "doc.Occurrences.AddByFilename"
9887: occurrence4 = doc.Occurrences.AddByFilename(filename1)
9888: stepName = "helpers.ClearInitialRelations"
9889: ClearInitialRelations(occurrence4)
9890: stepName = "occurrence4.PutTransform"
9891: occurrence4.PutTransform(0.05, 0.0, 0.0, 0, 0, 0)
9892: stepName = "doc.Relations3d.AddGround"
9893: ground5 = doc.Relations3d.AddGround(occurrence4)
9894: stepName = "helpers.SetFlexible"
9895: SetFlexible(doc, occurrence4)
9896: stepName = "helpers.MoveSubOccurrence"
9897: MoveSubOccurrence(occurrence4, 2, 0.006, 0.0, 0.0)
9898: stepName = "helpers.CardNote"
9899: CardNote("flexible subassembly: Solid Edge does not solve its relations for a part moved through the API, so the free moves are checked and the locked ones are not (the rigid copy refuses every move)")
9900: stepName = "helpers.CheckFreeInSub"
9901: CheckFreeInSub(occurrence2, 2, "pair1/pin", "", "", False)
9902: stepName = "helpers.CheckFreeInSub"
9903: CheckFreeInSub(occurrence4, 2, "pair2/pin", "Z", "XY", True)
9904: stepName = "helpers.CheckPlacements"
9905: array208 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 0.0, 0.0, 10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0, 50.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 56.0, 0.0, 10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0})
9906: CheckPlacements(doc, array208)
9907: stepName = "helpers.CheckAssembly"
9908: CheckAssembly(doc, 2, 2, 0)
            Case "A24b"
9910: stepName = "helpers.SubAssemblyFile"
9911: filename1 = SubAssemblyFile(doc, "A24b/A24-pair", "A24-pair")
9912: stepName = "doc.Occurrences.AddByFilename"
9913: occurrence2 = doc.Occurrences.AddByFilename(filename1)
9914: stepName = "helpers.ClearInitialRelations"
9915: ClearInitialRelations(occurrence2)
9916: stepName = "occurrence2.PutTransform"
9917: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
9918: stepName = "doc.Relations3d.AddGround"
9919: ground3 = doc.Relations3d.AddGround(occurrence2)
9920: stepName = "doc.Occurrences.AddByFilename"
9921: occurrence4 = doc.Occurrences.AddByFilename(filename1)
9922: stepName = "helpers.ClearInitialRelations"
9923: ClearInitialRelations(occurrence4)
9924: stepName = "occurrence4.PutTransform"
9925: occurrence4.PutTransform(0.05, 0.0, 0.0, 0, 0, 0)
9926: stepName = "doc.Relations3d.AddGround"
9927: ground5 = doc.Relations3d.AddGround(occurrence4)
9928: stepName = "helpers.SetFlexible"
9929: SetFlexible(doc, occurrence2)
9930: stepName = "helpers.MoveSubOccurrence"
9931: MoveSubOccurrence(occurrence2, 2, -0.006, 0.0, 0.0)
9932: stepName = "helpers.SetFlexible"
9933: SetFlexible(doc, occurrence4)
9934: stepName = "helpers.MoveSubOccurrence"
9935: MoveSubOccurrence(occurrence4, 2, 0.006, 0.0, 0.0)
9936: stepName = "helpers.CardNote"
9937: CardNote("flexible subassembly: Solid Edge does not solve its relations for a part moved through the API, so the free moves are checked and the locked ones are not (the rigid copy refuses every move)")
9938: stepName = "helpers.CheckFreeInSub"
9939: CheckFreeInSub(occurrence2, 2, "pair1/pin", "Z", "XY", True)
9940: stepName = "helpers.CheckFreeInSub"
9941: CheckFreeInSub(occurrence4, 2, "pair2/pin", "Z", "XY", True)
9942: stepName = "helpers.CheckPlacements"
9943: array209 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, -6.0, 0.0, 10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0, 50.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 56.0, 0.0, 10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0})
9944: CheckPlacements(doc, array209)
9945: stepName = "helpers.CheckAssembly"
9946: CheckAssembly(doc, 2, 2, 0)
            Case "A25a"
9948: stepName = "helpers.Dependency"
9949: filename1 = Dependency("P01a")
9950: stepName = "doc.Occurrences.AddByFilename"
9951: occurrence2 = doc.Occurrences.AddByFilename(filename1)
9952: stepName = "helpers.ClearInitialRelations"
9953: ClearInitialRelations(occurrence2)
9954: stepName = "occurrence2.PutTransform"
9955: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
9956: stepName = "doc.Relations3d.AddGround"
9957: ground3 = doc.Relations3d.AddGround(occurrence2)
9958: stepName = "helpers.Dependency"
9959: filename4 = Dependency("P16a")
9960: stepName = "doc.Occurrences.AddByFilename"
9961: occurrence5 = doc.Occurrences.AddByFilename(filename4)
9962: stepName = "helpers.ClearInitialRelations"
9963: ClearInitialRelations(occurrence5)
9964: stepName = "occurrence5.PutTransform"
9965: occurrence5.PutTransform(0.0, 0.0, 0.01, 0, 0, 0)
9966: stepName = "occurrence5.OccurrenceDocument.Models.Item"
9967: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
9968: stepName = "helpers.FaceAt"
9969: face7 = FaceAt(componentmodel6, 0.0, 0.0, 0.0, 0, 0, -1)
9970: stepName = "doc.CreateReference"
9971: reference8 = doc.CreateReference(occurrence5, face7)
9972: stepName = "occurrence2.OccurrenceDocument.Models.Item"
9973: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
9974: stepName = "helpers.FaceAt"
9975: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.01, 0, 0, 1)
9976: stepName = "doc.CreateReference"
9977: reference11 = doc.CreateReference(occurrence2, face10)
9978: stepName = "doc.Relations3d.AddPlanar"
9979: array210 = TypedArray("Double", New Object() {0.0, 0.0, 0.0})
9980: array211 = TypedArray("Double", New Object() {0.0, 0.0, 0.01})
9981: relation12 = doc.Relations3d.AddPlanar(reference8, reference11, False, array210, array211)
9982: stepName = "relation12.FixedOffset"
9983: relation12.FixedOffset = True
9984: stepName = "relation12.Offset"
9985: relation12.Offset = 0.0
9986: stepName = "relation12.NormalsAligned"
9987: relation12.NormalsAligned = False
9988: stepName = "helpers.Dependency"
9989: filename13 = Dependency("P02a")
9990: stepName = "doc.Occurrences.AddByFilename"
9991: occurrence14 = doc.Occurrences.AddByFilename(filename13)
9992: stepName = "helpers.ClearInitialRelations"
9993: ClearInitialRelations(occurrence14)
9994: stepName = "occurrence14.PutTransform"
9995: occurrence14.PutTransform(0.06, 0.0, 0.0, 0, 0, 0)
9996: stepName = "doc.Relations3d.AddGround"
9997: ground15 = doc.Relations3d.AddGround(occurrence14)
9998: stepName = "helpers.CheckJoint"
9999: CheckJoint(relation12, "planar", 0.0, 0.0, False)
10000: stepName = "helpers.CheckFree"
10001: CheckFree(occurrence5, "pin", "Z", "XY")
10002: stepName = "helpers.CheckPlacements"
10003: array212 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 0.0, 0.0, 10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0, 60.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0})
10004: CheckPlacements(doc, array212)
10005: stepName = "helpers.CheckAssembly"
10006: CheckAssembly(doc, 3, 3, 1)
            Case "A25b"
10008: stepName = "helpers.Dependency"
10009: filename1 = Dependency("P01a")
10010: stepName = "doc.Occurrences.AddByFilename"
10011: occurrence2 = doc.Occurrences.AddByFilename(filename1)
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
10039: array213 = TypedArray("Double", New Object() {0.0, 0.0, 0.0})
10040: array214 = TypedArray("Double", New Object() {0.0, 0.0, 0.01})
10041: relation12 = doc.Relations3d.AddPlanar(reference8, reference11, False, array213, array214)
10042: stepName = "relation12.FixedOffset"
10043: relation12.FixedOffset = True
10044: stepName = "relation12.Offset"
10045: relation12.Offset = 0.0
10046: stepName = "relation12.NormalsAligned"
10047: relation12.NormalsAligned = False
10048: stepName = "helpers.Dependency"
10049: filename13 = Dependency("P02a")
10050: stepName = "doc.Occurrences.AddByFilename"
10051: occurrence14 = doc.Occurrences.AddByFilename(filename13)
10052: stepName = "helpers.ClearInitialRelations"
10053: ClearInitialRelations(occurrence14)
10054: stepName = "occurrence14.PutTransform"
10055: occurrence14.PutTransform(0.06, 0.0, 0.0, 0, 0, 0)
10056: stepName = "doc.Relations3d.AddGround"
10057: ground15 = doc.Relations3d.AddGround(occurrence14)
10058: stepName = "helpers.SuppressOccurrence"
10059: SuppressOccurrence(occurrence5, True)
10060: stepName = "helpers.CheckPlacements"
10061: array215 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 60.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0})
10062: CheckPlacements(doc, array215)
10063: stepName = "helpers.CheckAssembly"
10064: CheckAssembly(doc, 2, 3, 0)
            Case "A25c"
10066: stepName = "helpers.Dependency"
10067: filename1 = Dependency("P01a")
10068: stepName = "doc.Occurrences.AddByFilename"
10069: occurrence2 = doc.Occurrences.AddByFilename(filename1)
10070: stepName = "helpers.ClearInitialRelations"
10071: ClearInitialRelations(occurrence2)
10072: stepName = "occurrence2.PutTransform"
10073: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
10074: stepName = "doc.Relations3d.AddGround"
10075: ground3 = doc.Relations3d.AddGround(occurrence2)
10076: stepName = "helpers.Dependency"
10077: filename4 = Dependency("P16a")
10078: stepName = "doc.Occurrences.AddByFilename"
10079: occurrence5 = doc.Occurrences.AddByFilename(filename4)
10080: stepName = "helpers.ClearInitialRelations"
10081: ClearInitialRelations(occurrence5)
10082: stepName = "occurrence5.PutTransform"
10083: occurrence5.PutTransform(0.0, 0.0, 0.01, 0, 0, 0)
10084: stepName = "occurrence5.OccurrenceDocument.Models.Item"
10085: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
10086: stepName = "helpers.FaceAt"
10087: face7 = FaceAt(componentmodel6, 0.0, 0.0, 0.0, 0, 0, -1)
10088: stepName = "doc.CreateReference"
10089: reference8 = doc.CreateReference(occurrence5, face7)
10090: stepName = "occurrence2.OccurrenceDocument.Models.Item"
10091: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
10092: stepName = "helpers.FaceAt"
10093: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.01, 0, 0, 1)
10094: stepName = "doc.CreateReference"
10095: reference11 = doc.CreateReference(occurrence2, face10)
10096: stepName = "doc.Relations3d.AddPlanar"
10097: array216 = TypedArray("Double", New Object() {0.0, 0.0, 0.0})
10098: array217 = TypedArray("Double", New Object() {0.0, 0.0, 0.01})
10099: relation12 = doc.Relations3d.AddPlanar(reference8, reference11, False, array216, array217)
10100: stepName = "relation12.FixedOffset"
10101: relation12.FixedOffset = True
10102: stepName = "relation12.Offset"
10103: relation12.Offset = 0.0
10104: stepName = "relation12.NormalsAligned"
10105: relation12.NormalsAligned = False
10106: stepName = "helpers.Dependency"
10107: filename13 = Dependency("P02a")
10108: stepName = "doc.Occurrences.AddByFilename"
10109: occurrence14 = doc.Occurrences.AddByFilename(filename13)
10110: stepName = "helpers.ClearInitialRelations"
10111: ClearInitialRelations(occurrence14)
10112: stepName = "occurrence14.PutTransform"
10113: occurrence14.PutTransform(0.06, 0.0, 0.0, 0, 0, 0)
10114: stepName = "doc.Relations3d.AddGround"
10115: ground15 = doc.Relations3d.AddGround(occurrence14)
10116: stepName = "helpers.SuppressOccurrence"
10117: SuppressOccurrence(occurrence14, True)
10118: stepName = "helpers.CheckJoint"
10119: CheckJoint(relation12, "planar", 0.0, 0.0, False)
10120: stepName = "helpers.CheckFree"
10121: CheckFree(occurrence5, "pin", "Z", "XY")
10122: stepName = "helpers.CheckPlacements"
10123: array218 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 0.0, 0.0, 10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0})
10124: CheckPlacements(doc, array218)
10125: stepName = "helpers.CheckAssembly"
10126: CheckAssembly(doc, 2, 3, 1)
            Case "A25d"
10128: stepName = "helpers.Dependency"
10129: filename1 = Dependency("P01a")
10130: stepName = "doc.Occurrences.AddByFilename"
10131: occurrence2 = doc.Occurrences.AddByFilename(filename1)
10132: stepName = "helpers.ClearInitialRelations"
10133: ClearInitialRelations(occurrence2)
10134: stepName = "occurrence2.PutTransform"
10135: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
10136: stepName = "doc.Relations3d.AddGround"
10137: ground3 = doc.Relations3d.AddGround(occurrence2)
10138: stepName = "helpers.Dependency"
10139: filename4 = Dependency("P16a")
10140: stepName = "doc.Occurrences.AddByFilename"
10141: occurrence5 = doc.Occurrences.AddByFilename(filename4)
10142: stepName = "helpers.ClearInitialRelations"
10143: ClearInitialRelations(occurrence5)
10144: stepName = "occurrence5.PutTransform"
10145: occurrence5.PutTransform(0.0, 0.0, 0.01, 0, 0, 0)
10146: stepName = "occurrence5.OccurrenceDocument.Models.Item"
10147: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
10148: stepName = "helpers.FaceAt"
10149: face7 = FaceAt(componentmodel6, 0.0, 0.0, 0.0, 0, 0, -1)
10150: stepName = "doc.CreateReference"
10151: reference8 = doc.CreateReference(occurrence5, face7)
10152: stepName = "occurrence2.OccurrenceDocument.Models.Item"
10153: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
10154: stepName = "helpers.FaceAt"
10155: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.01, 0, 0, 1)
10156: stepName = "doc.CreateReference"
10157: reference11 = doc.CreateReference(occurrence2, face10)
10158: stepName = "doc.Relations3d.AddPlanar"
10159: array219 = TypedArray("Double", New Object() {0.0, 0.0, 0.0})
10160: array220 = TypedArray("Double", New Object() {0.0, 0.0, 0.01})
10161: relation12 = doc.Relations3d.AddPlanar(reference8, reference11, False, array219, array220)
10162: stepName = "relation12.FixedOffset"
10163: relation12.FixedOffset = True
10164: stepName = "relation12.Offset"
10165: relation12.Offset = 0.0
10166: stepName = "relation12.NormalsAligned"
10167: relation12.NormalsAligned = False
10168: stepName = "helpers.Dependency"
10169: filename13 = Dependency("P02a")
10170: stepName = "doc.Occurrences.AddByFilename"
10171: occurrence14 = doc.Occurrences.AddByFilename(filename13)
10172: stepName = "helpers.ClearInitialRelations"
10173: ClearInitialRelations(occurrence14)
10174: stepName = "occurrence14.PutTransform"
10175: occurrence14.PutTransform(0.06, 0.0, 0.0, 0, 0, 0)
10176: stepName = "doc.Relations3d.AddGround"
10177: ground15 = doc.Relations3d.AddGround(occurrence14)
10178: stepName = "helpers.SuppressRelation"
10179: SuppressRelation(relation12)
10180: stepName = "helpers.CheckFree"
10181: CheckFree(occurrence5, "pin", "XYZ", "XYZ")
10182: stepName = "helpers.CheckPlacements"
10183: array221 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 0.0, 0.0, 10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0, 60.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0})
10184: CheckPlacements(doc, array221)
10185: stepName = "helpers.CheckAssembly"
10186: CheckAssembly(doc, 3, 3, 0)
            Case "A26a"
10188: stepName = "helpers.FamilyPartFile"
10189: filename1 = FamilyPartFile(doc, "A26-block", 0.02, 0.03, 0.01, 0.002)
10190: stepName = "helpers.PlaceFamilyMember"
10191: occurrence2 = PlaceFamilyMember(doc, filename1, "Tall")
10192: stepName = "helpers.ClearInitialRelations"
10193: ClearInitialRelations(occurrence2)
10194: stepName = "occurrence2.PutTransform"
10195: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
10196: stepName = "doc.Relations3d.AddGround"
10197: ground3 = doc.Relations3d.AddGround(occurrence2)
10198: stepName = "helpers.Dependency"
10199: filename4 = Dependency("P16a")
10200: stepName = "doc.Occurrences.AddByFilename"
10201: occurrence5 = doc.Occurrences.AddByFilename(filename4)
10202: stepName = "helpers.ClearInitialRelations"
10203: ClearInitialRelations(occurrence5)
10204: stepName = "occurrence5.PutTransform"
10205: occurrence5.PutTransform(0.0, 0.0, 0.012, 0, 0, 0)
10206: stepName = "occurrence5.OccurrenceDocument.Models.Item"
10207: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
10208: stepName = "helpers.FaceAt"
10209: face7 = FaceAt(componentmodel6, 0.0, 0.0, 0.0, 0, 0, -1)
10210: stepName = "doc.CreateReference"
10211: reference8 = doc.CreateReference(occurrence5, face7)
10212: stepName = "occurrence2.OccurrenceDocument.Models.Item"
10213: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
10214: stepName = "helpers.FaceAt"
10215: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.012, 0, 0, 1)
10216: stepName = "doc.CreateReference"
10217: reference11 = doc.CreateReference(occurrence2, face10)
10218: stepName = "doc.Relations3d.AddPlanar"
10219: array222 = TypedArray("Double", New Object() {0.0, 0.0, 0.0})
10220: array223 = TypedArray("Double", New Object() {0.0, 0.0, 0.012})
10221: relation12 = doc.Relations3d.AddPlanar(reference8, reference11, False, array222, array223)
10222: stepName = "relation12.FixedOffset"
10223: relation12.FixedOffset = True
10224: stepName = "relation12.Offset"
10225: relation12.Offset = 0.0
10226: stepName = "relation12.NormalsAligned"
10227: relation12.NormalsAligned = False
10228: stepName = "helpers.CheckJoint"
10229: CheckJoint(relation12, "planar", 0.0, 0.0, False)
10230: stepName = "helpers.CheckFree"
10231: CheckFree(occurrence5, "pin", "Z", "XY")
10232: stepName = "helpers.CheckPlacements"
10233: array224 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 0.0, 0.0, 12.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0})
10234: CheckPlacements(doc, array224)
10235: stepName = "helpers.CheckAssembly"
10236: CheckAssembly(doc, 2, 2, 1)
            Case "A26b"
10238: stepName = "helpers.FamilyPartFile"
10239: filename1 = FamilyPartFile(doc, "A26-block", 0.02, 0.03, 0.01, 0.002)
10240: stepName = "helpers.PlaceFamilyMember"
10241: occurrence2 = PlaceFamilyMember(doc, filename1, "Default")
10242: stepName = "helpers.ClearInitialRelations"
10243: ClearInitialRelations(occurrence2)
10244: stepName = "occurrence2.PutTransform"
10245: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
10246: stepName = "doc.Relations3d.AddGround"
10247: ground3 = doc.Relations3d.AddGround(occurrence2)
10248: stepName = "helpers.Dependency"
10249: filename4 = Dependency("P16a")
10250: stepName = "doc.Occurrences.AddByFilename"
10251: occurrence5 = doc.Occurrences.AddByFilename(filename4)
10252: stepName = "helpers.ClearInitialRelations"
10253: ClearInitialRelations(occurrence5)
10254: stepName = "occurrence5.PutTransform"
10255: occurrence5.PutTransform(0.0, 0.0, 0.01, 0, 0, 0)
10256: stepName = "occurrence5.OccurrenceDocument.Models.Item"
10257: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
10258: stepName = "helpers.FaceAt"
10259: face7 = FaceAt(componentmodel6, 0.0, 0.0, 0.0, 0, 0, -1)
10260: stepName = "doc.CreateReference"
10261: reference8 = doc.CreateReference(occurrence5, face7)
10262: stepName = "occurrence2.OccurrenceDocument.Models.Item"
10263: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
10264: stepName = "helpers.FaceAt"
10265: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.01, 0, 0, 1)
10266: stepName = "doc.CreateReference"
10267: reference11 = doc.CreateReference(occurrence2, face10)
10268: stepName = "doc.Relations3d.AddPlanar"
10269: array225 = TypedArray("Double", New Object() {0.0, 0.0, 0.0})
10270: array226 = TypedArray("Double", New Object() {0.0, 0.0, 0.01})
10271: relation12 = doc.Relations3d.AddPlanar(reference8, reference11, False, array225, array226)
10272: stepName = "relation12.FixedOffset"
10273: relation12.FixedOffset = True
10274: stepName = "relation12.Offset"
10275: relation12.Offset = 0.0
10276: stepName = "relation12.NormalsAligned"
10277: relation12.NormalsAligned = False
10278: stepName = "helpers.CheckJoint"
10279: CheckJoint(relation12, "planar", 0.0, 0.0, False)
10280: stepName = "helpers.CheckFree"
10281: CheckFree(occurrence5, "pin", "Z", "XY")
10282: stepName = "helpers.CheckPlacements"
10283: array227 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 0.0, 0.0, 10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0})
10284: CheckPlacements(doc, array227)
10285: stepName = "helpers.CheckAssembly"
10286: CheckAssembly(doc, 2, 2, 1)
            Case "S08a"
10288: stepName = "helpers.BasePlane"
10289: plane1 = BasePlane(doc, "XZ")
10290: stepName = "doc.ProfileSets.Add"
10291: ps2 = doc.ProfileSets.Add()
10292: stepName = "ps2.Profiles.Add"
10293: profile3 = ps2.Profiles.Add(plane1)
10294: stepName = "profile3.Lines2d.AddBy2Points"
10295: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.05, 0.0, 0.0, 0), Coordinate(profile3, 0.05, 0.0, 0.0, 1))
10296: stepName = "profile3.Dimensions.Constraint"
10297: profile3.Dimensions.Constraint = False
10298: stepName = "profile3.Dimensions.AddLength"
10299: dimension5 = profile3.Dimensions.AddLength(line4)
10300: stepName = "profile3.Lines2d.AddBy2Points"
10301: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.05, 0.0, 0.0, 0), Coordinate(profile3, 0.05, 0.0, 0.0, 1), Coordinate(profile3, 0.05, 0.0, 0.03, 0), Coordinate(profile3, 0.05, 0.0, 0.03, 1))
10302: stepName = "profile3.Dimensions.Constraint"
10303: profile3.Dimensions.Constraint = False
10304: stepName = "profile3.Dimensions.AddLength"
10305: dimension7 = profile3.Dimensions.AddLength(line6)
10306: stepName = "profile3.Relations2d.AddKeypoint"
10307: profile3.Relations2d.AddKeypoint(line4, 1, line6, 0)
10308: stepName = "profile3.Relations2d.AddFix"
10309: profile3.Relations2d.AddFix(line4)
10310: stepName = "profile3.End"
10311: validation8 = profile3.[End](12)
10312: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
10313: stepName = "profile3.Visible"
10314: profile3.Visible = False
10315: stepName = "doc.SetGlobalParameter"
10316: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
10317: stepName = "doc.SetGlobalParameter"
10318: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
10319: stepName = "doc.SetGlobalParameter"
10320: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
10321: stepName = "helpers.BodyVolume"
10322: volume9 = BodyVolume(doc)
10323: stepName = "doc.Models.AddBaseContourFlange"
10324: model = InvokeTyped(doc.Models, "Models", "AddBaseContourFlange", New Object() {profile3, ApiConstant("FeaturePropertyConstants", "igLeft"), ApiConstant("FeaturePropertyConstants", "igFinite"), ApiConstant("FeaturePropertyConstants", "igLeft"), 0.04, 0.001, 0.44, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
10325: stepName = "helpers.CheckFeature"
10326: CheckFeature(doc, model, volume9, "add", "doc.Models.AddBaseContourFlange", True)
10327: stepName = "doc.Models.Item"
10328: model = doc.Models.Item(1)
10329: stepName = "helpers.CheckContourBase"
10330: CheckContourBase(doc, model, 0.05, 0.03, 0.04, 0.002, 0.001)
            Case "S08b"
10332: stepName = "helpers.BasePlane"
10333: plane1 = BasePlane(doc, "XZ")
10334: stepName = "doc.ProfileSets.Add"
10335: ps2 = doc.ProfileSets.Add()
10336: stepName = "ps2.Profiles.Add"
10337: profile3 = ps2.Profiles.Add(plane1)
10338: stepName = "profile3.Lines2d.AddBy2Points"
10339: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.05, 0.0, 0.0, 0), Coordinate(profile3, 0.05, 0.0, 0.0, 1))
10340: stepName = "profile3.Dimensions.Constraint"
10341: profile3.Dimensions.Constraint = False
10342: stepName = "profile3.Dimensions.AddLength"
10343: dimension5 = profile3.Dimensions.AddLength(line4)
10344: stepName = "profile3.Lines2d.AddBy2Points"
10345: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.05, 0.0, 0.0, 0), Coordinate(profile3, 0.05, 0.0, 0.0, 1), Coordinate(profile3, 0.05, 0.0, 0.03, 0), Coordinate(profile3, 0.05, 0.0, 0.03, 1))
10346: stepName = "profile3.Dimensions.Constraint"
10347: profile3.Dimensions.Constraint = False
10348: stepName = "profile3.Dimensions.AddLength"
10349: dimension7 = profile3.Dimensions.AddLength(line6)
10350: stepName = "profile3.Relations2d.AddKeypoint"
10351: profile3.Relations2d.AddKeypoint(line4, 1, line6, 0)
10352: stepName = "profile3.Relations2d.AddFix"
10353: profile3.Relations2d.AddFix(line4)
10354: stepName = "profile3.End"
10355: validation8 = profile3.[End](12)
10356: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
10357: stepName = "profile3.Visible"
10358: profile3.Visible = False
10359: stepName = "doc.SetGlobalParameter"
10360: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
10361: stepName = "doc.SetGlobalParameter"
10362: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
10363: stepName = "doc.SetGlobalParameter"
10364: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
10365: stepName = "helpers.BodyVolume"
10366: volume9 = BodyVolume(doc)
10367: stepName = "doc.Models.AddBaseContourFlange"
10368: model = InvokeTyped(doc.Models, "Models", "AddBaseContourFlange", New Object() {profile3, ApiConstant("FeaturePropertyConstants", "igLeft"), ApiConstant("FeaturePropertyConstants", "igFinite"), ApiConstant("FeaturePropertyConstants", "igLeft"), 0.05, 0.001, 0.44, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
10369: stepName = "helpers.CheckFeature"
10370: CheckFeature(doc, model, volume9, "add", "doc.Models.AddBaseContourFlange", True)
10371: stepName = "doc.Models.Item"
10372: model = doc.Models.Item(1)
10373: stepName = "helpers.CheckContourBase"
10374: CheckContourBase(doc, model, 0.05, 0.03, 0.05, 0.002, 0.001)
            Case "S11a"
10376: stepName = "helpers.BasePlane"
10377: plane1 = BasePlane(doc, "XY")
10378: stepName = "doc.ProfileSets.Add"
10379: ps2 = doc.ProfileSets.Add()
10380: stepName = "ps2.Profiles.Add"
10381: profile3 = ps2.Profiles.Add(plane1)
10382: stepName = "profile3.Lines2d.AddBy2Points"
10383: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
10384: stepName = "profile3.Lines2d.AddBy2Points"
10385: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
10386: stepName = "profile3.Lines2d.AddBy2Points"
10387: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
10388: stepName = "profile3.Lines2d.AddBy2Points"
10389: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
10390: stepName = "profile3.Relations2d.AddKeypoint"
10391: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
10392: stepName = "profile3.Relations2d.AddKeypoint"
10393: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
10394: stepName = "profile3.Relations2d.AddKeypoint"
10395: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
10396: stepName = "profile3.Relations2d.AddKeypoint"
10397: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
10398: stepName = "profile3.Relations2d.AddFix"
10399: profile3.Relations2d.AddFix(line4)
10400: stepName = "profile3.Relations2d.AddFix"
10401: profile3.Relations2d.AddFix(line6)
10402: stepName = "profile3.Dimensions.Constraint"
10403: profile3.Dimensions.Constraint = False
10404: stepName = "profile3.Dimensions.AddLength"
10405: dimension8 = profile3.Dimensions.AddLength(line4)
10406: stepName = "profile3.Dimensions.AddLength"
10407: dimension9 = profile3.Dimensions.AddLength(line5)
10408: stepName = "profile3.End"
10409: validation10 = profile3.[End](12)
10410: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
10411: stepName = "profile3.Visible"
10412: profile3.Visible = False
10413: stepName = "doc.SetGlobalParameter"
10414: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
10415: stepName = "doc.SetGlobalParameter"
10416: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
10417: stepName = "doc.SetGlobalParameter"
10418: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
10419: stepName = "helpers.BodyVolume"
10420: volume11 = BodyVolume(doc)
10421: stepName = "doc.Models.AddBaseTab"
10422: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
10423: stepName = "helpers.CheckFeature"
10424: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
10425: stepName = "helpers.EdgeAt"
10426: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
10427: stepName = "helpers.FlangeDiagnostic"
10428: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
10429: stepName = "helpers.BodyVolume"
10430: volume15 = BodyVolume(doc)
10431: stepName = "model.MultiEdgeFlanges.Add"
10432: array228 = TypedArray("Object", New Object() {edge12})
10433: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array228, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
10434: stepName = "helpers.CheckFeature"
10435: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
10436: stepName = "helpers.FaceAt"
10437: face17 = FaceAt(model, 0.05, 0.03, 0.002, 0, 0, 1)
10438: stepName = "helpers.BendFace"
10439: bend18 = BendFace(model)
10440: stepName = "helpers.BodyVolume"
10441: volume19 = BodyVolume(doc)
10442: stepName = "model.Unbends.Add"
10443: unbend16 = InvokeTyped(model.Unbends, "Unbends", "Add", New Object() {face17, bend18})
10444: stepName = "helpers.CheckFeature"
10445: CheckFeature(doc, unbend16, volume19, "change", "model.Unbends.Add", False)
            Case "S11b"
10447: stepName = "helpers.BasePlane"
10448: plane1 = BasePlane(doc, "XY")
10449: stepName = "doc.ProfileSets.Add"
10450: ps2 = doc.ProfileSets.Add()
10451: stepName = "ps2.Profiles.Add"
10452: profile3 = ps2.Profiles.Add(plane1)
10453: stepName = "profile3.Lines2d.AddBy2Points"
10454: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
10455: stepName = "profile3.Lines2d.AddBy2Points"
10456: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
10457: stepName = "profile3.Lines2d.AddBy2Points"
10458: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
10459: stepName = "profile3.Lines2d.AddBy2Points"
10460: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
10461: stepName = "profile3.Relations2d.AddKeypoint"
10462: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
10463: stepName = "profile3.Relations2d.AddKeypoint"
10464: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
10465: stepName = "profile3.Relations2d.AddKeypoint"
10466: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
10467: stepName = "profile3.Relations2d.AddKeypoint"
10468: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
10469: stepName = "profile3.Relations2d.AddFix"
10470: profile3.Relations2d.AddFix(line4)
10471: stepName = "profile3.Relations2d.AddFix"
10472: profile3.Relations2d.AddFix(line6)
10473: stepName = "profile3.Dimensions.Constraint"
10474: profile3.Dimensions.Constraint = False
10475: stepName = "profile3.Dimensions.AddLength"
10476: dimension8 = profile3.Dimensions.AddLength(line4)
10477: stepName = "profile3.Dimensions.AddLength"
10478: dimension9 = profile3.Dimensions.AddLength(line5)
10479: stepName = "profile3.End"
10480: validation10 = profile3.[End](12)
10481: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
10482: stepName = "profile3.Visible"
10483: profile3.Visible = False
10484: stepName = "doc.SetGlobalParameter"
10485: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
10486: stepName = "doc.SetGlobalParameter"
10487: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
10488: stepName = "doc.SetGlobalParameter"
10489: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
10490: stepName = "helpers.BodyVolume"
10491: volume11 = BodyVolume(doc)
10492: stepName = "doc.Models.AddBaseTab"
10493: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
10494: stepName = "helpers.CheckFeature"
10495: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
10496: stepName = "helpers.EdgeAt"
10497: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
10498: stepName = "helpers.FlangeDiagnostic"
10499: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
10500: stepName = "helpers.BodyVolume"
10501: volume15 = BodyVolume(doc)
10502: stepName = "model.MultiEdgeFlanges.Add"
10503: array229 = TypedArray("Object", New Object() {edge12})
10504: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array229, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
10505: stepName = "helpers.CheckFeature"
10506: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
10507: stepName = "helpers.FaceAt"
10508: face17 = FaceAt(model, 0.05, 0.03, 0.002, 0, 0, 1)
10509: stepName = "helpers.BendFace"
10510: bend18 = BendFace(model)
10511: stepName = "helpers.BodyVolume"
10512: volume19 = BodyVolume(doc)
10513: stepName = "model.Unbends.Add"
10514: unbend16 = InvokeTyped(model.Unbends, "Unbends", "Add", New Object() {face17, bend18})
10515: stepName = "helpers.CheckFeature"
10516: CheckFeature(doc, unbend16, volume19, "change", "model.Unbends.Add", False)
10517: stepName = "helpers.FlatBendFace"
10518: bend21 = FlatBendFace(model, 0.002)
10519: stepName = "helpers.BodyVolume"
10520: volume22 = BodyVolume(doc)
10521: stepName = "model.Rebends.Add"
10522: rebend20 = InvokeTyped(model.Rebends, "Rebends", "Add", New Object() {bend21})
10523: stepName = "helpers.CheckFeature"
10524: CheckFeature(doc, rebend20, volume22, "change", "model.Rebends.Add", False)
            Case "S12a"
10526: stepName = "helpers.BasePlane"
10527: plane1 = BasePlane(doc, "XY")
10528: stepName = "doc.ProfileSets.Add"
10529: ps2 = doc.ProfileSets.Add()
10530: stepName = "ps2.Profiles.Add"
10531: profile3 = ps2.Profiles.Add(plane1)
10532: stepName = "profile3.Lines2d.AddBy2Points"
10533: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
10534: stepName = "profile3.Lines2d.AddBy2Points"
10535: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
10536: stepName = "profile3.Lines2d.AddBy2Points"
10537: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
10538: stepName = "profile3.Lines2d.AddBy2Points"
10539: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
10540: stepName = "profile3.Relations2d.AddKeypoint"
10541: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
10542: stepName = "profile3.Relations2d.AddKeypoint"
10543: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
10544: stepName = "profile3.Relations2d.AddKeypoint"
10545: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
10546: stepName = "profile3.Relations2d.AddKeypoint"
10547: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
10548: stepName = "profile3.Relations2d.AddFix"
10549: profile3.Relations2d.AddFix(line4)
10550: stepName = "profile3.Relations2d.AddFix"
10551: profile3.Relations2d.AddFix(line6)
10552: stepName = "profile3.Dimensions.Constraint"
10553: profile3.Dimensions.Constraint = False
10554: stepName = "profile3.Dimensions.AddLength"
10555: dimension8 = profile3.Dimensions.AddLength(line4)
10556: stepName = "profile3.Dimensions.AddLength"
10557: dimension9 = profile3.Dimensions.AddLength(line5)
10558: stepName = "profile3.End"
10559: validation10 = profile3.[End](12)
10560: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
10561: stepName = "profile3.Visible"
10562: profile3.Visible = False
10563: stepName = "doc.SetGlobalParameter"
10564: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
10565: stepName = "doc.SetGlobalParameter"
10566: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
10567: stepName = "doc.SetGlobalParameter"
10568: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
10569: stepName = "helpers.BodyVolume"
10570: volume11 = BodyVolume(doc)
10571: stepName = "doc.Models.AddBaseTab"
10572: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
10573: stepName = "helpers.CheckFeature"
10574: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
10575: stepName = "helpers.EdgeAt"
10576: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
10577: stepName = "helpers.FlangeDiagnostic"
10578: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
10579: stepName = "helpers.BodyVolume"
10580: volume15 = BodyVolume(doc)
10581: stepName = "model.MultiEdgeFlanges.Add"
10582: array230 = TypedArray("Object", New Object() {edge12})
10583: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array230, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
10584: stepName = "helpers.CheckFeature"
10585: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
10586: stepName = "helpers.FaceAt"
10587: face17 = FaceAt(model, 0.05, 0.03, 0.002, 0, 0, 1)
10588: stepName = "helpers.BendFace"
10589: bend18 = BendFace(model)
10590: stepName = "helpers.BodyVolume"
10591: volume19 = BodyVolume(doc)
10592: stepName = "model.Unbends.Add"
10593: unbend16 = InvokeTyped(model.Unbends, "Unbends", "Add", New Object() {face17, bend18})
10594: stepName = "helpers.CheckFeature"
10595: CheckFeature(doc, unbend16, volume19, "change", "model.Unbends.Add", False)
10596: stepName = "helpers.FaceAt"
10597: face20 = FaceAt(model, 0.05, 0.055, 0.002, 0, 0, 1)
10598: stepName = "doc.RefPlanes.AddParallelByDistance"
10599: plane21 = doc.RefPlanes.AddParallelByDistance(face20, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
10600: stepName = "doc.ProfileSets.Add"
10601: ps22 = doc.ProfileSets.Add()
10602: stepName = "ps22.Profiles.Add"
10603: profile23 = ps22.Profiles.Add(plane21)
10604: stepName = "profile23.Lines2d.AddBy2Points"
10605: line24 = profile23.Lines2d.AddBy2Points(Coordinate(profile23, 0.04, 0.05, 0.002, 0), Coordinate(profile23, 0.04, 0.05, 0.002, 1), Coordinate(profile23, 0.06, 0.05, 0.002, 0), Coordinate(profile23, 0.06, 0.05, 0.002, 1))
10606: stepName = "profile23.Lines2d.AddBy2Points"
10607: line25 = profile23.Lines2d.AddBy2Points(Coordinate(profile23, 0.06, 0.05, 0.002, 0), Coordinate(profile23, 0.06, 0.05, 0.002, 1), Coordinate(profile23, 0.06, 0.066, 0.002, 0), Coordinate(profile23, 0.06, 0.066, 0.002, 1))
10608: stepName = "profile23.Lines2d.AddBy2Points"
10609: line26 = profile23.Lines2d.AddBy2Points(Coordinate(profile23, 0.06, 0.066, 0.002, 0), Coordinate(profile23, 0.06, 0.066, 0.002, 1), Coordinate(profile23, 0.04, 0.066, 0.002, 0), Coordinate(profile23, 0.04, 0.066, 0.002, 1))
10610: stepName = "profile23.Lines2d.AddBy2Points"
10611: line27 = profile23.Lines2d.AddBy2Points(Coordinate(profile23, 0.04, 0.066, 0.002, 0), Coordinate(profile23, 0.04, 0.066, 0.002, 1), Coordinate(profile23, 0.04, 0.05, 0.002, 0), Coordinate(profile23, 0.04, 0.05, 0.002, 1))
10612: stepName = "profile23.Relations2d.AddKeypoint"
10613: profile23.Relations2d.AddKeypoint(line24, 1, line25, 0)
10614: stepName = "profile23.Relations2d.AddKeypoint"
10615: profile23.Relations2d.AddKeypoint(line25, 1, line26, 0)
10616: stepName = "profile23.Relations2d.AddKeypoint"
10617: profile23.Relations2d.AddKeypoint(line26, 1, line27, 0)
10618: stepName = "profile23.Relations2d.AddKeypoint"
10619: profile23.Relations2d.AddKeypoint(line27, 1, line24, 0)
10620: stepName = "profile23.Relations2d.AddFix"
10621: profile23.Relations2d.AddFix(line24)
10622: stepName = "profile23.Relations2d.AddFix"
10623: profile23.Relations2d.AddFix(line26)
10624: stepName = "profile23.Dimensions.Constraint"
10625: profile23.Dimensions.Constraint = False
10626: stepName = "profile23.Dimensions.AddLength"
10627: dimension28 = profile23.Dimensions.AddLength(line24)
10628: stepName = "profile23.Dimensions.AddLength"
10629: dimension29 = profile23.Dimensions.AddLength(line25)
10630: stepName = "profile23.End"
10631: validation30 = profile23.[End](12)
10632: If CInt(validation30) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation30))
10633: stepName = "profile23.Visible"
10634: profile23.Visible = False
10635: stepName = "helpers.BodyVolume"
10636: volume32 = BodyVolume(doc)
10637: stepName = "model.ExtrudedCutouts.AddThroughAll"
10638: feature31 = model.ExtrudedCutouts.AddThroughAll(profile23, 1, PlaneSide(plane21, 2, 1))
10639: stepName = "helpers.CheckFeature"
10640: CheckFeature(doc, feature31, volume32, "change", "model.ExtrudedCutouts.AddThroughAll", False)
10641: stepName = "helpers.FlatBendFace"
10642: bend34 = FlatBendFace(model, 0.002)
10643: stepName = "helpers.BodyVolume"
10644: volume35 = BodyVolume(doc)
10645: stepName = "model.Rebends.Add"
10646: rebend33 = InvokeTyped(model.Rebends, "Rebends", "Add", New Object() {bend34})
10647: stepName = "helpers.CheckFeature"
10648: CheckFeature(doc, rebend33, volume35, "change", "model.Rebends.Add", False)
            Case "S14a"
10650: stepName = "helpers.BasePlane"
10651: plane1 = BasePlane(doc, "XY")
10652: stepName = "doc.ProfileSets.Add"
10653: ps2 = doc.ProfileSets.Add()
10654: stepName = "ps2.Profiles.Add"
10655: profile3 = ps2.Profiles.Add(plane1)
10656: stepName = "profile3.Lines2d.AddBy2Points"
10657: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
10658: stepName = "profile3.Lines2d.AddBy2Points"
10659: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
10660: stepName = "profile3.Lines2d.AddBy2Points"
10661: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
10662: stepName = "profile3.Lines2d.AddBy2Points"
10663: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
10664: stepName = "profile3.Relations2d.AddKeypoint"
10665: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
10666: stepName = "profile3.Relations2d.AddKeypoint"
10667: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
10668: stepName = "profile3.Relations2d.AddKeypoint"
10669: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
10670: stepName = "profile3.Relations2d.AddKeypoint"
10671: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
10672: stepName = "profile3.Relations2d.AddFix"
10673: profile3.Relations2d.AddFix(line4)
10674: stepName = "profile3.Relations2d.AddFix"
10675: profile3.Relations2d.AddFix(line6)
10676: stepName = "profile3.Dimensions.Constraint"
10677: profile3.Dimensions.Constraint = False
10678: stepName = "profile3.Dimensions.AddLength"
10679: dimension8 = profile3.Dimensions.AddLength(line4)
10680: stepName = "profile3.Dimensions.AddLength"
10681: dimension9 = profile3.Dimensions.AddLength(line5)
10682: stepName = "profile3.End"
10683: validation10 = profile3.[End](12)
10684: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
10685: stepName = "profile3.Visible"
10686: profile3.Visible = False
10687: stepName = "doc.SetGlobalParameter"
10688: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
10689: stepName = "doc.SetGlobalParameter"
10690: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
10691: stepName = "doc.SetGlobalParameter"
10692: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
10693: stepName = "helpers.BodyVolume"
10694: volume11 = BodyVolume(doc)
10695: stepName = "doc.Models.AddBaseTab"
10696: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
10697: stepName = "helpers.CheckFeature"
10698: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
10699: stepName = "helpers.EdgeAt"
10700: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
10701: stepName = "helpers.FlangeDiagnostic"
10702: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
10703: stepName = "helpers.BodyVolume"
10704: volume15 = BodyVolume(doc)
10705: stepName = "model.MultiEdgeFlanges.Add"
10706: array231 = TypedArray("Object", New Object() {edge12})
10707: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array231, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
10708: stepName = "helpers.CheckFeature"
10709: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
10710: stepName = "helpers.BasePlane"
10711: plane16 = BasePlane(doc, "XZ")
10712: stepName = "doc.RefPlanes.AddParallelByDistance"
10713: plane17 = doc.RefPlanes.AddParallelByDistance(plane16, 0.03, PlaneSide(plane16, 1, 2))
10714: stepName = "helpers.BasePlane"
10715: plane18 = BasePlane(doc, "XZ")
10716: stepName = "doc.RefPlanes.AddParallelByDistance"
10717: plane19 = doc.RefPlanes.AddParallelByDistance(plane18, 0.03, PlaneSide(plane18, 1, 2))
10718: stepName = "helpers.BodyVolume"
10719: volume21 = BodyVolume(doc)
10720: stepName = "model.MirrorCopies.Add"
10721: array232 = TypedArray("MultiEdgeFlange", New Object() {flange14})
10722: mirror20 = model.MirrorCopies.Add(plane19, 1, array232)
10723: stepName = "helpers.CheckFeature"
10724: CheckFeature(doc, mirror20, volume21, "change", "model.MirrorCopies.Add", False)
            Case "S15a"
10726: stepName = "helpers.BasePlane"
10727: plane1 = BasePlane(doc, "XY")
10728: stepName = "doc.ProfileSets.Add"
10729: ps2 = doc.ProfileSets.Add()
10730: stepName = "ps2.Profiles.Add"
10731: profile3 = ps2.Profiles.Add(plane1)
10732: stepName = "profile3.Lines2d.AddBy2Points"
10733: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
10734: stepName = "profile3.Lines2d.AddBy2Points"
10735: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
10736: stepName = "profile3.Lines2d.AddBy2Points"
10737: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
10738: stepName = "profile3.Lines2d.AddBy2Points"
10739: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
10740: stepName = "profile3.Relations2d.AddKeypoint"
10741: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
10742: stepName = "profile3.Relations2d.AddKeypoint"
10743: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
10744: stepName = "profile3.Relations2d.AddKeypoint"
10745: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
10746: stepName = "profile3.Relations2d.AddKeypoint"
10747: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
10748: stepName = "profile3.Relations2d.AddFix"
10749: profile3.Relations2d.AddFix(line4)
10750: stepName = "profile3.Relations2d.AddFix"
10751: profile3.Relations2d.AddFix(line6)
10752: stepName = "profile3.Dimensions.Constraint"
10753: profile3.Dimensions.Constraint = False
10754: stepName = "profile3.Dimensions.AddLength"
10755: dimension8 = profile3.Dimensions.AddLength(line4)
10756: stepName = "profile3.Dimensions.AddLength"
10757: dimension9 = profile3.Dimensions.AddLength(line5)
10758: stepName = "profile3.End"
10759: validation10 = profile3.[End](12)
10760: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
10761: stepName = "profile3.Visible"
10762: profile3.Visible = False
10763: stepName = "doc.SetGlobalParameter"
10764: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
10765: stepName = "doc.SetGlobalParameter"
10766: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
10767: stepName = "doc.SetGlobalParameter"
10768: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
10769: stepName = "helpers.BodyVolume"
10770: volume11 = BodyVolume(doc)
10771: stepName = "doc.Models.AddBaseTab"
10772: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
10773: stepName = "helpers.CheckFeature"
10774: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
10775: stepName = "helpers.EdgeAt"
10776: edge12 = EdgeAt(model, 0.1, 0.06, 0.001, 2)
10777: stepName = "helpers.EdgeAt"
10778: edge13 = EdgeAt(model, 0.0, 0.06, 0.001, 2)
10779: stepName = "helpers.BodyVolume"
10780: volume15 = BodyVolume(doc)
10781: stepName = "model.Rounds.Add"
10782: array233 = TypedArray("Edge", New Object() {edge12, edge13})
10783: array234 = TypedArray("Double", New Object() {0.003, 0.003})
10784: round14 = model.Rounds.Add(2, array233, array234)
10785: stepName = "helpers.CheckFeature"
10786: CheckFeature(doc, round14, volume15, "change", "model.Rounds.Add", False)
            Case "S15b"
10788: stepName = "helpers.BasePlane"
10789: plane1 = BasePlane(doc, "XY")
10790: stepName = "doc.ProfileSets.Add"
10791: ps2 = doc.ProfileSets.Add()
10792: stepName = "ps2.Profiles.Add"
10793: profile3 = ps2.Profiles.Add(plane1)
10794: stepName = "profile3.Lines2d.AddBy2Points"
10795: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
10796: stepName = "profile3.Lines2d.AddBy2Points"
10797: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
10798: stepName = "profile3.Lines2d.AddBy2Points"
10799: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
10800: stepName = "profile3.Lines2d.AddBy2Points"
10801: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
10802: stepName = "profile3.Relations2d.AddKeypoint"
10803: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
10804: stepName = "profile3.Relations2d.AddKeypoint"
10805: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
10806: stepName = "profile3.Relations2d.AddKeypoint"
10807: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
10808: stepName = "profile3.Relations2d.AddKeypoint"
10809: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
10810: stepName = "profile3.Relations2d.AddFix"
10811: profile3.Relations2d.AddFix(line4)
10812: stepName = "profile3.Relations2d.AddFix"
10813: profile3.Relations2d.AddFix(line6)
10814: stepName = "profile3.Dimensions.Constraint"
10815: profile3.Dimensions.Constraint = False
10816: stepName = "profile3.Dimensions.AddLength"
10817: dimension8 = profile3.Dimensions.AddLength(line4)
10818: stepName = "profile3.Dimensions.AddLength"
10819: dimension9 = profile3.Dimensions.AddLength(line5)
10820: stepName = "profile3.End"
10821: validation10 = profile3.[End](12)
10822: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
10823: stepName = "profile3.Visible"
10824: profile3.Visible = False
10825: stepName = "doc.SetGlobalParameter"
10826: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
10827: stepName = "doc.SetGlobalParameter"
10828: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
10829: stepName = "doc.SetGlobalParameter"
10830: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
10831: stepName = "helpers.BodyVolume"
10832: volume11 = BodyVolume(doc)
10833: stepName = "doc.Models.AddBaseTab"
10834: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
10835: stepName = "helpers.CheckFeature"
10836: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
10837: stepName = "helpers.EdgeAt"
10838: edge12 = EdgeAt(model, 0.1, 0.06, 0.001, 2)
10839: stepName = "helpers.EdgeAt"
10840: edge13 = EdgeAt(model, 0.0, 0.06, 0.001, 2)
10841: stepName = "helpers.BodyVolume"
10842: volume15 = BodyVolume(doc)
10843: stepName = "model.Rounds.Add"
10844: array235 = TypedArray("Edge", New Object() {edge12, edge13})
10845: array236 = TypedArray("Double", New Object() {0.003, 0.003})
10846: round14 = model.Rounds.Add(2, array235, array236)
10847: stepName = "helpers.CheckFeature"
10848: CheckFeature(doc, round14, volume15, "change", "model.Rounds.Add", False)
10849: stepName = "helpers.FaceAt"
10850: face16 = FaceAt(model, 0.05, 0.03, 0.002, 0, 0, 1)
10851: stepName = "doc.RefPlanes.AddParallelByDistance"
10852: plane17 = doc.RefPlanes.AddParallelByDistance(face16, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
10853: stepName = "doc.ProfileSets.Add"
10854: ps18 = doc.ProfileSets.Add()
10855: stepName = "ps18.Profiles.Add"
10856: profile19 = ps18.Profiles.Add(plane17)
10857: stepName = "profile19.Lines2d.AddBy2Points"
10858: line20 = profile19.Lines2d.AddBy2Points(Coordinate(profile19, -0.005, 0.05, 0.002, 0), Coordinate(profile19, -0.005, 0.05, 0.002, 1), Coordinate(profile19, 0.01, 0.05, 0.002, 0), Coordinate(profile19, 0.01, 0.05, 0.002, 1))
10859: stepName = "profile19.Lines2d.AddBy2Points"
10860: line21 = profile19.Lines2d.AddBy2Points(Coordinate(profile19, 0.01, 0.05, 0.002, 0), Coordinate(profile19, 0.01, 0.05, 0.002, 1), Coordinate(profile19, 0.01, 0.065, 0.002, 0), Coordinate(profile19, 0.01, 0.065, 0.002, 1))
10861: stepName = "profile19.Lines2d.AddBy2Points"
10862: line22 = profile19.Lines2d.AddBy2Points(Coordinate(profile19, 0.01, 0.065, 0.002, 0), Coordinate(profile19, 0.01, 0.065, 0.002, 1), Coordinate(profile19, -0.005, 0.065, 0.002, 0), Coordinate(profile19, -0.005, 0.065, 0.002, 1))
10863: stepName = "profile19.Lines2d.AddBy2Points"
10864: line23 = profile19.Lines2d.AddBy2Points(Coordinate(profile19, -0.005, 0.065, 0.002, 0), Coordinate(profile19, -0.005, 0.065, 0.002, 1), Coordinate(profile19, -0.005, 0.05, 0.002, 0), Coordinate(profile19, -0.005, 0.05, 0.002, 1))
10865: stepName = "profile19.Relations2d.AddKeypoint"
10866: profile19.Relations2d.AddKeypoint(line20, 1, line21, 0)
10867: stepName = "profile19.Relations2d.AddKeypoint"
10868: profile19.Relations2d.AddKeypoint(line21, 1, line22, 0)
10869: stepName = "profile19.Relations2d.AddKeypoint"
10870: profile19.Relations2d.AddKeypoint(line22, 1, line23, 0)
10871: stepName = "profile19.Relations2d.AddKeypoint"
10872: profile19.Relations2d.AddKeypoint(line23, 1, line20, 0)
10873: stepName = "profile19.Relations2d.AddFix"
10874: profile19.Relations2d.AddFix(line20)
10875: stepName = "profile19.Relations2d.AddFix"
10876: profile19.Relations2d.AddFix(line22)
10877: stepName = "profile19.Dimensions.Constraint"
10878: profile19.Dimensions.Constraint = False
10879: stepName = "profile19.Dimensions.AddLength"
10880: dimension24 = profile19.Dimensions.AddLength(line20)
10881: stepName = "profile19.Dimensions.AddLength"
10882: dimension25 = profile19.Dimensions.AddLength(line21)
10883: stepName = "profile19.End"
10884: validation26 = profile19.[End](12)
10885: If CInt(validation26) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation26))
10886: stepName = "profile19.Visible"
10887: profile19.Visible = False
10888: stepName = "helpers.BodyVolume"
10889: volume28 = BodyVolume(doc)
10890: stepName = "model.ExtrudedCutouts.AddThroughAll"
10891: feature27 = model.ExtrudedCutouts.AddThroughAll(profile19, 1, PlaneSide(plane17, 2, 1))
10892: stepName = "helpers.CheckFeature"
10893: CheckFeature(doc, feature27, volume28, "change", "model.ExtrudedCutouts.AddThroughAll", False)
            Case "X01a"
10895: stepName = "helpers.BasePlane"
10896: plane1 = BasePlane(doc, "XY")
10897: stepName = "doc.ProfileSets.Add"
10898: ps2 = doc.ProfileSets.Add()
10899: stepName = "ps2.Profiles.Add"
10900: profile3 = ps2.Profiles.Add(plane1)
10901: stepName = "profile3.Lines2d.AddBy2Points"
10902: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1))
10903: stepName = "profile3.Lines2d.AddBy2Points"
10904: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1), Coordinate(profile3, 0.02, 0.01, 0.0, 0), Coordinate(profile3, 0.02, 0.01, 0.0, 1))
10905: stepName = "profile3.Lines2d.AddBy2Points"
10906: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.01, 0.0, 0), Coordinate(profile3, 0.02, 0.01, 0.0, 1), Coordinate(profile3, 0.0, 0.01, 0.0, 0), Coordinate(profile3, 0.0, 0.01, 0.0, 1))
10907: stepName = "profile3.Lines2d.AddBy2Points"
10908: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.01, 0.0, 0), Coordinate(profile3, 0.0, 0.01, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
10909: stepName = "profile3.Relations2d.AddKeypoint"
10910: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
10911: stepName = "profile3.Relations2d.AddKeypoint"
10912: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
10913: stepName = "profile3.Relations2d.AddKeypoint"
10914: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
10915: stepName = "profile3.Relations2d.AddKeypoint"
10916: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
10917: stepName = "profile3.Relations2d.AddFix"
10918: profile3.Relations2d.AddFix(line4)
10919: stepName = "profile3.Relations2d.AddFix"
10920: profile3.Relations2d.AddFix(line6)
10921: stepName = "profile3.Dimensions.Constraint"
10922: profile3.Dimensions.Constraint = False
10923: stepName = "profile3.Dimensions.AddLength"
10924: dimension8 = profile3.Dimensions.AddLength(line4)
10925: stepName = "profile3.Dimensions.AddLength"
10926: dimension9 = profile3.Dimensions.AddLength(line5)
10927: stepName = "profile3.Lines2d.AddBy2Points"
10928: line10 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1), Coordinate(profile3, 0.05, 0.0, 0.0, 0), Coordinate(profile3, 0.05, 0.0, 0.0, 1))
10929: stepName = "profile3.Lines2d.AddBy2Points"
10930: line11 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.05, 0.0, 0.0, 0), Coordinate(profile3, 0.05, 0.0, 0.0, 1), Coordinate(profile3, 0.05, 0.01, 0.0, 0), Coordinate(profile3, 0.05, 0.01, 0.0, 1))
10931: stepName = "profile3.Lines2d.AddBy2Points"
10932: line12 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.05, 0.01, 0.0, 0), Coordinate(profile3, 0.05, 0.01, 0.0, 1), Coordinate(profile3, 0.03, 0.01, 0.0, 0), Coordinate(profile3, 0.03, 0.01, 0.0, 1))
10933: stepName = "profile3.Lines2d.AddBy2Points"
10934: line13 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.01, 0.0, 0), Coordinate(profile3, 0.03, 0.01, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1))
10935: stepName = "profile3.Relations2d.AddKeypoint"
10936: profile3.Relations2d.AddKeypoint(line10, 1, line11, 0)
10937: stepName = "profile3.Relations2d.AddKeypoint"
10938: profile3.Relations2d.AddKeypoint(line11, 1, line12, 0)
10939: stepName = "profile3.Relations2d.AddKeypoint"
10940: profile3.Relations2d.AddKeypoint(line12, 1, line13, 0)
10941: stepName = "profile3.Relations2d.AddKeypoint"
10942: profile3.Relations2d.AddKeypoint(line13, 1, line10, 0)
10943: stepName = "profile3.Relations2d.AddFix"
10944: profile3.Relations2d.AddFix(line10)
10945: stepName = "profile3.Relations2d.AddFix"
10946: profile3.Relations2d.AddFix(line12)
10947: stepName = "profile3.Dimensions.Constraint"
10948: profile3.Dimensions.Constraint = False
10949: stepName = "profile3.Dimensions.AddLength"
10950: dimension14 = profile3.Dimensions.AddLength(line10)
10951: stepName = "profile3.Dimensions.AddLength"
10952: dimension15 = profile3.Dimensions.AddLength(line11)
10953: stepName = "profile3.End"
10954: validation16 = profile3.[End](1)
10955: If CInt(validation16) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation16))
10956: stepName = "profile3.Visible"
10957: profile3.Visible = False
10958: stepName = "helpers.BodyVolume"
10959: volume17 = BodyVolume(doc)
10960: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
10961: array237 = TypedArray("Profile", New Object() {profile3})
10962: model = doc.Models.AddFiniteExtrudedProtrusion(1, array237, PlaneSide(plane1, 2, 2), 0.005)
10963: stepName = "helpers.CheckFeature"
10964: CheckFeature(doc, model, volume17, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
10965: stepName = "model.ExtrudedProtrusions.Item"
10966: feature18 = model.ExtrudedProtrusions.Item(1)
            Case "X01b"
10968: stepName = "helpers.BasePlane"
10969: plane1 = BasePlane(doc, "XY")
10970: stepName = "doc.ProfileSets.Add"
10971: ps2 = doc.ProfileSets.Add()
10972: stepName = "ps2.Profiles.Add"
10973: profile3 = ps2.Profiles.Add(plane1)
10974: stepName = "profile3.Lines2d.AddBy2Points"
10975: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1))
10976: stepName = "profile3.Lines2d.AddBy2Points"
10977: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1), Coordinate(profile3, 0.02, 0.01, 0.0, 0), Coordinate(profile3, 0.02, 0.01, 0.0, 1))
10978: stepName = "profile3.Lines2d.AddBy2Points"
10979: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.01, 0.0, 0), Coordinate(profile3, 0.02, 0.01, 0.0, 1), Coordinate(profile3, 0.0, 0.01, 0.0, 0), Coordinate(profile3, 0.0, 0.01, 0.0, 1))
10980: stepName = "profile3.Lines2d.AddBy2Points"
10981: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.01, 0.0, 0), Coordinate(profile3, 0.0, 0.01, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
10982: stepName = "profile3.Relations2d.AddKeypoint"
10983: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
10984: stepName = "profile3.Relations2d.AddKeypoint"
10985: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
10986: stepName = "profile3.Relations2d.AddKeypoint"
10987: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
10988: stepName = "profile3.Relations2d.AddKeypoint"
10989: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
10990: stepName = "profile3.Relations2d.AddFix"
10991: profile3.Relations2d.AddFix(line4)
10992: stepName = "profile3.Relations2d.AddFix"
10993: profile3.Relations2d.AddFix(line6)
10994: stepName = "profile3.Dimensions.Constraint"
10995: profile3.Dimensions.Constraint = False
10996: stepName = "profile3.Dimensions.AddLength"
10997: dimension8 = profile3.Dimensions.AddLength(line4)
10998: stepName = "profile3.Dimensions.AddLength"
10999: dimension9 = profile3.Dimensions.AddLength(line5)
11000: stepName = "profile3.Lines2d.AddBy2Points"
11001: line10 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1), Coordinate(profile3, 0.05, 0.0, 0.0, 0), Coordinate(profile3, 0.05, 0.0, 0.0, 1))
11002: stepName = "profile3.Lines2d.AddBy2Points"
11003: line11 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.05, 0.0, 0.0, 0), Coordinate(profile3, 0.05, 0.0, 0.0, 1), Coordinate(profile3, 0.05, 0.01, 0.0, 0), Coordinate(profile3, 0.05, 0.01, 0.0, 1))
11004: stepName = "profile3.Lines2d.AddBy2Points"
11005: line12 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.05, 0.01, 0.0, 0), Coordinate(profile3, 0.05, 0.01, 0.0, 1), Coordinate(profile3, 0.03, 0.01, 0.0, 0), Coordinate(profile3, 0.03, 0.01, 0.0, 1))
11006: stepName = "profile3.Lines2d.AddBy2Points"
11007: line13 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.01, 0.0, 0), Coordinate(profile3, 0.03, 0.01, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1))
11008: stepName = "profile3.Relations2d.AddKeypoint"
11009: profile3.Relations2d.AddKeypoint(line10, 1, line11, 0)
11010: stepName = "profile3.Relations2d.AddKeypoint"
11011: profile3.Relations2d.AddKeypoint(line11, 1, line12, 0)
11012: stepName = "profile3.Relations2d.AddKeypoint"
11013: profile3.Relations2d.AddKeypoint(line12, 1, line13, 0)
11014: stepName = "profile3.Relations2d.AddKeypoint"
11015: profile3.Relations2d.AddKeypoint(line13, 1, line10, 0)
11016: stepName = "profile3.Relations2d.AddFix"
11017: profile3.Relations2d.AddFix(line10)
11018: stepName = "profile3.Relations2d.AddFix"
11019: profile3.Relations2d.AddFix(line12)
11020: stepName = "profile3.Dimensions.Constraint"
11021: profile3.Dimensions.Constraint = False
11022: stepName = "profile3.Dimensions.AddLength"
11023: dimension14 = profile3.Dimensions.AddLength(line10)
11024: stepName = "profile3.Dimensions.AddLength"
11025: dimension15 = profile3.Dimensions.AddLength(line11)
11026: stepName = "profile3.End"
11027: validation16 = profile3.[End](1)
11028: If CInt(validation16) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation16))
11029: stepName = "profile3.Visible"
11030: profile3.Visible = False
11031: stepName = "helpers.BodyVolume"
11032: volume17 = BodyVolume(doc)
11033: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
11034: array238 = TypedArray("Profile", New Object() {profile3})
11035: model = doc.Models.AddFiniteExtrudedProtrusion(1, array238, PlaneSide(plane1, 2, 2), 0.005)
11036: stepName = "helpers.CheckFeature"
11037: CheckFeature(doc, model, volume17, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
11038: stepName = "model.ExtrudedProtrusions.Item"
11039: feature18 = model.ExtrudedProtrusions.Item(1)
            Case "X01c"
11041: stepName = "helpers.BasePlane"
11042: plane1 = BasePlane(doc, "XY")
11043: stepName = "doc.ProfileSets.Add"
11044: ps2 = doc.ProfileSets.Add()
11045: stepName = "ps2.Profiles.Add"
11046: profile3 = ps2.Profiles.Add(plane1)
11047: stepName = "profile3.Lines2d.AddBy2Points"
11048: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1), Coordinate(profile3, 0.05, 0.0, 0.0, 0), Coordinate(profile3, 0.05, 0.0, 0.0, 1))
11049: stepName = "profile3.Lines2d.AddBy2Points"
11050: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.05, 0.0, 0.0, 0), Coordinate(profile3, 0.05, 0.0, 0.0, 1), Coordinate(profile3, 0.05, 0.01, 0.0, 0), Coordinate(profile3, 0.05, 0.01, 0.0, 1))
11051: stepName = "profile3.Lines2d.AddBy2Points"
11052: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.05, 0.01, 0.0, 0), Coordinate(profile3, 0.05, 0.01, 0.0, 1), Coordinate(profile3, 0.03, 0.01, 0.0, 0), Coordinate(profile3, 0.03, 0.01, 0.0, 1))
11053: stepName = "profile3.Lines2d.AddBy2Points"
11054: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.01, 0.0, 0), Coordinate(profile3, 0.03, 0.01, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1))
11055: stepName = "profile3.Relations2d.AddKeypoint"
11056: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
11057: stepName = "profile3.Relations2d.AddKeypoint"
11058: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
11059: stepName = "profile3.Relations2d.AddKeypoint"
11060: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
11061: stepName = "profile3.Relations2d.AddKeypoint"
11062: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
11063: stepName = "profile3.Relations2d.AddFix"
11064: profile3.Relations2d.AddFix(line4)
11065: stepName = "profile3.Relations2d.AddFix"
11066: profile3.Relations2d.AddFix(line6)
11067: stepName = "profile3.End"
11068: validation8 = profile3.[End](1)
11069: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
11070: stepName = "profile3.Visible"
11071: profile3.Visible = False
11072: stepName = "helpers.BodyVolume"
11073: volume9 = BodyVolume(doc)
11074: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
11075: array239 = TypedArray("Profile", New Object() {profile3})
11076: model = doc.Models.AddFiniteExtrudedProtrusion(1, array239, PlaneSide(plane1, 2, 2), 0.005)
11077: stepName = "helpers.CheckFeature"
11078: CheckFeature(doc, model, volume9, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
11079: stepName = "model.ExtrudedProtrusions.Item"
11080: feature10 = model.ExtrudedProtrusions.Item(1)
            Case "X02a"
11082: stepName = "helpers.BasePlane"
11083: plane1 = BasePlane(doc, "XY")
11084: stepName = "doc.ProfileSets.Add"
11085: ps2 = doc.ProfileSets.Add()
11086: stepName = "ps2.Profiles.Add"
11087: profile3 = ps2.Profiles.Add(plane1)
11088: stepName = "profile3.Lines2d.AddBy2Points"
11089: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.02, -0.015, 0.0, 0), Coordinate(profile3, -0.02, -0.015, 0.0, 1), Coordinate(profile3, 0.02, -0.015, 0.0, 0), Coordinate(profile3, 0.02, -0.015, 0.0, 1))
11090: stepName = "profile3.Lines2d.AddBy2Points"
11091: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, -0.015, 0.0, 0), Coordinate(profile3, 0.02, -0.015, 0.0, 1), Coordinate(profile3, 0.02, 0.015, 0.0, 0), Coordinate(profile3, 0.02, 0.015, 0.0, 1))
11092: stepName = "profile3.Lines2d.AddBy2Points"
11093: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.015, 0.0, 0), Coordinate(profile3, 0.02, 0.015, 0.0, 1), Coordinate(profile3, -0.02, 0.015, 0.0, 0), Coordinate(profile3, -0.02, 0.015, 0.0, 1))
11094: stepName = "profile3.Lines2d.AddBy2Points"
11095: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.02, 0.015, 0.0, 0), Coordinate(profile3, -0.02, 0.015, 0.0, 1), Coordinate(profile3, -0.02, -0.015, 0.0, 0), Coordinate(profile3, -0.02, -0.015, 0.0, 1))
11096: stepName = "profile3.Relations2d.AddKeypoint"
11097: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
11098: stepName = "profile3.Relations2d.AddKeypoint"
11099: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
11100: stepName = "profile3.Relations2d.AddKeypoint"
11101: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
11102: stepName = "profile3.Relations2d.AddKeypoint"
11103: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
11104: stepName = "profile3.Relations2d.AddFix"
11105: profile3.Relations2d.AddFix(line4)
11106: stepName = "profile3.Relations2d.AddFix"
11107: profile3.Relations2d.AddFix(line6)
11108: stepName = "profile3.Dimensions.Constraint"
11109: profile3.Dimensions.Constraint = False
11110: stepName = "profile3.Dimensions.AddLength"
11111: dimension8 = profile3.Dimensions.AddLength(line4)
11112: stepName = "profile3.Dimensions.AddLength"
11113: dimension9 = profile3.Dimensions.AddLength(line5)
11114: stepName = "profile3.Circles2d.AddByCenterRadius"
11115: circle10 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), 0.005)
11116: stepName = "profile3.Relations2d.AddFix"
11117: profile3.Relations2d.AddFix(circle10)
11118: stepName = "profile3.Dimensions.Constraint"
11119: profile3.Dimensions.Constraint = False
11120: stepName = "profile3.Dimensions.AddCircularDiameter"
11121: dimension11 = profile3.Dimensions.AddCircularDiameter(circle10)
11122: stepName = "profile3.End"
11123: validation12 = profile3.[End](8193)
11124: If CInt(validation12) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation12))
11125: stepName = "profile3.Visible"
11126: profile3.Visible = False
11127: stepName = "helpers.BodyVolume"
11128: volume13 = BodyVolume(doc)
11129: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
11130: array240 = TypedArray("Profile", New Object() {profile3})
11131: model = doc.Models.AddFiniteExtrudedProtrusion(1, array240, PlaneSide(plane1, 2, 2), 0.005)
11132: stepName = "helpers.CheckFeature"
11133: CheckFeature(doc, model, volume13, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
11134: stepName = "model.ExtrudedProtrusions.Item"
11135: feature14 = model.ExtrudedProtrusions.Item(1)
            Case "X02b"
11137: stepName = "helpers.BasePlane"
11138: plane1 = BasePlane(doc, "XY")
11139: stepName = "doc.ProfileSets.Add"
11140: ps2 = doc.ProfileSets.Add()
11141: stepName = "ps2.Profiles.Add"
11142: profile3 = ps2.Profiles.Add(plane1)
11143: stepName = "profile3.Circles2d.AddByCenterRadius"
11144: circle4 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), 0.005)
11145: stepName = "profile3.Relations2d.AddFix"
11146: profile3.Relations2d.AddFix(circle4)
11147: stepName = "profile3.End"
11148: validation5 = profile3.[End](1)
11149: If CInt(validation5) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation5))
11150: stepName = "profile3.Visible"
11151: profile3.Visible = False
11152: stepName = "helpers.BodyVolume"
11153: volume6 = BodyVolume(doc)
11154: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
11155: array241 = TypedArray("Profile", New Object() {profile3})
11156: model = doc.Models.AddFiniteExtrudedProtrusion(1, array241, PlaneSide(plane1, 2, 2), 0.005)
11157: stepName = "helpers.CheckFeature"
11158: CheckFeature(doc, model, volume6, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
11159: stepName = "model.ExtrudedProtrusions.Item"
11160: feature7 = model.ExtrudedProtrusions.Item(1)
            Case "X02c"
11162: stepName = "helpers.BasePlane"
11163: plane1 = BasePlane(doc, "XY")
11164: stepName = "doc.ProfileSets.Add"
11165: ps2 = doc.ProfileSets.Add()
11166: stepName = "ps2.Profiles.Add"
11167: profile3 = ps2.Profiles.Add(plane1)
11168: stepName = "profile3.Lines2d.AddBy2Points"
11169: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.02, -0.015, 0.0, 0), Coordinate(profile3, -0.02, -0.015, 0.0, 1), Coordinate(profile3, 0.02, -0.015, 0.0, 0), Coordinate(profile3, 0.02, -0.015, 0.0, 1))
11170: stepName = "profile3.Lines2d.AddBy2Points"
11171: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, -0.015, 0.0, 0), Coordinate(profile3, 0.02, -0.015, 0.0, 1), Coordinate(profile3, 0.02, 0.015, 0.0, 0), Coordinate(profile3, 0.02, 0.015, 0.0, 1))
11172: stepName = "profile3.Lines2d.AddBy2Points"
11173: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.015, 0.0, 0), Coordinate(profile3, 0.02, 0.015, 0.0, 1), Coordinate(profile3, -0.02, 0.015, 0.0, 0), Coordinate(profile3, -0.02, 0.015, 0.0, 1))
11174: stepName = "profile3.Lines2d.AddBy2Points"
11175: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.02, 0.015, 0.0, 0), Coordinate(profile3, -0.02, 0.015, 0.0, 1), Coordinate(profile3, -0.02, -0.015, 0.0, 0), Coordinate(profile3, -0.02, -0.015, 0.0, 1))
11176: stepName = "profile3.Relations2d.AddKeypoint"
11177: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
11178: stepName = "profile3.Relations2d.AddKeypoint"
11179: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
11180: stepName = "profile3.Relations2d.AddKeypoint"
11181: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
11182: stepName = "profile3.Relations2d.AddKeypoint"
11183: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
11184: stepName = "profile3.Relations2d.AddFix"
11185: profile3.Relations2d.AddFix(line4)
11186: stepName = "profile3.Relations2d.AddFix"
11187: profile3.Relations2d.AddFix(line6)
11188: stepName = "profile3.End"
11189: validation8 = profile3.[End](1)
11190: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
11191: stepName = "profile3.Visible"
11192: profile3.Visible = False
11193: stepName = "helpers.BodyVolume"
11194: volume9 = BodyVolume(doc)
11195: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
11196: array242 = TypedArray("Profile", New Object() {profile3})
11197: model = doc.Models.AddFiniteExtrudedProtrusion(1, array242, PlaneSide(plane1, 2, 2), 0.005)
11198: stepName = "helpers.CheckFeature"
11199: CheckFeature(doc, model, volume9, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
11200: stepName = "model.ExtrudedProtrusions.Item"
11201: feature10 = model.ExtrudedProtrusions.Item(1)
            Case "X03a"
11203: stepName = "helpers.BasePlane"
11204: plane1 = BasePlane(doc, "XY")
11205: stepName = "doc.ProfileSets.Add"
11206: ps2 = doc.ProfileSets.Add()
11207: stepName = "ps2.Profiles.Add"
11208: profile3 = ps2.Profiles.Add(plane1)
11209: stepName = "profile3.Lines2d.AddBy2Points"
11210: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.01, 0.0, 0), Coordinate(profile3, 0.02, 0.01, 0.0, 1), Coordinate(profile3, 0.03, 0.01, 0.0, 0), Coordinate(profile3, 0.03, 0.01, 0.0, 1))
11211: stepName = "profile3.Lines2d.AddBy2Points"
11212: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.01, 0.0, 0), Coordinate(profile3, 0.03, 0.01, 0.0, 1), Coordinate(profile3, 0.03, 0.02, 0.0, 0), Coordinate(profile3, 0.03, 0.02, 0.0, 1))
11213: stepName = "profile3.Lines2d.AddBy2Points"
11214: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.02, 0.0, 0), Coordinate(profile3, 0.03, 0.02, 0.0, 1), Coordinate(profile3, 0.02, 0.02, 0.0, 0), Coordinate(profile3, 0.02, 0.02, 0.0, 1))
11215: stepName = "profile3.Lines2d.AddBy2Points"
11216: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.02, 0.0, 0), Coordinate(profile3, 0.02, 0.02, 0.0, 1), Coordinate(profile3, 0.02, 0.01, 0.0, 0), Coordinate(profile3, 0.02, 0.01, 0.0, 1))
11217: stepName = "profile3.Relations2d.AddKeypoint"
11218: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
11219: stepName = "profile3.Relations2d.AddKeypoint"
11220: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
11221: stepName = "profile3.Relations2d.AddKeypoint"
11222: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
11223: stepName = "profile3.Relations2d.AddKeypoint"
11224: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
11225: stepName = "profile3.Relations2d.AddFix"
11226: profile3.Relations2d.AddFix(line4)
11227: stepName = "profile3.Relations2d.AddFix"
11228: profile3.Relations2d.AddFix(line6)
11229: stepName = "profile3.End"
11230: validation8 = profile3.[End](1)
11231: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
11232: stepName = "profile3.Visible"
11233: profile3.Visible = False
11234: stepName = "helpers.BodyVolume"
11235: volume9 = BodyVolume(doc)
11236: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
11237: array243 = TypedArray("Profile", New Object() {profile3})
11238: model = doc.Models.AddFiniteExtrudedProtrusion(1, array243, PlaneSide(plane1, 2, 2), 0.005)
11239: stepName = "helpers.CheckFeature"
11240: CheckFeature(doc, model, volume9, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
11241: stepName = "model.ExtrudedProtrusions.Item"
11242: feature10 = model.ExtrudedProtrusions.Item(1)
            Case "X03b"
11244: stepName = "helpers.BasePlane"
11245: plane1 = BasePlane(doc, "XY")
11246: stepName = "doc.ProfileSets.Add"
11247: ps2 = doc.ProfileSets.Add()
11248: stepName = "ps2.Profiles.Add"
11249: profile3 = ps2.Profiles.Add(plane1)
11250: stepName = "profile3.Lines2d.AddBy2Points"
11251: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.02, 0.0, 0), Coordinate(profile3, 0.0, 0.02, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
11252: stepName = "profile3.Lines2d.AddBy2Points"
11253: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1))
11254: stepName = "profile3.Lines2d.AddBy2Points"
11255: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.02, 0.0, 0), Coordinate(profile3, 0.03, 0.02, 0.0, 1))
11256: stepName = "profile3.Lines2d.AddBy2Points"
11257: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.02, 0.0, 0), Coordinate(profile3, 0.03, 0.02, 0.0, 1), Coordinate(profile3, 0.0, 0.02, 0.0, 0), Coordinate(profile3, 0.0, 0.02, 0.0, 1))
11258: stepName = "profile3.Relations2d.AddKeypoint"
11259: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
11260: stepName = "profile3.Relations2d.AddKeypoint"
11261: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
11262: stepName = "profile3.Relations2d.AddKeypoint"
11263: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
11264: stepName = "profile3.Relations2d.AddKeypoint"
11265: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
11266: stepName = "profile3.Relations2d.AddFix"
11267: profile3.Relations2d.AddFix(line4)
11268: stepName = "profile3.Relations2d.AddFix"
11269: profile3.Relations2d.AddFix(line6)
11270: stepName = "profile3.End"
11271: validation8 = profile3.[End](1)
11272: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
11273: stepName = "profile3.Visible"
11274: profile3.Visible = False
11275: stepName = "helpers.BodyVolume"
11276: volume9 = BodyVolume(doc)
11277: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
11278: array244 = TypedArray("Profile", New Object() {profile3})
11279: model = doc.Models.AddFiniteExtrudedProtrusion(1, array244, PlaneSide(plane1, 2, 2), 0.005)
11280: stepName = "helpers.CheckFeature"
11281: CheckFeature(doc, model, volume9, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
11282: stepName = "model.ExtrudedProtrusions.Item"
11283: feature10 = model.ExtrudedProtrusions.Item(1)
            Case "X03c"
11285: stepName = "helpers.BasePlane"
11286: plane1 = BasePlane(doc, "XY")
11287: stepName = "doc.ProfileSets.Add"
11288: ps2 = doc.ProfileSets.Add()
11289: stepName = "ps2.Profiles.Add"
11290: profile3 = ps2.Profiles.Add(plane1)
11291: stepName = "profile3.Lines2d.AddBy2Points"
11292: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.02, 0.0, 0), Coordinate(profile3, 0.02, 0.02, 0.0, 1), Coordinate(profile3, 0.0, 0.02, 0.0, 0), Coordinate(profile3, 0.0, 0.02, 0.0, 1))
11293: stepName = "profile3.Lines2d.AddBy2Points"
11294: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.02, 0.0, 0), Coordinate(profile3, 0.0, 0.02, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
11295: stepName = "profile3.Lines2d.AddBy2Points"
11296: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1))
11297: stepName = "profile3.Lines2d.AddBy2Points"
11298: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.01, 0.0, 0), Coordinate(profile3, 0.03, 0.01, 0.0, 1))
11299: stepName = "profile3.Lines2d.AddBy2Points"
11300: line8 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.01, 0.0, 0), Coordinate(profile3, 0.03, 0.01, 0.0, 1), Coordinate(profile3, 0.05, 0.01, 0.0, 0), Coordinate(profile3, 0.05, 0.01, 0.0, 1))
11301: stepName = "profile3.Lines2d.AddBy2Points"
11302: line9 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.05, 0.01, 0.0, 0), Coordinate(profile3, 0.05, 0.01, 0.0, 1), Coordinate(profile3, 0.05, 0.03, 0.0, 0), Coordinate(profile3, 0.05, 0.03, 0.0, 1))
11303: stepName = "profile3.Lines2d.AddBy2Points"
11304: line10 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.05, 0.03, 0.0, 0), Coordinate(profile3, 0.05, 0.03, 0.0, 1), Coordinate(profile3, 0.02, 0.03, 0.0, 0), Coordinate(profile3, 0.02, 0.03, 0.0, 1))
11305: stepName = "profile3.Lines2d.AddBy2Points"
11306: line11 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.03, 0.0, 0), Coordinate(profile3, 0.02, 0.03, 0.0, 1), Coordinate(profile3, 0.02, 0.02, 0.0, 0), Coordinate(profile3, 0.02, 0.02, 0.0, 1))
11307: stepName = "profile3.Relations2d.AddKeypoint"
11308: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
11309: stepName = "profile3.Relations2d.AddKeypoint"
11310: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
11311: stepName = "profile3.Relations2d.AddKeypoint"
11312: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
11313: stepName = "profile3.Relations2d.AddKeypoint"
11314: profile3.Relations2d.AddKeypoint(line7, 1, line8, 0)
11315: stepName = "profile3.Relations2d.AddKeypoint"
11316: profile3.Relations2d.AddKeypoint(line8, 1, line9, 0)
11317: stepName = "profile3.Relations2d.AddKeypoint"
11318: profile3.Relations2d.AddKeypoint(line9, 1, line10, 0)
11319: stepName = "profile3.Relations2d.AddKeypoint"
11320: profile3.Relations2d.AddKeypoint(line10, 1, line11, 0)
11321: stepName = "profile3.Relations2d.AddKeypoint"
11322: profile3.Relations2d.AddKeypoint(line11, 1, line4, 0)
11323: stepName = "profile3.Relations2d.AddFix"
11324: profile3.Relations2d.AddFix(line4)
11325: stepName = "profile3.Relations2d.AddFix"
11326: profile3.Relations2d.AddFix(line6)
11327: stepName = "profile3.Relations2d.AddFix"
11328: profile3.Relations2d.AddFix(line8)
11329: stepName = "profile3.Relations2d.AddFix"
11330: profile3.Relations2d.AddFix(line10)
11331: stepName = "profile3.End"
11332: validation12 = profile3.[End](1)
11333: If CInt(validation12) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation12))
11334: stepName = "profile3.Visible"
11335: profile3.Visible = False
11336: stepName = "helpers.BodyVolume"
11337: volume13 = BodyVolume(doc)
11338: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
11339: array245 = TypedArray("Profile", New Object() {profile3})
11340: model = doc.Models.AddFiniteExtrudedProtrusion(1, array245, PlaneSide(plane1, 2, 2), 0.005)
11341: stepName = "helpers.CheckFeature"
11342: CheckFeature(doc, model, volume13, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
11343: stepName = "model.ExtrudedProtrusions.Item"
11344: feature14 = model.ExtrudedProtrusions.Item(1)
            Case "X04a"
11346: stepName = "helpers.BasePlane"
11347: plane1 = BasePlane(doc, "XY")
11348: stepName = "doc.ProfileSets.Add"
11349: ps2 = doc.ProfileSets.Add()
11350: stepName = "ps2.Profiles.Add"
11351: profile3 = ps2.Profiles.Add(plane1)
11352: stepName = "profile3.Lines2d.AddBy2Points"
11353: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
11354: stepName = "profile3.Lines2d.AddBy2Points"
11355: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
11356: stepName = "profile3.Lines2d.AddBy2Points"
11357: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
11358: stepName = "profile3.Lines2d.AddBy2Points"
11359: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
11360: stepName = "profile3.Relations2d.AddKeypoint"
11361: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
11362: stepName = "profile3.Relations2d.AddKeypoint"
11363: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
11364: stepName = "profile3.Relations2d.AddKeypoint"
11365: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
11366: stepName = "profile3.Relations2d.AddKeypoint"
11367: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
11368: stepName = "profile3.Relations2d.AddFix"
11369: profile3.Relations2d.AddFix(line4)
11370: stepName = "profile3.Relations2d.AddFix"
11371: profile3.Relations2d.AddFix(line6)
11372: stepName = "profile3.Dimensions.Constraint"
11373: profile3.Dimensions.Constraint = False
11374: stepName = "profile3.Dimensions.AddLength"
11375: dimension8 = profile3.Dimensions.AddLength(line4)
11376: stepName = "profile3.Dimensions.AddLength"
11377: dimension9 = profile3.Dimensions.AddLength(line5)
11378: stepName = "profile3.End"
11379: validation10 = profile3.[End](12)
11380: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
11381: stepName = "profile3.Visible"
11382: profile3.Visible = False
11383: stepName = "helpers.BodyVolume"
11384: volume11 = BodyVolume(doc)
11385: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
11386: array246 = TypedArray("Profile", New Object() {profile3})
11387: model = doc.Models.AddFiniteExtrudedProtrusion(1, array246, PlaneSide(plane1, 2, 2), 0.01)
11388: stepName = "helpers.CheckFeature"
11389: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
11390: stepName = "model.ExtrudedProtrusions.Item"
11391: feature12 = model.ExtrudedProtrusions.Item(1)
11392: stepName = "helpers.FaceAt"
11393: face13 = FaceAt(model, 0.0, 0.0, 0.01, 0, 0, 1)
11394: stepName = "doc.RefPlanes.AddParallelByDistance"
11395: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
11396: stepName = "doc.ProfileSets.Add"
11397: ps15 = doc.ProfileSets.Add()
11398: stepName = "ps15.Profiles.Add"
11399: profile16 = ps15.Profiles.Add(plane14)
11400: stepName = "profile16.Lines2d.AddBy2Points"
11401: line17 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, -0.005, 0.015, 0.01, 0), Coordinate(profile16, -0.005, 0.015, 0.01, 1), Coordinate(profile16, -0.005, 0.005, 0.01, 0), Coordinate(profile16, -0.005, 0.005, 0.01, 1))
11402: stepName = "profile16.Dimensions.Constraint"
11403: profile16.Dimensions.Constraint = False
11404: stepName = "profile16.Dimensions.AddLength"
11405: dimension18 = profile16.Dimensions.AddLength(line17)
11406: stepName = "profile16.Lines2d.AddBy2Points"
11407: line19 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, -0.005, 0.005, 0.01, 0), Coordinate(profile16, -0.005, 0.005, 0.01, 1), Coordinate(profile16, 0.005, 0.005, 0.01, 0), Coordinate(profile16, 0.005, 0.005, 0.01, 1))
11408: stepName = "profile16.Dimensions.Constraint"
11409: profile16.Dimensions.Constraint = False
11410: stepName = "profile16.Dimensions.AddLength"
11411: dimension20 = profile16.Dimensions.AddLength(line19)
11412: stepName = "profile16.Lines2d.AddBy2Points"
11413: line21 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, 0.005, 0.005, 0.01, 0), Coordinate(profile16, 0.005, 0.005, 0.01, 1), Coordinate(profile16, 0.005, 0.015, 0.01, 0), Coordinate(profile16, 0.005, 0.015, 0.01, 1))
11414: stepName = "profile16.Dimensions.Constraint"
11415: profile16.Dimensions.Constraint = False
11416: stepName = "profile16.Dimensions.AddLength"
11417: dimension22 = profile16.Dimensions.AddLength(line21)
11418: stepName = "profile16.Relations2d.AddKeypoint"
11419: profile16.Relations2d.AddKeypoint(line17, 1, line19, 0)
11420: stepName = "profile16.Relations2d.AddKeypoint"
11421: profile16.Relations2d.AddKeypoint(line19, 1, line21, 0)
11422: stepName = "profile16.Relations2d.AddFix"
11423: profile16.Relations2d.AddFix(line17)
11424: stepName = "helpers.EdgeAt"
11425: edge23 = EdgeAt(model, 0.0, 0.015, 0.01, 0)
11426: stepName = "profile16.ProjectEdge"
11427: profile16.ProjectEdge(edge23)
11428: stepName = "profile16.End"
11429: validation24 = profile16.[End](1)
11430: stepName = "profile16.Visible"
11431: profile16.Visible = False
11432: stepName = "helpers.BodyVolume"
11433: volume26 = BodyVolume(doc)
11434: stepName = "model.ExtrudedProtrusions.AddFinite"
11435: feature25 = model.ExtrudedProtrusions.AddFinite(profile16, 1, PlaneSide(plane14, 2, 2), 0.005)
11436: stepName = "helpers.CheckFeature"
11437: CheckFeature(doc, feature25, volume26, "add", "model.ExtrudedProtrusions.AddFinite", False)
            Case "X04b"
11439: stepName = "helpers.BasePlane"
11440: plane1 = BasePlane(doc, "XY")
11441: stepName = "doc.ProfileSets.Add"
11442: ps2 = doc.ProfileSets.Add()
11443: stepName = "ps2.Profiles.Add"
11444: profile3 = ps2.Profiles.Add(plane1)
11445: stepName = "profile3.Lines2d.AddBy2Points"
11446: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
11447: stepName = "profile3.Lines2d.AddBy2Points"
11448: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
11449: stepName = "profile3.Lines2d.AddBy2Points"
11450: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
11451: stepName = "profile3.Lines2d.AddBy2Points"
11452: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
11453: stepName = "profile3.Relations2d.AddKeypoint"
11454: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
11455: stepName = "profile3.Relations2d.AddKeypoint"
11456: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
11457: stepName = "profile3.Relations2d.AddKeypoint"
11458: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
11459: stepName = "profile3.Relations2d.AddKeypoint"
11460: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
11461: stepName = "profile3.Relations2d.AddFix"
11462: profile3.Relations2d.AddFix(line4)
11463: stepName = "profile3.Relations2d.AddFix"
11464: profile3.Relations2d.AddFix(line6)
11465: stepName = "profile3.Dimensions.Constraint"
11466: profile3.Dimensions.Constraint = False
11467: stepName = "profile3.Dimensions.AddLength"
11468: dimension8 = profile3.Dimensions.AddLength(line4)
11469: stepName = "profile3.Dimensions.AddLength"
11470: dimension9 = profile3.Dimensions.AddLength(line5)
11471: stepName = "profile3.End"
11472: validation10 = profile3.[End](12)
11473: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
11474: stepName = "profile3.Visible"
11475: profile3.Visible = False
11476: stepName = "helpers.BodyVolume"
11477: volume11 = BodyVolume(doc)
11478: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
11479: array247 = TypedArray("Profile", New Object() {profile3})
11480: model = doc.Models.AddFiniteExtrudedProtrusion(1, array247, PlaneSide(plane1, 2, 2), 0.01)
11481: stepName = "helpers.CheckFeature"
11482: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
11483: stepName = "model.ExtrudedProtrusions.Item"
11484: feature12 = model.ExtrudedProtrusions.Item(1)
11485: stepName = "helpers.FaceAt"
11486: face13 = FaceAt(model, 0.0, 0.0, 0.01, 0, 0, 1)
11487: stepName = "doc.RefPlanes.AddParallelByDistance"
11488: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
11489: stepName = "doc.ProfileSets.Add"
11490: ps15 = doc.ProfileSets.Add()
11491: stepName = "ps15.Profiles.Add"
11492: profile16 = ps15.Profiles.Add(plane14)
11493: stepName = "profile16.Lines2d.AddBy2Points"
11494: line17 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, -0.005, 0.015, 0.01, 0), Coordinate(profile16, -0.005, 0.015, 0.01, 1), Coordinate(profile16, -0.005, 0.005, 0.01, 0), Coordinate(profile16, -0.005, 0.005, 0.01, 1))
11495: stepName = "profile16.Dimensions.Constraint"
11496: profile16.Dimensions.Constraint = False
11497: stepName = "profile16.Dimensions.AddLength"
11498: dimension18 = profile16.Dimensions.AddLength(line17)
11499: stepName = "profile16.Lines2d.AddBy2Points"
11500: line19 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, -0.005, 0.005, 0.01, 0), Coordinate(profile16, -0.005, 0.005, 0.01, 1), Coordinate(profile16, 0.005, 0.005, 0.01, 0), Coordinate(profile16, 0.005, 0.005, 0.01, 1))
11501: stepName = "profile16.Dimensions.Constraint"
11502: profile16.Dimensions.Constraint = False
11503: stepName = "profile16.Dimensions.AddLength"
11504: dimension20 = profile16.Dimensions.AddLength(line19)
11505: stepName = "profile16.Lines2d.AddBy2Points"
11506: line21 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, 0.005, 0.005, 0.01, 0), Coordinate(profile16, 0.005, 0.005, 0.01, 1), Coordinate(profile16, 0.005, 0.015, 0.01, 0), Coordinate(profile16, 0.005, 0.015, 0.01, 1))
11507: stepName = "profile16.Dimensions.Constraint"
11508: profile16.Dimensions.Constraint = False
11509: stepName = "profile16.Dimensions.AddLength"
11510: dimension22 = profile16.Dimensions.AddLength(line21)
11511: stepName = "profile16.Relations2d.AddKeypoint"
11512: profile16.Relations2d.AddKeypoint(line17, 1, line19, 0)
11513: stepName = "profile16.Relations2d.AddKeypoint"
11514: profile16.Relations2d.AddKeypoint(line19, 1, line21, 0)
11515: stepName = "profile16.Relations2d.AddFix"
11516: profile16.Relations2d.AddFix(line17)
11517: stepName = "helpers.EdgeAt"
11518: edge23 = EdgeAt(model, 0.0, 0.015, 0.01, 0)
11519: stepName = "profile16.ProjectEdge"
11520: profile16.ProjectEdge(edge23)
11521: stepName = "profile16.End"
11522: validation24 = profile16.[End](1)
11523: stepName = "profile16.Visible"
11524: profile16.Visible = False
11525: stepName = "helpers.BodyVolume"
11526: volume26 = BodyVolume(doc)
11527: stepName = "model.ExtrudedCutouts.AddFinite"
11528: feature25 = model.ExtrudedCutouts.AddFinite(profile16, 1, PlaneSide(plane14, 2, 1), 0.003)
11529: stepName = "helpers.CheckFeature"
11530: CheckFeature(doc, feature25, volume26, "change", "model.ExtrudedCutouts.AddFinite", False)
            Case "X05a"
11532: stepName = "helpers.BasePlane"
11533: plane1 = BasePlane(doc, "XY")
11534: stepName = "doc.ProfileSets.Add"
11535: ps2 = doc.ProfileSets.Add()
11536: stepName = "ps2.Profiles.Add"
11537: profile3 = ps2.Profiles.Add(plane1)
11538: stepName = "profile3.Lines2d.AddBy2Points"
11539: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1))
11540: stepName = "profile3.Lines2d.AddBy2Points"
11541: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1), Coordinate(profile3, 0.02, 0.02, 0.0, 0), Coordinate(profile3, 0.02, 0.02, 0.0, 1))
11542: stepName = "profile3.Lines2d.AddBy2Points"
11543: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.02, 0.0, 0), Coordinate(profile3, 0.02, 0.02, 0.0, 1), Coordinate(profile3, 0.0, 0.02, 0.0, 0), Coordinate(profile3, 0.0, 0.02, 0.0, 1))
11544: stepName = "profile3.Lines2d.AddBy2Points"
11545: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.02, 0.0, 0), Coordinate(profile3, 0.0, 0.02, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
11546: stepName = "profile3.Relations2d.AddKeypoint"
11547: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
11548: stepName = "profile3.Relations2d.AddKeypoint"
11549: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
11550: stepName = "profile3.Relations2d.AddKeypoint"
11551: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
11552: stepName = "profile3.Relations2d.AddKeypoint"
11553: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
11554: stepName = "profile3.Relations2d.AddFix"
11555: profile3.Relations2d.AddFix(line4)
11556: stepName = "profile3.Relations2d.AddFix"
11557: profile3.Relations2d.AddFix(line6)
11558: stepName = "profile3.End"
11559: validation8 = profile3.[End](1)
11560: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
11561: stepName = "profile3.Visible"
11562: profile3.Visible = False
11563: stepName = "helpers.BodyVolume"
11564: volume9 = BodyVolume(doc)
11565: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
11566: array248 = TypedArray("Profile", New Object() {profile3})
11567: model = doc.Models.AddFiniteExtrudedProtrusion(1, array248, PlaneSide(plane1, 2, 2), 0.005)
11568: stepName = "helpers.CheckFeature"
11569: CheckFeature(doc, model, volume9, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
11570: stepName = "model.ExtrudedProtrusions.Item"
11571: feature10 = model.ExtrudedProtrusions.Item(1)
11572: stepName = "helpers.BasePlane"
11573: plane11 = BasePlane(doc, "XY")
11574: stepName = "doc.ProfileSets.Add"
11575: ps12 = doc.ProfileSets.Add()
11576: stepName = "ps12.Profiles.Add"
11577: profile13 = ps12.Profiles.Add(plane11)
11578: stepName = "profile13.Lines2d.AddBy2Points"
11579: line14 = profile13.Lines2d.AddBy2Points(Coordinate(profile13, 0.03, 0.0, 0.0, 0), Coordinate(profile13, 0.03, 0.0, 0.0, 1), Coordinate(profile13, 0.05, 0.0, 0.0, 0), Coordinate(profile13, 0.05, 0.0, 0.0, 1))
11580: stepName = "profile13.Lines2d.AddBy2Points"
11581: line15 = profile13.Lines2d.AddBy2Points(Coordinate(profile13, 0.05, 0.0, 0.0, 0), Coordinate(profile13, 0.05, 0.0, 0.0, 1), Coordinate(profile13, 0.05, 0.02, 0.0, 0), Coordinate(profile13, 0.05, 0.02, 0.0, 1))
11582: stepName = "profile13.Lines2d.AddBy2Points"
11583: line16 = profile13.Lines2d.AddBy2Points(Coordinate(profile13, 0.05, 0.02, 0.0, 0), Coordinate(profile13, 0.05, 0.02, 0.0, 1), Coordinate(profile13, 0.03, 0.02, 0.0, 0), Coordinate(profile13, 0.03, 0.02, 0.0, 1))
11584: stepName = "profile13.Lines2d.AddBy2Points"
11585: line17 = profile13.Lines2d.AddBy2Points(Coordinate(profile13, 0.03, 0.02, 0.0, 0), Coordinate(profile13, 0.03, 0.02, 0.0, 1), Coordinate(profile13, 0.03, 0.0, 0.0, 0), Coordinate(profile13, 0.03, 0.0, 0.0, 1))
11586: stepName = "profile13.Relations2d.AddKeypoint"
11587: profile13.Relations2d.AddKeypoint(line14, 1, line15, 0)
11588: stepName = "profile13.Relations2d.AddKeypoint"
11589: profile13.Relations2d.AddKeypoint(line15, 1, line16, 0)
11590: stepName = "profile13.Relations2d.AddKeypoint"
11591: profile13.Relations2d.AddKeypoint(line16, 1, line17, 0)
11592: stepName = "profile13.Relations2d.AddKeypoint"
11593: profile13.Relations2d.AddKeypoint(line17, 1, line14, 0)
11594: stepName = "profile13.Relations2d.AddFix"
11595: profile13.Relations2d.AddFix(line14)
11596: stepName = "profile13.Relations2d.AddFix"
11597: profile13.Relations2d.AddFix(line16)
11598: stepName = "profile13.End"
11599: validation18 = profile13.[End](1)
11600: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
11601: stepName = "profile13.Visible"
11602: profile13.Visible = False
11603: stepName = "helpers.BodyVolume"
11604: volume20 = BodyVolume(doc)
11605: stepName = "model.ExtrudedProtrusions.AddFinite"
11606: feature19 = model.ExtrudedProtrusions.AddFinite(profile13, 1, PlaneSide(plane11, 2, 2), 0.01)
11607: stepName = "helpers.CheckFeature"
11608: CheckFeature(doc, feature19, volume20, "add", "model.ExtrudedProtrusions.AddFinite", False)
            Case "X05b"
11610: stepName = "helpers.BasePlane"
11611: plane1 = BasePlane(doc, "XY")
11612: stepName = "doc.ProfileSets.Add"
11613: ps2 = doc.ProfileSets.Add()
11614: stepName = "ps2.Profiles.Add"
11615: profile3 = ps2.Profiles.Add(plane1)
11616: stepName = "profile3.Lines2d.AddBy2Points"
11617: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1))
11618: stepName = "profile3.Lines2d.AddBy2Points"
11619: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1), Coordinate(profile3, 0.02, 0.02, 0.0, 0), Coordinate(profile3, 0.02, 0.02, 0.0, 1))
11620: stepName = "profile3.Lines2d.AddBy2Points"
11621: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.02, 0.0, 0), Coordinate(profile3, 0.02, 0.02, 0.0, 1), Coordinate(profile3, 0.0, 0.02, 0.0, 0), Coordinate(profile3, 0.0, 0.02, 0.0, 1))
11622: stepName = "profile3.Lines2d.AddBy2Points"
11623: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.02, 0.0, 0), Coordinate(profile3, 0.0, 0.02, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
11624: stepName = "profile3.Relations2d.AddKeypoint"
11625: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
11626: stepName = "profile3.Relations2d.AddKeypoint"
11627: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
11628: stepName = "profile3.Relations2d.AddKeypoint"
11629: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
11630: stepName = "profile3.Relations2d.AddKeypoint"
11631: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
11632: stepName = "profile3.Relations2d.AddFix"
11633: profile3.Relations2d.AddFix(line4)
11634: stepName = "profile3.Relations2d.AddFix"
11635: profile3.Relations2d.AddFix(line6)
11636: stepName = "profile3.End"
11637: validation8 = profile3.[End](1)
11638: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
11639: stepName = "profile3.Visible"
11640: profile3.Visible = False
11641: stepName = "helpers.BodyVolume"
11642: volume9 = BodyVolume(doc)
11643: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
11644: array249 = TypedArray("Profile", New Object() {profile3})
11645: model = doc.Models.AddFiniteExtrudedProtrusion(1, array249, PlaneSide(plane1, 2, 2), 0.005)
11646: stepName = "helpers.CheckFeature"
11647: CheckFeature(doc, model, volume9, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
11648: stepName = "model.ExtrudedProtrusions.Item"
11649: feature10 = model.ExtrudedProtrusions.Item(1)
11650: stepName = "helpers.BasePlane"
11651: plane11 = BasePlane(doc, "XY")
11652: stepName = "doc.ProfileSets.Add"
11653: ps12 = doc.ProfileSets.Add()
11654: stepName = "ps12.Profiles.Add"
11655: profile13 = ps12.Profiles.Add(plane11)
11656: stepName = "profile13.Lines2d.AddBy2Points"
11657: line14 = profile13.Lines2d.AddBy2Points(Coordinate(profile13, 0.03, 0.0, 0.0, 0), Coordinate(profile13, 0.03, 0.0, 0.0, 1), Coordinate(profile13, 0.05, 0.0, 0.0, 0), Coordinate(profile13, 0.05, 0.0, 0.0, 1))
11658: stepName = "profile13.Lines2d.AddBy2Points"
11659: line15 = profile13.Lines2d.AddBy2Points(Coordinate(profile13, 0.05, 0.0, 0.0, 0), Coordinate(profile13, 0.05, 0.0, 0.0, 1), Coordinate(profile13, 0.05, 0.02, 0.0, 0), Coordinate(profile13, 0.05, 0.02, 0.0, 1))
11660: stepName = "profile13.Lines2d.AddBy2Points"
11661: line16 = profile13.Lines2d.AddBy2Points(Coordinate(profile13, 0.05, 0.02, 0.0, 0), Coordinate(profile13, 0.05, 0.02, 0.0, 1), Coordinate(profile13, 0.03, 0.02, 0.0, 0), Coordinate(profile13, 0.03, 0.02, 0.0, 1))
11662: stepName = "profile13.Lines2d.AddBy2Points"
11663: line17 = profile13.Lines2d.AddBy2Points(Coordinate(profile13, 0.03, 0.02, 0.0, 0), Coordinate(profile13, 0.03, 0.02, 0.0, 1), Coordinate(profile13, 0.03, 0.0, 0.0, 0), Coordinate(profile13, 0.03, 0.0, 0.0, 1))
11664: stepName = "profile13.Relations2d.AddKeypoint"
11665: profile13.Relations2d.AddKeypoint(line14, 1, line15, 0)
11666: stepName = "profile13.Relations2d.AddKeypoint"
11667: profile13.Relations2d.AddKeypoint(line15, 1, line16, 0)
11668: stepName = "profile13.Relations2d.AddKeypoint"
11669: profile13.Relations2d.AddKeypoint(line16, 1, line17, 0)
11670: stepName = "profile13.Relations2d.AddKeypoint"
11671: profile13.Relations2d.AddKeypoint(line17, 1, line14, 0)
11672: stepName = "profile13.Relations2d.AddFix"
11673: profile13.Relations2d.AddFix(line14)
11674: stepName = "profile13.Relations2d.AddFix"
11675: profile13.Relations2d.AddFix(line16)
11676: stepName = "profile13.End"
11677: validation18 = profile13.[End](1)
11678: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
11679: stepName = "profile13.Visible"
11680: profile13.Visible = False
11681: stepName = "helpers.BodyVolume"
11682: volume20 = BodyVolume(doc)
11683: stepName = "model.ExtrudedProtrusions.AddFinite"
11684: feature19 = model.ExtrudedProtrusions.AddFinite(profile13, 1, PlaneSide(plane11, 2, 2), 0.015)
11685: stepName = "helpers.CheckFeature"
11686: CheckFeature(doc, feature19, volume20, "add", "model.ExtrudedProtrusions.AddFinite", False)
            Case "X06a"
11688: stepName = "helpers.BasePlane"
11689: plane1 = BasePlane(doc, "XY")
11690: stepName = "doc.ProfileSets.Add"
11691: ps2 = doc.ProfileSets.Add()
11692: stepName = "ps2.Profiles.Add"
11693: profile3 = ps2.Profiles.Add(plane1)
11694: stepName = "profile3.Lines2d.AddBy2Points"
11695: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.0, 0.0, 0), Coordinate(profile3, -0.01, 0.0, 0.0, 1), Coordinate(profile3, 0.01, 0.0, 0.0, 0), Coordinate(profile3, 0.01, 0.0, 0.0, 1))
11696: stepName = "profile3.Dimensions.Constraint"
11697: profile3.Dimensions.Constraint = False
11698: stepName = "profile3.Dimensions.AddLength"
11699: dimension5 = profile3.Dimensions.AddLength(line4)
11700: stepName = "profile3.Arcs2d.AddByCenterStartEnd"
11701: arc6 = profile3.Arcs2d.AddByCenterStartEnd(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.01, 0.0, 0.0, 0), Coordinate(profile3, 0.01, 0.0, 0.0, 1), Coordinate(profile3, -0.01, 0.0, 0.0, 0), Coordinate(profile3, -0.01, 0.0, 0.0, 1))
11702: stepName = "profile3.Dimensions.Constraint"
11703: profile3.Dimensions.Constraint = False
11704: stepName = "profile3.Dimensions.AddCircularDiameter"
11705: dimension7 = profile3.Dimensions.AddCircularDiameter(arc6)
11706: stepName = "profile3.Relations2d.AddKeypoint"
11707: profile3.Relations2d.AddKeypoint(line4, 1, arc6, 1)
11708: stepName = "profile3.Relations2d.AddFix"
11709: profile3.Relations2d.AddFix(line4)
11710: stepName = "profile3.End"
11711: validation8 = profile3.[End](12)
11712: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
11713: stepName = "profile3.Visible"
11714: profile3.Visible = False
11715: stepName = "helpers.BodyVolume"
11716: volume9 = BodyVolume(doc)
11717: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
11718: array250 = TypedArray("Profile", New Object() {profile3})
11719: model = doc.Models.AddFiniteExtrudedProtrusion(1, array250, PlaneSide(plane1, 2, 2), 0.005)
11720: stepName = "helpers.CheckFeature"
11721: CheckFeature(doc, model, volume9, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
11722: stepName = "model.ExtrudedProtrusions.Item"
11723: feature10 = model.ExtrudedProtrusions.Item(1)
            Case "X06b"
11725: stepName = "helpers.BasePlane"
11726: plane1 = BasePlane(doc, "XY")
11727: stepName = "doc.ProfileSets.Add"
11728: ps2 = doc.ProfileSets.Add()
11729: stepName = "ps2.Profiles.Add"
11730: profile3 = ps2.Profiles.Add(plane1)
11731: stepName = "profile3.Lines2d.AddBy2Points"
11732: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.0, 0.0, 0), Coordinate(profile3, -0.01, 0.0, 0.0, 1), Coordinate(profile3, 0.01, 0.0, 0.0, 0), Coordinate(profile3, 0.01, 0.0, 0.0, 1))
11733: stepName = "profile3.Dimensions.Constraint"
11734: profile3.Dimensions.Constraint = False
11735: stepName = "profile3.Dimensions.AddLength"
11736: dimension5 = profile3.Dimensions.AddLength(line4)
11737: stepName = "profile3.Arcs2d.AddByCenterStartEnd"
11738: arc6 = profile3.Arcs2d.AddByCenterStartEnd(Coordinate(profile3, -0.0, -0.0, 0.0, 0), Coordinate(profile3, -0.0, -0.0, 0.0, 1), Coordinate(profile3, 0.01, 0.0, 0.0, 0), Coordinate(profile3, 0.01, 0.0, 0.0, 1), Coordinate(profile3, -0.01, 0.0, 0.0, 0), Coordinate(profile3, -0.01, 0.0, 0.0, 1))
11739: stepName = "profile3.Dimensions.Constraint"
11740: profile3.Dimensions.Constraint = False
11741: stepName = "profile3.Dimensions.AddCircularDiameter"
11742: dimension7 = profile3.Dimensions.AddCircularDiameter(arc6)
11743: stepName = "profile3.Relations2d.AddKeypoint"
11744: profile3.Relations2d.AddKeypoint(line4, 1, arc6, 1)
11745: stepName = "profile3.Relations2d.AddFix"
11746: profile3.Relations2d.AddFix(line4)
11747: stepName = "profile3.End"
11748: validation8 = profile3.[End](12)
11749: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
11750: stepName = "profile3.Visible"
11751: profile3.Visible = False
11752: stepName = "helpers.BodyVolume"
11753: volume9 = BodyVolume(doc)
11754: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
11755: array251 = TypedArray("Profile", New Object() {profile3})
11756: model = doc.Models.AddFiniteExtrudedProtrusion(1, array251, PlaneSide(plane1, 2, 2), 0.005)
11757: stepName = "helpers.CheckFeature"
11758: CheckFeature(doc, model, volume9, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
11759: stepName = "model.ExtrudedProtrusions.Item"
11760: feature10 = model.ExtrudedProtrusions.Item(1)
            Case "X06c"
11762: stepName = "helpers.BasePlane"
11763: plane1 = BasePlane(doc, "XY")
11764: stepName = "doc.ProfileSets.Add"
11765: ps2 = doc.ProfileSets.Add()
11766: stepName = "ps2.Profiles.Add"
11767: profile3 = ps2.Profiles.Add(plane1)
11768: stepName = "profile3.Lines2d.AddBy2Points"
11769: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.005, 0.0, 0), Coordinate(profile3, -0.01, -0.005, 0.0, 1), Coordinate(profile3, 0.01, -0.005, 0.0, 0), Coordinate(profile3, 0.01, -0.005, 0.0, 1))
11770: stepName = "profile3.Dimensions.Constraint"
11771: profile3.Dimensions.Constraint = False
11772: stepName = "profile3.Dimensions.AddLength"
11773: dimension5 = profile3.Dimensions.AddLength(line4)
11774: stepName = "profile3.Arcs2d.AddByCenterStartEnd"
11775: arc6 = profile3.Arcs2d.AddByCenterStartEnd(Coordinate(profile3, 0.01, 0.0, 0.0, 0), Coordinate(profile3, 0.01, 0.0, 0.0, 1), Coordinate(profile3, 0.01, -0.005, 0.0, 0), Coordinate(profile3, 0.01, -0.005, 0.0, 1), Coordinate(profile3, 0.01, 0.005, 0.0, 0), Coordinate(profile3, 0.01, 0.005, 0.0, 1))
11776: stepName = "profile3.Dimensions.Constraint"
11777: profile3.Dimensions.Constraint = False
11778: stepName = "profile3.Dimensions.AddCircularDiameter"
11779: dimension7 = profile3.Dimensions.AddCircularDiameter(arc6)
11780: stepName = "profile3.Lines2d.AddBy2Points"
11781: line8 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.005, 0.0, 0), Coordinate(profile3, 0.01, 0.005, 0.0, 1), Coordinate(profile3, -0.01, 0.005, 0.0, 0), Coordinate(profile3, -0.01, 0.005, 0.0, 1))
11782: stepName = "profile3.Dimensions.Constraint"
11783: profile3.Dimensions.Constraint = False
11784: stepName = "profile3.Dimensions.AddLength"
11785: dimension9 = profile3.Dimensions.AddLength(line8)
11786: stepName = "profile3.Arcs2d.AddByCenterStartEnd"
11787: arc10 = profile3.Arcs2d.AddByCenterStartEnd(Coordinate(profile3, -0.01, 0.0, 0.0, 0), Coordinate(profile3, -0.01, 0.0, 0.0, 1), Coordinate(profile3, -0.01, 0.005, 0.0, 0), Coordinate(profile3, -0.01, 0.005, 0.0, 1), Coordinate(profile3, -0.01, -0.005, 0.0, 0), Coordinate(profile3, -0.01, -0.005, 0.0, 1))
11788: stepName = "profile3.Dimensions.Constraint"
11789: profile3.Dimensions.Constraint = False
11790: stepName = "profile3.Dimensions.AddCircularDiameter"
11791: dimension11 = profile3.Dimensions.AddCircularDiameter(arc10)
11792: stepName = "profile3.Relations2d.AddKeypoint"
11793: profile3.Relations2d.AddKeypoint(line4, 1, arc6, 1)
11794: stepName = "profile3.Relations2d.AddKeypoint"
11795: profile3.Relations2d.AddKeypoint(arc6, 2, line8, 0)
11796: stepName = "profile3.Relations2d.AddKeypoint"
11797: profile3.Relations2d.AddKeypoint(line8, 1, arc10, 1)
11798: stepName = "profile3.Relations2d.AddFix"
11799: profile3.Relations2d.AddFix(line4)
11800: stepName = "profile3.End"
11801: validation12 = profile3.[End](12)
11802: If CInt(validation12) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation12))
11803: stepName = "profile3.Visible"
11804: profile3.Visible = False
11805: stepName = "helpers.BodyVolume"
11806: volume13 = BodyVolume(doc)
11807: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
11808: array252 = TypedArray("Profile", New Object() {profile3})
11809: model = doc.Models.AddFiniteExtrudedProtrusion(1, array252, PlaneSide(plane1, 2, 2), 0.005)
11810: stepName = "helpers.CheckFeature"
11811: CheckFeature(doc, model, volume13, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
11812: stepName = "model.ExtrudedProtrusions.Item"
11813: feature14 = model.ExtrudedProtrusions.Item(1)
            Case "X07a"
11815: stepName = "helpers.BasePlane"
11816: plane1 = BasePlane(doc, "XY")
11817: stepName = "doc.ProfileSets.Add"
11818: ps2 = doc.ProfileSets.Add()
11819: stepName = "ps2.Profiles.Add"
11820: profile3 = ps2.Profiles.Add(plane1)
11821: stepName = "profile3.Lines2d.AddBy2Points"
11822: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
11823: stepName = "profile3.Lines2d.AddBy2Points"
11824: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
11825: stepName = "profile3.Lines2d.AddBy2Points"
11826: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
11827: stepName = "profile3.Lines2d.AddBy2Points"
11828: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
11829: stepName = "profile3.Relations2d.AddKeypoint"
11830: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
11831: stepName = "profile3.Relations2d.AddKeypoint"
11832: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
11833: stepName = "profile3.Relations2d.AddKeypoint"
11834: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
11835: stepName = "profile3.Relations2d.AddKeypoint"
11836: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
11837: stepName = "profile3.Relations2d.AddFix"
11838: profile3.Relations2d.AddFix(line4)
11839: stepName = "profile3.Relations2d.AddFix"
11840: profile3.Relations2d.AddFix(line6)
11841: stepName = "profile3.Dimensions.Constraint"
11842: profile3.Dimensions.Constraint = False
11843: stepName = "profile3.Dimensions.AddLength"
11844: dimension8 = profile3.Dimensions.AddLength(line4)
11845: stepName = "profile3.Dimensions.AddLength"
11846: dimension9 = profile3.Dimensions.AddLength(line5)
11847: stepName = "profile3.Lines2d.AddBy2Points"
11848: line10 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
11849: stepName = "profile3.ToggleConstruction"
11850: profile3.ToggleConstruction(line10)
11851: stepName = "profile3.Relations2d.AddFix"
11852: profile3.Relations2d.AddFix(line10)
11853: stepName = "profile3.Lines2d.AddBy2Points"
11854: line11 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
11855: stepName = "profile3.ToggleConstruction"
11856: profile3.ToggleConstruction(line11)
11857: stepName = "profile3.Relations2d.AddFix"
11858: profile3.Relations2d.AddFix(line11)
11859: stepName = "profile3.End"
11860: validation12 = profile3.[End](1)
11861: If CInt(validation12) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation12))
11862: stepName = "profile3.Visible"
11863: profile3.Visible = False
11864: stepName = "helpers.BodyVolume"
11865: volume13 = BodyVolume(doc)
11866: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
11867: array253 = TypedArray("Profile", New Object() {profile3})
11868: model = doc.Models.AddFiniteExtrudedProtrusion(1, array253, PlaneSide(plane1, 2, 2), 0.01)
11869: stepName = "helpers.CheckFeature"
11870: CheckFeature(doc, model, volume13, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
11871: stepName = "model.ExtrudedProtrusions.Item"
11872: feature14 = model.ExtrudedProtrusions.Item(1)
            Case "X07b"
11874: stepName = "helpers.BasePlane"
11875: plane1 = BasePlane(doc, "XY")
11876: stepName = "doc.ProfileSets.Add"
11877: ps2 = doc.ProfileSets.Add()
11878: stepName = "ps2.Profiles.Add"
11879: profile3 = ps2.Profiles.Add(plane1)
11880: stepName = "profile3.Lines2d.AddBy2Points"
11881: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
11882: stepName = "profile3.Lines2d.AddBy2Points"
11883: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
11884: stepName = "profile3.Lines2d.AddBy2Points"
11885: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
11886: stepName = "profile3.Lines2d.AddBy2Points"
11887: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
11888: stepName = "profile3.Relations2d.AddKeypoint"
11889: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
11890: stepName = "profile3.Relations2d.AddKeypoint"
11891: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
11892: stepName = "profile3.Relations2d.AddKeypoint"
11893: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
11894: stepName = "profile3.Relations2d.AddKeypoint"
11895: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
11896: stepName = "profile3.Relations2d.AddFix"
11897: profile3.Relations2d.AddFix(line4)
11898: stepName = "profile3.Relations2d.AddFix"
11899: profile3.Relations2d.AddFix(line6)
11900: stepName = "profile3.End"
11901: validation8 = profile3.[End](1)
11902: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
11903: stepName = "profile3.Visible"
11904: profile3.Visible = False
11905: stepName = "helpers.BodyVolume"
11906: volume9 = BodyVolume(doc)
11907: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
11908: array254 = TypedArray("Profile", New Object() {profile3})
11909: model = doc.Models.AddFiniteExtrudedProtrusion(1, array254, PlaneSide(plane1, 2, 2), 0.01)
11910: stepName = "helpers.CheckFeature"
11911: CheckFeature(doc, model, volume9, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
11912: stepName = "model.ExtrudedProtrusions.Item"
11913: feature10 = model.ExtrudedProtrusions.Item(1)
            Case "X08a"
11915: stepName = "helpers.BasePlane"
11916: plane1 = BasePlane(doc, "XY")
11917: stepName = "doc.ProfileSets.Add"
11918: ps2 = doc.ProfileSets.Add()
11919: stepName = "ps2.Profiles.Add"
11920: profile3 = ps2.Profiles.Add(plane1)
11921: stepName = "profile3.Lines2d.AddBy2Points"
11922: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
11923: stepName = "profile3.Dimensions.Constraint"
11924: profile3.Dimensions.Constraint = False
11925: stepName = "profile3.Dimensions.AddLength"
11926: dimension5 = profile3.Dimensions.AddLength(line4)
11927: stepName = "profile3.Lines2d.AddBy2Points"
11928: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.012, 0.0, 0), Coordinate(profile3, 0.01, 0.012, 0.0, 1))
11929: stepName = "profile3.Dimensions.Constraint"
11930: profile3.Dimensions.Constraint = False
11931: stepName = "profile3.Dimensions.AddLength"
11932: dimension7 = profile3.Dimensions.AddLength(line6)
11933: stepName = "profile3.Arcs2d.AddByCenterStartEnd"
11934: arc8 = profile3.Arcs2d.AddByCenterStartEnd(Coordinate(profile3, 0.007, 0.012, 0.0, 0), Coordinate(profile3, 0.007, 0.012, 0.0, 1), Coordinate(profile3, 0.01, 0.012, 0.0, 0), Coordinate(profile3, 0.01, 0.012, 0.0, 1), Coordinate(profile3, 0.007, 0.015, 0.0, 0), Coordinate(profile3, 0.007, 0.015, 0.0, 1))
11935: stepName = "profile3.Dimensions.Constraint"
11936: profile3.Dimensions.Constraint = False
11937: stepName = "profile3.Dimensions.AddCircularDiameter"
11938: dimension9 = profile3.Dimensions.AddCircularDiameter(arc8)
11939: stepName = "profile3.Lines2d.AddBy2Points"
11940: line10 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.007, 0.015, 0.0, 0), Coordinate(profile3, 0.007, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
11941: stepName = "profile3.Dimensions.Constraint"
11942: profile3.Dimensions.Constraint = False
11943: stepName = "profile3.Dimensions.AddLength"
11944: dimension11 = profile3.Dimensions.AddLength(line10)
11945: stepName = "profile3.Lines2d.AddBy2Points"
11946: line12 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
11947: stepName = "profile3.Dimensions.Constraint"
11948: profile3.Dimensions.Constraint = False
11949: stepName = "profile3.Dimensions.AddLength"
11950: dimension13 = profile3.Dimensions.AddLength(line12)
11951: stepName = "profile3.Relations2d.AddKeypoint"
11952: profile3.Relations2d.AddKeypoint(line4, 1, line6, 0)
11953: stepName = "profile3.Relations2d.AddKeypoint"
11954: profile3.Relations2d.AddKeypoint(line6, 1, arc8, 1)
11955: stepName = "profile3.Relations2d.AddKeypoint"
11956: profile3.Relations2d.AddKeypoint(arc8, 2, line10, 0)
11957: stepName = "profile3.Relations2d.AddKeypoint"
11958: profile3.Relations2d.AddKeypoint(line10, 1, line12, 0)
11959: stepName = "profile3.Relations2d.AddFix"
11960: profile3.Relations2d.AddFix(line4)
11961: stepName = "profile3.End"
11962: validation14 = profile3.[End](12)
11963: If CInt(validation14) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation14))
11964: stepName = "profile3.Visible"
11965: profile3.Visible = False
11966: stepName = "helpers.BodyVolume"
11967: volume15 = BodyVolume(doc)
11968: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
11969: array255 = TypedArray("Profile", New Object() {profile3})
11970: model = doc.Models.AddFiniteExtrudedProtrusion(1, array255, PlaneSide(plane1, 2, 2), 0.01)
11971: stepName = "helpers.CheckFeature"
11972: CheckFeature(doc, model, volume15, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
11973: stepName = "model.ExtrudedProtrusions.Item"
11974: feature16 = model.ExtrudedProtrusions.Item(1)
            Case "X08b"
11976: stepName = "helpers.BasePlane"
11977: plane1 = BasePlane(doc, "XY")
11978: stepName = "doc.ProfileSets.Add"
11979: ps2 = doc.ProfileSets.Add()
11980: stepName = "ps2.Profiles.Add"
11981: profile3 = ps2.Profiles.Add(plane1)
11982: stepName = "profile3.Lines2d.AddBy2Points"
11983: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
11984: stepName = "profile3.Dimensions.Constraint"
11985: profile3.Dimensions.Constraint = False
11986: stepName = "profile3.Dimensions.AddLength"
11987: dimension5 = profile3.Dimensions.AddLength(line4)
11988: stepName = "profile3.Lines2d.AddBy2Points"
11989: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.01, 0.0, 0), Coordinate(profile3, 0.01, 0.01, 0.0, 1))
11990: stepName = "profile3.Dimensions.Constraint"
11991: profile3.Dimensions.Constraint = False
11992: stepName = "profile3.Dimensions.AddLength"
11993: dimension7 = profile3.Dimensions.AddLength(line6)
11994: stepName = "profile3.Arcs2d.AddByCenterStartEnd"
11995: arc8 = profile3.Arcs2d.AddByCenterStartEnd(Coordinate(profile3, 0.005, 0.01, 0.0, 0), Coordinate(profile3, 0.005, 0.01, 0.0, 1), Coordinate(profile3, 0.01, 0.01, 0.0, 0), Coordinate(profile3, 0.01, 0.01, 0.0, 1), Coordinate(profile3, 0.005, 0.015, 0.0, 0), Coordinate(profile3, 0.005, 0.015, 0.0, 1))
11996: stepName = "profile3.Dimensions.Constraint"
11997: profile3.Dimensions.Constraint = False
11998: stepName = "profile3.Dimensions.AddCircularDiameter"
11999: dimension9 = profile3.Dimensions.AddCircularDiameter(arc8)
12000: stepName = "profile3.Lines2d.AddBy2Points"
12001: line10 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.005, 0.015, 0.0, 0), Coordinate(profile3, 0.005, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
12002: stepName = "profile3.Dimensions.Constraint"
12003: profile3.Dimensions.Constraint = False
12004: stepName = "profile3.Dimensions.AddLength"
12005: dimension11 = profile3.Dimensions.AddLength(line10)
12006: stepName = "profile3.Lines2d.AddBy2Points"
12007: line12 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
12008: stepName = "profile3.Dimensions.Constraint"
12009: profile3.Dimensions.Constraint = False
12010: stepName = "profile3.Dimensions.AddLength"
12011: dimension13 = profile3.Dimensions.AddLength(line12)
12012: stepName = "profile3.Relations2d.AddKeypoint"
12013: profile3.Relations2d.AddKeypoint(line4, 1, line6, 0)
12014: stepName = "profile3.Relations2d.AddKeypoint"
12015: profile3.Relations2d.AddKeypoint(line6, 1, arc8, 1)
12016: stepName = "profile3.Relations2d.AddKeypoint"
12017: profile3.Relations2d.AddKeypoint(arc8, 2, line10, 0)
12018: stepName = "profile3.Relations2d.AddKeypoint"
12019: profile3.Relations2d.AddKeypoint(line10, 1, line12, 0)
12020: stepName = "profile3.Relations2d.AddFix"
12021: profile3.Relations2d.AddFix(line4)
12022: stepName = "profile3.End"
12023: validation14 = profile3.[End](12)
12024: If CInt(validation14) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation14))
12025: stepName = "profile3.Visible"
12026: profile3.Visible = False
12027: stepName = "helpers.BodyVolume"
12028: volume15 = BodyVolume(doc)
12029: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
12030: array256 = TypedArray("Profile", New Object() {profile3})
12031: model = doc.Models.AddFiniteExtrudedProtrusion(1, array256, PlaneSide(plane1, 2, 2), 0.01)
12032: stepName = "helpers.CheckFeature"
12033: CheckFeature(doc, model, volume15, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
12034: stepName = "model.ExtrudedProtrusions.Item"
12035: feature16 = model.ExtrudedProtrusions.Item(1)
            Case "X09a"
12037: stepName = "helpers.BasePlane"
12038: plane1 = BasePlane(doc, "XY")
12039: stepName = "doc.ProfileSets.Add"
12040: ps2 = doc.ProfileSets.Add()
12041: stepName = "ps2.Profiles.Add"
12042: profile3 = ps2.Profiles.Add(plane1)
12043: stepName = "profile3.BSplineCurves2d.AddByPointsWithCloseOption"
12044: array257 = TypedArray("Double", New Object() {Coordinate(profile3, -0.02, 0.0, 0.0, 0), Coordinate(profile3, -0.02, 0.0, 0.0, 1), Coordinate(profile3, 0.0, -0.01, 0.0, 0), Coordinate(profile3, 0.0, -0.01, 0.0, 1), Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1), Coordinate(profile3, 0.0, 0.01, 0.0, 0), Coordinate(profile3, 0.0, 0.01, 0.0, 1)})
12045: spline4 = profile3.BSplineCurves2d.AddByPointsWithCloseOption(4, 4, array257, True)
12046: stepName = "profile3.End"
12047: validation5 = profile3.[End](12)
12048: If CInt(validation5) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation5))
12049: stepName = "profile3.Visible"
12050: profile3.Visible = False
12051: stepName = "helpers.BodyVolume"
12052: volume6 = BodyVolume(doc)
12053: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
12054: array258 = TypedArray("Profile", New Object() {profile3})
12055: model = doc.Models.AddFiniteExtrudedProtrusion(1, array258, PlaneSide(plane1, 2, 2), 0.005)
12056: stepName = "helpers.CheckFeature"
12057: CheckFeature(doc, model, volume6, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
12058: stepName = "model.ExtrudedProtrusions.Item"
12059: feature7 = model.ExtrudedProtrusions.Item(1)
            Case "X10a"
12061: stepName = "helpers.BasePlane"
12062: plane1 = BasePlane(doc, "XY")
12063: stepName = "doc.ProfileSets.Add"
12064: ps2 = doc.ProfileSets.Add()
12065: stepName = "ps2.Profiles.Add"
12066: profile3 = ps2.Profiles.Add(plane1)
12067: stepName = "profile3.Circles2d.AddByCenterRadius"
12068: circle4 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.01, 0.0, 0.0, 0), Coordinate(profile3, 0.01, 0.0, 0.0, 1), 0.001)
12069: stepName = "profile3.Relations2d.AddFix"
12070: profile3.Relations2d.AddFix(circle4)
12071: stepName = "profile3.Dimensions.Constraint"
12072: profile3.Dimensions.Constraint = False
12073: stepName = "profile3.Dimensions.AddCircularDiameter"
12074: dimension5 = profile3.Dimensions.AddCircularDiameter(circle4)
12075: stepName = "profile3.Lines2d.AddBy2Points"
12076: axisline6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.0, 0.1, 0.0, 0), Coordinate(profile3, 0.0, 0.1, 0.0, 1))
12077: stepName = "profile3.SetAxisOfRevolution"
12078: axis7 = profile3.SetAxisOfRevolution(axisline6)
12079: stepName = "profile3.End"
12080: validation8 = profile3.[End](12)
12081: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
12082: stepName = "profile3.Visible"
12083: profile3.Visible = False
12084: stepName = "helpers.BodyVolume"
12085: volume9 = BodyVolume(doc)
12086: stepName = "doc.Models.AddFiniteBaseHelix"
12087: array259 = TypedArray("Profile", New Object() {profile3})
12088: model = doc.Models.AddFiniteBaseHelix(axis7, ApiConstant("FeaturePropertyConstants", "igStart"), 1, array259, ApiConstant("FeaturePropertyConstants", "igLeft"), 0.02, 0.005, 4, ApiConstant("FeaturePropertyConstants", "igRight"))
12089: stepName = "helpers.CheckFeature"
12090: CheckFeature(doc, model, volume9, "add", "doc.Models.AddFiniteBaseHelix", True)
            Case "X10b"
12092: stepName = "helpers.BasePlane"
12093: plane1 = BasePlane(doc, "XY")
12094: stepName = "doc.ProfileSets.Add"
12095: ps2 = doc.ProfileSets.Add()
12096: stepName = "ps2.Profiles.Add"
12097: profile3 = ps2.Profiles.Add(plane1)
12098: stepName = "profile3.Circles2d.AddByCenterRadius"
12099: circle4 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.01, 0.0, 0.0, 0), Coordinate(profile3, 0.01, 0.0, 0.0, 1), 0.001)
12100: stepName = "profile3.Relations2d.AddFix"
12101: profile3.Relations2d.AddFix(circle4)
12102: stepName = "profile3.Dimensions.Constraint"
12103: profile3.Dimensions.Constraint = False
12104: stepName = "profile3.Dimensions.AddCircularDiameter"
12105: dimension5 = profile3.Dimensions.AddCircularDiameter(circle4)
12106: stepName = "profile3.Lines2d.AddBy2Points"
12107: axisline6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.0, 0.1, 0.0, 0), Coordinate(profile3, 0.0, 0.1, 0.0, 1))
12108: stepName = "profile3.SetAxisOfRevolution"
12109: axis7 = profile3.SetAxisOfRevolution(axisline6)
12110: stepName = "profile3.End"
12111: validation8 = profile3.[End](12)
12112: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
12113: stepName = "profile3.Visible"
12114: profile3.Visible = False
12115: stepName = "helpers.BodyVolume"
12116: volume9 = BodyVolume(doc)
12117: stepName = "doc.Models.AddFiniteBaseHelix"
12118: array260 = TypedArray("Profile", New Object() {profile3})
12119: model = doc.Models.AddFiniteBaseHelix(axis7, ApiConstant("FeaturePropertyConstants", "igEnd"), 1, array260, ApiConstant("FeaturePropertyConstants", "igLeft"), 0.02, 0.005, 4, ApiConstant("FeaturePropertyConstants", "igRight"))
12120: stepName = "helpers.CheckFeature"
12121: CheckFeature(doc, model, volume9, "add", "doc.Models.AddFiniteBaseHelix", True)
            Case "X10c"
12123: stepName = "helpers.BasePlane"
12124: plane1 = BasePlane(doc, "XY")
12125: stepName = "doc.ProfileSets.Add"
12126: ps2 = doc.ProfileSets.Add()
12127: stepName = "ps2.Profiles.Add"
12128: profile3 = ps2.Profiles.Add(plane1)
12129: stepName = "profile3.Circles2d.AddByCenterRadius"
12130: circle4 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.01, 0.0, 0.0, 0), Coordinate(profile3, 0.01, 0.0, 0.0, 1), 0.001)
12131: stepName = "profile3.Relations2d.AddFix"
12132: profile3.Relations2d.AddFix(circle4)
12133: stepName = "profile3.Dimensions.Constraint"
12134: profile3.Dimensions.Constraint = False
12135: stepName = "profile3.Dimensions.AddCircularDiameter"
12136: dimension5 = profile3.Dimensions.AddCircularDiameter(circle4)
12137: stepName = "profile3.Lines2d.AddBy2Points"
12138: axisline6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.0, 0.1, 0.0, 0), Coordinate(profile3, 0.0, 0.1, 0.0, 1))
12139: stepName = "profile3.SetAxisOfRevolution"
12140: axis7 = profile3.SetAxisOfRevolution(axisline6)
12141: stepName = "profile3.End"
12142: validation8 = profile3.[End](12)
12143: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
12144: stepName = "profile3.Visible"
12145: profile3.Visible = False
12146: stepName = "helpers.BodyVolume"
12147: volume9 = BodyVolume(doc)
12148: stepName = "doc.Models.AddFiniteBaseHelix"
12149: array261 = TypedArray("Profile", New Object() {profile3})
12150: model = doc.Models.AddFiniteBaseHelix(axis7, ApiConstant("FeaturePropertyConstants", "igStart"), 1, array261, ApiConstant("FeaturePropertyConstants", "igLeft"), 0.02, 0.005, 4, ApiConstant("FeaturePropertyConstants", "igLeft"))
12151: stepName = "helpers.CheckFeature"
12152: CheckFeature(doc, model, volume9, "add", "doc.Models.AddFiniteBaseHelix", True)
            Case "X10d"
12154: stepName = "helpers.BasePlane"
12155: plane1 = BasePlane(doc, "XY")
12156: stepName = "doc.ProfileSets.Add"
12157: ps2 = doc.ProfileSets.Add()
12158: stepName = "ps2.Profiles.Add"
12159: profile3 = ps2.Profiles.Add(plane1)
12160: stepName = "profile3.Circles2d.AddByCenterRadius"
12161: circle4 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.01, 0.0, 0.0, 0), Coordinate(profile3, 0.01, 0.0, 0.0, 1), 0.001)
12162: stepName = "profile3.Relations2d.AddFix"
12163: profile3.Relations2d.AddFix(circle4)
12164: stepName = "profile3.Dimensions.Constraint"
12165: profile3.Dimensions.Constraint = False
12166: stepName = "profile3.Dimensions.AddCircularDiameter"
12167: dimension5 = profile3.Dimensions.AddCircularDiameter(circle4)
12168: stepName = "profile3.Lines2d.AddBy2Points"
12169: axisline6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.0, 0.1, 0.0, 0), Coordinate(profile3, 0.0, 0.1, 0.0, 1))
12170: stepName = "profile3.SetAxisOfRevolution"
12171: axis7 = profile3.SetAxisOfRevolution(axisline6)
12172: stepName = "profile3.End"
12173: validation8 = profile3.[End](12)
12174: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
12175: stepName = "profile3.Visible"
12176: profile3.Visible = False
12177: stepName = "helpers.BodyVolume"
12178: volume9 = BodyVolume(doc)
12179: stepName = "doc.Models.AddFiniteBaseHelix"
12180: array262 = TypedArray("Profile", New Object() {profile3})
12181: model = doc.Models.AddFiniteBaseHelix(axis7, ApiConstant("FeaturePropertyConstants", "igStart"), 1, array262, ApiConstant("FeaturePropertyConstants", "igLeft"), 0.02, 0.005, 4, ApiConstant("FeaturePropertyConstants", "igRight"))
12182: stepName = "helpers.CheckFeature"
12183: CheckFeature(doc, model, volume9, "add", "doc.Models.AddFiniteBaseHelix", True)
            Case "X10e"
12185: stepName = "helpers.BasePlane"
12186: plane1 = BasePlane(doc, "XY")
12187: stepName = "doc.ProfileSets.Add"
12188: ps2 = doc.ProfileSets.Add()
12189: stepName = "ps2.Profiles.Add"
12190: profile3 = ps2.Profiles.Add(plane1)
12191: stepName = "profile3.Circles2d.AddByCenterRadius"
12192: circle4 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.01, 0.0, 0.0, 0), Coordinate(profile3, 0.01, 0.0, 0.0, 1), 0.001)
12193: stepName = "profile3.Relations2d.AddFix"
12194: profile3.Relations2d.AddFix(circle4)
12195: stepName = "profile3.Dimensions.Constraint"
12196: profile3.Dimensions.Constraint = False
12197: stepName = "profile3.Dimensions.AddCircularDiameter"
12198: dimension5 = profile3.Dimensions.AddCircularDiameter(circle4)
12199: stepName = "profile3.Lines2d.AddBy2Points"
12200: axisline6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.0, 0.1, 0.0, 0), Coordinate(profile3, 0.0, 0.1, 0.0, 1))
12201: stepName = "profile3.SetAxisOfRevolution"
12202: axis7 = profile3.SetAxisOfRevolution(axisline6)
12203: stepName = "profile3.End"
12204: validation8 = profile3.[End](12)
12205: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
12206: stepName = "profile3.Visible"
12207: profile3.Visible = False
12208: stepName = "helpers.BodyVolume"
12209: volume9 = BodyVolume(doc)
12210: stepName = "doc.Models.AddFiniteBaseHelix"
12211: array263 = TypedArray("Profile", New Object() {profile3})
12212: model = doc.Models.AddFiniteBaseHelix(axis7, ApiConstant("FeaturePropertyConstants", "igStart"), 1, array263, ApiConstant("FeaturePropertyConstants", "igLeft"), 0.02, 0.005, 4.0, ApiConstant("FeaturePropertyConstants", "igRight"))
12213: stepName = "helpers.CheckFeature"
12214: CheckFeature(doc, model, volume9, "add", "doc.Models.AddFiniteBaseHelix", True)
            Case "X10g"
12216: stepName = "helpers.BasePlane"
12217: plane1 = BasePlane(doc, "XY")
12218: stepName = "doc.ProfileSets.Add"
12219: ps2 = doc.ProfileSets.Add()
12220: stepName = "ps2.Profiles.Add"
12221: profile3 = ps2.Profiles.Add(plane1)
12222: stepName = "profile3.Circles2d.AddByCenterRadius"
12223: circle4 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.008, -0.006, 0.0, 0), Coordinate(profile3, 0.008, -0.006, 0.0, 1), 0.001)
12224: stepName = "profile3.Relations2d.AddFix"
12225: profile3.Relations2d.AddFix(circle4)
12226: stepName = "profile3.Dimensions.Constraint"
12227: profile3.Dimensions.Constraint = False
12228: stepName = "profile3.Dimensions.AddCircularDiameter"
12229: dimension5 = profile3.Dimensions.AddCircularDiameter(circle4)
12230: stepName = "profile3.Lines2d.AddBy2Points"
12231: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.04, 0.0, 0), Coordinate(profile3, 0.03, 0.04, 0.0, 1))
12232: stepName = "profile3.ToggleConstruction"
12233: profile3.ToggleConstruction(line6)
12234: stepName = "profile3.Relations2d.AddFix"
12235: profile3.Relations2d.AddFix(line6)
12236: stepName = "profile3.SetAxisOfRevolution"
12237: axis7 = profile3.SetAxisOfRevolution(line6)
12238: stepName = "profile3.End"
12239: validation8 = profile3.[End](1)
12240: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
12241: stepName = "profile3.Visible"
12242: profile3.Visible = False
12243: stepName = "helpers.BodyVolume"
12244: volume9 = BodyVolume(doc)
12245: stepName = "doc.Models.AddFiniteBaseHelix"
12246: array264 = TypedArray("Profile", New Object() {profile3})
12247: model = doc.Models.AddFiniteBaseHelix(axis7, ApiConstant("FeaturePropertyConstants", "igStart"), 1, array264, ApiConstant("FeaturePropertyConstants", "igLeft"), 0.02, 0.005, 4, ApiConstant("FeaturePropertyConstants", "igRight"))
12248: stepName = "helpers.CheckFeature"
12249: CheckFeature(doc, model, volume9, "add", "doc.Models.AddFiniteBaseHelix", True)
            Case "X11a"
12251: stepName = "helpers.BasePlane"
12252: plane1 = BasePlane(doc, "XY")
12253: stepName = "doc.ProfileSets.Add"
12254: ps2 = doc.ProfileSets.Add()
12255: stepName = "ps2.Profiles.Add"
12256: profile3 = ps2.Profiles.Add(plane1)
12257: stepName = "profile3.Lines2d.AddBy2Points"
12258: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.0, 0.0, 0), Coordinate(profile3, -0.01, 0.0, 0.0, 1), Coordinate(profile3, 0.01, 0.0, 0.0, 0), Coordinate(profile3, 0.01, 0.0, 0.0, 1))
12259: stepName = "profile3.Dimensions.Constraint"
12260: profile3.Dimensions.Constraint = False
12261: stepName = "profile3.Dimensions.AddLength"
12262: dimension5 = profile3.Dimensions.AddLength(line4)
12263: stepName = "profile3.Arcs2d.AddByCenterStartEnd"
12264: arc6 = profile3.Arcs2d.AddByCenterStartEnd(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.01, 0.0, 0.0, 0), Coordinate(profile3, 0.01, 0.0, 0.0, 1), Coordinate(profile3, -0.01, 0.0, 0.0, 0), Coordinate(profile3, -0.01, 0.0, 0.0, 1))
12265: stepName = "profile3.Dimensions.Constraint"
12266: profile3.Dimensions.Constraint = False
12267: stepName = "profile3.Dimensions.AddCircularDiameter"
12268: dimension7 = profile3.Dimensions.AddCircularDiameter(arc6)
12269: stepName = "profile3.Relations2d.AddKeypoint"
12270: profile3.Relations2d.AddKeypoint(line4, 1, arc6, 1)
12271: stepName = "profile3.Relations2d.AddFix"
12272: profile3.Relations2d.AddFix(line4)
12273: stepName = "profile3.End"
12274: validation8 = profile3.[End](12)
12275: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
12276: stepName = "profile3.Visible"
12277: profile3.Visible = False
12278: stepName = "helpers.BodyVolume"
12279: volume9 = BodyVolume(doc)
12280: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
12281: array265 = TypedArray("Profile", New Object() {profile3})
12282: model = doc.Models.AddFiniteExtrudedProtrusion(1, array265, PlaneSide(plane1, 2, 2), 0.03)
12283: stepName = "helpers.CheckFeature"
12284: CheckFeature(doc, model, volume9, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
12285: stepName = "model.ExtrudedProtrusions.Item"
12286: feature10 = model.ExtrudedProtrusions.Item(1)
12287: stepName = "helpers.BasePlane"
12288: plane11 = BasePlane(doc, "XZ")
12289: stepName = "doc.RefPlanes.AddParallelByDistance"
12290: plane12 = doc.RefPlanes.AddParallelByDistance(plane11, 0.03, PlaneSide(plane11, 1, 2))
12291: stepName = "doc.ProfileSets.Add"
12292: ps13 = doc.ProfileSets.Add()
12293: stepName = "ps13.Profiles.Add"
12294: profile14 = ps13.Profiles.Add(plane12)
12295: stepName = "profile14.Lines2d.AddBy2Points"
12296: line15 = profile14.Lines2d.AddBy2Points(Coordinate(profile14, -0.003, 0.03, 0.012, 0), Coordinate(profile14, -0.003, 0.03, 0.012, 1), Coordinate(profile14, 0.003, 0.03, 0.012, 0), Coordinate(profile14, 0.003, 0.03, 0.012, 1))
12297: stepName = "profile14.Lines2d.AddBy2Points"
12298: line16 = profile14.Lines2d.AddBy2Points(Coordinate(profile14, 0.003, 0.03, 0.012, 0), Coordinate(profile14, 0.003, 0.03, 0.012, 1), Coordinate(profile14, 0.003, 0.03, 0.018, 0), Coordinate(profile14, 0.003, 0.03, 0.018, 1))
12299: stepName = "profile14.Lines2d.AddBy2Points"
12300: line17 = profile14.Lines2d.AddBy2Points(Coordinate(profile14, 0.003, 0.03, 0.018, 0), Coordinate(profile14, 0.003, 0.03, 0.018, 1), Coordinate(profile14, -0.003, 0.03, 0.018, 0), Coordinate(profile14, -0.003, 0.03, 0.018, 1))
12301: stepName = "profile14.Lines2d.AddBy2Points"
12302: line18 = profile14.Lines2d.AddBy2Points(Coordinate(profile14, -0.003, 0.03, 0.018, 0), Coordinate(profile14, -0.003, 0.03, 0.018, 1), Coordinate(profile14, -0.003, 0.03, 0.012, 0), Coordinate(profile14, -0.003, 0.03, 0.012, 1))
12303: stepName = "profile14.Relations2d.AddKeypoint"
12304: profile14.Relations2d.AddKeypoint(line15, 1, line16, 0)
12305: stepName = "profile14.Relations2d.AddKeypoint"
12306: profile14.Relations2d.AddKeypoint(line16, 1, line17, 0)
12307: stepName = "profile14.Relations2d.AddKeypoint"
12308: profile14.Relations2d.AddKeypoint(line17, 1, line18, 0)
12309: stepName = "profile14.Relations2d.AddKeypoint"
12310: profile14.Relations2d.AddKeypoint(line18, 1, line15, 0)
12311: stepName = "profile14.Relations2d.AddFix"
12312: profile14.Relations2d.AddFix(line15)
12313: stepName = "profile14.Relations2d.AddFix"
12314: profile14.Relations2d.AddFix(line17)
12315: stepName = "profile14.Dimensions.Constraint"
12316: profile14.Dimensions.Constraint = False
12317: stepName = "profile14.Dimensions.AddLength"
12318: dimension19 = profile14.Dimensions.AddLength(line15)
12319: stepName = "profile14.Dimensions.AddLength"
12320: dimension20 = profile14.Dimensions.AddLength(line16)
12321: stepName = "profile14.End"
12322: validation21 = profile14.[End](12)
12323: If CInt(validation21) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation21))
12324: stepName = "profile14.Visible"
12325: profile14.Visible = False
12326: stepName = "helpers.FaceAt"
12327: face23 = FaceAt(model, 0.0, 0.01, 0.015, 0, 1, 0)
12328: stepName = "helpers.FromToFace"
12329: feature22 = FromToFace(model, "ExtrudedProtrusions", profile14, plane12, face23, PlaneSide(plane12, 1, 1))
            Case "X11b"
12331: stepName = "helpers.BasePlane"
12332: plane1 = BasePlane(doc, "XY")
12333: stepName = "doc.ProfileSets.Add"
12334: ps2 = doc.ProfileSets.Add()
12335: stepName = "ps2.Profiles.Add"
12336: profile3 = ps2.Profiles.Add(plane1)
12337: stepName = "profile3.Lines2d.AddBy2Points"
12338: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.0, 0.0, 0), Coordinate(profile3, -0.01, 0.0, 0.0, 1), Coordinate(profile3, 0.01, 0.0, 0.0, 0), Coordinate(profile3, 0.01, 0.0, 0.0, 1))
12339: stepName = "profile3.Dimensions.Constraint"
12340: profile3.Dimensions.Constraint = False
12341: stepName = "profile3.Dimensions.AddLength"
12342: dimension5 = profile3.Dimensions.AddLength(line4)
12343: stepName = "profile3.Arcs2d.AddByCenterStartEnd"
12344: arc6 = profile3.Arcs2d.AddByCenterStartEnd(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.01, 0.0, 0.0, 0), Coordinate(profile3, 0.01, 0.0, 0.0, 1), Coordinate(profile3, -0.01, 0.0, 0.0, 0), Coordinate(profile3, -0.01, 0.0, 0.0, 1))
12345: stepName = "profile3.Dimensions.Constraint"
12346: profile3.Dimensions.Constraint = False
12347: stepName = "profile3.Dimensions.AddCircularDiameter"
12348: dimension7 = profile3.Dimensions.AddCircularDiameter(arc6)
12349: stepName = "profile3.Relations2d.AddKeypoint"
12350: profile3.Relations2d.AddKeypoint(line4, 1, arc6, 1)
12351: stepName = "profile3.Relations2d.AddFix"
12352: profile3.Relations2d.AddFix(line4)
12353: stepName = "profile3.End"
12354: validation8 = profile3.[End](12)
12355: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
12356: stepName = "profile3.Visible"
12357: profile3.Visible = False
12358: stepName = "helpers.BodyVolume"
12359: volume9 = BodyVolume(doc)
12360: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
12361: array266 = TypedArray("Profile", New Object() {profile3})
12362: model = doc.Models.AddFiniteExtrudedProtrusion(1, array266, PlaneSide(plane1, 2, 2), 0.03)
12363: stepName = "helpers.CheckFeature"
12364: CheckFeature(doc, model, volume9, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
12365: stepName = "model.ExtrudedProtrusions.Item"
12366: feature10 = model.ExtrudedProtrusions.Item(1)
12367: stepName = "helpers.BasePlane"
12368: plane11 = BasePlane(doc, "XZ")
12369: stepName = "doc.RefPlanes.AddParallelByDistance"
12370: plane12 = doc.RefPlanes.AddParallelByDistance(plane11, 0.03, PlaneSide(plane11, 1, 2))
12371: stepName = "doc.ProfileSets.Add"
12372: ps13 = doc.ProfileSets.Add()
12373: stepName = "ps13.Profiles.Add"
12374: profile14 = ps13.Profiles.Add(plane12)
12375: stepName = "profile14.Lines2d.AddBy2Points"
12376: line15 = profile14.Lines2d.AddBy2Points(Coordinate(profile14, -0.003, 0.03, 0.012, 0), Coordinate(profile14, -0.003, 0.03, 0.012, 1), Coordinate(profile14, 0.003, 0.03, 0.012, 0), Coordinate(profile14, 0.003, 0.03, 0.012, 1))
12377: stepName = "profile14.Lines2d.AddBy2Points"
12378: line16 = profile14.Lines2d.AddBy2Points(Coordinate(profile14, 0.003, 0.03, 0.012, 0), Coordinate(profile14, 0.003, 0.03, 0.012, 1), Coordinate(profile14, 0.003, 0.03, 0.018, 0), Coordinate(profile14, 0.003, 0.03, 0.018, 1))
12379: stepName = "profile14.Lines2d.AddBy2Points"
12380: line17 = profile14.Lines2d.AddBy2Points(Coordinate(profile14, 0.003, 0.03, 0.018, 0), Coordinate(profile14, 0.003, 0.03, 0.018, 1), Coordinate(profile14, -0.003, 0.03, 0.018, 0), Coordinate(profile14, -0.003, 0.03, 0.018, 1))
12381: stepName = "profile14.Lines2d.AddBy2Points"
12382: line18 = profile14.Lines2d.AddBy2Points(Coordinate(profile14, -0.003, 0.03, 0.018, 0), Coordinate(profile14, -0.003, 0.03, 0.018, 1), Coordinate(profile14, -0.003, 0.03, 0.012, 0), Coordinate(profile14, -0.003, 0.03, 0.012, 1))
12383: stepName = "profile14.Relations2d.AddKeypoint"
12384: profile14.Relations2d.AddKeypoint(line15, 1, line16, 0)
12385: stepName = "profile14.Relations2d.AddKeypoint"
12386: profile14.Relations2d.AddKeypoint(line16, 1, line17, 0)
12387: stepName = "profile14.Relations2d.AddKeypoint"
12388: profile14.Relations2d.AddKeypoint(line17, 1, line18, 0)
12389: stepName = "profile14.Relations2d.AddKeypoint"
12390: profile14.Relations2d.AddKeypoint(line18, 1, line15, 0)
12391: stepName = "profile14.Relations2d.AddFix"
12392: profile14.Relations2d.AddFix(line15)
12393: stepName = "profile14.Relations2d.AddFix"
12394: profile14.Relations2d.AddFix(line17)
12395: stepName = "profile14.Dimensions.Constraint"
12396: profile14.Dimensions.Constraint = False
12397: stepName = "profile14.Dimensions.AddLength"
12398: dimension19 = profile14.Dimensions.AddLength(line15)
12399: stepName = "profile14.Dimensions.AddLength"
12400: dimension20 = profile14.Dimensions.AddLength(line16)
12401: stepName = "profile14.End"
12402: validation21 = profile14.[End](12)
12403: If CInt(validation21) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation21))
12404: stepName = "profile14.Visible"
12405: profile14.Visible = False
12406: stepName = "helpers.FaceAt"
12407: face23 = FaceAt(model, 0.0, 0.0, 0.015, 0, -1, 0)
12408: stepName = "helpers.FromToFace"
12409: feature22 = FromToFace(model, "ExtrudedProtrusions", profile14, plane12, face23, PlaneSide(plane12, 1, 1))
            Case "X12a"
12411: stepName = "helpers.BasePlane"
12412: plane1 = BasePlane(doc, "XY")
12413: stepName = "doc.ProfileSets.Add"
12414: ps2 = doc.ProfileSets.Add()
12415: stepName = "ps2.Profiles.Add"
12416: profile3 = ps2.Profiles.Add(plane1)
12417: stepName = "profile3.Lines2d.AddBy2Points"
12418: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.03, -0.02, 0.0, 0), Coordinate(profile3, -0.03, -0.02, 0.0, 1), Coordinate(profile3, 0.03, -0.02, 0.0, 0), Coordinate(profile3, 0.03, -0.02, 0.0, 1))
12419: stepName = "profile3.Lines2d.AddBy2Points"
12420: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, -0.02, 0.0, 0), Coordinate(profile3, 0.03, -0.02, 0.0, 1), Coordinate(profile3, 0.03, 0.02, 0.0, 0), Coordinate(profile3, 0.03, 0.02, 0.0, 1))
12421: stepName = "profile3.Lines2d.AddBy2Points"
12422: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.02, 0.0, 0), Coordinate(profile3, 0.03, 0.02, 0.0, 1), Coordinate(profile3, -0.03, 0.02, 0.0, 0), Coordinate(profile3, -0.03, 0.02, 0.0, 1))
12423: stepName = "profile3.Lines2d.AddBy2Points"
12424: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.03, 0.02, 0.0, 0), Coordinate(profile3, -0.03, 0.02, 0.0, 1), Coordinate(profile3, -0.03, -0.02, 0.0, 0), Coordinate(profile3, -0.03, -0.02, 0.0, 1))
12425: stepName = "profile3.Relations2d.AddKeypoint"
12426: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
12427: stepName = "profile3.Relations2d.AddKeypoint"
12428: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
12429: stepName = "profile3.Relations2d.AddKeypoint"
12430: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
12431: stepName = "profile3.Relations2d.AddKeypoint"
12432: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
12433: stepName = "profile3.Relations2d.AddFix"
12434: profile3.Relations2d.AddFix(line4)
12435: stepName = "profile3.Relations2d.AddFix"
12436: profile3.Relations2d.AddFix(line6)
12437: stepName = "profile3.Dimensions.Constraint"
12438: profile3.Dimensions.Constraint = False
12439: stepName = "profile3.Dimensions.AddLength"
12440: dimension8 = profile3.Dimensions.AddLength(line4)
12441: stepName = "profile3.Dimensions.AddLength"
12442: dimension9 = profile3.Dimensions.AddLength(line5)
12443: stepName = "profile3.End"
12444: validation10 = profile3.[End](12)
12445: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
12446: stepName = "profile3.Visible"
12447: profile3.Visible = False
12448: stepName = "helpers.BodyVolume"
12449: volume11 = BodyVolume(doc)
12450: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
12451: array267 = TypedArray("Profile", New Object() {profile3})
12452: model = doc.Models.AddFiniteExtrudedProtrusion(1, array267, PlaneSide(plane1, 2, 2), 0.005)
12453: stepName = "helpers.CheckFeature"
12454: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
12455: stepName = "model.ExtrudedProtrusions.Item"
12456: feature12 = model.ExtrudedProtrusions.Item(1)
12457: stepName = "helpers.FaceAt"
12458: face13 = FaceAt(model, 0.0, 0.0, 0.005, 0, 0, 1)
12459: stepName = "doc.RefPlanes.AddParallelByDistance"
12460: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
12461: stepName = "doc.ProfileSets.Add"
12462: ps15 = doc.ProfileSets.Add()
12463: stepName = "ps15.Profiles.Add"
12464: profile16 = ps15.Profiles.Add(plane14)
12465: stepName = "profile16.Holes2d.Add"
12466: point17 = profile16.Holes2d.Add(Coordinate(profile16, 0.0, 0.0, 0.005, 0), Coordinate(profile16, 0.0, 0.0, 0.005, 1))
12467: stepName = "profile16.End"
12468: validation18 = profile16.[End](1)
12469: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
12470: stepName = "profile16.Visible"
12471: profile16.Visible = False
12472: stepName = "doc.HoleDataCollection.Add"
12473: holedata19 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.004, 0.0, 0.0, 0.0, 0.0, 0)
12474: stepName = "helpers.BodyVolume"
12475: volume21 = BodyVolume(doc)
12476: stepName = "model.Holes.AddThroughAll"
12477: hole20 = model.Holes.AddThroughAll(profile16, 1, holedata19)
12478: stepName = "helpers.CheckFeature"
12479: CheckFeature(doc, hole20, volume21, "change", "model.Holes.AddThroughAll", False)
12480: stepName = "helpers.BasePlane"
12481: plane22 = BasePlane(doc, "XY")
12482: stepName = "helpers.BodyVolume"
12483: volume24 = BodyVolume(doc)
12484: stepName = "model.Patterns.AddByRectangular"
12485: array268 = TypedArray("Hole", New Object() {hole20})
12486: pattern23 = model.Patterns.AddByRectangular(1, array268, plane22, 3, 2, 0.01, 0.01, 0, ApiConstant("PatternOffsetTypeConstants", "sePatternFixedOffset"), 0)
12487: stepName = "helpers.CheckFeature"
12488: CheckFeature(doc, pattern23, volume24, "change", "model.Patterns.AddByRectangular", False)
            Case "X12b"
12490: stepName = "helpers.BasePlane"
12491: plane1 = BasePlane(doc, "XY")
12492: stepName = "doc.ProfileSets.Add"
12493: ps2 = doc.ProfileSets.Add()
12494: stepName = "ps2.Profiles.Add"
12495: profile3 = ps2.Profiles.Add(plane1)
12496: stepName = "profile3.Lines2d.AddBy2Points"
12497: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.03, -0.02, 0.0, 0), Coordinate(profile3, -0.03, -0.02, 0.0, 1), Coordinate(profile3, 0.03, -0.02, 0.0, 0), Coordinate(profile3, 0.03, -0.02, 0.0, 1))
12498: stepName = "profile3.Lines2d.AddBy2Points"
12499: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, -0.02, 0.0, 0), Coordinate(profile3, 0.03, -0.02, 0.0, 1), Coordinate(profile3, 0.03, 0.02, 0.0, 0), Coordinate(profile3, 0.03, 0.02, 0.0, 1))
12500: stepName = "profile3.Lines2d.AddBy2Points"
12501: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.02, 0.0, 0), Coordinate(profile3, 0.03, 0.02, 0.0, 1), Coordinate(profile3, -0.03, 0.02, 0.0, 0), Coordinate(profile3, -0.03, 0.02, 0.0, 1))
12502: stepName = "profile3.Lines2d.AddBy2Points"
12503: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.03, 0.02, 0.0, 0), Coordinate(profile3, -0.03, 0.02, 0.0, 1), Coordinate(profile3, -0.03, -0.02, 0.0, 0), Coordinate(profile3, -0.03, -0.02, 0.0, 1))
12504: stepName = "profile3.Relations2d.AddKeypoint"
12505: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
12506: stepName = "profile3.Relations2d.AddKeypoint"
12507: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
12508: stepName = "profile3.Relations2d.AddKeypoint"
12509: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
12510: stepName = "profile3.Relations2d.AddKeypoint"
12511: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
12512: stepName = "profile3.Relations2d.AddFix"
12513: profile3.Relations2d.AddFix(line4)
12514: stepName = "profile3.Relations2d.AddFix"
12515: profile3.Relations2d.AddFix(line6)
12516: stepName = "profile3.Dimensions.Constraint"
12517: profile3.Dimensions.Constraint = False
12518: stepName = "profile3.Dimensions.AddLength"
12519: dimension8 = profile3.Dimensions.AddLength(line4)
12520: stepName = "profile3.Dimensions.AddLength"
12521: dimension9 = profile3.Dimensions.AddLength(line5)
12522: stepName = "profile3.End"
12523: validation10 = profile3.[End](12)
12524: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
12525: stepName = "profile3.Visible"
12526: profile3.Visible = False
12527: stepName = "helpers.BodyVolume"
12528: volume11 = BodyVolume(doc)
12529: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
12530: array269 = TypedArray("Profile", New Object() {profile3})
12531: model = doc.Models.AddFiniteExtrudedProtrusion(1, array269, PlaneSide(plane1, 2, 2), 0.005)
12532: stepName = "helpers.CheckFeature"
12533: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
12534: stepName = "model.ExtrudedProtrusions.Item"
12535: feature12 = model.ExtrudedProtrusions.Item(1)
12536: stepName = "helpers.FaceAt"
12537: face13 = FaceAt(model, 0.0, 0.0, 0.005, 0, 0, 1)
12538: stepName = "doc.RefPlanes.AddParallelByDistance"
12539: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
12540: stepName = "doc.ProfileSets.Add"
12541: ps15 = doc.ProfileSets.Add()
12542: stepName = "ps15.Profiles.Add"
12543: profile16 = ps15.Profiles.Add(plane14)
12544: stepName = "profile16.Holes2d.Add"
12545: point17 = profile16.Holes2d.Add(Coordinate(profile16, 0.0, 0.0, 0.005, 0), Coordinate(profile16, 0.0, 0.0, 0.005, 1))
12546: stepName = "profile16.End"
12547: validation18 = profile16.[End](1)
12548: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
12549: stepName = "profile16.Visible"
12550: profile16.Visible = False
12551: stepName = "doc.HoleDataCollection.Add"
12552: holedata19 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.004, 0.0, 0.0, 0.0, 0.0, 0)
12553: stepName = "helpers.BodyVolume"
12554: volume21 = BodyVolume(doc)
12555: stepName = "model.Holes.AddThroughAll"
12556: hole20 = model.Holes.AddThroughAll(profile16, 1, holedata19)
12557: stepName = "helpers.CheckFeature"
12558: CheckFeature(doc, hole20, volume21, "change", "model.Holes.AddThroughAll", False)
12559: stepName = "helpers.BasePlane"
12560: plane22 = BasePlane(doc, "XY")
12561: stepName = "helpers.BodyVolume"
12562: volume24 = BodyVolume(doc)
12563: stepName = "model.Patterns.AddByRectangular"
12564: array270 = TypedArray("Hole", New Object() {hole20})
12565: pattern23 = model.Patterns.AddByRectangular(1, array270, plane22, 3, 2, 0.01, 0.01, 0, ApiConstant("PatternOffsetTypeConstants", "sePatternFixedOffset"), 5)
12566: stepName = "helpers.CheckFeature"
12567: CheckFeature(doc, pattern23, volume24, "change", "model.Patterns.AddByRectangular", False)
12568: stepName = "helpers.CheckHolePattern"
12569: CheckHolePattern(model, 0.004, -0.02, 0.0, 0.0, 0.01)
            Case "X12c"
12571: stepName = "helpers.BasePlane"
12572: plane1 = BasePlane(doc, "XY")
12573: stepName = "doc.ProfileSets.Add"
12574: ps2 = doc.ProfileSets.Add()
12575: stepName = "ps2.Profiles.Add"
12576: profile3 = ps2.Profiles.Add(plane1)
12577: stepName = "profile3.Lines2d.AddBy2Points"
12578: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.03, -0.02, 0.0, 0), Coordinate(profile3, -0.03, -0.02, 0.0, 1), Coordinate(profile3, 0.03, -0.02, 0.0, 0), Coordinate(profile3, 0.03, -0.02, 0.0, 1))
12579: stepName = "profile3.Lines2d.AddBy2Points"
12580: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, -0.02, 0.0, 0), Coordinate(profile3, 0.03, -0.02, 0.0, 1), Coordinate(profile3, 0.03, 0.02, 0.0, 0), Coordinate(profile3, 0.03, 0.02, 0.0, 1))
12581: stepName = "profile3.Lines2d.AddBy2Points"
12582: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.02, 0.0, 0), Coordinate(profile3, 0.03, 0.02, 0.0, 1), Coordinate(profile3, -0.03, 0.02, 0.0, 0), Coordinate(profile3, -0.03, 0.02, 0.0, 1))
12583: stepName = "profile3.Lines2d.AddBy2Points"
12584: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.03, 0.02, 0.0, 0), Coordinate(profile3, -0.03, 0.02, 0.0, 1), Coordinate(profile3, -0.03, -0.02, 0.0, 0), Coordinate(profile3, -0.03, -0.02, 0.0, 1))
12585: stepName = "profile3.Relations2d.AddKeypoint"
12586: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
12587: stepName = "profile3.Relations2d.AddKeypoint"
12588: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
12589: stepName = "profile3.Relations2d.AddKeypoint"
12590: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
12591: stepName = "profile3.Relations2d.AddKeypoint"
12592: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
12593: stepName = "profile3.Relations2d.AddFix"
12594: profile3.Relations2d.AddFix(line4)
12595: stepName = "profile3.Relations2d.AddFix"
12596: profile3.Relations2d.AddFix(line6)
12597: stepName = "profile3.Dimensions.Constraint"
12598: profile3.Dimensions.Constraint = False
12599: stepName = "profile3.Dimensions.AddLength"
12600: dimension8 = profile3.Dimensions.AddLength(line4)
12601: stepName = "profile3.Dimensions.AddLength"
12602: dimension9 = profile3.Dimensions.AddLength(line5)
12603: stepName = "profile3.End"
12604: validation10 = profile3.[End](12)
12605: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
12606: stepName = "profile3.Visible"
12607: profile3.Visible = False
12608: stepName = "helpers.BodyVolume"
12609: volume11 = BodyVolume(doc)
12610: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
12611: array271 = TypedArray("Profile", New Object() {profile3})
12612: model = doc.Models.AddFiniteExtrudedProtrusion(1, array271, PlaneSide(plane1, 2, 2), 0.005)
12613: stepName = "helpers.CheckFeature"
12614: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
12615: stepName = "model.ExtrudedProtrusions.Item"
12616: feature12 = model.ExtrudedProtrusions.Item(1)
12617: stepName = "helpers.FaceAt"
12618: face13 = FaceAt(model, 0.0, 0.0, 0.005, 0, 0, 1)
12619: stepName = "doc.RefPlanes.AddParallelByDistance"
12620: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
12621: stepName = "doc.ProfileSets.Add"
12622: ps15 = doc.ProfileSets.Add()
12623: stepName = "ps15.Profiles.Add"
12624: profile16 = ps15.Profiles.Add(plane14)
12625: stepName = "profile16.Holes2d.Add"
12626: point17 = profile16.Holes2d.Add(Coordinate(profile16, 0.0, 0.0, 0.005, 0), Coordinate(profile16, 0.0, 0.0, 0.005, 1))
12627: stepName = "profile16.End"
12628: validation18 = profile16.[End](1)
12629: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
12630: stepName = "profile16.Visible"
12631: profile16.Visible = False
12632: stepName = "doc.HoleDataCollection.Add"
12633: holedata19 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.004, 0.0, 0.0, 0.0, 0.0, 0)
12634: stepName = "helpers.BodyVolume"
12635: volume21 = BodyVolume(doc)
12636: stepName = "model.Holes.AddThroughAll"
12637: hole20 = model.Holes.AddThroughAll(profile16, 1, holedata19)
12638: stepName = "helpers.CheckFeature"
12639: CheckFeature(doc, hole20, volume21, "change", "model.Holes.AddThroughAll", False)
12640: stepName = "helpers.BasePlane"
12641: plane22 = BasePlane(doc, "XY")
12642: stepName = "helpers.BodyVolume"
12643: volume24 = BodyVolume(doc)
12644: stepName = "model.Patterns.AddByRectangular"
12645: array272 = TypedArray("Hole", New Object() {hole20})
12646: pattern23 = model.Patterns.AddByRectangular(1, array272, plane22, 3, 2, 0.01, 0.01, 0, ApiConstant("PatternOffsetTypeConstants", "sePatternFixedOffset"), 2)
12647: stepName = "helpers.CheckFeature"
12648: CheckFeature(doc, pattern23, volume24, "change", "model.Patterns.AddByRectangular", False)
12649: stepName = "helpers.CheckHolePattern"
12650: CheckHolePattern(model, 0.004, 0.0, 0.02, -0.01, 0.0)
            Case "X13a"
12652: stepName = "helpers.BasePlane"
12653: plane1 = BasePlane(doc, "XZ")
12654: stepName = "doc.ProfileSets.Add"
12655: ps2 = doc.ProfileSets.Add()
12656: stepName = "ps2.Profiles.Add"
12657: profile3 = ps2.Profiles.Add(plane1)
12658: stepName = "profile3.Lines2d.AddBy2Points"
12659: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1))
12660: stepName = "profile3.Lines2d.AddBy2Points"
12661: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.04, 0), Coordinate(profile3, 0.03, 0.0, 0.04, 1))
12662: stepName = "profile3.Lines2d.AddBy2Points"
12663: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.0, 0.04, 0), Coordinate(profile3, 0.03, 0.0, 0.04, 1), Coordinate(profile3, 0.02, 0.0, 0.04, 0), Coordinate(profile3, 0.02, 0.0, 0.04, 1))
12664: stepName = "profile3.Lines2d.AddBy2Points"
12665: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.0, 0.04, 0), Coordinate(profile3, 0.02, 0.0, 0.04, 1), Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1))
12666: stepName = "profile3.Relations2d.AddKeypoint"
12667: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
12668: stepName = "profile3.Relations2d.AddKeypoint"
12669: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
12670: stepName = "profile3.Relations2d.AddKeypoint"
12671: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
12672: stepName = "profile3.Relations2d.AddKeypoint"
12673: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
12674: stepName = "profile3.Relations2d.AddFix"
12675: profile3.Relations2d.AddFix(line4)
12676: stepName = "profile3.Relations2d.AddFix"
12677: profile3.Relations2d.AddFix(line6)
12678: stepName = "profile3.Dimensions.Constraint"
12679: profile3.Dimensions.Constraint = False
12680: stepName = "profile3.Dimensions.AddLength"
12681: dimension8 = profile3.Dimensions.AddLength(line4)
12682: stepName = "profile3.Dimensions.AddLength"
12683: dimension9 = profile3.Dimensions.AddLength(line5)
12684: stepName = "profile3.End"
12685: validation10 = profile3.[End](12)
12686: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
12687: stepName = "profile3.Visible"
12688: profile3.Visible = False
12689: stepName = "profile3.Lines2d.AddBy2Points"
12690: axisline11 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.1, 0), Coordinate(profile3, 0.0, 0.0, 0.1, 1))
12691: stepName = "profile3.SetAxisOfRevolution"
12692: axis12 = profile3.SetAxisOfRevolution(axisline11)
12693: stepName = "helpers.BodyVolume"
12694: volume13 = BodyVolume(doc)
12695: stepName = "doc.Models.AddFiniteRevolvedProtrusion"
12696: array273 = TypedArray("Profile", New Object() {profile3})
12697: model = doc.Models.AddFiniteRevolvedProtrusion(1, array273, axis12, 2, 4.71238898038469)
12698: stepName = "helpers.CheckFeature"
12699: CheckFeature(doc, model, volume13, "add", "doc.Models.AddFiniteRevolvedProtrusion", True)
12700: stepName = "model.RevolvedProtrusions.Item"
12701: feature14 = model.RevolvedProtrusions.Item(1)
            Case "X13b"
12703: stepName = "helpers.BasePlane"
12704: plane1 = BasePlane(doc, "XZ")
12705: stepName = "doc.ProfileSets.Add"
12706: ps2 = doc.ProfileSets.Add()
12707: stepName = "ps2.Profiles.Add"
12708: profile3 = ps2.Profiles.Add(plane1)
12709: stepName = "profile3.Lines2d.AddBy2Points"
12710: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1))
12711: stepName = "profile3.Lines2d.AddBy2Points"
12712: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.04, 0), Coordinate(profile3, 0.03, 0.0, 0.04, 1))
12713: stepName = "profile3.Lines2d.AddBy2Points"
12714: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.0, 0.04, 0), Coordinate(profile3, 0.03, 0.0, 0.04, 1), Coordinate(profile3, 0.02, 0.0, 0.04, 0), Coordinate(profile3, 0.02, 0.0, 0.04, 1))
12715: stepName = "profile3.Lines2d.AddBy2Points"
12716: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.0, 0.04, 0), Coordinate(profile3, 0.02, 0.0, 0.04, 1), Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1))
12717: stepName = "profile3.Relations2d.AddKeypoint"
12718: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
12719: stepName = "profile3.Relations2d.AddKeypoint"
12720: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
12721: stepName = "profile3.Relations2d.AddKeypoint"
12722: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
12723: stepName = "profile3.Relations2d.AddKeypoint"
12724: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
12725: stepName = "profile3.Relations2d.AddFix"
12726: profile3.Relations2d.AddFix(line4)
12727: stepName = "profile3.Relations2d.AddFix"
12728: profile3.Relations2d.AddFix(line6)
12729: stepName = "profile3.Dimensions.Constraint"
12730: profile3.Dimensions.Constraint = False
12731: stepName = "profile3.Dimensions.AddLength"
12732: dimension8 = profile3.Dimensions.AddLength(line4)
12733: stepName = "profile3.Dimensions.AddLength"
12734: dimension9 = profile3.Dimensions.AddLength(line5)
12735: stepName = "profile3.End"
12736: validation10 = profile3.[End](12)
12737: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
12738: stepName = "profile3.Visible"
12739: profile3.Visible = False
12740: stepName = "profile3.Lines2d.AddBy2Points"
12741: axisline11 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.1, 0), Coordinate(profile3, 0.0, 0.0, 0.1, 1))
12742: stepName = "profile3.SetAxisOfRevolution"
12743: axis12 = profile3.SetAxisOfRevolution(axisline11)
12744: stepName = "helpers.BodyVolume"
12745: volume13 = BodyVolume(doc)
12746: stepName = "doc.Models.AddFiniteRevolvedProtrusion"
12747: array274 = TypedArray("Profile", New Object() {profile3})
12748: model = doc.Models.AddFiniteRevolvedProtrusion(1, array274, axis12, 1, 4.71238898038469)
12749: stepName = "helpers.CheckFeature"
12750: CheckFeature(doc, model, volume13, "add", "doc.Models.AddFiniteRevolvedProtrusion", True)
12751: stepName = "model.RevolvedProtrusions.Item"
12752: feature14 = model.RevolvedProtrusions.Item(1)
            Case "X14a"
12754: stepName = "helpers.BasePlane"
12755: plane1 = BasePlane(doc, "XY")
12756: stepName = "doc.ProfileSets.Add"
12757: ps2 = doc.ProfileSets.Add()
12758: stepName = "ps2.Profiles.Add"
12759: profile3 = ps2.Profiles.Add(plane1)
12760: stepName = "profile3.Lines2d.AddBy2Points"
12761: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
12762: stepName = "profile3.Lines2d.AddBy2Points"
12763: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
12764: stepName = "profile3.Lines2d.AddBy2Points"
12765: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
12766: stepName = "profile3.Lines2d.AddBy2Points"
12767: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
12768: stepName = "profile3.Relations2d.AddKeypoint"
12769: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
12770: stepName = "profile3.Relations2d.AddKeypoint"
12771: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
12772: stepName = "profile3.Relations2d.AddKeypoint"
12773: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
12774: stepName = "profile3.Relations2d.AddKeypoint"
12775: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
12776: stepName = "profile3.Relations2d.AddFix"
12777: profile3.Relations2d.AddFix(line4)
12778: stepName = "profile3.Relations2d.AddFix"
12779: profile3.Relations2d.AddFix(line6)
12780: stepName = "profile3.Dimensions.Constraint"
12781: profile3.Dimensions.Constraint = False
12782: stepName = "profile3.Dimensions.AddLength"
12783: dimension8 = profile3.Dimensions.AddLength(line4)
12784: stepName = "profile3.Dimensions.AddLength"
12785: dimension9 = profile3.Dimensions.AddLength(line5)
12786: stepName = "profile3.End"
12787: validation10 = profile3.[End](12)
12788: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
12789: stepName = "profile3.Visible"
12790: profile3.Visible = False
12791: stepName = "helpers.BodyVolume"
12792: volume11 = BodyVolume(doc)
12793: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
12794: array275 = TypedArray("Profile", New Object() {profile3})
12795: model = doc.Models.AddFiniteExtrudedProtrusion(1, array275, PlaneSide(plane1, 2, 2), 0.01)
12796: stepName = "helpers.CheckFeature"
12797: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
12798: stepName = "model.ExtrudedProtrusions.Item"
12799: feature12 = model.ExtrudedProtrusions.Item(1)
12800: stepName = "helpers.FaceAt"
12801: face13 = FaceAt(model, 0.0, 0.015, 0.005, 0, 1, 0)
12802: stepName = "doc.RefPlanes.AddParallelByDistance"
12803: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
12804: stepName = "doc.ProfileSets.Add"
12805: ps15 = doc.ProfileSets.Add()
12806: stepName = "ps15.Profiles.Add"
12807: profile16 = ps15.Profiles.Add(plane14)
12808: stepName = "profile16.Lines2d.AddBy2Points"
12809: line17 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, -0.0025, 0.015, 0.0025, 0), Coordinate(profile16, -0.0025, 0.015, 0.0025, 1), Coordinate(profile16, 0.0025, 0.015, 0.0025, 0), Coordinate(profile16, 0.0025, 0.015, 0.0025, 1))
12810: stepName = "profile16.Lines2d.AddBy2Points"
12811: line18 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, 0.0025, 0.015, 0.0025, 0), Coordinate(profile16, 0.0025, 0.015, 0.0025, 1), Coordinate(profile16, 0.0025, 0.015, 0.0075, 0), Coordinate(profile16, 0.0025, 0.015, 0.0075, 1))
12812: stepName = "profile16.Lines2d.AddBy2Points"
12813: line19 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, 0.0025, 0.015, 0.0075, 0), Coordinate(profile16, 0.0025, 0.015, 0.0075, 1), Coordinate(profile16, -0.0025, 0.015, 0.0075, 0), Coordinate(profile16, -0.0025, 0.015, 0.0075, 1))
12814: stepName = "profile16.Lines2d.AddBy2Points"
12815: line20 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, -0.0025, 0.015, 0.0075, 0), Coordinate(profile16, -0.0025, 0.015, 0.0075, 1), Coordinate(profile16, -0.0025, 0.015, 0.0025, 0), Coordinate(profile16, -0.0025, 0.015, 0.0025, 1))
12816: stepName = "profile16.Relations2d.AddKeypoint"
12817: profile16.Relations2d.AddKeypoint(line17, 1, line18, 0)
12818: stepName = "profile16.Relations2d.AddKeypoint"
12819: profile16.Relations2d.AddKeypoint(line18, 1, line19, 0)
12820: stepName = "profile16.Relations2d.AddKeypoint"
12821: profile16.Relations2d.AddKeypoint(line19, 1, line20, 0)
12822: stepName = "profile16.Relations2d.AddKeypoint"
12823: profile16.Relations2d.AddKeypoint(line20, 1, line17, 0)
12824: stepName = "profile16.Relations2d.AddFix"
12825: profile16.Relations2d.AddFix(line17)
12826: stepName = "profile16.Relations2d.AddFix"
12827: profile16.Relations2d.AddFix(line19)
12828: stepName = "profile16.Dimensions.Constraint"
12829: profile16.Dimensions.Constraint = False
12830: stepName = "profile16.Dimensions.AddLength"
12831: dimension21 = profile16.Dimensions.AddLength(line17)
12832: stepName = "profile16.Dimensions.AddLength"
12833: dimension22 = profile16.Dimensions.AddLength(line18)
12834: stepName = "profile16.End"
12835: validation23 = profile16.[End](1)
12836: If CInt(validation23) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation23))
12837: stepName = "profile16.Visible"
12838: profile16.Visible = False
12839: stepName = "helpers.BodyVolume"
12840: volume25 = BodyVolume(doc)
12841: stepName = "model.ExtrudedProtrusions.AddFinite"
12842: feature24 = model.ExtrudedProtrusions.AddFinite(profile16, 1, PlaneSide(plane14, 1, 2), 0.005)
12843: stepName = "helpers.CheckFeature"
12844: CheckFeature(doc, feature24, volume25, "add", "model.ExtrudedProtrusions.AddFinite", False)
12845: stepName = "helpers.EdgeAt"
12846: edge26 = EdgeAt(model, -0.0025, 0.0175, 0.0025, 1)
12847: stepName = "helpers.EdgeAt"
12848: edge27 = EdgeAt(model, -0.0025, 0.0175, 0.0075, 1)
12849: stepName = "helpers.EdgeAt"
12850: edge28 = EdgeAt(model, 0.0025, 0.0175, 0.0025, 1)
12851: stepName = "helpers.EdgeAt"
12852: edge29 = EdgeAt(model, 0.0025, 0.0175, 0.0075, 1)
12853: stepName = "helpers.BodyVolume"
12854: volume31 = BodyVolume(doc)
12855: stepName = "model.Rounds.Add"
12856: array276 = TypedArray("Edge", New Object() {edge26, edge27, edge28, edge29})
12857: array277 = TypedArray("Double", New Object() {0.001, 0.001, 0.001, 0.001})
12858: round30 = model.Rounds.Add(4, array276, array277)
12859: stepName = "helpers.CheckFeature"
12860: CheckFeature(doc, round30, volume31, "change", "model.Rounds.Add", False)
12861: stepName = "helpers.BasePlane"
12862: plane32 = BasePlane(doc, "XZ")
12863: stepName = "helpers.BodyVolume"
12864: volume34 = BodyVolume(doc)
12865: stepName = "model.MirrorCopies.Add"
12866: array278 = TypedArray("Object", New Object() {feature24, round30})
12867: mirror33 = model.MirrorCopies.Add(plane32, 2, array278)
12868: stepName = "helpers.CheckFeature"
12869: CheckFeature(doc, mirror33, volume34, "change", "model.MirrorCopies.Add", False)
            Case "X14b"
12871: stepName = "helpers.BasePlane"
12872: plane1 = BasePlane(doc, "XY")
12873: stepName = "doc.ProfileSets.Add"
12874: ps2 = doc.ProfileSets.Add()
12875: stepName = "ps2.Profiles.Add"
12876: profile3 = ps2.Profiles.Add(plane1)
12877: stepName = "profile3.Lines2d.AddBy2Points"
12878: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
12879: stepName = "profile3.Lines2d.AddBy2Points"
12880: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
12881: stepName = "profile3.Lines2d.AddBy2Points"
12882: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
12883: stepName = "profile3.Lines2d.AddBy2Points"
12884: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
12885: stepName = "profile3.Relations2d.AddKeypoint"
12886: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
12887: stepName = "profile3.Relations2d.AddKeypoint"
12888: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
12889: stepName = "profile3.Relations2d.AddKeypoint"
12890: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
12891: stepName = "profile3.Relations2d.AddKeypoint"
12892: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
12893: stepName = "profile3.Relations2d.AddFix"
12894: profile3.Relations2d.AddFix(line4)
12895: stepName = "profile3.Relations2d.AddFix"
12896: profile3.Relations2d.AddFix(line6)
12897: stepName = "profile3.Dimensions.Constraint"
12898: profile3.Dimensions.Constraint = False
12899: stepName = "profile3.Dimensions.AddLength"
12900: dimension8 = profile3.Dimensions.AddLength(line4)
12901: stepName = "profile3.Dimensions.AddLength"
12902: dimension9 = profile3.Dimensions.AddLength(line5)
12903: stepName = "profile3.End"
12904: validation10 = profile3.[End](12)
12905: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
12906: stepName = "profile3.Visible"
12907: profile3.Visible = False
12908: stepName = "helpers.BodyVolume"
12909: volume11 = BodyVolume(doc)
12910: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
12911: array279 = TypedArray("Profile", New Object() {profile3})
12912: model = doc.Models.AddFiniteExtrudedProtrusion(1, array279, PlaneSide(plane1, 2, 2), 0.01)
12913: stepName = "helpers.CheckFeature"
12914: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
12915: stepName = "model.ExtrudedProtrusions.Item"
12916: feature12 = model.ExtrudedProtrusions.Item(1)
12917: stepName = "helpers.FaceAt"
12918: face13 = FaceAt(model, 0.0, 0.015, 0.005, 0, 1, 0)
12919: stepName = "doc.RefPlanes.AddParallelByDistance"
12920: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
12921: stepName = "doc.ProfileSets.Add"
12922: ps15 = doc.ProfileSets.Add()
12923: stepName = "ps15.Profiles.Add"
12924: profile16 = ps15.Profiles.Add(plane14)
12925: stepName = "profile16.Lines2d.AddBy2Points"
12926: line17 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, -0.0025, 0.015, 0.0025, 0), Coordinate(profile16, -0.0025, 0.015, 0.0025, 1), Coordinate(profile16, 0.0025, 0.015, 0.0025, 0), Coordinate(profile16, 0.0025, 0.015, 0.0025, 1))
12927: stepName = "profile16.Lines2d.AddBy2Points"
12928: line18 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, 0.0025, 0.015, 0.0025, 0), Coordinate(profile16, 0.0025, 0.015, 0.0025, 1), Coordinate(profile16, 0.0025, 0.015, 0.0075, 0), Coordinate(profile16, 0.0025, 0.015, 0.0075, 1))
12929: stepName = "profile16.Lines2d.AddBy2Points"
12930: line19 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, 0.0025, 0.015, 0.0075, 0), Coordinate(profile16, 0.0025, 0.015, 0.0075, 1), Coordinate(profile16, -0.0025, 0.015, 0.0075, 0), Coordinate(profile16, -0.0025, 0.015, 0.0075, 1))
12931: stepName = "profile16.Lines2d.AddBy2Points"
12932: line20 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, -0.0025, 0.015, 0.0075, 0), Coordinate(profile16, -0.0025, 0.015, 0.0075, 1), Coordinate(profile16, -0.0025, 0.015, 0.0025, 0), Coordinate(profile16, -0.0025, 0.015, 0.0025, 1))
12933: stepName = "profile16.Relations2d.AddKeypoint"
12934: profile16.Relations2d.AddKeypoint(line17, 1, line18, 0)
12935: stepName = "profile16.Relations2d.AddKeypoint"
12936: profile16.Relations2d.AddKeypoint(line18, 1, line19, 0)
12937: stepName = "profile16.Relations2d.AddKeypoint"
12938: profile16.Relations2d.AddKeypoint(line19, 1, line20, 0)
12939: stepName = "profile16.Relations2d.AddKeypoint"
12940: profile16.Relations2d.AddKeypoint(line20, 1, line17, 0)
12941: stepName = "profile16.Relations2d.AddFix"
12942: profile16.Relations2d.AddFix(line17)
12943: stepName = "profile16.Relations2d.AddFix"
12944: profile16.Relations2d.AddFix(line19)
12945: stepName = "profile16.Dimensions.Constraint"
12946: profile16.Dimensions.Constraint = False
12947: stepName = "profile16.Dimensions.AddLength"
12948: dimension21 = profile16.Dimensions.AddLength(line17)
12949: stepName = "profile16.Dimensions.AddLength"
12950: dimension22 = profile16.Dimensions.AddLength(line18)
12951: stepName = "profile16.End"
12952: validation23 = profile16.[End](1)
12953: If CInt(validation23) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation23))
12954: stepName = "profile16.Visible"
12955: profile16.Visible = False
12956: stepName = "helpers.BodyVolume"
12957: volume25 = BodyVolume(doc)
12958: stepName = "model.ExtrudedProtrusions.AddFinite"
12959: feature24 = model.ExtrudedProtrusions.AddFinite(profile16, 1, PlaneSide(plane14, 1, 2), 0.005)
12960: stepName = "helpers.CheckFeature"
12961: CheckFeature(doc, feature24, volume25, "add", "model.ExtrudedProtrusions.AddFinite", False)
12962: stepName = "helpers.EdgeAt"
12963: edge26 = EdgeAt(model, -0.0025, 0.0175, 0.0025, 1)
12964: stepName = "helpers.EdgeAt"
12965: edge27 = EdgeAt(model, -0.0025, 0.0175, 0.0075, 1)
12966: stepName = "helpers.EdgeAt"
12967: edge28 = EdgeAt(model, 0.0025, 0.0175, 0.0025, 1)
12968: stepName = "helpers.EdgeAt"
12969: edge29 = EdgeAt(model, 0.0025, 0.0175, 0.0075, 1)
12970: stepName = "helpers.BodyVolume"
12971: volume31 = BodyVolume(doc)
12972: stepName = "model.Rounds.Add"
12973: array280 = TypedArray("Edge", New Object() {edge26, edge27, edge28, edge29})
12974: array281 = TypedArray("Double", New Object() {0.001, 0.001, 0.001, 0.001})
12975: round30 = model.Rounds.Add(4, array280, array281)
12976: stepName = "helpers.CheckFeature"
12977: CheckFeature(doc, round30, volume31, "change", "model.Rounds.Add", False)
12978: stepName = "helpers.BasePlane"
12979: plane32 = BasePlane(doc, "XZ")
12980: stepName = "helpers.BodyVolume"
12981: volume34 = BodyVolume(doc)
12982: stepName = "model.MirrorCopies.Add"
12983: array282 = TypedArray("ExtrudedProtrusion", New Object() {feature24})
12984: mirror33 = model.MirrorCopies.Add(plane32, 1, array282)
12985: stepName = "helpers.CheckFeature"
12986: CheckFeature(doc, mirror33, volume34, "add", "model.MirrorCopies.Add", False)
            Case "X15a"
12988: stepName = "helpers.BasePlane"
12989: plane1 = BasePlane(doc, "XY")
12990: stepName = "doc.ProfileSets.Add"
12991: ps2 = doc.ProfileSets.Add()
12992: stepName = "ps2.Profiles.Add"
12993: profile3 = ps2.Profiles.Add(plane1)
12994: stepName = "profile3.Lines2d.AddBy2Points"
12995: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
12996: stepName = "profile3.Lines2d.AddBy2Points"
12997: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
12998: stepName = "profile3.Lines2d.AddBy2Points"
12999: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
13000: stepName = "profile3.Lines2d.AddBy2Points"
13001: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
13002: stepName = "profile3.Relations2d.AddKeypoint"
13003: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
13004: stepName = "profile3.Relations2d.AddKeypoint"
13005: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
13006: stepName = "profile3.Relations2d.AddKeypoint"
13007: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
13008: stepName = "profile3.Relations2d.AddKeypoint"
13009: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
13010: stepName = "profile3.Relations2d.AddFix"
13011: profile3.Relations2d.AddFix(line4)
13012: stepName = "profile3.Relations2d.AddFix"
13013: profile3.Relations2d.AddFix(line6)
13014: stepName = "profile3.Dimensions.Constraint"
13015: profile3.Dimensions.Constraint = False
13016: stepName = "profile3.Dimensions.AddLength"
13017: dimension8 = profile3.Dimensions.AddLength(line4)
13018: stepName = "profile3.Dimensions.AddLength"
13019: dimension9 = profile3.Dimensions.AddLength(line5)
13020: stepName = "profile3.End"
13021: validation10 = profile3.[End](12)
13022: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
13023: stepName = "profile3.Visible"
13024: profile3.Visible = False
13025: stepName = "helpers.BodyVolume"
13026: volume11 = BodyVolume(doc)
13027: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
13028: array283 = TypedArray("Profile", New Object() {profile3})
13029: model = doc.Models.AddFiniteExtrudedProtrusion(1, array283, PlaneSide(plane1, 2, 2), 0.01)
13030: stepName = "helpers.CheckFeature"
13031: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
13032: stepName = "model.ExtrudedProtrusions.Item"
13033: feature12 = model.ExtrudedProtrusions.Item(1)
13034: stepName = "helpers.EdgeAt"
13035: edge13 = EdgeAt(model, 0.01, 0.0, 0.01, 1)
13036: stepName = "helpers.BodyVolume"
13037: volume15 = BodyVolume(doc)
13038: stepName = "model.Chamfers.AddEqualSetback"
13039: array284 = TypedArray("Edge", New Object() {edge13})
13040: chamfer14 = model.Chamfers.AddEqualSetback(1, array284, 0.001)
13041: stepName = "helpers.CheckFeature"
13042: CheckFeature(doc, chamfer14, volume15, "change", "model.Chamfers.AddEqualSetback", False)
13043: stepName = "helpers.EdgeAt"
13044: edge16 = EdgeAt(model, 0.01, 0.015, 0.005, 2)
13045: stepName = "helpers.BodyVolume"
13046: volume18 = BodyVolume(doc)
13047: stepName = "model.Rounds.Add"
13048: array285 = TypedArray("Edge", New Object() {edge16})
13049: array286 = TypedArray("Double", New Object() {0.002})
13050: round17 = model.Rounds.Add(1, array285, array286)
13051: stepName = "helpers.CheckFeature"
13052: CheckFeature(doc, round17, volume18, "change", "model.Rounds.Add", False)
            Case "X15b"
13054: stepName = "helpers.BasePlane"
13055: plane1 = BasePlane(doc, "XY")
13056: stepName = "doc.ProfileSets.Add"
13057: ps2 = doc.ProfileSets.Add()
13058: stepName = "ps2.Profiles.Add"
13059: profile3 = ps2.Profiles.Add(plane1)
13060: stepName = "profile3.Lines2d.AddBy2Points"
13061: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
13062: stepName = "profile3.Lines2d.AddBy2Points"
13063: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
13064: stepName = "profile3.Lines2d.AddBy2Points"
13065: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
13066: stepName = "profile3.Lines2d.AddBy2Points"
13067: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
13068: stepName = "profile3.Relations2d.AddKeypoint"
13069: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
13070: stepName = "profile3.Relations2d.AddKeypoint"
13071: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
13072: stepName = "profile3.Relations2d.AddKeypoint"
13073: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
13074: stepName = "profile3.Relations2d.AddKeypoint"
13075: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
13076: stepName = "profile3.Relations2d.AddFix"
13077: profile3.Relations2d.AddFix(line4)
13078: stepName = "profile3.Relations2d.AddFix"
13079: profile3.Relations2d.AddFix(line6)
13080: stepName = "profile3.Dimensions.Constraint"
13081: profile3.Dimensions.Constraint = False
13082: stepName = "profile3.Dimensions.AddLength"
13083: dimension8 = profile3.Dimensions.AddLength(line4)
13084: stepName = "profile3.Dimensions.AddLength"
13085: dimension9 = profile3.Dimensions.AddLength(line5)
13086: stepName = "profile3.End"
13087: validation10 = profile3.[End](12)
13088: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
13089: stepName = "profile3.Visible"
13090: profile3.Visible = False
13091: stepName = "helpers.BodyVolume"
13092: volume11 = BodyVolume(doc)
13093: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
13094: array287 = TypedArray("Profile", New Object() {profile3})
13095: model = doc.Models.AddFiniteExtrudedProtrusion(1, array287, PlaneSide(plane1, 2, 2), 0.01)
13096: stepName = "helpers.CheckFeature"
13097: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
13098: stepName = "model.ExtrudedProtrusions.Item"
13099: feature12 = model.ExtrudedProtrusions.Item(1)
13100: stepName = "helpers.EdgeAt"
13101: edge13 = EdgeAt(model, 0.01, 0.015, 0.005, 2)
13102: stepName = "helpers.BodyVolume"
13103: volume15 = BodyVolume(doc)
13104: stepName = "model.Rounds.Add"
13105: array288 = TypedArray("Edge", New Object() {edge13})
13106: array289 = TypedArray("Double", New Object() {0.002})
13107: round14 = model.Rounds.Add(1, array288, array289)
13108: stepName = "helpers.CheckFeature"
13109: CheckFeature(doc, round14, volume15, "change", "model.Rounds.Add", False)
            Case "E01a"
13111: stepName = "helpers.BasePlane"
13112: plane1 = BasePlane(doc, "XY")
13113: stepName = "doc.RefPlanes.AddParallelByDistance"
13114: plane2 = doc.RefPlanes.AddParallelByDistance(plane1, 0.012, PlaneSide(plane1, 2, 2))
13115: stepName = "helpers.BasePlane"
13116: plane3 = BasePlane(doc, "XY")
13117: stepName = "doc.RefPlanes.AddParallelByDistance"
13118: plane4 = doc.RefPlanes.AddParallelByDistance(plane3, 0.003, PlaneSide(plane3, 2, 1))
13119: stepName = "helpers.BasePlane"
13120: plane5 = BasePlane(doc, "XY")
13121: stepName = "doc.ProfileSets.Add"
13122: ps6 = doc.ProfileSets.Add()
13123: stepName = "ps6.Profiles.Add"
13124: profile7 = ps6.Profiles.Add(plane5)
13125: stepName = "profile7.Lines2d.AddBy2Points"
13126: line8 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, -0.01, -0.015, 0.0, 0), Coordinate(profile7, -0.01, -0.015, 0.0, 1), Coordinate(profile7, 0.01, -0.015, 0.0, 0), Coordinate(profile7, 0.01, -0.015, 0.0, 1))
13127: stepName = "profile7.Lines2d.AddBy2Points"
13128: line9 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, 0.01, -0.015, 0.0, 0), Coordinate(profile7, 0.01, -0.015, 0.0, 1), Coordinate(profile7, 0.01, 0.015, 0.0, 0), Coordinate(profile7, 0.01, 0.015, 0.0, 1))
13129: stepName = "profile7.Lines2d.AddBy2Points"
13130: line10 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, 0.01, 0.015, 0.0, 0), Coordinate(profile7, 0.01, 0.015, 0.0, 1), Coordinate(profile7, -0.01, 0.015, 0.0, 0), Coordinate(profile7, -0.01, 0.015, 0.0, 1))
13131: stepName = "profile7.Lines2d.AddBy2Points"
13132: line11 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, -0.01, 0.015, 0.0, 0), Coordinate(profile7, -0.01, 0.015, 0.0, 1), Coordinate(profile7, -0.01, -0.015, 0.0, 0), Coordinate(profile7, -0.01, -0.015, 0.0, 1))
13133: stepName = "profile7.Relations2d.AddKeypoint"
13134: profile7.Relations2d.AddKeypoint(line8, 1, line9, 0)
13135: stepName = "profile7.Relations2d.AddKeypoint"
13136: profile7.Relations2d.AddKeypoint(line9, 1, line10, 0)
13137: stepName = "profile7.Relations2d.AddKeypoint"
13138: profile7.Relations2d.AddKeypoint(line10, 1, line11, 0)
13139: stepName = "profile7.Relations2d.AddKeypoint"
13140: profile7.Relations2d.AddKeypoint(line11, 1, line8, 0)
13141: stepName = "profile7.Relations2d.AddFix"
13142: profile7.Relations2d.AddFix(line8)
13143: stepName = "profile7.Relations2d.AddFix"
13144: profile7.Relations2d.AddFix(line10)
13145: stepName = "profile7.Dimensions.Constraint"
13146: profile7.Dimensions.Constraint = False
13147: stepName = "profile7.Dimensions.AddLength"
13148: dimension12 = profile7.Dimensions.AddLength(line8)
13149: stepName = "profile7.Dimensions.AddLength"
13150: dimension13 = profile7.Dimensions.AddLength(line9)
13151: stepName = "profile7.End"
13152: validation14 = profile7.[End](12)
13153: If CInt(validation14) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation14))
13154: stepName = "profile7.Visible"
13155: profile7.Visible = False
13156: stepName = "helpers.BodyVolume"
13157: volume15 = BodyVolume(doc)
13158: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
13159: array290 = TypedArray("Profile", New Object() {profile7})
13160: model = doc.Models.AddFiniteExtrudedProtrusion(1, array290, PlaneSide(plane5, 2, 2), 0.01)
13161: stepName = "helpers.CheckFeature"
13162: CheckFeature(doc, model, volume15, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
13163: stepName = "model.ExtrudedProtrusions.Item"
13164: feature16 = model.ExtrudedProtrusions.Item(1)
            Case "E01b"
13166: stepName = "helpers.BasePlane"
13167: plane1 = BasePlane(doc, "XY")
13168: stepName = "doc.RefPlanes.AddParallelByDistance"
13169: plane2 = doc.RefPlanes.AddParallelByDistance(plane1, 0.012, PlaneSide(plane1, 2, 2))
13170: stepName = "helpers.BasePlane"
13171: plane3 = BasePlane(doc, "XY")
13172: stepName = "doc.RefPlanes.AddParallelByDistance"
13173: plane4 = doc.RefPlanes.AddParallelByDistance(plane3, 0.003, PlaneSide(plane3, 2, 1))
13174: stepName = "helpers.BasePlane"
13175: plane5 = BasePlane(doc, "XY")
13176: stepName = "doc.ProfileSets.Add"
13177: ps6 = doc.ProfileSets.Add()
13178: stepName = "ps6.Profiles.Add"
13179: profile7 = ps6.Profiles.Add(plane5)
13180: stepName = "profile7.Lines2d.AddBy2Points"
13181: line8 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, -0.01, -0.015, 0.0, 0), Coordinate(profile7, -0.01, -0.015, 0.0, 1), Coordinate(profile7, 0.01, -0.015, 0.0, 0), Coordinate(profile7, 0.01, -0.015, 0.0, 1))
13182: stepName = "profile7.Lines2d.AddBy2Points"
13183: line9 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, 0.01, -0.015, 0.0, 0), Coordinate(profile7, 0.01, -0.015, 0.0, 1), Coordinate(profile7, 0.01, 0.015, 0.0, 0), Coordinate(profile7, 0.01, 0.015, 0.0, 1))
13184: stepName = "profile7.Lines2d.AddBy2Points"
13185: line10 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, 0.01, 0.015, 0.0, 0), Coordinate(profile7, 0.01, 0.015, 0.0, 1), Coordinate(profile7, -0.01, 0.015, 0.0, 0), Coordinate(profile7, -0.01, 0.015, 0.0, 1))
13186: stepName = "profile7.Lines2d.AddBy2Points"
13187: line11 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, -0.01, 0.015, 0.0, 0), Coordinate(profile7, -0.01, 0.015, 0.0, 1), Coordinate(profile7, -0.01, -0.015, 0.0, 0), Coordinate(profile7, -0.01, -0.015, 0.0, 1))
13188: stepName = "profile7.Relations2d.AddKeypoint"
13189: profile7.Relations2d.AddKeypoint(line8, 1, line9, 0)
13190: stepName = "profile7.Relations2d.AddKeypoint"
13191: profile7.Relations2d.AddKeypoint(line9, 1, line10, 0)
13192: stepName = "profile7.Relations2d.AddKeypoint"
13193: profile7.Relations2d.AddKeypoint(line10, 1, line11, 0)
13194: stepName = "profile7.Relations2d.AddKeypoint"
13195: profile7.Relations2d.AddKeypoint(line11, 1, line8, 0)
13196: stepName = "profile7.Relations2d.AddFix"
13197: profile7.Relations2d.AddFix(line8)
13198: stepName = "profile7.Relations2d.AddFix"
13199: profile7.Relations2d.AddFix(line10)
13200: stepName = "profile7.Dimensions.Constraint"
13201: profile7.Dimensions.Constraint = False
13202: stepName = "profile7.Dimensions.AddLength"
13203: dimension12 = profile7.Dimensions.AddLength(line8)
13204: stepName = "profile7.Dimensions.AddLength"
13205: dimension13 = profile7.Dimensions.AddLength(line9)
13206: stepName = "profile7.End"
13207: validation14 = profile7.[End](12)
13208: If CInt(validation14) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation14))
13209: stepName = "profile7.Visible"
13210: profile7.Visible = False
13211: stepName = "helpers.BodyVolume"
13212: volume15 = BodyVolume(doc)
13213: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
13214: array291 = TypedArray("Profile", New Object() {profile7})
13215: model = doc.Models.AddFiniteExtrudedProtrusion(1, array291, PlaneSide(plane5, 2, 3), 0.01)
13216: stepName = "helpers.CheckFeature"
13217: CheckFeature(doc, model, volume15, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
13218: stepName = "model.ExtrudedProtrusions.Item"
13219: feature16 = model.ExtrudedProtrusions.Item(1)
            Case "E01c"
13221: stepName = "helpers.BasePlane"
13222: plane1 = BasePlane(doc, "XY")
13223: stepName = "doc.RefPlanes.AddParallelByDistance"
13224: plane2 = doc.RefPlanes.AddParallelByDistance(plane1, 0.012, PlaneSide(plane1, 2, 2))
13225: stepName = "helpers.BasePlane"
13226: plane3 = BasePlane(doc, "XY")
13227: stepName = "doc.RefPlanes.AddParallelByDistance"
13228: plane4 = doc.RefPlanes.AddParallelByDistance(plane3, 0.003, PlaneSide(plane3, 2, 1))
13229: stepName = "helpers.BasePlane"
13230: plane5 = BasePlane(doc, "XY")
13231: stepName = "doc.ProfileSets.Add"
13232: ps6 = doc.ProfileSets.Add()
13233: stepName = "ps6.Profiles.Add"
13234: profile7 = ps6.Profiles.Add(plane5)
13235: stepName = "profile7.Lines2d.AddBy2Points"
13236: line8 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, -0.01, -0.015, 0.0, 0), Coordinate(profile7, -0.01, -0.015, 0.0, 1), Coordinate(profile7, 0.01, -0.015, 0.0, 0), Coordinate(profile7, 0.01, -0.015, 0.0, 1))
13237: stepName = "profile7.Lines2d.AddBy2Points"
13238: line9 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, 0.01, -0.015, 0.0, 0), Coordinate(profile7, 0.01, -0.015, 0.0, 1), Coordinate(profile7, 0.01, 0.015, 0.0, 0), Coordinate(profile7, 0.01, 0.015, 0.0, 1))
13239: stepName = "profile7.Lines2d.AddBy2Points"
13240: line10 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, 0.01, 0.015, 0.0, 0), Coordinate(profile7, 0.01, 0.015, 0.0, 1), Coordinate(profile7, -0.01, 0.015, 0.0, 0), Coordinate(profile7, -0.01, 0.015, 0.0, 1))
13241: stepName = "profile7.Lines2d.AddBy2Points"
13242: line11 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, -0.01, 0.015, 0.0, 0), Coordinate(profile7, -0.01, 0.015, 0.0, 1), Coordinate(profile7, -0.01, -0.015, 0.0, 0), Coordinate(profile7, -0.01, -0.015, 0.0, 1))
13243: stepName = "profile7.Relations2d.AddKeypoint"
13244: profile7.Relations2d.AddKeypoint(line8, 1, line9, 0)
13245: stepName = "profile7.Relations2d.AddKeypoint"
13246: profile7.Relations2d.AddKeypoint(line9, 1, line10, 0)
13247: stepName = "profile7.Relations2d.AddKeypoint"
13248: profile7.Relations2d.AddKeypoint(line10, 1, line11, 0)
13249: stepName = "profile7.Relations2d.AddKeypoint"
13250: profile7.Relations2d.AddKeypoint(line11, 1, line8, 0)
13251: stepName = "profile7.Relations2d.AddFix"
13252: profile7.Relations2d.AddFix(line8)
13253: stepName = "profile7.Relations2d.AddFix"
13254: profile7.Relations2d.AddFix(line10)
13255: stepName = "profile7.Dimensions.Constraint"
13256: profile7.Dimensions.Constraint = False
13257: stepName = "profile7.Dimensions.AddLength"
13258: dimension12 = profile7.Dimensions.AddLength(line8)
13259: stepName = "profile7.Dimensions.AddLength"
13260: dimension13 = profile7.Dimensions.AddLength(line9)
13261: stepName = "profile7.End"
13262: validation14 = profile7.[End](12)
13263: If CInt(validation14) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation14))
13264: stepName = "profile7.Visible"
13265: profile7.Visible = False
13266: stepName = "helpers.BodyVolume"
13267: volume15 = BodyVolume(doc)
13268: stepName = "helpers.ExtrudeTwoSided"
13269: model = ExtrudeTwoSided(doc, profile7, 0.01, 0.004)
13270: stepName = "helpers.CheckFeature"
13271: CheckFeature(doc, model, volume15, "add", "two-sided extrusion", True)
13272: stepName = "model.ExtrudedProtrusions.Item"
13273: feature16 = model.ExtrudedProtrusions.Item(1)
            Case "E01d"
13275: stepName = "helpers.BasePlane"
13276: plane1 = BasePlane(doc, "XY")
13277: stepName = "doc.RefPlanes.AddParallelByDistance"
13278: plane2 = doc.RefPlanes.AddParallelByDistance(plane1, 0.012, PlaneSide(plane1, 2, 2))
13279: stepName = "helpers.BasePlane"
13280: plane3 = BasePlane(doc, "XY")
13281: stepName = "doc.RefPlanes.AddParallelByDistance"
13282: plane4 = doc.RefPlanes.AddParallelByDistance(plane3, 0.003, PlaneSide(plane3, 2, 1))
13283: stepName = "helpers.BasePlane"
13284: plane5 = BasePlane(doc, "XY")
13285: stepName = "doc.ProfileSets.Add"
13286: ps6 = doc.ProfileSets.Add()
13287: stepName = "ps6.Profiles.Add"
13288: profile7 = ps6.Profiles.Add(plane5)
13289: stepName = "profile7.Lines2d.AddBy2Points"
13290: line8 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, -0.01, -0.015, 0.0, 0), Coordinate(profile7, -0.01, -0.015, 0.0, 1), Coordinate(profile7, 0.01, -0.015, 0.0, 0), Coordinate(profile7, 0.01, -0.015, 0.0, 1))
13291: stepName = "profile7.Lines2d.AddBy2Points"
13292: line9 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, 0.01, -0.015, 0.0, 0), Coordinate(profile7, 0.01, -0.015, 0.0, 1), Coordinate(profile7, 0.01, 0.015, 0.0, 0), Coordinate(profile7, 0.01, 0.015, 0.0, 1))
13293: stepName = "profile7.Lines2d.AddBy2Points"
13294: line10 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, 0.01, 0.015, 0.0, 0), Coordinate(profile7, 0.01, 0.015, 0.0, 1), Coordinate(profile7, -0.01, 0.015, 0.0, 0), Coordinate(profile7, -0.01, 0.015, 0.0, 1))
13295: stepName = "profile7.Lines2d.AddBy2Points"
13296: line11 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, -0.01, 0.015, 0.0, 0), Coordinate(profile7, -0.01, 0.015, 0.0, 1), Coordinate(profile7, -0.01, -0.015, 0.0, 0), Coordinate(profile7, -0.01, -0.015, 0.0, 1))
13297: stepName = "profile7.Relations2d.AddKeypoint"
13298: profile7.Relations2d.AddKeypoint(line8, 1, line9, 0)
13299: stepName = "profile7.Relations2d.AddKeypoint"
13300: profile7.Relations2d.AddKeypoint(line9, 1, line10, 0)
13301: stepName = "profile7.Relations2d.AddKeypoint"
13302: profile7.Relations2d.AddKeypoint(line10, 1, line11, 0)
13303: stepName = "profile7.Relations2d.AddKeypoint"
13304: profile7.Relations2d.AddKeypoint(line11, 1, line8, 0)
13305: stepName = "profile7.Relations2d.AddFix"
13306: profile7.Relations2d.AddFix(line8)
13307: stepName = "profile7.Relations2d.AddFix"
13308: profile7.Relations2d.AddFix(line10)
13309: stepName = "profile7.Dimensions.Constraint"
13310: profile7.Dimensions.Constraint = False
13311: stepName = "profile7.Dimensions.AddLength"
13312: dimension12 = profile7.Dimensions.AddLength(line8)
13313: stepName = "profile7.Dimensions.AddLength"
13314: dimension13 = profile7.Dimensions.AddLength(line9)
13315: stepName = "profile7.End"
13316: validation14 = profile7.[End](12)
13317: If CInt(validation14) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation14))
13318: stepName = "profile7.Visible"
13319: profile7.Visible = False
13320: stepName = "helpers.BasePlane"
13321: plane15 = BasePlane(doc, "XY")
13322: stepName = "doc.RefPlanes.AddParallelByDistance"
13323: plane16 = doc.RefPlanes.AddParallelByDistance(plane15, 0.012, PlaneSide(plane15, 2, 2))
13324: stepName = "helpers.BodyVolume"
13325: volume17 = BodyVolume(doc)
13326: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
13327: array292 = TypedArray("Profile", New Object() {profile7})
13328: model = doc.Models.AddFiniteExtrudedProtrusion(1, array292, PlaneSide(plane5, 2, 2), 0.01, System.Reflection.Missing.Value, System.Reflection.Missing.Value, plane5, plane16)
13329: stepName = "helpers.CheckFeature"
13330: CheckFeature(doc, model, volume17, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
13331: stepName = "model.ExtrudedProtrusions.Item"
13332: feature18 = model.ExtrudedProtrusions.Item(1)
            Case "E01e"
13334: stepName = "helpers.BasePlane"
13335: plane1 = BasePlane(doc, "XY")
13336: stepName = "doc.RefPlanes.AddParallelByDistance"
13337: plane2 = doc.RefPlanes.AddParallelByDistance(plane1, 0.012, PlaneSide(plane1, 2, 2))
13338: stepName = "helpers.BasePlane"
13339: plane3 = BasePlane(doc, "XY")
13340: stepName = "doc.RefPlanes.AddParallelByDistance"
13341: plane4 = doc.RefPlanes.AddParallelByDistance(plane3, 0.003, PlaneSide(plane3, 2, 1))
13342: stepName = "helpers.BasePlane"
13343: plane5 = BasePlane(doc, "XY")
13344: stepName = "doc.ProfileSets.Add"
13345: ps6 = doc.ProfileSets.Add()
13346: stepName = "ps6.Profiles.Add"
13347: profile7 = ps6.Profiles.Add(plane5)
13348: stepName = "profile7.Lines2d.AddBy2Points"
13349: line8 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, -0.01, -0.015, 0.0, 0), Coordinate(profile7, -0.01, -0.015, 0.0, 1), Coordinate(profile7, 0.01, -0.015, 0.0, 0), Coordinate(profile7, 0.01, -0.015, 0.0, 1))
13350: stepName = "profile7.Lines2d.AddBy2Points"
13351: line9 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, 0.01, -0.015, 0.0, 0), Coordinate(profile7, 0.01, -0.015, 0.0, 1), Coordinate(profile7, 0.01, 0.015, 0.0, 0), Coordinate(profile7, 0.01, 0.015, 0.0, 1))
13352: stepName = "profile7.Lines2d.AddBy2Points"
13353: line10 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, 0.01, 0.015, 0.0, 0), Coordinate(profile7, 0.01, 0.015, 0.0, 1), Coordinate(profile7, -0.01, 0.015, 0.0, 0), Coordinate(profile7, -0.01, 0.015, 0.0, 1))
13354: stepName = "profile7.Lines2d.AddBy2Points"
13355: line11 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, -0.01, 0.015, 0.0, 0), Coordinate(profile7, -0.01, 0.015, 0.0, 1), Coordinate(profile7, -0.01, -0.015, 0.0, 0), Coordinate(profile7, -0.01, -0.015, 0.0, 1))
13356: stepName = "profile7.Relations2d.AddKeypoint"
13357: profile7.Relations2d.AddKeypoint(line8, 1, line9, 0)
13358: stepName = "profile7.Relations2d.AddKeypoint"
13359: profile7.Relations2d.AddKeypoint(line9, 1, line10, 0)
13360: stepName = "profile7.Relations2d.AddKeypoint"
13361: profile7.Relations2d.AddKeypoint(line10, 1, line11, 0)
13362: stepName = "profile7.Relations2d.AddKeypoint"
13363: profile7.Relations2d.AddKeypoint(line11, 1, line8, 0)
13364: stepName = "profile7.Relations2d.AddFix"
13365: profile7.Relations2d.AddFix(line8)
13366: stepName = "profile7.Relations2d.AddFix"
13367: profile7.Relations2d.AddFix(line10)
13368: stepName = "profile7.Dimensions.Constraint"
13369: profile7.Dimensions.Constraint = False
13370: stepName = "profile7.Dimensions.AddLength"
13371: dimension12 = profile7.Dimensions.AddLength(line8)
13372: stepName = "profile7.Dimensions.AddLength"
13373: dimension13 = profile7.Dimensions.AddLength(line9)
13374: stepName = "profile7.End"
13375: validation14 = profile7.[End](12)
13376: If CInt(validation14) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation14))
13377: stepName = "profile7.Visible"
13378: profile7.Visible = False
13379: stepName = "helpers.BasePlane"
13380: plane15 = BasePlane(doc, "XY")
13381: stepName = "doc.RefPlanes.AddParallelByDistance"
13382: plane16 = doc.RefPlanes.AddParallelByDistance(plane15, 0.012, PlaneSide(plane15, 2, 2))
13383: stepName = "helpers.BasePlane"
13384: plane17 = BasePlane(doc, "XY")
13385: stepName = "doc.RefPlanes.AddParallelByDistance"
13386: plane18 = doc.RefPlanes.AddParallelByDistance(plane17, 0.003, PlaneSide(plane17, 2, 1))
13387: stepName = "helpers.BodyVolume"
13388: volume19 = BodyVolume(doc)
13389: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
13390: array293 = TypedArray("Profile", New Object() {profile7})
13391: model = doc.Models.AddFiniteExtrudedProtrusion(1, array293, PlaneSide(plane5, 2, 2), 0.01, System.Reflection.Missing.Value, System.Reflection.Missing.Value, plane18, plane16)
13392: stepName = "helpers.CheckFeature"
13393: CheckFeature(doc, model, volume19, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
13394: stepName = "model.ExtrudedProtrusions.Item"
13395: feature20 = model.ExtrudedProtrusions.Item(1)
            Case "E01f"
13397: stepName = "helpers.BasePlane"
13398: plane1 = BasePlane(doc, "XY")
13399: stepName = "doc.RefPlanes.AddParallelByDistance"
13400: plane2 = doc.RefPlanes.AddParallelByDistance(plane1, 0.012, PlaneSide(plane1, 2, 2))
13401: stepName = "helpers.BasePlane"
13402: plane3 = BasePlane(doc, "XY")
13403: stepName = "doc.RefPlanes.AddParallelByDistance"
13404: plane4 = doc.RefPlanes.AddParallelByDistance(plane3, 0.003, PlaneSide(plane3, 2, 1))
13405: stepName = "helpers.BasePlane"
13406: plane5 = BasePlane(doc, "XY")
13407: stepName = "doc.ProfileSets.Add"
13408: ps6 = doc.ProfileSets.Add()
13409: stepName = "ps6.Profiles.Add"
13410: profile7 = ps6.Profiles.Add(plane5)
13411: stepName = "profile7.Lines2d.AddBy2Points"
13412: line8 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, -0.01, -0.015, 0.0, 0), Coordinate(profile7, -0.01, -0.015, 0.0, 1), Coordinate(profile7, 0.01, -0.015, 0.0, 0), Coordinate(profile7, 0.01, -0.015, 0.0, 1))
13413: stepName = "profile7.Lines2d.AddBy2Points"
13414: line9 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, 0.01, -0.015, 0.0, 0), Coordinate(profile7, 0.01, -0.015, 0.0, 1), Coordinate(profile7, 0.01, 0.015, 0.0, 0), Coordinate(profile7, 0.01, 0.015, 0.0, 1))
13415: stepName = "profile7.Lines2d.AddBy2Points"
13416: line10 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, 0.01, 0.015, 0.0, 0), Coordinate(profile7, 0.01, 0.015, 0.0, 1), Coordinate(profile7, -0.01, 0.015, 0.0, 0), Coordinate(profile7, -0.01, 0.015, 0.0, 1))
13417: stepName = "profile7.Lines2d.AddBy2Points"
13418: line11 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, -0.01, 0.015, 0.0, 0), Coordinate(profile7, -0.01, 0.015, 0.0, 1), Coordinate(profile7, -0.01, -0.015, 0.0, 0), Coordinate(profile7, -0.01, -0.015, 0.0, 1))
13419: stepName = "profile7.Relations2d.AddKeypoint"
13420: profile7.Relations2d.AddKeypoint(line8, 1, line9, 0)
13421: stepName = "profile7.Relations2d.AddKeypoint"
13422: profile7.Relations2d.AddKeypoint(line9, 1, line10, 0)
13423: stepName = "profile7.Relations2d.AddKeypoint"
13424: profile7.Relations2d.AddKeypoint(line10, 1, line11, 0)
13425: stepName = "profile7.Relations2d.AddKeypoint"
13426: profile7.Relations2d.AddKeypoint(line11, 1, line8, 0)
13427: stepName = "profile7.Relations2d.AddFix"
13428: profile7.Relations2d.AddFix(line8)
13429: stepName = "profile7.Relations2d.AddFix"
13430: profile7.Relations2d.AddFix(line10)
13431: stepName = "profile7.Dimensions.Constraint"
13432: profile7.Dimensions.Constraint = False
13433: stepName = "profile7.Dimensions.AddLength"
13434: dimension12 = profile7.Dimensions.AddLength(line8)
13435: stepName = "profile7.Dimensions.AddLength"
13436: dimension13 = profile7.Dimensions.AddLength(line9)
13437: stepName = "profile7.End"
13438: validation14 = profile7.[End](12)
13439: If CInt(validation14) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation14))
13440: stepName = "profile7.Visible"
13441: profile7.Visible = False
13442: stepName = "helpers.BodyVolume"
13443: volume15 = BodyVolume(doc)
13444: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
13445: array294 = TypedArray("Profile", New Object() {profile7})
13446: model = doc.Models.AddFiniteExtrudedProtrusion(1, array294, PlaneSide(plane5, 2, 2), 0.01)
13447: stepName = "helpers.CheckFeature"
13448: CheckFeature(doc, model, volume15, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
13449: stepName = "model.ExtrudedProtrusions.Item"
13450: feature16 = model.ExtrudedProtrusions.Item(1)
13451: stepName = "helpers.BodyVolume"
13452: volume17 = BodyVolume(doc)
13453: stepName = "helpers.TaperExtrusion"
13454: TaperExtrusion(doc, feature16, 0.08726646259971647, True)
13455: stepName = "helpers.CheckFeature"
13456: CheckFeature(doc, model, volume17, "change", "taper", True)
            Case "E02a"
13458: stepName = "helpers.BasePlane"
13459: plane1 = BasePlane(doc, "XY")
13460: stepName = "doc.ProfileSets.Add"
13461: ps2 = doc.ProfileSets.Add()
13462: stepName = "ps2.Profiles.Add"
13463: profile3 = ps2.Profiles.Add(plane1)
13464: stepName = "profile3.Lines2d.AddBy2Points"
13465: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
13466: stepName = "profile3.Lines2d.AddBy2Points"
13467: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
13468: stepName = "profile3.Lines2d.AddBy2Points"
13469: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
13470: stepName = "profile3.Lines2d.AddBy2Points"
13471: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
13472: stepName = "profile3.Relations2d.AddKeypoint"
13473: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
13474: stepName = "profile3.Relations2d.AddKeypoint"
13475: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
13476: stepName = "profile3.Relations2d.AddKeypoint"
13477: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
13478: stepName = "profile3.Relations2d.AddKeypoint"
13479: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
13480: stepName = "profile3.Relations2d.AddFix"
13481: profile3.Relations2d.AddFix(line4)
13482: stepName = "profile3.Relations2d.AddFix"
13483: profile3.Relations2d.AddFix(line6)
13484: stepName = "profile3.Dimensions.Constraint"
13485: profile3.Dimensions.Constraint = False
13486: stepName = "profile3.Dimensions.AddLength"
13487: dimension8 = profile3.Dimensions.AddLength(line4)
13488: stepName = "profile3.Dimensions.AddLength"
13489: dimension9 = profile3.Dimensions.AddLength(line5)
13490: stepName = "profile3.End"
13491: validation10 = profile3.[End](12)
13492: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
13493: stepName = "profile3.Visible"
13494: profile3.Visible = False
13495: stepName = "helpers.BodyVolume"
13496: volume11 = BodyVolume(doc)
13497: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
13498: array295 = TypedArray("Profile", New Object() {profile3})
13499: model = doc.Models.AddFiniteExtrudedProtrusion(1, array295, PlaneSide(plane1, 2, 2), 0.01)
13500: stepName = "helpers.CheckFeature"
13501: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
13502: stepName = "model.ExtrudedProtrusions.Item"
13503: feature12 = model.ExtrudedProtrusions.Item(1)
13504: stepName = "helpers.BasePlane"
13505: plane13 = BasePlane(doc, "XY")
13506: stepName = "doc.ProfileSets.Add"
13507: ps14 = doc.ProfileSets.Add()
13508: stepName = "ps14.Profiles.Add"
13509: profile15 = ps14.Profiles.Add(plane13)
13510: stepName = "profile15.Circles2d.AddByCenterRadius"
13511: circle16 = profile15.Circles2d.AddByCenterRadius(Coordinate(profile15, 0.0, 0.0, 0.0, 0), Coordinate(profile15, 0.0, 0.0, 0.0, 1), 0.008)
13512: stepName = "profile15.Relations2d.AddFix"
13513: profile15.Relations2d.AddFix(circle16)
13514: stepName = "profile15.Dimensions.Constraint"
13515: profile15.Dimensions.Constraint = False
13516: stepName = "profile15.Dimensions.AddCircularDiameter"
13517: dimension17 = profile15.Dimensions.AddCircularDiameter(circle16)
13518: stepName = "profile15.End"
13519: validation18 = profile15.[End](12)
13520: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
13521: stepName = "profile15.Visible"
13522: profile15.Visible = False
13523: stepName = "helpers.NewBody"
13524: NewBody(doc, "Body3")
13525: stepName = "helpers.BodyVolume"
13526: volume19 = BodyVolume(doc)
13527: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
13528: array296 = TypedArray("Profile", New Object() {profile15})
13529: model = doc.Models.AddFiniteExtrudedProtrusion(1, array296, PlaneSide(plane13, 2, 2), 0.015)
13530: stepName = "helpers.CheckFeature"
13531: CheckFeature(doc, model, volume19, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
            Case "E02b"
13533: stepName = "helpers.BasePlane"
13534: plane1 = BasePlane(doc, "XY")
13535: stepName = "doc.ProfileSets.Add"
13536: ps2 = doc.ProfileSets.Add()
13537: stepName = "ps2.Profiles.Add"
13538: profile3 = ps2.Profiles.Add(plane1)
13539: stepName = "profile3.Lines2d.AddBy2Points"
13540: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
13541: stepName = "profile3.Lines2d.AddBy2Points"
13542: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
13543: stepName = "profile3.Lines2d.AddBy2Points"
13544: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
13545: stepName = "profile3.Lines2d.AddBy2Points"
13546: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
13547: stepName = "profile3.Relations2d.AddKeypoint"
13548: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
13549: stepName = "profile3.Relations2d.AddKeypoint"
13550: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
13551: stepName = "profile3.Relations2d.AddKeypoint"
13552: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
13553: stepName = "profile3.Relations2d.AddKeypoint"
13554: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
13555: stepName = "profile3.Relations2d.AddFix"
13556: profile3.Relations2d.AddFix(line4)
13557: stepName = "profile3.Relations2d.AddFix"
13558: profile3.Relations2d.AddFix(line6)
13559: stepName = "profile3.Dimensions.Constraint"
13560: profile3.Dimensions.Constraint = False
13561: stepName = "profile3.Dimensions.AddLength"
13562: dimension8 = profile3.Dimensions.AddLength(line4)
13563: stepName = "profile3.Dimensions.AddLength"
13564: dimension9 = profile3.Dimensions.AddLength(line5)
13565: stepName = "profile3.End"
13566: validation10 = profile3.[End](12)
13567: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
13568: stepName = "profile3.Visible"
13569: profile3.Visible = False
13570: stepName = "helpers.BodyVolume"
13571: volume11 = BodyVolume(doc)
13572: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
13573: array297 = TypedArray("Profile", New Object() {profile3})
13574: model = doc.Models.AddFiniteExtrudedProtrusion(1, array297, PlaneSide(plane1, 2, 2), 0.01)
13575: stepName = "helpers.CheckFeature"
13576: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
13577: stepName = "model.ExtrudedProtrusions.Item"
13578: feature12 = model.ExtrudedProtrusions.Item(1)
13579: stepName = "helpers.BasePlane"
13580: plane13 = BasePlane(doc, "XY")
13581: stepName = "doc.ProfileSets.Add"
13582: ps14 = doc.ProfileSets.Add()
13583: stepName = "ps14.Profiles.Add"
13584: profile15 = ps14.Profiles.Add(plane13)
13585: stepName = "profile15.Circles2d.AddByCenterRadius"
13586: circle16 = profile15.Circles2d.AddByCenterRadius(Coordinate(profile15, 0.0, 0.0, 0.0, 0), Coordinate(profile15, 0.0, 0.0, 0.0, 1), 0.008)
13587: stepName = "profile15.Relations2d.AddFix"
13588: profile15.Relations2d.AddFix(circle16)
13589: stepName = "profile15.Dimensions.Constraint"
13590: profile15.Dimensions.Constraint = False
13591: stepName = "profile15.Dimensions.AddCircularDiameter"
13592: dimension17 = profile15.Dimensions.AddCircularDiameter(circle16)
13593: stepName = "profile15.End"
13594: validation18 = profile15.[End](12)
13595: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
13596: stepName = "profile15.Visible"
13597: profile15.Visible = False
13598: stepName = "helpers.BodyVolume"
13599: volume20 = BodyVolume(doc)
13600: stepName = "model.ExtrudedProtrusions.AddFinite"
13601: feature19 = model.ExtrudedProtrusions.AddFinite(profile15, 1, PlaneSide(plane13, 2, 2), 0.015)
13602: stepName = "helpers.CheckFeature"
13603: CheckFeature(doc, feature19, volume20, "add", "model.ExtrudedProtrusions.AddFinite", False)
            Case "E02c"
13605: stepName = "helpers.BasePlane"
13606: plane1 = BasePlane(doc, "XY")
13607: stepName = "doc.ProfileSets.Add"
13608: ps2 = doc.ProfileSets.Add()
13609: stepName = "ps2.Profiles.Add"
13610: profile3 = ps2.Profiles.Add(plane1)
13611: stepName = "profile3.Lines2d.AddBy2Points"
13612: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
13613: stepName = "profile3.Lines2d.AddBy2Points"
13614: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
13615: stepName = "profile3.Lines2d.AddBy2Points"
13616: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
13617: stepName = "profile3.Lines2d.AddBy2Points"
13618: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
13619: stepName = "profile3.Relations2d.AddKeypoint"
13620: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
13621: stepName = "profile3.Relations2d.AddKeypoint"
13622: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
13623: stepName = "profile3.Relations2d.AddKeypoint"
13624: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
13625: stepName = "profile3.Relations2d.AddKeypoint"
13626: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
13627: stepName = "profile3.Relations2d.AddFix"
13628: profile3.Relations2d.AddFix(line4)
13629: stepName = "profile3.Relations2d.AddFix"
13630: profile3.Relations2d.AddFix(line6)
13631: stepName = "profile3.Dimensions.Constraint"
13632: profile3.Dimensions.Constraint = False
13633: stepName = "profile3.Dimensions.AddLength"
13634: dimension8 = profile3.Dimensions.AddLength(line4)
13635: stepName = "profile3.Dimensions.AddLength"
13636: dimension9 = profile3.Dimensions.AddLength(line5)
13637: stepName = "profile3.End"
13638: validation10 = profile3.[End](12)
13639: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
13640: stepName = "profile3.Visible"
13641: profile3.Visible = False
13642: stepName = "helpers.BodyVolume"
13643: volume11 = BodyVolume(doc)
13644: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
13645: array298 = TypedArray("Profile", New Object() {profile3})
13646: model = doc.Models.AddFiniteExtrudedProtrusion(1, array298, PlaneSide(plane1, 2, 2), 0.01)
13647: stepName = "helpers.CheckFeature"
13648: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
13649: stepName = "model.ExtrudedProtrusions.Item"
13650: feature12 = model.ExtrudedProtrusions.Item(1)
13651: stepName = "helpers.BasePlane"
13652: plane13 = BasePlane(doc, "XY")
13653: stepName = "doc.ProfileSets.Add"
13654: ps14 = doc.ProfileSets.Add()
13655: stepName = "ps14.Profiles.Add"
13656: profile15 = ps14.Profiles.Add(plane13)
13657: stepName = "profile15.Circles2d.AddByCenterRadius"
13658: circle16 = profile15.Circles2d.AddByCenterRadius(Coordinate(profile15, 0.0, 0.0, 0.0, 0), Coordinate(profile15, 0.0, 0.0, 0.0, 1), 0.008)
13659: stepName = "profile15.Relations2d.AddFix"
13660: profile15.Relations2d.AddFix(circle16)
13661: stepName = "profile15.Dimensions.Constraint"
13662: profile15.Dimensions.Constraint = False
13663: stepName = "profile15.Dimensions.AddCircularDiameter"
13664: dimension17 = profile15.Dimensions.AddCircularDiameter(circle16)
13665: stepName = "profile15.End"
13666: validation18 = profile15.[End](12)
13667: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
13668: stepName = "profile15.Visible"
13669: profile15.Visible = False
13670: stepName = "helpers.BodyVolume"
13671: volume20 = BodyVolume(doc)
13672: stepName = "model.ExtrudedCutouts.AddFinite"
13673: feature19 = model.ExtrudedCutouts.AddFinite(profile15, 1, PlaneSide(plane13, 2, 2), 0.015)
13674: stepName = "helpers.CheckFeature"
13675: CheckFeature(doc, feature19, volume20, "change", "model.ExtrudedCutouts.AddFinite", False)
            Case "E02d"
13677: stepName = "helpers.BasePlane"
13678: plane1 = BasePlane(doc, "XY")
13679: stepName = "doc.ProfileSets.Add"
13680: ps2 = doc.ProfileSets.Add()
13681: stepName = "ps2.Profiles.Add"
13682: profile3 = ps2.Profiles.Add(plane1)
13683: stepName = "profile3.Lines2d.AddBy2Points"
13684: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
13685: stepName = "profile3.Lines2d.AddBy2Points"
13686: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
13687: stepName = "profile3.Lines2d.AddBy2Points"
13688: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
13689: stepName = "profile3.Lines2d.AddBy2Points"
13690: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
13691: stepName = "profile3.Relations2d.AddKeypoint"
13692: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
13693: stepName = "profile3.Relations2d.AddKeypoint"
13694: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
13695: stepName = "profile3.Relations2d.AddKeypoint"
13696: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
13697: stepName = "profile3.Relations2d.AddKeypoint"
13698: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
13699: stepName = "profile3.Relations2d.AddFix"
13700: profile3.Relations2d.AddFix(line4)
13701: stepName = "profile3.Relations2d.AddFix"
13702: profile3.Relations2d.AddFix(line6)
13703: stepName = "profile3.Dimensions.Constraint"
13704: profile3.Dimensions.Constraint = False
13705: stepName = "profile3.Dimensions.AddLength"
13706: dimension8 = profile3.Dimensions.AddLength(line4)
13707: stepName = "profile3.Dimensions.AddLength"
13708: dimension9 = profile3.Dimensions.AddLength(line5)
13709: stepName = "profile3.End"
13710: validation10 = profile3.[End](12)
13711: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
13712: stepName = "profile3.Visible"
13713: profile3.Visible = False
13714: stepName = "helpers.BodyVolume"
13715: volume11 = BodyVolume(doc)
13716: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
13717: array299 = TypedArray("Profile", New Object() {profile3})
13718: model = doc.Models.AddFiniteExtrudedProtrusion(1, array299, PlaneSide(plane1, 2, 2), 0.01)
13719: stepName = "helpers.CheckFeature"
13720: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
13721: stepName = "model.ExtrudedProtrusions.Item"
13722: feature12 = model.ExtrudedProtrusions.Item(1)
13723: stepName = "helpers.BasePlane"
13724: plane13 = BasePlane(doc, "XY")
13725: stepName = "doc.ProfileSets.Add"
13726: ps14 = doc.ProfileSets.Add()
13727: stepName = "ps14.Profiles.Add"
13728: profile15 = ps14.Profiles.Add(plane13)
13729: stepName = "profile15.Circles2d.AddByCenterRadius"
13730: circle16 = profile15.Circles2d.AddByCenterRadius(Coordinate(profile15, 0.0, 0.0, 0.0, 0), Coordinate(profile15, 0.0, 0.0, 0.0, 1), 0.008)
13731: stepName = "profile15.Relations2d.AddFix"
13732: profile15.Relations2d.AddFix(circle16)
13733: stepName = "profile15.Dimensions.Constraint"
13734: profile15.Dimensions.Constraint = False
13735: stepName = "profile15.Dimensions.AddCircularDiameter"
13736: dimension17 = profile15.Dimensions.AddCircularDiameter(circle16)
13737: stepName = "profile15.End"
13738: validation18 = profile15.[End](12)
13739: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
13740: stepName = "profile15.Visible"
13741: profile15.Visible = False
13742: stepName = "helpers.NewBody"
13743: NewBody(doc, "Body3")
13744: stepName = "helpers.BodyVolume"
13745: volume19 = BodyVolume(doc)
13746: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
13747: array300 = TypedArray("Profile", New Object() {profile15})
13748: model = doc.Models.AddFiniteExtrudedProtrusion(1, array300, PlaneSide(plane13, 2, 2), 0.015)
13749: stepName = "helpers.CheckFeature"
13750: CheckFeature(doc, model, volume19, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
13751: stepName = "helpers.BodyVolume"
13752: volume20 = BodyVolume(doc)
13753: stepName = "helpers.IntersectBodies"
13754: IntersectBodies(doc, 1, 2)
13755: stepName = "helpers.CheckFeature"
13756: CheckFeature(doc, model, volume20, "change", "intersect", True)
            Case "E02e"
13758: stepName = "helpers.BasePlane"
13759: plane1 = BasePlane(doc, "XY")
13760: stepName = "doc.ProfileSets.Add"
13761: ps2 = doc.ProfileSets.Add()
13762: stepName = "ps2.Profiles.Add"
13763: profile3 = ps2.Profiles.Add(plane1)
13764: stepName = "profile3.Lines2d.AddBy2Points"
13765: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
13766: stepName = "profile3.Lines2d.AddBy2Points"
13767: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
13768: stepName = "profile3.Lines2d.AddBy2Points"
13769: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
13770: stepName = "profile3.Lines2d.AddBy2Points"
13771: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
13772: stepName = "profile3.Relations2d.AddKeypoint"
13773: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
13774: stepName = "profile3.Relations2d.AddKeypoint"
13775: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
13776: stepName = "profile3.Relations2d.AddKeypoint"
13777: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
13778: stepName = "profile3.Relations2d.AddKeypoint"
13779: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
13780: stepName = "profile3.Relations2d.AddFix"
13781: profile3.Relations2d.AddFix(line4)
13782: stepName = "profile3.Relations2d.AddFix"
13783: profile3.Relations2d.AddFix(line6)
13784: stepName = "profile3.Dimensions.Constraint"
13785: profile3.Dimensions.Constraint = False
13786: stepName = "profile3.Dimensions.AddLength"
13787: dimension8 = profile3.Dimensions.AddLength(line4)
13788: stepName = "profile3.Dimensions.AddLength"
13789: dimension9 = profile3.Dimensions.AddLength(line5)
13790: stepName = "profile3.End"
13791: validation10 = profile3.[End](12)
13792: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
13793: stepName = "profile3.Visible"
13794: profile3.Visible = False
13795: stepName = "helpers.BodyVolume"
13796: volume11 = BodyVolume(doc)
13797: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
13798: array301 = TypedArray("Profile", New Object() {profile3})
13799: model = doc.Models.AddFiniteExtrudedProtrusion(1, array301, PlaneSide(plane1, 2, 2), 0.01)
13800: stepName = "helpers.CheckFeature"
13801: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
13802: stepName = "model.ExtrudedProtrusions.Item"
13803: feature12 = model.ExtrudedProtrusions.Item(1)
13804: stepName = "helpers.BasePlane"
13805: plane13 = BasePlane(doc, "XY")
13806: stepName = "doc.ProfileSets.Add"
13807: ps14 = doc.ProfileSets.Add()
13808: stepName = "ps14.Profiles.Add"
13809: profile15 = ps14.Profiles.Add(plane13)
13810: stepName = "profile15.Circles2d.AddByCenterRadius"
13811: circle16 = profile15.Circles2d.AddByCenterRadius(Coordinate(profile15, 0.0, 0.0, 0.0, 0), Coordinate(profile15, 0.0, 0.0, 0.0, 1), 0.008)
13812: stepName = "profile15.Relations2d.AddFix"
13813: profile15.Relations2d.AddFix(circle16)
13814: stepName = "profile15.Dimensions.Constraint"
13815: profile15.Dimensions.Constraint = False
13816: stepName = "profile15.Dimensions.AddCircularDiameter"
13817: dimension17 = profile15.Dimensions.AddCircularDiameter(circle16)
13818: stepName = "profile15.End"
13819: validation18 = profile15.[End](12)
13820: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
13821: stepName = "profile15.Visible"
13822: profile15.Visible = False
13823: stepName = "helpers.BodyVolume"
13824: volume20 = BodyVolume(doc)
13825: stepName = "model.ExtrudedCutouts.AddThroughAll"
13826: feature19 = model.ExtrudedCutouts.AddThroughAll(profile15, 1, PlaneSide(plane13, 2, 2))
13827: stepName = "helpers.CheckFeature"
13828: CheckFeature(doc, feature19, volume20, "change", "model.ExtrudedCutouts.AddThroughAll", False)
            Case "E03a"
13830: stepName = "helpers.BasePlane"
13831: plane1 = BasePlane(doc, "XY")
13832: stepName = "doc.ProfileSets.Add"
13833: ps2 = doc.ProfileSets.Add()
13834: stepName = "ps2.Profiles.Add"
13835: profile3 = ps2.Profiles.Add(plane1)
13836: stepName = "profile3.Lines2d.AddBy2Points"
13837: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
13838: stepName = "profile3.Lines2d.AddBy2Points"
13839: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
13840: stepName = "profile3.Lines2d.AddBy2Points"
13841: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
13842: stepName = "profile3.Lines2d.AddBy2Points"
13843: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
13844: stepName = "profile3.Relations2d.AddKeypoint"
13845: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
13846: stepName = "profile3.Relations2d.AddKeypoint"
13847: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
13848: stepName = "profile3.Relations2d.AddKeypoint"
13849: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
13850: stepName = "profile3.Relations2d.AddKeypoint"
13851: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
13852: stepName = "profile3.Relations2d.AddFix"
13853: profile3.Relations2d.AddFix(line4)
13854: stepName = "profile3.Relations2d.AddFix"
13855: profile3.Relations2d.AddFix(line6)
13856: stepName = "profile3.Dimensions.Constraint"
13857: profile3.Dimensions.Constraint = False
13858: stepName = "profile3.Dimensions.AddLength"
13859: dimension8 = profile3.Dimensions.AddLength(line4)
13860: stepName = "profile3.Dimensions.AddLength"
13861: dimension9 = profile3.Dimensions.AddLength(line5)
13862: stepName = "profile3.End"
13863: validation10 = profile3.[End](12)
13864: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
13865: stepName = "profile3.Visible"
13866: profile3.Visible = False
13867: stepName = "helpers.BodyVolume"
13868: volume11 = BodyVolume(doc)
13869: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
13870: array302 = TypedArray("Profile", New Object() {profile3})
13871: model = doc.Models.AddFiniteExtrudedProtrusion(1, array302, PlaneSide(plane1, 2, 2), 0.01)
13872: stepName = "helpers.CheckFeature"
13873: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
13874: stepName = "model.ExtrudedProtrusions.Item"
13875: feature12 = model.ExtrudedProtrusions.Item(1)
13876: stepName = "helpers.BasePlane"
13877: plane13 = BasePlane(doc, "YZ")
13878: stepName = "doc.RefPlanes.AddParallelByDistance"
13879: plane14 = doc.RefPlanes.AddParallelByDistance(plane13, 0.03, PlaneSide(plane13, 0, 2))
13880: stepName = "helpers.BasePlane"
13881: plane15 = BasePlane(doc, "YZ")
13882: stepName = "doc.RefPlanes.AddParallelByDistance"
13883: plane16 = doc.RefPlanes.AddParallelByDistance(plane15, 0.03, PlaneSide(plane15, 0, 2))
13884: stepName = "helpers.SplitBody"
13885: SplitBody(doc, model, plane16)
            Case "E03b"
13887: stepName = "helpers.BasePlane"
13888: plane1 = BasePlane(doc, "XY")
13889: stepName = "doc.ProfileSets.Add"
13890: ps2 = doc.ProfileSets.Add()
13891: stepName = "ps2.Profiles.Add"
13892: profile3 = ps2.Profiles.Add(plane1)
13893: stepName = "profile3.Lines2d.AddBy2Points"
13894: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
13895: stepName = "profile3.Lines2d.AddBy2Points"
13896: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
13897: stepName = "profile3.Lines2d.AddBy2Points"
13898: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
13899: stepName = "profile3.Lines2d.AddBy2Points"
13900: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
13901: stepName = "profile3.Relations2d.AddKeypoint"
13902: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
13903: stepName = "profile3.Relations2d.AddKeypoint"
13904: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
13905: stepName = "profile3.Relations2d.AddKeypoint"
13906: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
13907: stepName = "profile3.Relations2d.AddKeypoint"
13908: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
13909: stepName = "profile3.Relations2d.AddFix"
13910: profile3.Relations2d.AddFix(line4)
13911: stepName = "profile3.Relations2d.AddFix"
13912: profile3.Relations2d.AddFix(line6)
13913: stepName = "profile3.Dimensions.Constraint"
13914: profile3.Dimensions.Constraint = False
13915: stepName = "profile3.Dimensions.AddLength"
13916: dimension8 = profile3.Dimensions.AddLength(line4)
13917: stepName = "profile3.Dimensions.AddLength"
13918: dimension9 = profile3.Dimensions.AddLength(line5)
13919: stepName = "profile3.End"
13920: validation10 = profile3.[End](12)
13921: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
13922: stepName = "profile3.Visible"
13923: profile3.Visible = False
13924: stepName = "helpers.BodyVolume"
13925: volume11 = BodyVolume(doc)
13926: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
13927: array303 = TypedArray("Profile", New Object() {profile3})
13928: model = doc.Models.AddFiniteExtrudedProtrusion(1, array303, PlaneSide(plane1, 2, 2), 0.01)
13929: stepName = "helpers.CheckFeature"
13930: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
13931: stepName = "model.ExtrudedProtrusions.Item"
13932: feature12 = model.ExtrudedProtrusions.Item(1)
13933: stepName = "helpers.BasePlane"
13934: plane13 = BasePlane(doc, "YZ")
13935: stepName = "doc.RefPlanes.AddParallelByDistance"
13936: plane14 = doc.RefPlanes.AddParallelByDistance(plane13, 0.03, PlaneSide(plane13, 0, 2))
13937: stepName = "helpers.BodyVolume"
13938: volume15 = BodyVolume(doc)
13939: stepName = "helpers.BasePlane"
13940: plane16 = BasePlane(doc, "YZ")
13941: stepName = "doc.RefPlanes.AddParallelByDistance"
13942: plane17 = doc.RefPlanes.AddParallelByDistance(plane16, 0.03, PlaneSide(plane16, 0, 2))
13943: stepName = "helpers.TrimBody"
13944: TrimBody(model, plane17, 5)
13945: stepName = "helpers.CheckFeature"
13946: CheckFeature(doc, model, volume15, "change", "trim", True)
            Case "E03c"
13948: stepName = "helpers.BasePlane"
13949: plane1 = BasePlane(doc, "XY")
13950: stepName = "doc.ProfileSets.Add"
13951: ps2 = doc.ProfileSets.Add()
13952: stepName = "ps2.Profiles.Add"
13953: profile3 = ps2.Profiles.Add(plane1)
13954: stepName = "profile3.Lines2d.AddBy2Points"
13955: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
13956: stepName = "profile3.Lines2d.AddBy2Points"
13957: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
13958: stepName = "profile3.Lines2d.AddBy2Points"
13959: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
13960: stepName = "profile3.Lines2d.AddBy2Points"
13961: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
13962: stepName = "profile3.Relations2d.AddKeypoint"
13963: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
13964: stepName = "profile3.Relations2d.AddKeypoint"
13965: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
13966: stepName = "profile3.Relations2d.AddKeypoint"
13967: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
13968: stepName = "profile3.Relations2d.AddKeypoint"
13969: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
13970: stepName = "profile3.Relations2d.AddFix"
13971: profile3.Relations2d.AddFix(line4)
13972: stepName = "profile3.Relations2d.AddFix"
13973: profile3.Relations2d.AddFix(line6)
13974: stepName = "profile3.Dimensions.Constraint"
13975: profile3.Dimensions.Constraint = False
13976: stepName = "profile3.Dimensions.AddLength"
13977: dimension8 = profile3.Dimensions.AddLength(line4)
13978: stepName = "profile3.Dimensions.AddLength"
13979: dimension9 = profile3.Dimensions.AddLength(line5)
13980: stepName = "profile3.End"
13981: validation10 = profile3.[End](12)
13982: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
13983: stepName = "profile3.Visible"
13984: profile3.Visible = False
13985: stepName = "helpers.BodyVolume"
13986: volume11 = BodyVolume(doc)
13987: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
13988: array304 = TypedArray("Profile", New Object() {profile3})
13989: model = doc.Models.AddFiniteExtrudedProtrusion(1, array304, PlaneSide(plane1, 2, 2), 0.01)
13990: stepName = "helpers.CheckFeature"
13991: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
13992: stepName = "model.ExtrudedProtrusions.Item"
13993: feature12 = model.ExtrudedProtrusions.Item(1)
13994: stepName = "helpers.BasePlane"
13995: plane13 = BasePlane(doc, "YZ")
13996: stepName = "doc.RefPlanes.AddParallelByDistance"
13997: plane14 = doc.RefPlanes.AddParallelByDistance(plane13, 0.03, PlaneSide(plane13, 0, 2))
13998: stepName = "helpers.BodyVolume"
13999: volume15 = BodyVolume(doc)
14000: stepName = "helpers.BasePlane"
14001: plane16 = BasePlane(doc, "YZ")
14002: stepName = "doc.RefPlanes.AddParallelByDistance"
14003: plane17 = doc.RefPlanes.AddParallelByDistance(plane16, 0.03, PlaneSide(plane16, 0, 2))
14004: stepName = "helpers.TrimBody"
14005: TrimBody(model, plane17, 4)
14006: stepName = "helpers.CheckFeature"
14007: CheckFeature(doc, model, volume15, "change", "trim", True)
            Case "E03d"
14009: stepName = "helpers.BasePlane"
14010: plane1 = BasePlane(doc, "XY")
14011: stepName = "doc.ProfileSets.Add"
14012: ps2 = doc.ProfileSets.Add()
14013: stepName = "ps2.Profiles.Add"
14014: profile3 = ps2.Profiles.Add(plane1)
14015: stepName = "profile3.Lines2d.AddBy2Points"
14016: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
14017: stepName = "profile3.Lines2d.AddBy2Points"
14018: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
14019: stepName = "profile3.Lines2d.AddBy2Points"
14020: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
14021: stepName = "profile3.Lines2d.AddBy2Points"
14022: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
14023: stepName = "profile3.Relations2d.AddKeypoint"
14024: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
14025: stepName = "profile3.Relations2d.AddKeypoint"
14026: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
14027: stepName = "profile3.Relations2d.AddKeypoint"
14028: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
14029: stepName = "profile3.Relations2d.AddKeypoint"
14030: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
14031: stepName = "profile3.Relations2d.AddFix"
14032: profile3.Relations2d.AddFix(line4)
14033: stepName = "profile3.Relations2d.AddFix"
14034: profile3.Relations2d.AddFix(line6)
14035: stepName = "profile3.Dimensions.Constraint"
14036: profile3.Dimensions.Constraint = False
14037: stepName = "profile3.Dimensions.AddLength"
14038: dimension8 = profile3.Dimensions.AddLength(line4)
14039: stepName = "profile3.Dimensions.AddLength"
14040: dimension9 = profile3.Dimensions.AddLength(line5)
14041: stepName = "profile3.End"
14042: validation10 = profile3.[End](12)
14043: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
14044: stepName = "profile3.Visible"
14045: profile3.Visible = False
14046: stepName = "helpers.BodyVolume"
14047: volume11 = BodyVolume(doc)
14048: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
14049: array305 = TypedArray("Profile", New Object() {profile3})
14050: model = doc.Models.AddFiniteExtrudedProtrusion(1, array305, PlaneSide(plane1, 2, 2), 0.01)
14051: stepName = "helpers.CheckFeature"
14052: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
14053: stepName = "model.ExtrudedProtrusions.Item"
14054: feature12 = model.ExtrudedProtrusions.Item(1)
14055: stepName = "helpers.BasePlane"
14056: plane13 = BasePlane(doc, "YZ")
14057: stepName = "doc.RefPlanes.AddParallelByDistance"
14058: plane14 = doc.RefPlanes.AddParallelByDistance(plane13, 0.03, PlaneSide(plane13, 0, 2))
14059: stepName = "helpers.FaceAt"
14060: face15 = FaceAt(model, 0.05, 0.03, 0.01, 0, 0, 1)
14061: stepName = "helpers.BasePlane"
14062: plane16 = BasePlane(doc, "YZ")
14063: stepName = "doc.RefPlanes.AddParallelByDistance"
14064: plane17 = doc.RefPlanes.AddParallelByDistance(plane16, 0.03, PlaneSide(plane16, 0, 2))
14065: stepName = "helpers.SplitFaceBy"
14066: SplitFaceBy(model, face15, plane17)
            Case "E03e"
14068: stepName = "helpers.BasePlane"
14069: plane1 = BasePlane(doc, "XY")
14070: stepName = "doc.ProfileSets.Add"
14071: ps2 = doc.ProfileSets.Add()
14072: stepName = "ps2.Profiles.Add"
14073: profile3 = ps2.Profiles.Add(plane1)
14074: stepName = "profile3.Lines2d.AddBy2Points"
14075: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
14076: stepName = "profile3.Lines2d.AddBy2Points"
14077: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
14078: stepName = "profile3.Lines2d.AddBy2Points"
14079: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
14080: stepName = "profile3.Lines2d.AddBy2Points"
14081: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
14082: stepName = "profile3.Relations2d.AddKeypoint"
14083: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
14084: stepName = "profile3.Relations2d.AddKeypoint"
14085: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
14086: stepName = "profile3.Relations2d.AddKeypoint"
14087: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
14088: stepName = "profile3.Relations2d.AddKeypoint"
14089: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
14090: stepName = "profile3.Relations2d.AddFix"
14091: profile3.Relations2d.AddFix(line4)
14092: stepName = "profile3.Relations2d.AddFix"
14093: profile3.Relations2d.AddFix(line6)
14094: stepName = "profile3.Dimensions.Constraint"
14095: profile3.Dimensions.Constraint = False
14096: stepName = "profile3.Dimensions.AddLength"
14097: dimension8 = profile3.Dimensions.AddLength(line4)
14098: stepName = "profile3.Dimensions.AddLength"
14099: dimension9 = profile3.Dimensions.AddLength(line5)
14100: stepName = "profile3.End"
14101: validation10 = profile3.[End](12)
14102: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
14103: stepName = "profile3.Visible"
14104: profile3.Visible = False
14105: stepName = "helpers.BodyVolume"
14106: volume11 = BodyVolume(doc)
14107: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
14108: array306 = TypedArray("Profile", New Object() {profile3})
14109: model = doc.Models.AddFiniteExtrudedProtrusion(1, array306, PlaneSide(plane1, 2, 2), 0.01)
14110: stepName = "helpers.CheckFeature"
14111: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
14112: stepName = "model.ExtrudedProtrusions.Item"
14113: feature12 = model.ExtrudedProtrusions.Item(1)
14114: stepName = "helpers.BasePlane"
14115: plane13 = BasePlane(doc, "YZ")
14116: stepName = "doc.RefPlanes.AddParallelByDistance"
14117: plane14 = doc.RefPlanes.AddParallelByDistance(plane13, 0.03, PlaneSide(plane13, 0, 2))
14118: stepName = "helpers.BasePlane"
14119: plane15 = BasePlane(doc, "XY")
14120: stepName = "doc.ProfileSets.Add"
14121: ps16 = doc.ProfileSets.Add()
14122: stepName = "ps16.Profiles.Add"
14123: profile17 = ps16.Profiles.Add(plane15)
14124: stepName = "profile17.Lines2d.AddBy2Points"
14125: line18 = profile17.Lines2d.AddBy2Points(Coordinate(profile17, 0.03, -0.01, 0.0, 0), Coordinate(profile17, 0.03, -0.01, 0.0, 1), Coordinate(profile17, 0.03, 0.07, 0.0, 0), Coordinate(profile17, 0.03, 0.07, 0.0, 1))
14126: stepName = "profile17.Dimensions.Constraint"
14127: profile17.Dimensions.Constraint = False
14128: stepName = "profile17.Dimensions.AddLength"
14129: dimension19 = profile17.Dimensions.AddLength(line18)
14130: stepName = "profile17.Relations2d.AddFix"
14131: profile17.Relations2d.AddFix(line18)
14132: stepName = "profile17.End"
14133: validation20 = profile17.[End](12)
14134: If CInt(validation20) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation20))
14135: stepName = "profile17.Visible"
14136: profile17.Visible = False
14137: stepName = "helpers.SurfaceBody"
14138: surface21 = SurfaceBody(doc, profile17, PlaneSide(plane15, 2, 3), 0.03)
14139: stepName = "helpers.SplitBody"
14140: SplitBody(doc, model, surface21)
            Case "F01a"
14142: stepName = "helpers.BasePlane"
14143: plane1 = BasePlane(doc, "XY")
14144: stepName = "doc.ProfileSets.Add"
14145: ps2 = doc.ProfileSets.Add()
14146: stepName = "ps2.Profiles.Add"
14147: profile3 = ps2.Profiles.Add(plane1)
14148: stepName = "profile3.Lines2d.AddBy2Points"
14149: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
14150: stepName = "profile3.Lines2d.AddBy2Points"
14151: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
14152: stepName = "profile3.Lines2d.AddBy2Points"
14153: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
14154: stepName = "profile3.Lines2d.AddBy2Points"
14155: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
14156: stepName = "profile3.Relations2d.AddKeypoint"
14157: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
14158: stepName = "profile3.Relations2d.AddKeypoint"
14159: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
14160: stepName = "profile3.Relations2d.AddKeypoint"
14161: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
14162: stepName = "profile3.Relations2d.AddKeypoint"
14163: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
14164: stepName = "profile3.Relations2d.AddFix"
14165: profile3.Relations2d.AddFix(line4)
14166: stepName = "profile3.Relations2d.AddFix"
14167: profile3.Relations2d.AddFix(line6)
14168: stepName = "profile3.Dimensions.Constraint"
14169: profile3.Dimensions.Constraint = False
14170: stepName = "profile3.Dimensions.AddLength"
14171: dimension8 = profile3.Dimensions.AddLength(line4)
14172: stepName = "profile3.Dimensions.AddLength"
14173: dimension9 = profile3.Dimensions.AddLength(line5)
14174: stepName = "profile3.End"
14175: validation10 = profile3.[End](12)
14176: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
14177: stepName = "profile3.Visible"
14178: profile3.Visible = False
14179: stepName = "helpers.BodyVolume"
14180: volume11 = BodyVolume(doc)
14181: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
14182: array307 = TypedArray("Profile", New Object() {profile3})
14183: model = doc.Models.AddFiniteExtrudedProtrusion(1, array307, PlaneSide(plane1, 2, 2), 0.01)
14184: stepName = "helpers.CheckFeature"
14185: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
14186: stepName = "model.ExtrudedProtrusions.Item"
14187: feature12 = model.ExtrudedProtrusions.Item(1)
            Case "F01b"
14189: stepName = "helpers.BasePlane"
14190: plane1 = BasePlane(doc, "XY")
14191: stepName = "doc.ProfileSets.Add"
14192: ps2 = doc.ProfileSets.Add()
14193: stepName = "ps2.Profiles.Add"
14194: profile3 = ps2.Profiles.Add(plane1)
14195: stepName = "profile3.Lines2d.AddBy2Points"
14196: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
14197: stepName = "profile3.Lines2d.AddBy2Points"
14198: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
14199: stepName = "profile3.Lines2d.AddBy2Points"
14200: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
14201: stepName = "profile3.Lines2d.AddBy2Points"
14202: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
14203: stepName = "profile3.Relations2d.AddKeypoint"
14204: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
14205: stepName = "profile3.Relations2d.AddKeypoint"
14206: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
14207: stepName = "profile3.Relations2d.AddKeypoint"
14208: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
14209: stepName = "profile3.Relations2d.AddKeypoint"
14210: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
14211: stepName = "profile3.Relations2d.AddFix"
14212: profile3.Relations2d.AddFix(line4)
14213: stepName = "profile3.Relations2d.AddFix"
14214: profile3.Relations2d.AddFix(line6)
14215: stepName = "profile3.Dimensions.Constraint"
14216: profile3.Dimensions.Constraint = False
14217: stepName = "profile3.Dimensions.AddLength"
14218: dimension8 = profile3.Dimensions.AddLength(line4)
14219: stepName = "profile3.Dimensions.AddLength"
14220: dimension9 = profile3.Dimensions.AddLength(line5)
14221: stepName = "profile3.End"
14222: validation10 = profile3.[End](12)
14223: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
14224: stepName = "profile3.Visible"
14225: profile3.Visible = False
14226: stepName = "helpers.BodyVolume"
14227: volume11 = BodyVolume(doc)
14228: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
14229: array308 = TypedArray("Profile", New Object() {profile3})
14230: model = doc.Models.AddFiniteExtrudedProtrusion(1, array308, PlaneSide(plane1, 2, 2), 0.012)
14231: stepName = "helpers.CheckFeature"
14232: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
14233: stepName = "model.ExtrudedProtrusions.Item"
14234: feature12 = model.ExtrudedProtrusions.Item(1)
            Case "F04a"
14236: stepName = "helpers.BasePlane"
14237: plane1 = BasePlane(doc, "XY")
14238: stepName = "doc.ProfileSets.Add"
14239: ps2 = doc.ProfileSets.Add()
14240: stepName = "ps2.Profiles.Add"
14241: profile3 = ps2.Profiles.Add(plane1)
14242: stepName = "profile3.Lines2d.AddBy2Points"
14243: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
14244: stepName = "profile3.Lines2d.AddBy2Points"
14245: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
14246: stepName = "profile3.Lines2d.AddBy2Points"
14247: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
14248: stepName = "profile3.Lines2d.AddBy2Points"
14249: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
14250: stepName = "profile3.Relations2d.AddKeypoint"
14251: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
14252: stepName = "profile3.Relations2d.AddKeypoint"
14253: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
14254: stepName = "profile3.Relations2d.AddKeypoint"
14255: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
14256: stepName = "profile3.Relations2d.AddKeypoint"
14257: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
14258: stepName = "profile3.Relations2d.AddFix"
14259: profile3.Relations2d.AddFix(line4)
14260: stepName = "profile3.Relations2d.AddFix"
14261: profile3.Relations2d.AddFix(line6)
14262: stepName = "profile3.Dimensions.Constraint"
14263: profile3.Dimensions.Constraint = False
14264: stepName = "profile3.Dimensions.AddLength"
14265: dimension8 = profile3.Dimensions.AddLength(line4)
14266: stepName = "profile3.Dimensions.AddLength"
14267: dimension9 = profile3.Dimensions.AddLength(line5)
14268: stepName = "profile3.End"
14269: validation10 = profile3.[End](12)
14270: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
14271: stepName = "profile3.Visible"
14272: profile3.Visible = False
14273: stepName = "helpers.BodyVolume"
14274: volume11 = BodyVolume(doc)
14275: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
14276: array309 = TypedArray("Profile", New Object() {profile3})
14277: model = doc.Models.AddFiniteExtrudedProtrusion(1, array309, PlaneSide(plane1, 2, 2), 0.01)
14278: stepName = "helpers.CheckFeature"
14279: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
14280: stepName = "model.ExtrudedProtrusions.Item"
14281: feature12 = model.ExtrudedProtrusions.Item(1)
14282: stepName = "helpers.FaceAt"
14283: face13 = FaceAt(model, 0.0, 0.0, 0.01, 0, 0, 1)
14284: stepName = "doc.RefPlanes.AddParallelByDistance"
14285: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
14286: stepName = "doc.ProfileSets.Add"
14287: ps15 = doc.ProfileSets.Add()
14288: stepName = "ps15.Profiles.Add"
14289: profile16 = ps15.Profiles.Add(plane14)
14290: stepName = "profile16.Holes2d.Add"
14291: point17 = profile16.Holes2d.Add(Coordinate(profile16, 0.0, 0.0, 0.01, 0), Coordinate(profile16, 0.0, 0.0, 0.01, 1))
14292: stepName = "profile16.End"
14293: validation18 = profile16.[End](1)
14294: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
14295: stepName = "profile16.Visible"
14296: profile16.Visible = False
14297: stepName = "doc.HoleDataCollection.Add"
14298: holedata19 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.005, 0.0, 0.0, 0.0, 0.0, 0)
14299: stepName = "helpers.BodyVolume"
14300: volume21 = BodyVolume(doc)
14301: stepName = "model.Holes.AddThroughAll"
14302: hole20 = model.Holes.AddThroughAll(profile16, 1, holedata19)
14303: stepName = "helpers.CheckFeature"
14304: CheckFeature(doc, hole20, volume21, "change", "model.Holes.AddThroughAll", False)
            Case "F04b"
14306: stepName = "helpers.BasePlane"
14307: plane1 = BasePlane(doc, "XY")
14308: stepName = "doc.ProfileSets.Add"
14309: ps2 = doc.ProfileSets.Add()
14310: stepName = "ps2.Profiles.Add"
14311: profile3 = ps2.Profiles.Add(plane1)
14312: stepName = "profile3.Lines2d.AddBy2Points"
14313: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
14314: stepName = "profile3.Lines2d.AddBy2Points"
14315: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
14316: stepName = "profile3.Lines2d.AddBy2Points"
14317: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
14318: stepName = "profile3.Lines2d.AddBy2Points"
14319: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
14320: stepName = "profile3.Relations2d.AddKeypoint"
14321: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
14322: stepName = "profile3.Relations2d.AddKeypoint"
14323: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
14324: stepName = "profile3.Relations2d.AddKeypoint"
14325: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
14326: stepName = "profile3.Relations2d.AddKeypoint"
14327: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
14328: stepName = "profile3.Relations2d.AddFix"
14329: profile3.Relations2d.AddFix(line4)
14330: stepName = "profile3.Relations2d.AddFix"
14331: profile3.Relations2d.AddFix(line6)
14332: stepName = "profile3.Dimensions.Constraint"
14333: profile3.Dimensions.Constraint = False
14334: stepName = "profile3.Dimensions.AddLength"
14335: dimension8 = profile3.Dimensions.AddLength(line4)
14336: stepName = "profile3.Dimensions.AddLength"
14337: dimension9 = profile3.Dimensions.AddLength(line5)
14338: stepName = "profile3.End"
14339: validation10 = profile3.[End](12)
14340: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
14341: stepName = "profile3.Visible"
14342: profile3.Visible = False
14343: stepName = "helpers.BodyVolume"
14344: volume11 = BodyVolume(doc)
14345: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
14346: array310 = TypedArray("Profile", New Object() {profile3})
14347: model = doc.Models.AddFiniteExtrudedProtrusion(1, array310, PlaneSide(plane1, 2, 2), 0.01)
14348: stepName = "helpers.CheckFeature"
14349: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
14350: stepName = "model.ExtrudedProtrusions.Item"
14351: feature12 = model.ExtrudedProtrusions.Item(1)
14352: stepName = "helpers.FaceAt"
14353: face13 = FaceAt(model, 0.0, 0.0, 0.01, 0, 0, 1)
14354: stepName = "doc.RefPlanes.AddParallelByDistance"
14355: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
14356: stepName = "doc.ProfileSets.Add"
14357: ps15 = doc.ProfileSets.Add()
14358: stepName = "ps15.Profiles.Add"
14359: profile16 = ps15.Profiles.Add(plane14)
14360: stepName = "profile16.Holes2d.Add"
14361: point17 = profile16.Holes2d.Add(Coordinate(profile16, 0.0, 0.0, 0.01, 0), Coordinate(profile16, 0.0, 0.0, 0.01, 1))
14362: stepName = "profile16.End"
14363: validation18 = profile16.[End](1)
14364: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
14365: stepName = "profile16.Visible"
14366: profile16.Visible = False
14367: stepName = "doc.HoleDataCollection.Add"
14368: holedata19 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igCounterboreHole"), 0.005, 0.009, 0.003, 0.0, 0.0, 0)
14369: stepName = "helpers.BodyVolume"
14370: volume21 = BodyVolume(doc)
14371: stepName = "model.Holes.AddThroughAll"
14372: hole20 = model.Holes.AddThroughAll(profile16, 1, holedata19)
14373: stepName = "helpers.CheckFeature"
14374: CheckFeature(doc, hole20, volume21, "change", "model.Holes.AddThroughAll", False)
            Case "F04c"
14376: stepName = "helpers.BasePlane"
14377: plane1 = BasePlane(doc, "XY")
14378: stepName = "doc.ProfileSets.Add"
14379: ps2 = doc.ProfileSets.Add()
14380: stepName = "ps2.Profiles.Add"
14381: profile3 = ps2.Profiles.Add(plane1)
14382: stepName = "profile3.Lines2d.AddBy2Points"
14383: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
14384: stepName = "profile3.Lines2d.AddBy2Points"
14385: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
14386: stepName = "profile3.Lines2d.AddBy2Points"
14387: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
14388: stepName = "profile3.Lines2d.AddBy2Points"
14389: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
14390: stepName = "profile3.Relations2d.AddKeypoint"
14391: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
14392: stepName = "profile3.Relations2d.AddKeypoint"
14393: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
14394: stepName = "profile3.Relations2d.AddKeypoint"
14395: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
14396: stepName = "profile3.Relations2d.AddKeypoint"
14397: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
14398: stepName = "profile3.Relations2d.AddFix"
14399: profile3.Relations2d.AddFix(line4)
14400: stepName = "profile3.Relations2d.AddFix"
14401: profile3.Relations2d.AddFix(line6)
14402: stepName = "profile3.Dimensions.Constraint"
14403: profile3.Dimensions.Constraint = False
14404: stepName = "profile3.Dimensions.AddLength"
14405: dimension8 = profile3.Dimensions.AddLength(line4)
14406: stepName = "profile3.Dimensions.AddLength"
14407: dimension9 = profile3.Dimensions.AddLength(line5)
14408: stepName = "profile3.End"
14409: validation10 = profile3.[End](12)
14410: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
14411: stepName = "profile3.Visible"
14412: profile3.Visible = False
14413: stepName = "helpers.BodyVolume"
14414: volume11 = BodyVolume(doc)
14415: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
14416: array311 = TypedArray("Profile", New Object() {profile3})
14417: model = doc.Models.AddFiniteExtrudedProtrusion(1, array311, PlaneSide(plane1, 2, 2), 0.01)
14418: stepName = "helpers.CheckFeature"
14419: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
14420: stepName = "model.ExtrudedProtrusions.Item"
14421: feature12 = model.ExtrudedProtrusions.Item(1)
14422: stepName = "helpers.FaceAt"
14423: face13 = FaceAt(model, 0.0, 0.0, 0.01, 0, 0, 1)
14424: stepName = "doc.RefPlanes.AddParallelByDistance"
14425: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
14426: stepName = "doc.ProfileSets.Add"
14427: ps15 = doc.ProfileSets.Add()
14428: stepName = "ps15.Profiles.Add"
14429: profile16 = ps15.Profiles.Add(plane14)
14430: stepName = "profile16.Holes2d.Add"
14431: point17 = profile16.Holes2d.Add(Coordinate(profile16, 0.0, 0.0, 0.01, 0), Coordinate(profile16, 0.0, 0.0, 0.01, 1))
14432: stepName = "profile16.End"
14433: validation18 = profile16.[End](1)
14434: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
14435: stepName = "profile16.Visible"
14436: profile16.Visible = False
14437: stepName = "doc.HoleDataCollection.Add"
14438: holedata19 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.005, 0.0, 0.0, 0.0, 0.0, 0)
14439: stepName = "helpers.BodyVolume"
14440: volume21 = BodyVolume(doc)
14441: stepName = "model.Holes.AddFinite"
14442: hole20 = model.Holes.AddFinite(profile16, 1, 0.006, holedata19)
14443: stepName = "helpers.CheckFeature"
14444: CheckFeature(doc, hole20, volume21, "change", "model.Holes.AddFinite", False)
            Case "F04d"
14446: stepName = "helpers.BasePlane"
14447: plane1 = BasePlane(doc, "XY")
14448: stepName = "doc.ProfileSets.Add"
14449: ps2 = doc.ProfileSets.Add()
14450: stepName = "ps2.Profiles.Add"
14451: profile3 = ps2.Profiles.Add(plane1)
14452: stepName = "profile3.Lines2d.AddBy2Points"
14453: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
14454: stepName = "profile3.Lines2d.AddBy2Points"
14455: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
14456: stepName = "profile3.Lines2d.AddBy2Points"
14457: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
14458: stepName = "profile3.Lines2d.AddBy2Points"
14459: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
14460: stepName = "profile3.Relations2d.AddKeypoint"
14461: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
14462: stepName = "profile3.Relations2d.AddKeypoint"
14463: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
14464: stepName = "profile3.Relations2d.AddKeypoint"
14465: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
14466: stepName = "profile3.Relations2d.AddKeypoint"
14467: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
14468: stepName = "profile3.Relations2d.AddFix"
14469: profile3.Relations2d.AddFix(line4)
14470: stepName = "profile3.Relations2d.AddFix"
14471: profile3.Relations2d.AddFix(line6)
14472: stepName = "profile3.Dimensions.Constraint"
14473: profile3.Dimensions.Constraint = False
14474: stepName = "profile3.Dimensions.AddLength"
14475: dimension8 = profile3.Dimensions.AddLength(line4)
14476: stepName = "profile3.Dimensions.AddLength"
14477: dimension9 = profile3.Dimensions.AddLength(line5)
14478: stepName = "profile3.End"
14479: validation10 = profile3.[End](12)
14480: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
14481: stepName = "profile3.Visible"
14482: profile3.Visible = False
14483: stepName = "helpers.BodyVolume"
14484: volume11 = BodyVolume(doc)
14485: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
14486: array312 = TypedArray("Profile", New Object() {profile3})
14487: model = doc.Models.AddFiniteExtrudedProtrusion(1, array312, PlaneSide(plane1, 2, 2), 0.01)
14488: stepName = "helpers.CheckFeature"
14489: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
14490: stepName = "model.ExtrudedProtrusions.Item"
14491: feature12 = model.ExtrudedProtrusions.Item(1)
14492: stepName = "helpers.FaceAt"
14493: face13 = FaceAt(model, 0.0, 0.0, 0.01, 0, 0, 1)
14494: stepName = "doc.RefPlanes.AddParallelByDistance"
14495: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
14496: stepName = "doc.ProfileSets.Add"
14497: ps15 = doc.ProfileSets.Add()
14498: stepName = "ps15.Profiles.Add"
14499: profile16 = ps15.Profiles.Add(plane14)
14500: stepName = "profile16.Holes2d.Add"
14501: point17 = profile16.Holes2d.Add(Coordinate(profile16, 0.0, 0.0, 0.01, 0), Coordinate(profile16, 0.0, 0.0, 0.01, 1))
14502: stepName = "profile16.End"
14503: validation18 = profile16.[End](1)
14504: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
14505: stepName = "profile16.Visible"
14506: profile16.Visible = False
14507: stepName = "doc.HoleDataCollection.Add"
14508: holedata19 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.005, 0.0, 0.0, 0.0, 0.0, 0)
14509: stepName = "helpers.FaceAt"
14510: face21 = FaceAt(model, 0.0, 0.0, 0.01, 0, 0, 1)
14511: stepName = "helpers.FaceAt"
14512: face22 = FaceAt(model, 0.0, 0.0, 0.0, 0, 0, -1)
14513: stepName = "helpers.BodyVolume"
14514: volume23 = BodyVolume(doc)
14515: stepName = "model.Holes.AddFromTo"
14516: hole20 = model.Holes.AddFromTo(profile16, face21, face22, holedata19)
14517: stepName = "helpers.CheckFeature"
14518: CheckFeature(doc, hole20, volume23, "change", "model.Holes.AddFromTo", False)
            Case "F04e"
14520: stepName = "helpers.BasePlane"
14521: plane1 = BasePlane(doc, "XY")
14522: stepName = "doc.ProfileSets.Add"
14523: ps2 = doc.ProfileSets.Add()
14524: stepName = "ps2.Profiles.Add"
14525: profile3 = ps2.Profiles.Add(plane1)
14526: stepName = "profile3.Lines2d.AddBy2Points"
14527: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
14528: stepName = "profile3.Lines2d.AddBy2Points"
14529: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
14530: stepName = "profile3.Lines2d.AddBy2Points"
14531: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
14532: stepName = "profile3.Lines2d.AddBy2Points"
14533: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
14534: stepName = "profile3.Relations2d.AddKeypoint"
14535: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
14536: stepName = "profile3.Relations2d.AddKeypoint"
14537: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
14538: stepName = "profile3.Relations2d.AddKeypoint"
14539: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
14540: stepName = "profile3.Relations2d.AddKeypoint"
14541: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
14542: stepName = "profile3.Relations2d.AddFix"
14543: profile3.Relations2d.AddFix(line4)
14544: stepName = "profile3.Relations2d.AddFix"
14545: profile3.Relations2d.AddFix(line6)
14546: stepName = "profile3.Dimensions.Constraint"
14547: profile3.Dimensions.Constraint = False
14548: stepName = "profile3.Dimensions.AddLength"
14549: dimension8 = profile3.Dimensions.AddLength(line4)
14550: stepName = "profile3.Dimensions.AddLength"
14551: dimension9 = profile3.Dimensions.AddLength(line5)
14552: stepName = "profile3.End"
14553: validation10 = profile3.[End](12)
14554: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
14555: stepName = "profile3.Visible"
14556: profile3.Visible = False
14557: stepName = "helpers.BodyVolume"
14558: volume11 = BodyVolume(doc)
14559: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
14560: array313 = TypedArray("Profile", New Object() {profile3})
14561: model = doc.Models.AddFiniteExtrudedProtrusion(1, array313, PlaneSide(plane1, 2, 2), 0.01)
14562: stepName = "helpers.CheckFeature"
14563: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
14564: stepName = "model.ExtrudedProtrusions.Item"
14565: feature12 = model.ExtrudedProtrusions.Item(1)
14566: stepName = "helpers.FaceAt"
14567: face13 = FaceAt(model, 0.0, 0.0, 0.01, 0, 0, 1)
14568: stepName = "doc.RefPlanes.AddParallelByDistance"
14569: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
14570: stepName = "doc.ProfileSets.Add"
14571: ps15 = doc.ProfileSets.Add()
14572: stepName = "ps15.Profiles.Add"
14573: profile16 = ps15.Profiles.Add(plane14)
14574: stepName = "profile16.Holes2d.Add"
14575: point17 = profile16.Holes2d.Add(Coordinate(profile16, 0.0, 0.0, 0.01, 0), Coordinate(profile16, 0.0, 0.0, 0.01, 1))
14576: stepName = "profile16.End"
14577: validation18 = profile16.[End](1)
14578: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
14579: stepName = "profile16.Visible"
14580: profile16.Visible = False
14581: stepName = "doc.HoleDataCollection.Add"
14582: holedata19 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.005, 0.0, 0.0, 0.0, 0.0, 118)
14583: stepName = "helpers.BodyVolume"
14584: volume21 = BodyVolume(doc)
14585: stepName = "model.Holes.AddFinite"
14586: hole20 = model.Holes.AddFinite(profile16, 1, 0.006, holedata19)
14587: stepName = "helpers.CheckFeature"
14588: CheckFeature(doc, hole20, volume21, "change", "model.Holes.AddFinite", False)
            Case "F10a"
14590: stepName = "helpers.ComponentFile"
14591: filename1 = ComponentFile(doc, "F10a-block")
14592: stepName = "doc.Occurrences.AddByFilename"
14593: occurrence2 = doc.Occurrences.AddByFilename(filename1)
14594: stepName = "helpers.ClearInitialRelations"
14595: ClearInitialRelations(occurrence2)
14596: stepName = "occurrence2.PutTransform"
14597: occurrence2.PutTransform(0, 0, 0, 0, 0, 0)
14598: stepName = "doc.Relations3d.AddGround"
14599: ground3 = doc.Relations3d.AddGround(occurrence2)
14600: stepName = "helpers.ComponentFile"
14601: filename4 = ComponentFile(doc, "F10a-pin")
14602: stepName = "doc.Occurrences.AddByFilename"
14603: occurrence5 = doc.Occurrences.AddByFilename(filename4)
14604: stepName = "helpers.ClearInitialRelations"
14605: ClearInitialRelations(occurrence5)
14606: stepName = "occurrence5.PutTransform"
14607: occurrence5.PutTransform(0, 0, 0, 0, 0, 0)
14608: stepName = "helpers.FusionJoint"
14609: FusionJoint(doc, occurrence2, occurrence5, "rigid", 0.0)
14610: stepName = "helpers.CheckAssembly"
14611: CheckAssembly(doc, 2, 4, 3)
            Case "F10b"
14613: stepName = "helpers.ComponentFile"
14614: filename1 = ComponentFile(doc, "F10b-block")
14615: stepName = "doc.Occurrences.AddByFilename"
14616: occurrence2 = doc.Occurrences.AddByFilename(filename1)
14617: stepName = "helpers.ClearInitialRelations"
14618: ClearInitialRelations(occurrence2)
14619: stepName = "occurrence2.PutTransform"
14620: occurrence2.PutTransform(0, 0, 0, 0, 0, 0)
14621: stepName = "doc.Relations3d.AddGround"
14622: ground3 = doc.Relations3d.AddGround(occurrence2)
14623: stepName = "helpers.ComponentFile"
14624: filename4 = ComponentFile(doc, "F10b-pin")
14625: stepName = "doc.Occurrences.AddByFilename"
14626: occurrence5 = doc.Occurrences.AddByFilename(filename4)
14627: stepName = "helpers.ClearInitialRelations"
14628: ClearInitialRelations(occurrence5)
14629: stepName = "occurrence5.PutTransform"
14630: occurrence5.PutTransform(0, 0, 0, 0, 0, 0)
14631: stepName = "helpers.FusionJoint"
14632: FusionJoint(doc, occurrence2, occurrence5, "revolute", 0.0)
14633: stepName = "helpers.CheckAssembly"
14634: CheckAssembly(doc, 2, 3, 2)
            Case "F10c"
14636: stepName = "helpers.ComponentFile"
14637: filename1 = ComponentFile(doc, "F10c-block")
14638: stepName = "doc.Occurrences.AddByFilename"
14639: occurrence2 = doc.Occurrences.AddByFilename(filename1)
14640: stepName = "helpers.ClearInitialRelations"
14641: ClearInitialRelations(occurrence2)
14642: stepName = "occurrence2.PutTransform"
14643: occurrence2.PutTransform(0, 0, 0, 0, 0, 0)
14644: stepName = "doc.Relations3d.AddGround"
14645: ground3 = doc.Relations3d.AddGround(occurrence2)
14646: stepName = "helpers.ComponentFile"
14647: filename4 = ComponentFile(doc, "F10c-pin")
14648: stepName = "doc.Occurrences.AddByFilename"
14649: occurrence5 = doc.Occurrences.AddByFilename(filename4)
14650: stepName = "helpers.ClearInitialRelations"
14651: ClearInitialRelations(occurrence5)
14652: stepName = "occurrence5.PutTransform"
14653: occurrence5.PutTransform(0, 0, 0, 0, 0, 0)
14654: stepName = "helpers.FusionJoint"
14655: FusionJoint(doc, occurrence2, occurrence5, "slider", 0.0)
14656: stepName = "helpers.CheckAssembly"
14657: CheckAssembly(doc, 2, 3, 2)
            Case "F10d"
14659: stepName = "helpers.ComponentFile"
14660: filename1 = ComponentFile(doc, "F10d-block")
14661: stepName = "doc.Occurrences.AddByFilename"
14662: occurrence2 = doc.Occurrences.AddByFilename(filename1)
14663: stepName = "helpers.ClearInitialRelations"
14664: ClearInitialRelations(occurrence2)
14665: stepName = "occurrence2.PutTransform"
14666: occurrence2.PutTransform(0, 0, 0, 0, 0, 0)
14667: stepName = "doc.Relations3d.AddGround"
14668: ground3 = doc.Relations3d.AddGround(occurrence2)
14669: stepName = "helpers.ComponentFile"
14670: filename4 = ComponentFile(doc, "F10d-pin")
14671: stepName = "doc.Occurrences.AddByFilename"
14672: occurrence5 = doc.Occurrences.AddByFilename(filename4)
14673: stepName = "helpers.ClearInitialRelations"
14674: ClearInitialRelations(occurrence5)
14675: stepName = "occurrence5.PutTransform"
14676: occurrence5.PutTransform(0, 0, 0, 0, 0, 0)
14677: stepName = "helpers.FusionJoint"
14678: FusionJoint(doc, occurrence2, occurrence5, "rigid", 0.0)
14679: stepName = "ground3.Delete"
14680: ground3.Delete()
14681: stepName = "helpers.CheckAssembly"
14682: CheckAssembly(doc, 2, 3, 3)
            Case "F10e"
14684: stepName = "helpers.ComponentFile"
14685: filename1 = ComponentFile(doc, "F10e-block")
14686: stepName = "doc.Occurrences.AddByFilename"
14687: occurrence2 = doc.Occurrences.AddByFilename(filename1)
14688: stepName = "helpers.ClearInitialRelations"
14689: ClearInitialRelations(occurrence2)
14690: stepName = "occurrence2.PutTransform"
14691: occurrence2.PutTransform(0, 0, 0, 0, 0, 0)
14692: stepName = "doc.Relations3d.AddGround"
14693: ground3 = doc.Relations3d.AddGround(occurrence2)
14694: stepName = "helpers.ComponentFile"
14695: filename4 = ComponentFile(doc, "F10e-pin")
14696: stepName = "doc.Occurrences.AddByFilename"
14697: occurrence5 = doc.Occurrences.AddByFilename(filename4)
14698: stepName = "helpers.ClearInitialRelations"
14699: ClearInitialRelations(occurrence5)
14700: stepName = "occurrence5.PutTransform"
14701: occurrence5.PutTransform(0, 0, 0, 0, 0, 0)
14702: stepName = "helpers.FusionJoint"
14703: FusionJoint(doc, occurrence2, occurrence5, "rigid", 0.0)
14704: stepName = "occurrence5.Visible"
14705: occurrence5.Visible = False
14706: stepName = "helpers.CheckAssembly"
14707: CheckAssembly(doc, 2, 4, 3)
            Case "F10f"
14709: stepName = "helpers.ComponentFile"
14710: filename1 = ComponentFile(doc, "F10f-block")
14711: stepName = "doc.Occurrences.AddByFilename"
14712: occurrence2 = doc.Occurrences.AddByFilename(filename1)
14713: stepName = "helpers.ClearInitialRelations"
14714: ClearInitialRelations(occurrence2)
14715: stepName = "occurrence2.PutTransform"
14716: occurrence2.PutTransform(0, 0, 0, 0, 0, 0)
14717: stepName = "doc.Relations3d.AddGround"
14718: ground3 = doc.Relations3d.AddGround(occurrence2)
14719: stepName = "helpers.ComponentFile"
14720: filename4 = ComponentFile(doc, "F10f-pin")
14721: stepName = "doc.Occurrences.AddByFilename"
14722: occurrence5 = doc.Occurrences.AddByFilename(filename4)
14723: stepName = "helpers.ClearInitialRelations"
14724: ClearInitialRelations(occurrence5)
14725: stepName = "occurrence5.PutTransform"
14726: occurrence5.PutTransform(0, 0, 0, 0, 0, 0)
14727: stepName = "helpers.FusionJoint"
14728: FusionJoint(doc, occurrence2, occurrence5, "slider", 0.0)
14729: stepName = "helpers.DriveJoint"
14730: DriveJoint(occurrence5, "slider", 0.005, 0)
14731: stepName = "helpers.CheckAssembly"
14732: CheckAssembly(doc, 2, 3, 2)
            Case "F10g"
14734: stepName = "helpers.ComponentFile"
14735: filename1 = ComponentFile(doc, "F10g-block")
14736: stepName = "doc.Occurrences.AddByFilename"
14737: occurrence2 = doc.Occurrences.AddByFilename(filename1)
14738: stepName = "helpers.ClearInitialRelations"
14739: ClearInitialRelations(occurrence2)
14740: stepName = "occurrence2.PutTransform"
14741: occurrence2.PutTransform(0, 0, 0, 0, 0, 0)
14742: stepName = "doc.Relations3d.AddGround"
14743: ground3 = doc.Relations3d.AddGround(occurrence2)
14744: stepName = "helpers.ComponentFile"
14745: filename4 = ComponentFile(doc, "F10g-pin")
14746: stepName = "doc.Occurrences.AddByFilename"
14747: occurrence5 = doc.Occurrences.AddByFilename(filename4)
14748: stepName = "helpers.ClearInitialRelations"
14749: ClearInitialRelations(occurrence5)
14750: stepName = "occurrence5.PutTransform"
14751: occurrence5.PutTransform(0, 0, 0, 0, 0, 0)
14752: stepName = "helpers.FusionJoint"
14753: FusionJoint(doc, occurrence2, occurrence5, "revolute", 0.0)
14754: stepName = "helpers.DriveJoint"
14755: DriveJoint(occurrence5, "revolute", 0.0, 90)
14756: stepName = "helpers.CheckAssembly"
14757: CheckAssembly(doc, 2, 3, 2)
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
14771: stepName = "helpers.BasePlane"
14772: plane1 = BasePlane(doc, "XZ")
14773: stepName = "doc.ProfileSets.Add"
14774: ps2 = doc.ProfileSets.Add()
14775: stepName = "ps2.Profiles.Add"
14776: profile3 = ps2.Profiles.Add(plane1)
14777: stepName = "profile3.Lines2d.AddBy2Points"
14778: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.04, 0.0, 0.0, 0), Coordinate(profile3, 0.04, 0.0, 0.0, 1))
14779: stepName = "profile3.Dimensions.Constraint"
14780: profile3.Dimensions.Constraint = False
14781: stepName = "profile3.Dimensions.AddLength"
14782: dimension5 = profile3.Dimensions.AddLength(line4)
14783: stepName = "profile3.Lines2d.AddBy2Points"
14784: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.04, 0.0, 0.0, 0), Coordinate(profile3, 0.04, 0.0, 0.0, 1), Coordinate(profile3, 0.04, 0.0, 0.005, 0), Coordinate(profile3, 0.04, 0.0, 0.005, 1))
14785: stepName = "profile3.Dimensions.Constraint"
14786: profile3.Dimensions.Constraint = False
14787: stepName = "profile3.Dimensions.AddLength"
14788: dimension7 = profile3.Dimensions.AddLength(line6)
14789: stepName = "profile3.Lines2d.AddBy2Points"
14790: line8 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.04, 0.0, 0.005, 0), Coordinate(profile3, 0.04, 0.0, 0.005, 1), Coordinate(profile3, 0.005, 0.0, 0.005, 0), Coordinate(profile3, 0.005, 0.0, 0.005, 1))
14791: stepName = "profile3.Dimensions.Constraint"
14792: profile3.Dimensions.Constraint = False
14793: stepName = "profile3.Dimensions.AddLength"
14794: dimension9 = profile3.Dimensions.AddLength(line8)
14795: stepName = "profile3.Lines2d.AddBy2Points"
14796: line10 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.005, 0.0, 0.005, 0), Coordinate(profile3, 0.005, 0.0, 0.005, 1), Coordinate(profile3, 0.005, 0.0, 0.03, 0), Coordinate(profile3, 0.005, 0.0, 0.03, 1))
14797: stepName = "profile3.Dimensions.Constraint"
14798: profile3.Dimensions.Constraint = False
14799: stepName = "profile3.Dimensions.AddLength"
14800: dimension11 = profile3.Dimensions.AddLength(line10)
14801: stepName = "profile3.Lines2d.AddBy2Points"
14802: line12 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.005, 0.0, 0.03, 0), Coordinate(profile3, 0.005, 0.0, 0.03, 1), Coordinate(profile3, 0.0, 0.0, 0.03, 0), Coordinate(profile3, 0.0, 0.0, 0.03, 1))
14803: stepName = "profile3.Dimensions.Constraint"
14804: profile3.Dimensions.Constraint = False
14805: stepName = "profile3.Dimensions.AddLength"
14806: dimension13 = profile3.Dimensions.AddLength(line12)
14807: stepName = "profile3.Lines2d.AddBy2Points"
14808: line14 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.03, 0), Coordinate(profile3, 0.0, 0.0, 0.03, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
14809: stepName = "profile3.Dimensions.Constraint"
14810: profile3.Dimensions.Constraint = False
14811: stepName = "profile3.Dimensions.AddLength"
14812: dimension15 = profile3.Dimensions.AddLength(line14)
14813: stepName = "profile3.Relations2d.AddKeypoint"
14814: profile3.Relations2d.AddKeypoint(line4, 1, line6, 0)
14815: stepName = "profile3.Relations2d.AddKeypoint"
14816: profile3.Relations2d.AddKeypoint(line6, 1, line8, 0)
14817: stepName = "profile3.Relations2d.AddKeypoint"
14818: profile3.Relations2d.AddKeypoint(line8, 1, line10, 0)
14819: stepName = "profile3.Relations2d.AddKeypoint"
14820: profile3.Relations2d.AddKeypoint(line10, 1, line12, 0)
14821: stepName = "profile3.Relations2d.AddKeypoint"
14822: profile3.Relations2d.AddKeypoint(line12, 1, line14, 0)
14823: stepName = "profile3.Relations2d.AddFix"
14824: profile3.Relations2d.AddFix(line4)
14825: stepName = "profile3.End"
14826: validation16 = profile3.[End](12)
14827: If CInt(validation16) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation16))
14828: stepName = "profile3.Visible"
14829: profile3.Visible = False
14830: stepName = "helpers.BodyVolume"
14831: volume17 = BodyVolume(doc)
14832: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
14833: array314 = TypedArray("Profile", New Object() {profile3})
14834: model = doc.Models.AddFiniteExtrudedProtrusion(1, array314, PlaneSide(plane1, 1, 2), 0.03)
14835: stepName = "helpers.CheckFeature"
14836: CheckFeature(doc, model, volume17, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
14837: stepName = "model.ExtrudedProtrusions.Item"
14838: feature18 = model.ExtrudedProtrusions.Item(1)
14839: stepName = "helpers.FaceAt"
14840: face19 = FaceAt(model, 0.025, 0.015, 0.005, 0, 0, 1)
14841: stepName = "doc.RefPlanes.AddParallelByDistance"
14842: plane20 = doc.RefPlanes.AddParallelByDistance(face19, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
14843: stepName = "doc.ProfileSets.Add"
14844: ps21 = doc.ProfileSets.Add()
14845: stepName = "ps21.Profiles.Add"
14846: profile22 = ps21.Profiles.Add(plane20)
14847: stepName = "profile22.Holes2d.Add"
14848: point23 = profile22.Holes2d.Add(Coordinate(profile22, 0.025, 0.015, 0.005, 0), Coordinate(profile22, 0.025, 0.015, 0.005, 1))
14849: stepName = "profile22.End"
14850: validation24 = profile22.[End](1)
14851: If CInt(validation24) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation24))
14852: stepName = "profile22.Visible"
14853: profile22.Visible = False
14854: stepName = "doc.HoleDataCollection.Add"
14855: holedata25 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.006, 0.0, 0.0, 0.0, 0.0, 0)
14856: stepName = "helpers.BodyVolume"
14857: volume27 = BodyVolume(doc)
14858: stepName = "model.Holes.AddThroughAll"
14859: hole26 = model.Holes.AddThroughAll(profile22, 1, holedata25)
14860: stepName = "helpers.CheckFeature"
14861: CheckFeature(doc, hole26, volume27, "change", "model.Holes.AddThroughAll", False)
            Case "D05a"
            Case "D06a"
14864: stepName = "helpers.BasePlane"
14865: plane1 = BasePlane(doc, "XY")
14866: stepName = "doc.ProfileSets.Add"
14867: ps2 = doc.ProfileSets.Add()
14868: stepName = "ps2.Profiles.Add"
14869: profile3 = ps2.Profiles.Add(plane1)
14870: stepName = "profile3.Lines2d.AddBy2Points"
14871: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.06, 0.0, 0.0, 0), Coordinate(profile3, 0.06, 0.0, 0.0, 1))
14872: stepName = "profile3.Dimensions.Constraint"
14873: profile3.Dimensions.Constraint = False
14874: stepName = "profile3.Dimensions.AddLength"
14875: dimension5 = profile3.Dimensions.AddLength(line4)
14876: stepName = "profile3.Lines2d.AddBy2Points"
14877: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.06, 0.0, 0.0, 0), Coordinate(profile3, 0.06, 0.0, 0.0, 1), Coordinate(profile3, 0.06, 0.02, 0.0, 0), Coordinate(profile3, 0.06, 0.02, 0.0, 1))
14878: stepName = "profile3.Dimensions.Constraint"
14879: profile3.Dimensions.Constraint = False
14880: stepName = "profile3.Dimensions.AddLength"
14881: dimension7 = profile3.Dimensions.AddLength(line6)
14882: stepName = "profile3.Lines2d.AddBy2Points"
14883: line8 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.06, 0.02, 0.0, 0), Coordinate(profile3, 0.06, 0.02, 0.0, 1), Coordinate(profile3, 0.04, 0.04, 0.0, 0), Coordinate(profile3, 0.04, 0.04, 0.0, 1))
14884: stepName = "profile3.Dimensions.Constraint"
14885: profile3.Dimensions.Constraint = False
14886: stepName = "profile3.Dimensions.AddLength"
14887: dimension9 = profile3.Dimensions.AddLength(line8)
14888: stepName = "profile3.Lines2d.AddBy2Points"
14889: line10 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.04, 0.04, 0.0, 0), Coordinate(profile3, 0.04, 0.04, 0.0, 1), Coordinate(profile3, 0.0, 0.04, 0.0, 0), Coordinate(profile3, 0.0, 0.04, 0.0, 1))
14890: stepName = "profile3.Dimensions.Constraint"
14891: profile3.Dimensions.Constraint = False
14892: stepName = "profile3.Dimensions.AddLength"
14893: dimension11 = profile3.Dimensions.AddLength(line10)
14894: stepName = "profile3.Lines2d.AddBy2Points"
14895: line12 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.04, 0.0, 0), Coordinate(profile3, 0.0, 0.04, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
14896: stepName = "profile3.Dimensions.Constraint"
14897: profile3.Dimensions.Constraint = False
14898: stepName = "profile3.Dimensions.AddLength"
14899: dimension13 = profile3.Dimensions.AddLength(line12)
14900: stepName = "profile3.Relations2d.AddKeypoint"
14901: profile3.Relations2d.AddKeypoint(line4, 1, line6, 0)
14902: stepName = "profile3.Relations2d.AddKeypoint"
14903: profile3.Relations2d.AddKeypoint(line6, 1, line8, 0)
14904: stepName = "profile3.Relations2d.AddKeypoint"
14905: profile3.Relations2d.AddKeypoint(line8, 1, line10, 0)
14906: stepName = "profile3.Relations2d.AddKeypoint"
14907: profile3.Relations2d.AddKeypoint(line10, 1, line12, 0)
14908: stepName = "profile3.Relations2d.AddFix"
14909: profile3.Relations2d.AddFix(line4)
14910: stepName = "profile3.End"
14911: validation14 = profile3.[End](12)
14912: If CInt(validation14) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation14))
14913: stepName = "profile3.Visible"
14914: profile3.Visible = False
14915: stepName = "helpers.BodyVolume"
14916: volume15 = BodyVolume(doc)
14917: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
14918: array315 = TypedArray("Profile", New Object() {profile3})
14919: model = doc.Models.AddFiniteExtrudedProtrusion(1, array315, PlaneSide(plane1, 2, 2), 0.01)
14920: stepName = "helpers.CheckFeature"
14921: CheckFeature(doc, model, volume15, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
14922: stepName = "model.ExtrudedProtrusions.Item"
14923: feature16 = model.ExtrudedProtrusions.Item(1)
14924: stepName = "helpers.FaceAt"
14925: face17 = FaceAt(model, 0.02, 0.02, 0.01, 0, 0, 1)
14926: stepName = "doc.RefPlanes.AddParallelByDistance"
14927: plane18 = doc.RefPlanes.AddParallelByDistance(face17, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
14928: stepName = "doc.ProfileSets.Add"
14929: ps19 = doc.ProfileSets.Add()
14930: stepName = "ps19.Profiles.Add"
14931: profile20 = ps19.Profiles.Add(plane18)
14932: stepName = "profile20.Holes2d.Add"
14933: point21 = profile20.Holes2d.Add(Coordinate(profile20, 0.02, 0.02, 0.01, 0), Coordinate(profile20, 0.02, 0.02, 0.01, 1))
14934: stepName = "profile20.End"
14935: validation22 = profile20.[End](1)
14936: If CInt(validation22) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation22))
14937: stepName = "profile20.Visible"
14938: profile20.Visible = False
14939: stepName = "doc.HoleDataCollection.Add"
14940: holedata23 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.01, 0.0, 0.0, 0.0, 0.0, 0)
14941: stepName = "helpers.BodyVolume"
14942: volume25 = BodyVolume(doc)
14943: stepName = "model.Holes.AddThroughAll"
14944: hole24 = model.Holes.AddThroughAll(profile20, 1, holedata23)
14945: stepName = "helpers.CheckFeature"
14946: CheckFeature(doc, hole24, volume25, "change", "model.Holes.AddThroughAll", False)
            Case "D08a"
            Case "D08b"
            Case "D09a"
            Case "D09b"
            Case "A12a/A12-sub"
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
            Case "A12b/A12-sub"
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
            Case "A12c/A12-sub"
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
15016: stepName = "doc.Relations3d.AddGround"
15017: ground6 = doc.Relations3d.AddGround(occurrence5)
15018: stepName = "helpers.CheckAssembly"
15019: CheckAssembly(doc, 2, 2, 0)
            Case "A13a/A13-pair"
15021: stepName = "helpers.Dependency"
15022: filename1 = Dependency("P01a")
15023: stepName = "doc.Occurrences.AddByFilename"
15024: occurrence2 = doc.Occurrences.AddByFilename(filename1)
15025: stepName = "helpers.ClearInitialRelations"
15026: ClearInitialRelations(occurrence2)
15027: stepName = "occurrence2.PutTransform"
15028: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
15029: stepName = "doc.Relations3d.AddGround"
15030: ground3 = doc.Relations3d.AddGround(occurrence2)
15031: stepName = "helpers.Dependency"
15032: filename4 = Dependency("P16a")
15033: stepName = "doc.Occurrences.AddByFilename"
15034: occurrence5 = doc.Occurrences.AddByFilename(filename4)
15035: stepName = "helpers.ClearInitialRelations"
15036: ClearInitialRelations(occurrence5)
15037: stepName = "occurrence5.PutTransform"
15038: occurrence5.PutTransform(0.0, 0.0, 0.01, 0, 0, 0)
15039: stepName = "doc.Relations3d.AddGround"
15040: ground6 = doc.Relations3d.AddGround(occurrence5)
15041: stepName = "helpers.CheckAssembly"
15042: CheckAssembly(doc, 2, 2, 0)
            Case "A13a/A13-mid"
15044: stepName = "helpers.Dependency"
15045: filename1 = Dependency("P02a")
15046: stepName = "doc.Occurrences.AddByFilename"
15047: occurrence2 = doc.Occurrences.AddByFilename(filename1)
15048: stepName = "helpers.ClearInitialRelations"
15049: ClearInitialRelations(occurrence2)
15050: stepName = "occurrence2.PutTransform"
15051: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
15052: stepName = "doc.Relations3d.AddGround"
15053: ground3 = doc.Relations3d.AddGround(occurrence2)
15054: stepName = "helpers.SubAssemblyFile"
15055: filename4 = SubAssemblyFile(doc, "A13a/A13-pair", "A13-pair")
15056: stepName = "doc.Occurrences.AddByFilename"
15057: occurrence5 = doc.Occurrences.AddByFilename(filename4)
15058: stepName = "helpers.ClearInitialRelations"
15059: ClearInitialRelations(occurrence5)
15060: stepName = "occurrence5.PutTransform"
15061: occurrence5.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
15062: stepName = "doc.Relations3d.AddGround"
15063: ground6 = doc.Relations3d.AddGround(occurrence5)
15064: stepName = "helpers.CheckAssembly"
15065: CheckAssembly(doc, 2, 2, 0)
            Case "A13b/A13-pair"
15067: stepName = "helpers.Dependency"
15068: filename1 = Dependency("P01a")
15069: stepName = "doc.Occurrences.AddByFilename"
15070: occurrence2 = doc.Occurrences.AddByFilename(filename1)
15071: stepName = "helpers.ClearInitialRelations"
15072: ClearInitialRelations(occurrence2)
15073: stepName = "occurrence2.PutTransform"
15074: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
15075: stepName = "doc.Relations3d.AddGround"
15076: ground3 = doc.Relations3d.AddGround(occurrence2)
15077: stepName = "helpers.Dependency"
15078: filename4 = Dependency("P16a")
15079: stepName = "doc.Occurrences.AddByFilename"
15080: occurrence5 = doc.Occurrences.AddByFilename(filename4)
15081: stepName = "helpers.ClearInitialRelations"
15082: ClearInitialRelations(occurrence5)
15083: stepName = "occurrence5.PutTransform"
15084: occurrence5.PutTransform(0.0, 0.0, 0.01, 0, 0, 0)
15085: stepName = "doc.Relations3d.AddGround"
15086: ground6 = doc.Relations3d.AddGround(occurrence5)
15087: stepName = "helpers.CheckAssembly"
15088: CheckAssembly(doc, 2, 2, 0)
            Case "A13b/A13-mid"
15090: stepName = "helpers.Dependency"
15091: filename1 = Dependency("P02a")
15092: stepName = "doc.Occurrences.AddByFilename"
15093: occurrence2 = doc.Occurrences.AddByFilename(filename1)
15094: stepName = "helpers.ClearInitialRelations"
15095: ClearInitialRelations(occurrence2)
15096: stepName = "occurrence2.PutTransform"
15097: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
15098: stepName = "doc.Relations3d.AddGround"
15099: ground3 = doc.Relations3d.AddGround(occurrence2)
15100: stepName = "helpers.SubAssemblyFile"
15101: filename4 = SubAssemblyFile(doc, "A13b/A13-pair", "A13-pair")
15102: stepName = "doc.Occurrences.AddByFilename"
15103: occurrence5 = doc.Occurrences.AddByFilename(filename4)
15104: stepName = "helpers.ClearInitialRelations"
15105: ClearInitialRelations(occurrence5)
15106: stepName = "occurrence5.PutTransform"
15107: occurrence5.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
15108: stepName = "doc.Relations3d.AddGround"
15109: ground6 = doc.Relations3d.AddGround(occurrence5)
15110: stepName = "helpers.CheckAssembly"
15111: CheckAssembly(doc, 2, 2, 0)
            Case "A21a/A21-pair"
15113: stepName = "helpers.Dependency"
15114: filename1 = Dependency("P01a")
15115: stepName = "doc.Occurrences.AddByFilename"
15116: occurrence2 = doc.Occurrences.AddByFilename(filename1)
15117: stepName = "helpers.ClearInitialRelations"
15118: ClearInitialRelations(occurrence2)
15119: stepName = "occurrence2.PutTransform"
15120: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
15121: stepName = "doc.Relations3d.AddGround"
15122: ground3 = doc.Relations3d.AddGround(occurrence2)
15123: stepName = "helpers.Dependency"
15124: filename4 = Dependency("P16a")
15125: stepName = "doc.Occurrences.AddByFilename"
15126: occurrence5 = doc.Occurrences.AddByFilename(filename4)
15127: stepName = "helpers.ClearInitialRelations"
15128: ClearInitialRelations(occurrence5)
15129: stepName = "occurrence5.PutTransform"
15130: occurrence5.PutTransform(0.0, 0.0, 0.01, 0, 0, 0)
15131: stepName = "doc.Relations3d.AddGround"
15132: ground6 = doc.Relations3d.AddGround(occurrence5)
15133: stepName = "helpers.CheckAssembly"
15134: CheckAssembly(doc, 2, 2, 0)
            Case "A21b/A21-pair"
15136: stepName = "helpers.Dependency"
15137: filename1 = Dependency("P01a")
15138: stepName = "doc.Occurrences.AddByFilename"
15139: occurrence2 = doc.Occurrences.AddByFilename(filename1)
15140: stepName = "helpers.ClearInitialRelations"
15141: ClearInitialRelations(occurrence2)
15142: stepName = "occurrence2.PutTransform"
15143: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
15144: stepName = "doc.Relations3d.AddGround"
15145: ground3 = doc.Relations3d.AddGround(occurrence2)
15146: stepName = "helpers.Dependency"
15147: filename4 = Dependency("P16a")
15148: stepName = "doc.Occurrences.AddByFilename"
15149: occurrence5 = doc.Occurrences.AddByFilename(filename4)
15150: stepName = "helpers.ClearInitialRelations"
15151: ClearInitialRelations(occurrence5)
15152: stepName = "occurrence5.PutTransform"
15153: occurrence5.PutTransform(0.0, 0.0, 0.01, 0, 0, 0)
15154: stepName = "doc.Relations3d.AddGround"
15155: ground6 = doc.Relations3d.AddGround(occurrence5)
15156: stepName = "helpers.CheckAssembly"
15157: CheckAssembly(doc, 2, 2, 0)
            Case "A21c/A21-pair"
15159: stepName = "helpers.Dependency"
15160: filename1 = Dependency("P01a")
15161: stepName = "doc.Occurrences.AddByFilename"
15162: occurrence2 = doc.Occurrences.AddByFilename(filename1)
15163: stepName = "helpers.ClearInitialRelations"
15164: ClearInitialRelations(occurrence2)
15165: stepName = "occurrence2.PutTransform"
15166: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
15167: stepName = "doc.Relations3d.AddGround"
15168: ground3 = doc.Relations3d.AddGround(occurrence2)
15169: stepName = "helpers.Dependency"
15170: filename4 = Dependency("P16a")
15171: stepName = "doc.Occurrences.AddByFilename"
15172: occurrence5 = doc.Occurrences.AddByFilename(filename4)
15173: stepName = "helpers.ClearInitialRelations"
15174: ClearInitialRelations(occurrence5)
15175: stepName = "occurrence5.PutTransform"
15176: occurrence5.PutTransform(0.0, 0.0, 0.01, 0, 0, 0)
15177: stepName = "doc.Relations3d.AddGround"
15178: ground6 = doc.Relations3d.AddGround(occurrence5)
15179: stepName = "helpers.CheckAssembly"
15180: CheckAssembly(doc, 2, 2, 0)
            Case "A22a/A21-pair"
15182: stepName = "helpers.Dependency"
15183: filename1 = Dependency("P01a")
15184: stepName = "doc.Occurrences.AddByFilename"
15185: occurrence2 = doc.Occurrences.AddByFilename(filename1)
15186: stepName = "helpers.ClearInitialRelations"
15187: ClearInitialRelations(occurrence2)
15188: stepName = "occurrence2.PutTransform"
15189: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
15190: stepName = "doc.Relations3d.AddGround"
15191: ground3 = doc.Relations3d.AddGround(occurrence2)
15192: stepName = "helpers.Dependency"
15193: filename4 = Dependency("P16a")
15194: stepName = "doc.Occurrences.AddByFilename"
15195: occurrence5 = doc.Occurrences.AddByFilename(filename4)
15196: stepName = "helpers.ClearInitialRelations"
15197: ClearInitialRelations(occurrence5)
15198: stepName = "occurrence5.PutTransform"
15199: occurrence5.PutTransform(0.0, 0.0, 0.01, 0, 0, 0)
15200: stepName = "doc.Relations3d.AddGround"
15201: ground6 = doc.Relations3d.AddGround(occurrence5)
15202: stepName = "helpers.CheckAssembly"
15203: CheckAssembly(doc, 2, 2, 0)
            Case "A22b/A21-pair"
15205: stepName = "helpers.Dependency"
15206: filename1 = Dependency("P01a")
15207: stepName = "doc.Occurrences.AddByFilename"
15208: occurrence2 = doc.Occurrences.AddByFilename(filename1)
15209: stepName = "helpers.ClearInitialRelations"
15210: ClearInitialRelations(occurrence2)
15211: stepName = "occurrence2.PutTransform"
15212: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
15213: stepName = "doc.Relations3d.AddGround"
15214: ground3 = doc.Relations3d.AddGround(occurrence2)
15215: stepName = "helpers.Dependency"
15216: filename4 = Dependency("P16a")
15217: stepName = "doc.Occurrences.AddByFilename"
15218: occurrence5 = doc.Occurrences.AddByFilename(filename4)
15219: stepName = "helpers.ClearInitialRelations"
15220: ClearInitialRelations(occurrence5)
15221: stepName = "occurrence5.PutTransform"
15222: occurrence5.PutTransform(0.0, 0.0, 0.01, 0, 0, 0)
15223: stepName = "doc.Relations3d.AddGround"
15224: ground6 = doc.Relations3d.AddGround(occurrence5)
15225: stepName = "helpers.CheckAssembly"
15226: CheckAssembly(doc, 2, 2, 0)
            Case "A24a/A24-pair"
15228: stepName = "helpers.Dependency"
15229: filename1 = Dependency("P01a")
15230: stepName = "doc.Occurrences.AddByFilename"
15231: occurrence2 = doc.Occurrences.AddByFilename(filename1)
15232: stepName = "helpers.ClearInitialRelations"
15233: ClearInitialRelations(occurrence2)
15234: stepName = "occurrence2.PutTransform"
15235: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
15236: stepName = "doc.Relations3d.AddGround"
15237: ground3 = doc.Relations3d.AddGround(occurrence2)
15238: stepName = "helpers.Dependency"
15239: filename4 = Dependency("P16a")
15240: stepName = "doc.Occurrences.AddByFilename"
15241: occurrence5 = doc.Occurrences.AddByFilename(filename4)
15242: stepName = "helpers.ClearInitialRelations"
15243: ClearInitialRelations(occurrence5)
15244: stepName = "occurrence5.PutTransform"
15245: occurrence5.PutTransform(0.0, 0.0, 0.01, 0, 0, 0)
15246: stepName = "occurrence5.OccurrenceDocument.Models.Item"
15247: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
15248: stepName = "helpers.FaceAt"
15249: face7 = FaceAt(componentmodel6, 0.0, 0.0, 0.0, 0, 0, -1)
15250: stepName = "doc.CreateReference"
15251: reference8 = doc.CreateReference(occurrence5, face7)
15252: stepName = "occurrence2.OccurrenceDocument.Models.Item"
15253: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
15254: stepName = "helpers.FaceAt"
15255: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.01, 0, 0, 1)
15256: stepName = "doc.CreateReference"
15257: reference11 = doc.CreateReference(occurrence2, face10)
15258: stepName = "doc.Relations3d.AddPlanar"
15259: array316 = TypedArray("Double", New Object() {0.0, 0.0, 0.0})
15260: array317 = TypedArray("Double", New Object() {0.0, 0.0, 0.01})
15261: relation12 = doc.Relations3d.AddPlanar(reference8, reference11, False, array316, array317)
15262: stepName = "relation12.FixedOffset"
15263: relation12.FixedOffset = True
15264: stepName = "relation12.Offset"
15265: relation12.Offset = 0.0
15266: stepName = "relation12.NormalsAligned"
15267: relation12.NormalsAligned = False
15268: stepName = "helpers.CheckJoint"
15269: CheckJoint(relation12, "planar", 0.0, 0.0, False)
15270: stepName = "helpers.CheckAssembly"
15271: CheckAssembly(doc, 2, 2, 1)
            Case "A24b/A24-pair"
15273: stepName = "helpers.Dependency"
15274: filename1 = Dependency("P01a")
15275: stepName = "doc.Occurrences.AddByFilename"
15276: occurrence2 = doc.Occurrences.AddByFilename(filename1)
15277: stepName = "helpers.ClearInitialRelations"
15278: ClearInitialRelations(occurrence2)
15279: stepName = "occurrence2.PutTransform"
15280: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
15281: stepName = "doc.Relations3d.AddGround"
15282: ground3 = doc.Relations3d.AddGround(occurrence2)
15283: stepName = "helpers.Dependency"
15284: filename4 = Dependency("P16a")
15285: stepName = "doc.Occurrences.AddByFilename"
15286: occurrence5 = doc.Occurrences.AddByFilename(filename4)
15287: stepName = "helpers.ClearInitialRelations"
15288: ClearInitialRelations(occurrence5)
15289: stepName = "occurrence5.PutTransform"
15290: occurrence5.PutTransform(0.0, 0.0, 0.01, 0, 0, 0)
15291: stepName = "occurrence5.OccurrenceDocument.Models.Item"
15292: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
15293: stepName = "helpers.FaceAt"
15294: face7 = FaceAt(componentmodel6, 0.0, 0.0, 0.0, 0, 0, -1)
15295: stepName = "doc.CreateReference"
15296: reference8 = doc.CreateReference(occurrence5, face7)
15297: stepName = "occurrence2.OccurrenceDocument.Models.Item"
15298: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
15299: stepName = "helpers.FaceAt"
15300: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.01, 0, 0, 1)
15301: stepName = "doc.CreateReference"
15302: reference11 = doc.CreateReference(occurrence2, face10)
15303: stepName = "doc.Relations3d.AddPlanar"
15304: array318 = TypedArray("Double", New Object() {0.0, 0.0, 0.0})
15305: array319 = TypedArray("Double", New Object() {0.0, 0.0, 0.01})
15306: relation12 = doc.Relations3d.AddPlanar(reference8, reference11, False, array318, array319)
15307: stepName = "relation12.FixedOffset"
15308: relation12.FixedOffset = True
15309: stepName = "relation12.Offset"
15310: relation12.Offset = 0.0
15311: stepName = "relation12.NormalsAligned"
15312: relation12.NormalsAligned = False
15313: stepName = "helpers.CheckJoint"
15314: CheckJoint(relation12, "planar", 0.0, 0.0, False)
15315: stepName = "helpers.CheckAssembly"
15316: CheckAssembly(doc, 2, 2, 1)
            Case "F10a-block"
15318: stepName = "helpers.BasePlane"
15319: plane1 = BasePlane(doc, "XY")
15320: stepName = "doc.ProfileSets.Add"
15321: ps2 = doc.ProfileSets.Add()
15322: stepName = "ps2.Profiles.Add"
15323: profile3 = ps2.Profiles.Add(plane1)
15324: stepName = "profile3.Lines2d.AddBy2Points"
15325: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
15326: stepName = "profile3.Lines2d.AddBy2Points"
15327: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
15328: stepName = "profile3.Lines2d.AddBy2Points"
15329: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
15330: stepName = "profile3.Lines2d.AddBy2Points"
15331: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
15332: stepName = "profile3.Relations2d.AddKeypoint"
15333: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
15334: stepName = "profile3.Relations2d.AddKeypoint"
15335: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
15336: stepName = "profile3.Relations2d.AddKeypoint"
15337: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
15338: stepName = "profile3.Relations2d.AddKeypoint"
15339: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
15340: stepName = "profile3.Relations2d.AddFix"
15341: profile3.Relations2d.AddFix(line4)
15342: stepName = "profile3.Relations2d.AddFix"
15343: profile3.Relations2d.AddFix(line6)
15344: stepName = "profile3.Dimensions.Constraint"
15345: profile3.Dimensions.Constraint = False
15346: stepName = "profile3.Dimensions.AddLength"
15347: dimension8 = profile3.Dimensions.AddLength(line4)
15348: stepName = "profile3.Dimensions.AddLength"
15349: dimension9 = profile3.Dimensions.AddLength(line5)
15350: stepName = "profile3.End"
15351: validation10 = profile3.[End](12)
15352: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
15353: stepName = "profile3.Visible"
15354: profile3.Visible = False
15355: stepName = "helpers.BodyVolume"
15356: volume11 = BodyVolume(doc)
15357: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
15358: array320 = TypedArray("Profile", New Object() {profile3})
15359: model = doc.Models.AddFiniteExtrudedProtrusion(1, array320, PlaneSide(plane1, 2, 2), 0.01)
15360: stepName = "helpers.CheckFeature"
15361: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
15362: stepName = "model.ExtrudedProtrusions.Item"
15363: feature12 = model.ExtrudedProtrusions.Item(1)
            Case "F10a-pin"
15365: stepName = "helpers.BasePlane"
15366: plane1 = BasePlane(doc, "XY")
15367: stepName = "doc.ProfileSets.Add"
15368: ps2 = doc.ProfileSets.Add()
15369: stepName = "ps2.Profiles.Add"
15370: profile3 = ps2.Profiles.Add(plane1)
15371: stepName = "profile3.Circles2d.AddByCenterRadius"
15372: circle4 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), 0.0025)
15373: stepName = "profile3.Relations2d.AddFix"
15374: profile3.Relations2d.AddFix(circle4)
15375: stepName = "profile3.Dimensions.Constraint"
15376: profile3.Dimensions.Constraint = False
15377: stepName = "profile3.Dimensions.AddCircularDiameter"
15378: dimension5 = profile3.Dimensions.AddCircularDiameter(circle4)
15379: stepName = "profile3.End"
15380: validation6 = profile3.[End](12)
15381: If CInt(validation6) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation6))
15382: stepName = "profile3.Visible"
15383: profile3.Visible = False
15384: stepName = "helpers.BodyVolume"
15385: volume7 = BodyVolume(doc)
15386: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
15387: array321 = TypedArray("Profile", New Object() {profile3})
15388: model = doc.Models.AddFiniteExtrudedProtrusion(1, array321, PlaneSide(plane1, 2, 2), 0.02)
15389: stepName = "helpers.CheckFeature"
15390: CheckFeature(doc, model, volume7, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
15391: stepName = "model.ExtrudedProtrusions.Item"
15392: feature8 = model.ExtrudedProtrusions.Item(1)
            Case "F10b-block"
15394: stepName = "helpers.BasePlane"
15395: plane1 = BasePlane(doc, "XY")
15396: stepName = "doc.ProfileSets.Add"
15397: ps2 = doc.ProfileSets.Add()
15398: stepName = "ps2.Profiles.Add"
15399: profile3 = ps2.Profiles.Add(plane1)
15400: stepName = "profile3.Lines2d.AddBy2Points"
15401: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
15402: stepName = "profile3.Lines2d.AddBy2Points"
15403: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
15404: stepName = "profile3.Lines2d.AddBy2Points"
15405: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
15406: stepName = "profile3.Lines2d.AddBy2Points"
15407: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
15408: stepName = "profile3.Relations2d.AddKeypoint"
15409: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
15410: stepName = "profile3.Relations2d.AddKeypoint"
15411: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
15412: stepName = "profile3.Relations2d.AddKeypoint"
15413: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
15414: stepName = "profile3.Relations2d.AddKeypoint"
15415: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
15416: stepName = "profile3.Relations2d.AddFix"
15417: profile3.Relations2d.AddFix(line4)
15418: stepName = "profile3.Relations2d.AddFix"
15419: profile3.Relations2d.AddFix(line6)
15420: stepName = "profile3.Dimensions.Constraint"
15421: profile3.Dimensions.Constraint = False
15422: stepName = "profile3.Dimensions.AddLength"
15423: dimension8 = profile3.Dimensions.AddLength(line4)
15424: stepName = "profile3.Dimensions.AddLength"
15425: dimension9 = profile3.Dimensions.AddLength(line5)
15426: stepName = "profile3.End"
15427: validation10 = profile3.[End](12)
15428: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
15429: stepName = "profile3.Visible"
15430: profile3.Visible = False
15431: stepName = "helpers.BodyVolume"
15432: volume11 = BodyVolume(doc)
15433: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
15434: array322 = TypedArray("Profile", New Object() {profile3})
15435: model = doc.Models.AddFiniteExtrudedProtrusion(1, array322, PlaneSide(plane1, 2, 2), 0.01)
15436: stepName = "helpers.CheckFeature"
15437: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
15438: stepName = "model.ExtrudedProtrusions.Item"
15439: feature12 = model.ExtrudedProtrusions.Item(1)
            Case "F10b-pin"
15441: stepName = "helpers.BasePlane"
15442: plane1 = BasePlane(doc, "XY")
15443: stepName = "doc.ProfileSets.Add"
15444: ps2 = doc.ProfileSets.Add()
15445: stepName = "ps2.Profiles.Add"
15446: profile3 = ps2.Profiles.Add(plane1)
15447: stepName = "profile3.Circles2d.AddByCenterRadius"
15448: circle4 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), 0.0025)
15449: stepName = "profile3.Relations2d.AddFix"
15450: profile3.Relations2d.AddFix(circle4)
15451: stepName = "profile3.Dimensions.Constraint"
15452: profile3.Dimensions.Constraint = False
15453: stepName = "profile3.Dimensions.AddCircularDiameter"
15454: dimension5 = profile3.Dimensions.AddCircularDiameter(circle4)
15455: stepName = "profile3.End"
15456: validation6 = profile3.[End](12)
15457: If CInt(validation6) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation6))
15458: stepName = "profile3.Visible"
15459: profile3.Visible = False
15460: stepName = "helpers.BodyVolume"
15461: volume7 = BodyVolume(doc)
15462: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
15463: array323 = TypedArray("Profile", New Object() {profile3})
15464: model = doc.Models.AddFiniteExtrudedProtrusion(1, array323, PlaneSide(plane1, 2, 2), 0.02)
15465: stepName = "helpers.CheckFeature"
15466: CheckFeature(doc, model, volume7, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
15467: stepName = "model.ExtrudedProtrusions.Item"
15468: feature8 = model.ExtrudedProtrusions.Item(1)
            Case "F10c-block"
15470: stepName = "helpers.BasePlane"
15471: plane1 = BasePlane(doc, "XY")
15472: stepName = "doc.ProfileSets.Add"
15473: ps2 = doc.ProfileSets.Add()
15474: stepName = "ps2.Profiles.Add"
15475: profile3 = ps2.Profiles.Add(plane1)
15476: stepName = "profile3.Lines2d.AddBy2Points"
15477: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
15478: stepName = "profile3.Lines2d.AddBy2Points"
15479: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
15480: stepName = "profile3.Lines2d.AddBy2Points"
15481: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
15482: stepName = "profile3.Lines2d.AddBy2Points"
15483: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
15484: stepName = "profile3.Relations2d.AddKeypoint"
15485: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
15486: stepName = "profile3.Relations2d.AddKeypoint"
15487: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
15488: stepName = "profile3.Relations2d.AddKeypoint"
15489: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
15490: stepName = "profile3.Relations2d.AddKeypoint"
15491: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
15492: stepName = "profile3.Relations2d.AddFix"
15493: profile3.Relations2d.AddFix(line4)
15494: stepName = "profile3.Relations2d.AddFix"
15495: profile3.Relations2d.AddFix(line6)
15496: stepName = "profile3.Dimensions.Constraint"
15497: profile3.Dimensions.Constraint = False
15498: stepName = "profile3.Dimensions.AddLength"
15499: dimension8 = profile3.Dimensions.AddLength(line4)
15500: stepName = "profile3.Dimensions.AddLength"
15501: dimension9 = profile3.Dimensions.AddLength(line5)
15502: stepName = "profile3.End"
15503: validation10 = profile3.[End](12)
15504: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
15505: stepName = "profile3.Visible"
15506: profile3.Visible = False
15507: stepName = "helpers.BodyVolume"
15508: volume11 = BodyVolume(doc)
15509: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
15510: array324 = TypedArray("Profile", New Object() {profile3})
15511: model = doc.Models.AddFiniteExtrudedProtrusion(1, array324, PlaneSide(plane1, 2, 2), 0.01)
15512: stepName = "helpers.CheckFeature"
15513: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
15514: stepName = "model.ExtrudedProtrusions.Item"
15515: feature12 = model.ExtrudedProtrusions.Item(1)
            Case "F10c-pin"
15517: stepName = "helpers.BasePlane"
15518: plane1 = BasePlane(doc, "XY")
15519: stepName = "doc.ProfileSets.Add"
15520: ps2 = doc.ProfileSets.Add()
15521: stepName = "ps2.Profiles.Add"
15522: profile3 = ps2.Profiles.Add(plane1)
15523: stepName = "profile3.Circles2d.AddByCenterRadius"
15524: circle4 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), 0.0025)
15525: stepName = "profile3.Relations2d.AddFix"
15526: profile3.Relations2d.AddFix(circle4)
15527: stepName = "profile3.Dimensions.Constraint"
15528: profile3.Dimensions.Constraint = False
15529: stepName = "profile3.Dimensions.AddCircularDiameter"
15530: dimension5 = profile3.Dimensions.AddCircularDiameter(circle4)
15531: stepName = "profile3.End"
15532: validation6 = profile3.[End](12)
15533: If CInt(validation6) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation6))
15534: stepName = "profile3.Visible"
15535: profile3.Visible = False
15536: stepName = "helpers.BodyVolume"
15537: volume7 = BodyVolume(doc)
15538: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
15539: array325 = TypedArray("Profile", New Object() {profile3})
15540: model = doc.Models.AddFiniteExtrudedProtrusion(1, array325, PlaneSide(plane1, 2, 2), 0.02)
15541: stepName = "helpers.CheckFeature"
15542: CheckFeature(doc, model, volume7, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
15543: stepName = "model.ExtrudedProtrusions.Item"
15544: feature8 = model.ExtrudedProtrusions.Item(1)
            Case "F10d-block"
15546: stepName = "helpers.BasePlane"
15547: plane1 = BasePlane(doc, "XY")
15548: stepName = "doc.ProfileSets.Add"
15549: ps2 = doc.ProfileSets.Add()
15550: stepName = "ps2.Profiles.Add"
15551: profile3 = ps2.Profiles.Add(plane1)
15552: stepName = "profile3.Lines2d.AddBy2Points"
15553: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
15554: stepName = "profile3.Lines2d.AddBy2Points"
15555: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
15556: stepName = "profile3.Lines2d.AddBy2Points"
15557: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
15558: stepName = "profile3.Lines2d.AddBy2Points"
15559: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
15560: stepName = "profile3.Relations2d.AddKeypoint"
15561: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
15562: stepName = "profile3.Relations2d.AddKeypoint"
15563: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
15564: stepName = "profile3.Relations2d.AddKeypoint"
15565: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
15566: stepName = "profile3.Relations2d.AddKeypoint"
15567: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
15568: stepName = "profile3.Relations2d.AddFix"
15569: profile3.Relations2d.AddFix(line4)
15570: stepName = "profile3.Relations2d.AddFix"
15571: profile3.Relations2d.AddFix(line6)
15572: stepName = "profile3.Dimensions.Constraint"
15573: profile3.Dimensions.Constraint = False
15574: stepName = "profile3.Dimensions.AddLength"
15575: dimension8 = profile3.Dimensions.AddLength(line4)
15576: stepName = "profile3.Dimensions.AddLength"
15577: dimension9 = profile3.Dimensions.AddLength(line5)
15578: stepName = "profile3.End"
15579: validation10 = profile3.[End](12)
15580: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
15581: stepName = "profile3.Visible"
15582: profile3.Visible = False
15583: stepName = "helpers.BodyVolume"
15584: volume11 = BodyVolume(doc)
15585: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
15586: array326 = TypedArray("Profile", New Object() {profile3})
15587: model = doc.Models.AddFiniteExtrudedProtrusion(1, array326, PlaneSide(plane1, 2, 2), 0.01)
15588: stepName = "helpers.CheckFeature"
15589: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
15590: stepName = "model.ExtrudedProtrusions.Item"
15591: feature12 = model.ExtrudedProtrusions.Item(1)
            Case "F10d-pin"
15593: stepName = "helpers.BasePlane"
15594: plane1 = BasePlane(doc, "XY")
15595: stepName = "doc.ProfileSets.Add"
15596: ps2 = doc.ProfileSets.Add()
15597: stepName = "ps2.Profiles.Add"
15598: profile3 = ps2.Profiles.Add(plane1)
15599: stepName = "profile3.Circles2d.AddByCenterRadius"
15600: circle4 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), 0.0025)
15601: stepName = "profile3.Relations2d.AddFix"
15602: profile3.Relations2d.AddFix(circle4)
15603: stepName = "profile3.Dimensions.Constraint"
15604: profile3.Dimensions.Constraint = False
15605: stepName = "profile3.Dimensions.AddCircularDiameter"
15606: dimension5 = profile3.Dimensions.AddCircularDiameter(circle4)
15607: stepName = "profile3.End"
15608: validation6 = profile3.[End](12)
15609: If CInt(validation6) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation6))
15610: stepName = "profile3.Visible"
15611: profile3.Visible = False
15612: stepName = "helpers.BodyVolume"
15613: volume7 = BodyVolume(doc)
15614: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
15615: array327 = TypedArray("Profile", New Object() {profile3})
15616: model = doc.Models.AddFiniteExtrudedProtrusion(1, array327, PlaneSide(plane1, 2, 2), 0.02)
15617: stepName = "helpers.CheckFeature"
15618: CheckFeature(doc, model, volume7, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
15619: stepName = "model.ExtrudedProtrusions.Item"
15620: feature8 = model.ExtrudedProtrusions.Item(1)
            Case "F10e-block"
15622: stepName = "helpers.BasePlane"
15623: plane1 = BasePlane(doc, "XY")
15624: stepName = "doc.ProfileSets.Add"
15625: ps2 = doc.ProfileSets.Add()
15626: stepName = "ps2.Profiles.Add"
15627: profile3 = ps2.Profiles.Add(plane1)
15628: stepName = "profile3.Lines2d.AddBy2Points"
15629: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
15630: stepName = "profile3.Lines2d.AddBy2Points"
15631: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
15632: stepName = "profile3.Lines2d.AddBy2Points"
15633: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
15634: stepName = "profile3.Lines2d.AddBy2Points"
15635: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
15636: stepName = "profile3.Relations2d.AddKeypoint"
15637: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
15638: stepName = "profile3.Relations2d.AddKeypoint"
15639: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
15640: stepName = "profile3.Relations2d.AddKeypoint"
15641: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
15642: stepName = "profile3.Relations2d.AddKeypoint"
15643: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
15644: stepName = "profile3.Relations2d.AddFix"
15645: profile3.Relations2d.AddFix(line4)
15646: stepName = "profile3.Relations2d.AddFix"
15647: profile3.Relations2d.AddFix(line6)
15648: stepName = "profile3.Dimensions.Constraint"
15649: profile3.Dimensions.Constraint = False
15650: stepName = "profile3.Dimensions.AddLength"
15651: dimension8 = profile3.Dimensions.AddLength(line4)
15652: stepName = "profile3.Dimensions.AddLength"
15653: dimension9 = profile3.Dimensions.AddLength(line5)
15654: stepName = "profile3.End"
15655: validation10 = profile3.[End](12)
15656: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
15657: stepName = "profile3.Visible"
15658: profile3.Visible = False
15659: stepName = "helpers.BodyVolume"
15660: volume11 = BodyVolume(doc)
15661: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
15662: array328 = TypedArray("Profile", New Object() {profile3})
15663: model = doc.Models.AddFiniteExtrudedProtrusion(1, array328, PlaneSide(plane1, 2, 2), 0.01)
15664: stepName = "helpers.CheckFeature"
15665: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
15666: stepName = "model.ExtrudedProtrusions.Item"
15667: feature12 = model.ExtrudedProtrusions.Item(1)
            Case "F10e-pin"
15669: stepName = "helpers.BasePlane"
15670: plane1 = BasePlane(doc, "XY")
15671: stepName = "doc.ProfileSets.Add"
15672: ps2 = doc.ProfileSets.Add()
15673: stepName = "ps2.Profiles.Add"
15674: profile3 = ps2.Profiles.Add(plane1)
15675: stepName = "profile3.Circles2d.AddByCenterRadius"
15676: circle4 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), 0.0025)
15677: stepName = "profile3.Relations2d.AddFix"
15678: profile3.Relations2d.AddFix(circle4)
15679: stepName = "profile3.Dimensions.Constraint"
15680: profile3.Dimensions.Constraint = False
15681: stepName = "profile3.Dimensions.AddCircularDiameter"
15682: dimension5 = profile3.Dimensions.AddCircularDiameter(circle4)
15683: stepName = "profile3.End"
15684: validation6 = profile3.[End](12)
15685: If CInt(validation6) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation6))
15686: stepName = "profile3.Visible"
15687: profile3.Visible = False
15688: stepName = "helpers.BodyVolume"
15689: volume7 = BodyVolume(doc)
15690: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
15691: array329 = TypedArray("Profile", New Object() {profile3})
15692: model = doc.Models.AddFiniteExtrudedProtrusion(1, array329, PlaneSide(plane1, 2, 2), 0.02)
15693: stepName = "helpers.CheckFeature"
15694: CheckFeature(doc, model, volume7, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
15695: stepName = "model.ExtrudedProtrusions.Item"
15696: feature8 = model.ExtrudedProtrusions.Item(1)
            Case "F10f-block"
15698: stepName = "helpers.BasePlane"
15699: plane1 = BasePlane(doc, "XY")
15700: stepName = "doc.ProfileSets.Add"
15701: ps2 = doc.ProfileSets.Add()
15702: stepName = "ps2.Profiles.Add"
15703: profile3 = ps2.Profiles.Add(plane1)
15704: stepName = "profile3.Lines2d.AddBy2Points"
15705: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
15706: stepName = "profile3.Lines2d.AddBy2Points"
15707: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
15708: stepName = "profile3.Lines2d.AddBy2Points"
15709: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
15710: stepName = "profile3.Lines2d.AddBy2Points"
15711: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
15712: stepName = "profile3.Relations2d.AddKeypoint"
15713: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
15714: stepName = "profile3.Relations2d.AddKeypoint"
15715: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
15716: stepName = "profile3.Relations2d.AddKeypoint"
15717: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
15718: stepName = "profile3.Relations2d.AddKeypoint"
15719: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
15720: stepName = "profile3.Relations2d.AddFix"
15721: profile3.Relations2d.AddFix(line4)
15722: stepName = "profile3.Relations2d.AddFix"
15723: profile3.Relations2d.AddFix(line6)
15724: stepName = "profile3.Dimensions.Constraint"
15725: profile3.Dimensions.Constraint = False
15726: stepName = "profile3.Dimensions.AddLength"
15727: dimension8 = profile3.Dimensions.AddLength(line4)
15728: stepName = "profile3.Dimensions.AddLength"
15729: dimension9 = profile3.Dimensions.AddLength(line5)
15730: stepName = "profile3.End"
15731: validation10 = profile3.[End](12)
15732: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
15733: stepName = "profile3.Visible"
15734: profile3.Visible = False
15735: stepName = "helpers.BodyVolume"
15736: volume11 = BodyVolume(doc)
15737: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
15738: array330 = TypedArray("Profile", New Object() {profile3})
15739: model = doc.Models.AddFiniteExtrudedProtrusion(1, array330, PlaneSide(plane1, 2, 2), 0.01)
15740: stepName = "helpers.CheckFeature"
15741: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
15742: stepName = "model.ExtrudedProtrusions.Item"
15743: feature12 = model.ExtrudedProtrusions.Item(1)
            Case "F10f-pin"
15745: stepName = "helpers.BasePlane"
15746: plane1 = BasePlane(doc, "XY")
15747: stepName = "doc.ProfileSets.Add"
15748: ps2 = doc.ProfileSets.Add()
15749: stepName = "ps2.Profiles.Add"
15750: profile3 = ps2.Profiles.Add(plane1)
15751: stepName = "profile3.Circles2d.AddByCenterRadius"
15752: circle4 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), 0.0025)
15753: stepName = "profile3.Relations2d.AddFix"
15754: profile3.Relations2d.AddFix(circle4)
15755: stepName = "profile3.Dimensions.Constraint"
15756: profile3.Dimensions.Constraint = False
15757: stepName = "profile3.Dimensions.AddCircularDiameter"
15758: dimension5 = profile3.Dimensions.AddCircularDiameter(circle4)
15759: stepName = "profile3.End"
15760: validation6 = profile3.[End](12)
15761: If CInt(validation6) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation6))
15762: stepName = "profile3.Visible"
15763: profile3.Visible = False
15764: stepName = "helpers.BodyVolume"
15765: volume7 = BodyVolume(doc)
15766: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
15767: array331 = TypedArray("Profile", New Object() {profile3})
15768: model = doc.Models.AddFiniteExtrudedProtrusion(1, array331, PlaneSide(plane1, 2, 2), 0.02)
15769: stepName = "helpers.CheckFeature"
15770: CheckFeature(doc, model, volume7, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
15771: stepName = "model.ExtrudedProtrusions.Item"
15772: feature8 = model.ExtrudedProtrusions.Item(1)
            Case "F10g-block"
15774: stepName = "helpers.BasePlane"
15775: plane1 = BasePlane(doc, "XY")
15776: stepName = "doc.ProfileSets.Add"
15777: ps2 = doc.ProfileSets.Add()
15778: stepName = "ps2.Profiles.Add"
15779: profile3 = ps2.Profiles.Add(plane1)
15780: stepName = "profile3.Lines2d.AddBy2Points"
15781: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
15782: stepName = "profile3.Lines2d.AddBy2Points"
15783: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
15784: stepName = "profile3.Lines2d.AddBy2Points"
15785: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
15786: stepName = "profile3.Lines2d.AddBy2Points"
15787: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
15788: stepName = "profile3.Relations2d.AddKeypoint"
15789: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
15790: stepName = "profile3.Relations2d.AddKeypoint"
15791: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
15792: stepName = "profile3.Relations2d.AddKeypoint"
15793: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
15794: stepName = "profile3.Relations2d.AddKeypoint"
15795: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
15796: stepName = "profile3.Relations2d.AddFix"
15797: profile3.Relations2d.AddFix(line4)
15798: stepName = "profile3.Relations2d.AddFix"
15799: profile3.Relations2d.AddFix(line6)
15800: stepName = "profile3.Dimensions.Constraint"
15801: profile3.Dimensions.Constraint = False
15802: stepName = "profile3.Dimensions.AddLength"
15803: dimension8 = profile3.Dimensions.AddLength(line4)
15804: stepName = "profile3.Dimensions.AddLength"
15805: dimension9 = profile3.Dimensions.AddLength(line5)
15806: stepName = "profile3.End"
15807: validation10 = profile3.[End](12)
15808: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
15809: stepName = "profile3.Visible"
15810: profile3.Visible = False
15811: stepName = "helpers.BodyVolume"
15812: volume11 = BodyVolume(doc)
15813: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
15814: array332 = TypedArray("Profile", New Object() {profile3})
15815: model = doc.Models.AddFiniteExtrudedProtrusion(1, array332, PlaneSide(plane1, 2, 2), 0.01)
15816: stepName = "helpers.CheckFeature"
15817: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
15818: stepName = "model.ExtrudedProtrusions.Item"
15819: feature12 = model.ExtrudedProtrusions.Item(1)
            Case "F10g-pin"
15821: stepName = "helpers.BasePlane"
15822: plane1 = BasePlane(doc, "XY")
15823: stepName = "doc.ProfileSets.Add"
15824: ps2 = doc.ProfileSets.Add()
15825: stepName = "ps2.Profiles.Add"
15826: profile3 = ps2.Profiles.Add(plane1)
15827: stepName = "profile3.Circles2d.AddByCenterRadius"
15828: circle4 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), 0.0025)
15829: stepName = "profile3.Relations2d.AddFix"
15830: profile3.Relations2d.AddFix(circle4)
15831: stepName = "profile3.Dimensions.Constraint"
15832: profile3.Dimensions.Constraint = False
15833: stepName = "profile3.Dimensions.AddCircularDiameter"
15834: dimension5 = profile3.Dimensions.AddCircularDiameter(circle4)
15835: stepName = "profile3.End"
15836: validation6 = profile3.[End](12)
15837: If CInt(validation6) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation6))
15838: stepName = "profile3.Visible"
15839: profile3.Visible = False
15840: stepName = "helpers.BodyVolume"
15841: volume7 = BodyVolume(doc)
15842: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
15843: array333 = TypedArray("Profile", New Object() {profile3})
15844: model = doc.Models.AddFiniteExtrudedProtrusion(1, array333, PlaneSide(plane1, 2, 2), 0.02)
15845: stepName = "helpers.CheckFeature"
15846: CheckFeature(doc, model, volume7, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
15847: stepName = "model.ExtrudedProtrusions.Item"
15848: feature8 = model.ExtrudedProtrusions.Item(1)
            Case "D09a-D09-part"
15850: stepName = "helpers.BasePlane"
15851: plane1 = BasePlane(doc, "XY")
15852: stepName = "doc.ProfileSets.Add"
15853: ps2 = doc.ProfileSets.Add()
15854: stepName = "ps2.Profiles.Add"
15855: profile3 = ps2.Profiles.Add(plane1)
15856: stepName = "profile3.Lines2d.AddBy2Points"
15857: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
15858: stepName = "profile3.Lines2d.AddBy2Points"
15859: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
15860: stepName = "profile3.Lines2d.AddBy2Points"
15861: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
15862: stepName = "profile3.Lines2d.AddBy2Points"
15863: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
15864: stepName = "profile3.Relations2d.AddKeypoint"
15865: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
15866: stepName = "profile3.Relations2d.AddKeypoint"
15867: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
15868: stepName = "profile3.Relations2d.AddKeypoint"
15869: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
15870: stepName = "profile3.Relations2d.AddKeypoint"
15871: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
15872: stepName = "profile3.Relations2d.AddFix"
15873: profile3.Relations2d.AddFix(line4)
15874: stepName = "profile3.Relations2d.AddFix"
15875: profile3.Relations2d.AddFix(line6)
15876: stepName = "profile3.Dimensions.Constraint"
15877: profile3.Dimensions.Constraint = False
15878: stepName = "profile3.Dimensions.AddLength"
15879: dimension8 = profile3.Dimensions.AddLength(line4)
15880: stepName = "profile3.Dimensions.AddLength"
15881: dimension9 = profile3.Dimensions.AddLength(line5)
15882: stepName = "profile3.End"
15883: validation10 = profile3.[End](12)
15884: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
15885: stepName = "profile3.Visible"
15886: profile3.Visible = False
15887: stepName = "helpers.BodyVolume"
15888: volume11 = BodyVolume(doc)
15889: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
15890: array334 = TypedArray("Profile", New Object() {profile3})
15891: model = doc.Models.AddFiniteExtrudedProtrusion(1, array334, PlaneSide(plane1, 2, 2), 0.01)
15892: stepName = "helpers.CheckFeature"
15893: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
15894: stepName = "model.ExtrudedProtrusions.Item"
15895: feature12 = model.ExtrudedProtrusions.Item(1)
            Case "D09b-D09-part"
15897: stepName = "helpers.BasePlane"
15898: plane1 = BasePlane(doc, "XY")
15899: stepName = "doc.ProfileSets.Add"
15900: ps2 = doc.ProfileSets.Add()
15901: stepName = "ps2.Profiles.Add"
15902: profile3 = ps2.Profiles.Add(plane1)
15903: stepName = "profile3.Lines2d.AddBy2Points"
15904: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
15905: stepName = "profile3.Lines2d.AddBy2Points"
15906: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
15907: stepName = "profile3.Lines2d.AddBy2Points"
15908: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
15909: stepName = "profile3.Lines2d.AddBy2Points"
15910: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
15911: stepName = "profile3.Relations2d.AddKeypoint"
15912: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
15913: stepName = "profile3.Relations2d.AddKeypoint"
15914: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
15915: stepName = "profile3.Relations2d.AddKeypoint"
15916: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
15917: stepName = "profile3.Relations2d.AddKeypoint"
15918: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
15919: stepName = "profile3.Relations2d.AddFix"
15920: profile3.Relations2d.AddFix(line4)
15921: stepName = "profile3.Relations2d.AddFix"
15922: profile3.Relations2d.AddFix(line6)
15923: stepName = "profile3.Dimensions.Constraint"
15924: profile3.Dimensions.Constraint = False
15925: stepName = "profile3.Dimensions.AddLength"
15926: dimension8 = profile3.Dimensions.AddLength(line4)
15927: stepName = "profile3.Dimensions.AddLength"
15928: dimension9 = profile3.Dimensions.AddLength(line5)
15929: stepName = "profile3.End"
15930: validation10 = profile3.[End](12)
15931: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
15932: stepName = "profile3.Visible"
15933: profile3.Visible = False
15934: stepName = "helpers.BodyVolume"
15935: volume11 = BodyVolume(doc)
15936: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
15937: array335 = TypedArray("Profile", New Object() {profile3})
15938: model = doc.Models.AddFiniteExtrudedProtrusion(1, array335, PlaneSide(plane1, 2, 2), 0.01)
15939: stepName = "helpers.CheckFeature"
15940: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
15941: stepName = "model.ExtrudedProtrusions.Item"
15942: feature12 = model.ExtrudedProtrusions.Item(1)
            Case Else
15944: Throw New Exception("No emitted design: " & id)
        End Select
        Catch ex As Exception
15947: If flangeDiagnosticText <> "" Then LogMessage(id & ": " & flangeDiagnosticText)
15948: If Not ex.Data.Contains("FixtureLine") Then ex.Data("FixtureLine") = Erl()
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
15959: Return ConvertLibrary(DirectCast(library, System.Runtime.InteropServices.ComTypes.ITypeLib))
    End Function
    Public Shared Function ConvertLibrary(ByVal library As System.Runtime.InteropServices.ComTypes.ITypeLib) As System.Reflection.Assembly
15962: Dim name As String = System.Runtime.InteropServices.Marshal.GetTypeLibName(library)
15963: If Cache.ContainsKey(name) Then Return Cache(name)
15964: Dim converter As New System.Runtime.InteropServices.TypeLibConverter()
15965: Dim result As System.Reflection.Assembly = converter.ConvertTypeLibToAssembly(library, "Interop." & name & ".dll", System.Runtime.InteropServices.TypeLibImporterFlags.None, New InteropSink(), Nothing, Nothing, "Interop." & name, Nothing)
        Cache.Add(name, result)
15967: Return result
    End Function
End Class

'@
Add-Type -TypeDefinition $source -Language VisualBasic -ReferencedAssemblies 'System.dll','System.Core.dll','Microsoft.VisualBasic.dll','System.Web.Extensions.dll'
[SolidEdgeFixtureBuilder]::DiagnoseFlange($OutputFolder)
