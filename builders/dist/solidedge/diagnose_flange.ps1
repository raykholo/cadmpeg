# Requires Windows PowerShell 5.1 (64 bit), .NET Framework 4.x, running Solid Edge.
param([string]$OutputFolder = (Join-Path $env:PUBLIC 'FixtureOut'))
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
    Public Const BuilderVersion As String = "2026.11.25.2"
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
94: result.SetValue(If(element Is GetType(Integer), CType(Convert.ToInt32(items(i)), Object), If(element.IsEnum, [Enum].ToObject(element, Convert.ToInt32(items(i))), items(i))), i)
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
    ' The flat spiral coil (measured on z87, 2026-11-24, Solid Edge 2026). Constructions.HelicalCurves.AddSpiralCurve builds
    ' only with the axis given as an edge of a design body or of the base coordinate system (a profile's axis of revolution,
    ' a 2D or 3D sketch line and a construction-surface edge all leave the curve failed), and only with a base plane that
    ' contains the axis (the plane square to it fails). The start is a space point at the circle centre. With the Y axis,
    ' RightHanded False winds it right-handed about +Y (from +X toward -Z first); the curve itself sits at the far end of
    ' the coordinate-system axis, but the sweep of the sketch along it puts the solid through the sketch (y -1..1).
    Private Function SpiralCoil(ByVal doc As Object, ByVal section As Object, ByVal axisName As String, ByVal cx As Double, ByVal cy As Double, ByVal cz As Double, ByVal pitch As Double, ByVal turns As Double, ByVal rightHand As Boolean) As Object
        Try
341: If axisName <> "Y" Then Throw New Exception("spiral coil: only the Y axis is measured")
342: stepName = "spiral curve"
343: Dim axis As Object = doc.CoordinateSystems.Item(1).Axis(2)
344: Dim r0 As Double = Math.Sqrt(cx * cx + cz * cz)
345: Dim args As Object() = {axis, 1, TypedArray("PointTypeConstants", New Object() {ApiConstant("PointTypeConstants", "igSpacePoint")}), TypedArray("Object", New Object() {Nothing}), New Double() {cx, cy, cz}, BasePlane(doc, "XY"), Not rightHand, ApiConstant("SpiralCurveMethodType", "igSpiralCurveMethodEndDiameterAndTurns"), True, True, 2 * r0, 2 * (r0 + pitch * turns), turns, pitch}
346: Dim method As System.Reflection.MethodInfo = ApiType("HelicalCurves").GetMethod("AddSpiralCurve")
347: Dim curve As Object = method.Invoke(doc.Constructions.HelicalCurves, BindEnums(method, args))
        ' Late-bound HelicalCurve.Edges raises a type mismatch on the installed 2026; the imported signature works.
349: Dim getEdges As System.Reflection.MethodInfo = ApiType("HelicalCurve").GetMethod("get_Edges")
350: Dim edges As Object = getEdges.Invoke(curve, BindEnums(getEdges, New Object() {ApiConstant("FeatureTopologyQueryTypeConstants", "igQueryAll")}))
351: If CInt(edges.Count) <> 1 Then Throw New Exception("spiral curve failed (" & CStr(edges.Count) & " edges)")
352: stepName = "spiral sweep"
353: Dim model As Object = Sweep3D(doc, edges, section)
        ' The winding: a quarter turn from the start, the wire lies on the rotated side (right hand about +Y: u x ... = -Z for +X).
355: Dim ux As Double = cx / r0, uz As Double = cz / r0
356: Dim vx As Double = If(rightHand, uz, -uz), vz As Double = If(rightHand, -ux, ux)
357: Dim rq As Double = r0 + pitch / 4
358: Dim body As Object = doc.Models.Item(1).Body
359: If Not BodyContains(body, New Double() {rq * vx, cy, rq * vz}) OrElse BodyContains(body, New Double() {-rq * vx, cy, -rq * vz}) Then Throw New Exception("spiral coil wound the wrong way (quarter-turn point not inside the wire)")
360: Return model
        Catch ex As Exception
362: If Not ex.Data.Contains("FixtureLine") Then ex.Data("FixtureLine") = Erl()
            Throw
        End Try
    End Function
    Private Function BindEnums(ByVal method As System.Reflection.MethodInfo, ByVal values As Object()) As Object()
367: Dim parameters As System.Reflection.ParameterInfo() = method.GetParameters()
368: Dim actual(parameters.Length - 1) As Object
        For i As Integer = 0 To parameters.Length - 1
370: Dim target As Type = parameters(i).ParameterType
371: If target.IsByRef Then target = target.GetElementType()
372: Dim v As Object = If(i < values.Length, values(i), System.Reflection.Missing.Value)
373: If v IsNot Nothing AndAlso v IsNot System.Reflection.Missing.Value AndAlso target.IsEnum Then v = [Enum].ToObject(target, Convert.ToInt32(v))
            actual(i) = v
        Next
376: Return actual
    End Function
    Private Function InvokeModels(ByVal models As Object, ByVal member As String, ByVal args As Object()) As Object
        ' Invoke the imported signature directly so Object parameters retain their VARIANT shape.
380: Dim method As System.Reflection.MethodInfo = ApiType("Models").GetMethod(member)
381: Dim parameters As System.Reflection.ParameterInfo() = method.GetParameters()
382: Dim actual(parameters.Length - 1) As Object
        For i As Integer = 0 To actual.Length - 1
            actual(i) = If(i < args.Length, args(Math.Min(i, args.Length - 1)), System.Reflection.Missing.Value)
        Next
386: Return method.Invoke(models, actual)
    End Function
    Private Function TrySectionShapes(ByVal models As Object, ByVal member As String, ByVal original As Object()) As Object
389: Dim section As Integer = If(member = "AddSweptProtrusion", 4, 1)
390: Dim origin As Integer = section + 2
391: Dim lastFailure As Exception = Nothing
392: Dim signatureLogged As Boolean = False
        LogMessage(member & " shapes: profiles 0=Profile[] 1=Object[]; types 0=Int32[] 1=Object[] of Int32 2=FeaturePropertyConstants[]; origins 0=Object[] of Double[2] 1=Double[n,2] 2=Nothing; maps 0=Nothing 1=empty Object[]")
        For profileKind As Integer = 0 To 1
        For typeKind As Integer = 0 To 2
        For originKind As Integer = 0 To 2
        For mapKind As Integer = 0 To 1
        For traceProfileKind As Integer = 0 To If(section = 4, 1, 0)
        For traceTypeKind As Integer = 0 To If(section = 4, 2, 0)
400: Dim args As Object() = DirectCast(original.Clone(), Object())
            args(section) = ArrayShape(DirectCast(original(section), Array), profileKind, False)
            args(section + 1) = ArrayShape(DirectCast(original(section + 1), Array), typeKind, True)
403: If section = 4 Then
                args(1) = ArrayShape(DirectCast(original(1), Array), traceProfileKind, False)
                args(2) = ArrayShape(DirectCast(original(2), Array), traceTypeKind, True)
            End If
407: If originKind = 1 Then
408: Dim pairs As Array = DirectCast(original(origin), Array)
409: Dim matrix(pairs.Length - 1, 1) As Double
                For i As Integer = 0 To pairs.Length - 1
411: Dim pair As Array = DirectCast(pairs.GetValue(i), Array)
                    matrix(i, 0) = CDbl(pair.GetValue(0))
                    matrix(i, 1) = CDbl(pair.GetValue(1))
                Next
                args(origin) = matrix
            ElseIf originKind = 2 Then
                args(origin) = Nothing
            End If
            args(origin + 1) = If(mapKind = 0, Nothing, New Object() {})
420: Dim shape As String = "profiles=" & profileKind & " types=" & typeKind & " origins=" & originKind & " maps=" & mapKind & " traceProfiles=" & traceProfileKind & " traceTypes=" & traceTypeKind
            Try
422: Dim result As Object = InvokeModels(models, member, args)
423: If result Is Nothing Then Throw New Exception(member & " returned Nothing")
                LogMessage(stepName & " accepted " & shape)
425: Return result
            Catch ex As Exception
427: If Not DispatchError(ex) Then Throw
428: If Not signatureLogged Then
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
441: Throw New Exception(member & " exhausted argument shapes", lastFailure)
    End Function
    Public Sub DiagnoseLoft(ByVal output As String)
444: Dim app As Object = System.Runtime.InteropServices.Marshal.GetActiveObject("SolidEdge.Application")
        Directory.CreateDirectory(output)
        RunFolder = output
447: Dim doc As Object = Nothing
448: Dim alerts As Boolean = CBool(app.DisplayAlerts)
        Try
            app.DisplayAlerts = False
451: doc = app.Documents.Add("SolidEdge.PartDocument")
452: doc.ModelingMode = 2
            InitializeInterop(app)
454: Dim first As Object = BasePlane(doc, "XY")
455: Dim second As Object = doc.RefPlanes.AddParallelByDistance(first, 0.02, ApiConstant("ReferenceElementConstants", "igNormalSide"))
456: Dim profiles As New List(Of Object)()
            For Each plane As Object In New Object() {first, second}
458: Dim profile As Object = doc.ProfileSets.Add().Profiles.Add(plane)
                profile.Circles2d.AddByCenterRadius(0.0, 0.0, 0.005)
460: If CInt(profile.End(1)) <> 0 Then Throw New Exception("Diagnostic circle validation failed")
                profiles.Add(profile)
            Next
463: stepName = "diagnose Models.AddLoftedProtrusion"
464: Dim none As Object = ApiConstant("FeaturePropertyConstants", "igNone")
465: Dim kinds As Array = TypedArray("Int32", New Object() {ApiConstant("FeaturePropertyConstants", "igProfileBasedCrossSection"), ApiConstant("FeaturePropertyConstants", "igProfileBasedCrossSection")})
466: Dim origins As Object() = {New Double() {0, 0}, New Double() {0, 0}}
467: Dim result As Object = TrySectionShapes(doc.Models, "AddLoftedProtrusion", New Object() {2, TypedArray("Profile", profiles.ToArray()), kinds, origins, Nothing, ApiConstant("FeaturePropertyConstants", "igLeft"), none, 0.0, Nothing, none, 0.0, Nothing, none, 0.0, none, 0.0})
            CheckFeature(doc, result, 0, "add", "diagnose Models.AddLoftedProtrusion", True)
            LogMessage("Diagnostic loft succeeded; volume=" & CStr(result.Body.Volume))
        Finally
            Try
472: If doc IsNot Nothing Then doc.Close(False, System.Reflection.Missing.Value, False)
            Finally
                app.DisplayAlerts = alerts
            End Try
        End Try
    End Sub

    Private Function DiagnosticBaseTab(ByVal app As Object, ByRef doc As Object) As Object
480: doc = app.Documents.Add("SolidEdge.SheetMetalDocument")
481: doc.ModelingMode = 2
        doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
        doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
        doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
485: Dim plane As Object = BasePlane(doc, "XY")
486: Dim profile As Object = doc.ProfileSets.Add().Profiles.Add(plane)
487: Dim points As Double(,) = {{0, 0}, {0.1, 0}, {0.1, 0.06}, {0, 0.06}}
        For i As Integer = 0 To 3
489: Dim j As Integer = (i + 1) Mod 4
            profile.Lines2d.AddBy2Points(Coordinate(profile, points(i, 0), points(i, 1), 0, 0), Coordinate(profile, points(i, 0), points(i, 1), 0, 1), Coordinate(profile, points(j, 0), points(j, 1), 0, 0), Coordinate(profile, points(j, 0), points(j, 1), 0, 1))
        Next
        ' Join the corners like the builder's own profiles (line end = 1 to the next line's start = 0).
        For i As Integer = 1 To 4
            profile.Relations2d.AddKeypoint(profile.Lines2d.Item(i), 1, profile.Lines2d.Item((i Mod 4) + 1), 0)
        Next
496: If CInt(profile.End(1)) <> 0 Then Throw New Exception("Diagnostic tab profile invalid")
497: Dim model As Object = doc.Models.AddBaseTab(profile, PlaneSide(plane, 2, 2))
        CheckFeature(doc, model, 0, "add", "diagnostic base tab", True)
499: Return model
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
518: Dim x1, y1, z1, x2, y2, z2 As Double
            flange.Range(x1, y1, z1, x2, y2, z2)
            LogMessage(phase & " returned.Range(m)=" & String.Join(",", New String() {CStr(x1), CStr(y1), CStr(z1), CStr(x2), CStr(y2), CStr(z2)}))
        Catch ex As Exception
            LogMessage(phase & " returned.Range unavailable: " & SafeError(ex))
        End Try
    End Sub
    Private Function DiagnosticArguments(ByVal method As System.Reflection.MethodInfo, ByVal edge As Object, ByVal face As Object, ByVal matchPlane As Object, ByVal side As String, ByVal thickness As String) As Object()
526: Dim parameters As System.Reflection.ParameterInfo() = method.GetParameters()
527: Dim args(parameters.Length - 1) As Object
        For i As Integer = 0 To parameters.Length - 1
529: Dim p As System.Reflection.ParameterInfo = parameters(i)
530: Dim key As String = p.Name.ToLowerInvariant()
531: Dim v As Object = System.Reflection.Missing.Value
            Select Case key
                Case "plocatededge", "locatededge", "edge", "pedges", "edgearray" : v = edge
                Case "prefface", "referenceface", "matchface" : v = If(key = "matchface", matchPlane, face)
                Case "flangeside" : v = ApiConstant("FeaturePropertyConstants", side)
                Case "flangelength" : v = 0.02
                Case "thicknessside"
538: If thickness <> "missing" Then v = ApiConstant("FeaturePropertyConstants", thickness)
                Case "insideradius" : v = 0.001
                Case "neutralfactor" : v = 0.44
                Case "bendangle" : v = Math.PI / 2
                Case "flangetype" : v = ApiConstant("FeaturePropertyConstants", If(method.Name = "AddByMatchFace", "igFlangeMatchFace", "igFlangeFullEdge"))
                Case "offsettype", "matchfaceoffsettype" : v = ApiConstant("FeaturePropertyConstants", "igNone")
                Case "offsetvalue", "matchfaceoffsetvalue" : v = 0.0
                Case Else
546: If Not p.IsOptional Then
                        ' Deliberately log unmatched required inputs rather than inventing geometry.
                        LogMessage("UNBOUND required " & p.Name & ":" & p.ParameterType.ToString() & " supplied Nothing")
                        v = Nothing
                    End If
            End Select
            args(i) = v
553: Dim rendered As String = If(v Is System.Reflection.Missing.Value, "Missing", If(v Is Nothing, "Nothing", If(System.Runtime.InteropServices.Marshal.IsComObject(v), "COM geometry", Convert.ToString(v, Globalization.CultureInfo.InvariantCulture))))
            LogMessage("  " & p.Name & "=" & rendered)
        Next
556: Return BindFlangeArguments(method, args)
    End Function
    Private Function BindFlangeArguments(ByVal method As System.Reflection.MethodInfo, ByVal values As Object()) As Object()
559: Dim parameters As System.Reflection.ParameterInfo() = method.GetParameters()
560: If values.Length <> parameters.Length Then Throw New Exception("Flange argument count differs from installed signature")
561: Dim args(parameters.Length - 1) As Object
        For i As Integer = 0 To parameters.Length - 1
563: Dim p As System.Reflection.ParameterInfo = parameters(i)
564: Dim v As Object = values(i)
565: Dim target As Type = p.ParameterType
566: If target.IsByRef Then target = target.GetElementType()
567: If v IsNot Nothing AndAlso v IsNot System.Reflection.Missing.Value AndAlso target.IsEnum Then v = [Enum].ToObject(target, Convert.ToInt32(v))
            args(i) = v
        Next
570: Return args
    End Function
    Private Function InvokeMultiEdgeFlange(ByVal flanges As Object, ByVal values As Object()) As Object
573: Dim method As System.Reflection.MethodInfo = ApiType("MultiEdgeFlanges").GetMethod("Add")
574: If method Is Nothing Then Throw New Exception("Installed MultiEdgeFlanges.Add signature missing")
575: Return method.Invoke(flanges, BindFlangeArguments(method, values))
    End Function
    Private Function EdgeStartsLow(ByVal edge As Object) As Boolean
578: Dim start(2), finish(2) As Double
        edge.StartVertex.GetPointData(start)
        edge.EndVertex.GetPointData(finish)
581: Dim axis As Integer = 0
        For k As Integer = 1 To 2
583: If Math.Abs(finish(k) - start(k)) > Math.Abs(finish(axis) - start(axis)) Then axis = k
        Next
585: Return start(axis) < finish(axis)
    End Function
    ' Real run on z87 (2026-11-22): the from-end flange extents count from the edge's own start vertex (type 138) or end
    ' vertex (139); the two-offset type (140) takes the start-vertex offset first. The recipes count from the low end.
    Private Function FlangeExtent(ByVal edge As Object, ByVal kind As String) As Integer
590: If kind = "offset" Then Return CInt(ApiConstant("FeaturePropertyConstants", "igFlangeFromBothEndsOfEdge"))
591: Return CInt(ApiConstant("FeaturePropertyConstants", If(EdgeStartsLow(edge), "igFlangeStartFromEndEdge", "igFlangeEndFromEndEdge")))
    End Function
    Private Function FlangeWidth1(ByVal edge As Object, ByVal kind As String, ByVal first As Double, ByVal second As Double) As Double
594: If kind = "offset" AndAlso Not EdgeStartsLow(edge) Then Return second
595: Return first
    End Function
    Private Function FlangeWidth2(ByVal edge As Object, ByVal kind As String, ByVal first As Double, ByVal second As Double) As Double
598: If kind = "offset" AndAlso Not EdgeStartsLow(edge) Then Return first
599: Return second
    End Function
    Private Function InvokeFlange(ByVal flanges As Object, ByVal values As Object()) As Object
602: Dim method As System.Reflection.MethodInfo = ApiType("Flanges").GetMethod("Add")
603: Return method.Invoke(flanges, BindFlangeArguments(method, values))
    End Function
    Public Sub DiagnoseFlange(ByVal output As String)
        Directory.CreateDirectory(output)
        RunFolder = output
608: Dim app As Object = System.Runtime.InteropServices.Marshal.GetActiveObject("SolidEdge.Application")
        InitializeInterop(app)
610: Dim alerts As Boolean = CBool(app.DisplayAlerts)
611: Dim methods As New List(Of System.Reflection.MethodInfo)()
        Try
            app.DisplayAlerts = False
            LogMessage("BEGIN flange diagnostic; volumes m^3; endpoints and ranges m; fresh document per attempt")
            ' Inventory first, including all creation members on Flanges and any flange member on Models.
            For Each owner As String In New String() {"Flanges", "Models", "EdgebarFeatures"}
                Try
618: Dim found As Integer = 0
                    For Each method As System.Reflection.MethodInfo In ApiType(owner).GetMethods()
620: If method.Name.IndexOf("Flange", StringComparison.OrdinalIgnoreCase) < 0 AndAlso Not (owner = "Flanges" AndAlso method.Name.StartsWith("Add")) Then Continue For
                        found += 1
622: Dim parameters As New List(Of String)()
                        For Each p As System.Reflection.ParameterInfo In method.GetParameters()
                            parameters.Add(p.Name & ":" & p.ParameterType.ToString() & If(p.IsOptional, " optional", " required"))
                        Next
                        LogMessage("INSTALLED " & owner & "." & method.Name & "(" & String.Join(", ", parameters.ToArray()) & ") -> " & method.ReturnType.ToString())
627: If method.Name.StartsWith("Add") Then methods.Add(method)
                    Next
                    LogMessage(owner & " matching methods=" & CStr(found))
                Catch ex As Exception
                    LogMessage(owner & " inventory unavailable: " & SafeError(ex))
                End Try
            Next
            ' Eight straight perimeter edges: four at z=.002 and four at z=0.
635: Dim corners As Double(,) = {{0, 0}, {0.1, 0}, {0.1, 0.06}, {0, 0.06}}
636: Dim attempt As Integer = 0
            For Each method As System.Reflection.MethodInfo In methods
            For Each z As Double In New Double() {0.002, 0.0}
            For edgeIndex As Integer = 0 To 3
            For Each side As String In New String() {"igLeft", "igRight"}
            For Each thickness As String In New String() {"igLeft", "igRight", "missing"}
            For Each recompute As Boolean In New Boolean() {False, True}
                attempt += 1
644: Dim doc As Object = Nothing, model As Object = Nothing, flange As Object = Nothing
645: Dim label As String = "case=" & CStr(attempt) & " " & method.DeclaringType.Name & "." & method.Name & " edge=" & CStr(edgeIndex) & " z=" & CStr(z) & " side=" & side & " thickness=" & thickness & " recompute=" & CStr(recompute)
                LogMessage(label)
                Try
                    model = DiagnosticBaseTab(app, doc)
                    DiagnosticReadings(doc, model, Nothing, "before")
650: Dim j As Integer = (edgeIndex + 1) Mod 4
651: Dim x As Double = (corners(edgeIndex, 0) + corners(j, 0)) / 2
652: Dim y As Double = (corners(edgeIndex, 1) + corners(j, 1)) / 2
653: Dim edge As Object = EdgeAt(model, x, y, z, If(edgeIndex Mod 2 = 0, 0, 1))
654: Dim a(2), b(2) As Double
                    edge.StartVertex.GetPointData(a)
                    edge.EndVertex.GetPointData(b)
                    LogMessage("selected endpoints(m)=" & String.Join(",", Array.ConvertAll(a, Function(v) CStr(v))) & " -> " & String.Join(",", Array.ConvertAll(b, Function(v) CStr(v))))
658: Dim face As Object = FaceAt(model, x, y, z, 0, 0, If(z > 0, 1, -1))
659: Dim matchPlane As Object = Nothing
660: If method.Name = "AddByMatchFace" Then
661: Dim axis As Integer = If(edgeIndex Mod 2 = 0, 1, 0)
662: Dim base As Object = BasePlane(doc, If(axis = 1, "XZ", "YZ"))
663: Dim location As Double = If(axis = 1, y, x)
664: Dim sign As Integer = If(edgeIndex = 0 OrElse edgeIndex = 3, -1, 1)
665: Dim offset As Double = location + sign * 0.02
                        matchPlane = doc.RefPlanes.AddParallelByDistance(base, Math.Abs(offset), PlaneSide(base, axis, If(offset >= 0, 2, 1)))
                        LogMessage("MatchFace reference plane offset(m)=" & CStr(offset))
                    End If
669: Dim owner As Object = Nothing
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
681: Dim args As Object() = DiagnosticArguments(method, edge, face, matchPlane, side, thickness)
                    Try
                        flange = method.Invoke(owner, args)
                        LogMessage("creation returned " & If(flange Is Nothing, "Nothing", "object"))
                    Catch ex As Exception
                        LogMessage("creation failed: " & SafeError(ex))
                    End Try
688: If recompute Then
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
700: If doc IsNot Nothing Then
                        Try
702: doc.Close(False, System.Reflection.Missing.Value, False)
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
722: Dim normal(2), root(2) As Double
723: Dim plane As Object = planes.GetValue(i)
724: plane.GetNormal(normal)
725: plane.GetRootPoint(root)
            LogMessage("Loft section " & CStr(i) & " root(m)=" & String.Join(",", Array.ConvertAll(root, Function(v) CStr(v))) & " normal=" & String.Join(",", Array.ConvertAll(normal, Function(v) CStr(v))))
            For j As Integer = 0 To i - 1
728: Dim otherNormal(2), otherRoot(2) As Double
729: Dim other As Object = planes.GetValue(j)
                other.GetNormal(otherNormal)
                other.GetRootPoint(otherRoot)
732: Dim dot As Double = 0, distance As Double = 0
                For k As Integer = 0 To 2
                    dot += normal(k) * otherNormal(k)
                    distance += normal(k) * (root(k) - otherRoot(k))
                Next
737: If Math.Abs(dot) > 0.999999 AndAlso Math.Abs(distance) < 0.0000001 Then Throw New Exception("Coincident loft section planes")
            Next
        Next
    End Sub

    Private Function BodyVolume(ByVal doc As Object) As Double
743: Dim total As Double = 0
        For i As Integer = 1 To doc.Models.Count
745: Dim volume As Double
            Try
                volume = CDbl(doc.Models.Item(i).Body.Volume)
            Catch readFailure As System.Runtime.InteropServices.COMException
                ' Measured on z87: after an intersect the consumed tool body stays in the model list but has no readable body.
                Continue For
            End Try
752: If Double.IsNaN(volume) OrElse Double.IsInfinity(volume) OrElse volume <= 0 Then Throw New Exception("Invalid body volume")
            total += volume
        Next
755: Return total
    End Function
    Private Sub CheckFeature(ByVal doc As Object, ByVal feature As Object, ByVal before As Double, ByVal effect As String, ByVal label As String, ByVal isModel As Boolean)
        ' Real Solid Edge 2026: reading Status (or a Model's Features) on a good feature can raise E_FAIL, and
        ' Status codes vary by feature type. The volume change is the dependable signal: a feature that leaves
        ' the body unchanged (or an additive one that does not add) is a silent failure.
761: If feature Is Nothing Then Throw New Exception(label & ": returned no feature")
762: Dim after As Double = BodyVolume(doc)
763: Dim tolerance As Double = Math.Max(0.000000000000001, Math.Abs(before) * 0.000000001)
764: If Math.Abs(after - before) <= tolerance OrElse (effect = "add" AndAlso after <= before + tolerance) Then Throw New Exception(label & ": feature changed nothing or did not add material; volume before=" & CStr(before) & " after=" & CStr(after) & " m^3")
765: If label = "model.MultiEdgeFlanges.Add" OrElse label = "model.Flanges.Add" Then
766: Dim low(2), high(2) As Double
            doc.Models.Item(1).Body.GetRange(low, high)
768: If (flangeDirection = "+Z" AndAlso high(2) <= flangeBeforeHigh(2) + 0.0000001) OrElse (flangeDirection = "-Z" AndAlso low(2) >= flangeBeforeLow(2) - 0.0000001) Then Throw New Exception(label & ": flange did not grow in requested direction " & flangeDirection)
        End If
    End Sub
    Private flangeBeforeLow(2), flangeBeforeHigh(2) As Double
    Private flangeDirection As String
    Private Function FlangeDiagnostic(ByVal model As Object, ByVal direction As String, ByVal edge As Object, ByVal side As Object, ByVal height As Double, ByVal radius As Double, ByVal neutral As Double, ByVal angle As Double) As Object
774: Dim start(2), finish(2) As Double
        flangeDirection = direction
        model.Body.GetRange(flangeBeforeLow, flangeBeforeHigh)
        edge.StartVertex.GetPointData(start)
        edge.EndVertex.GetPointData(finish)
        flangeDiagnosticText = "MultiEdgeFlanges.Add endpoints(m)=(" & String.Join(",", Array.ConvertAll(Of Double, String)(start, Function(v As Double) v.ToString("R", Globalization.CultureInfo.InvariantCulture))) & ") -> (" & String.Join(",", Array.ConvertAll(Of Double, String)(finish, Function(v As Double) v.ToString("R", Globalization.CultureInfo.InvariantCulture))) & "); side=" & CStr(side) & ", length(m)=" & CStr(height) & ", radius and neutral factor taken from the document rules (" & CStr(radius) & ", " & CStr(neutral) & "), angle(rad)=" & CStr(angle) & ", one edge"
780: Dim method As System.Reflection.MethodInfo = ApiType("MultiEdgeFlanges").GetMethod("Add")
781: If method Is Nothing Then Throw New Exception("Installed MultiEdgeFlanges.Add signature missing")
782: If method.GetParameters().Length <> 26 Then Throw New Exception("Installed MultiEdgeFlanges.Add has " & CStr(method.GetParameters().Length) & " parameters; expected 26")
783: If height <= 0 Then Throw New Exception("FlangeLength must be positive metres")
784: Return Nothing
    End Function
    Private Function PlaneSide(ByVal plane As Object, ByVal axis As Integer, ByVal side As Integer) As Integer
        Try
788: If side = 3 Then Return side
789: Dim normal(2) As Double
790: plane.GetNormal(normal)
791: If Math.Abs(normal(axis)) < 0.999999 Then Throw New Exception("Extrusion/offset axis is not normal to sketch plane")
792: Return If(normal(axis) < 0, 3-side, side)
        Catch ex As Exception
794: If Not ex.Data.Contains("FixtureLine") Then ex.Data("FixtureLine") = Erl()
            Throw
        End Try
    End Function
    Private Function Coordinate(ByVal profile As Object, ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal index As Integer) As Double
        Try
800: Dim u, v As Double
801: profile.Convert3DCoordinate(x, y, z, u, v)
802: Return If(index = 0, u, v)
        Catch ex As Exception
804: If Not ex.Data.Contains("FixtureLine") Then ex.Data("FixtureLine") = Erl()
            Throw
        End Try
    End Function
    Private Function BasePlane(ByVal doc As Object, ByVal name As String) As Object
        Try
        ' Identify defaults by measured normals, independent of template plane order.
811: Dim axis As Integer = If(name = "XY", 2, If(name = "XZ", 1, 0))
812: Dim matches As New List(Of Object)()
        For i As Integer = 1 To doc.RefPlanes.Count
814: Dim candidate As Object = doc.RefPlanes.Item(i)
815: Dim normal(2), root(2) As Double
816: candidate.GetNormal(normal)
817: candidate.GetRootPoint(root)
818: If Math.Abs(normal(axis)) > 0.999999 AndAlso Math.Abs(root(axis)) < 0.0000001 Then matches.Add(candidate)
        Next
820: If matches.Count <> 1 Then Throw New Exception("Expected one origin reference plane " & name & "; found " & matches.Count)
821: Return matches(0)
        Catch ex As Exception
823: If Not ex.Data.Contains("FixtureLine") Then ex.Data("FixtureLine") = Erl()
            Throw
        End Try
    End Function
    Private Function Unique(ByVal matches As List(Of Object), ByVal label As String) As Object
        Try
829: If matches.Count <> 1 Then Throw New Exception(label & " selector expected one match; found " & matches.Count)
830: Return matches(0)
        Catch ex As Exception
832: If Not ex.Data.Contains("FixtureLine") Then ex.Data("FixtureLine") = Erl()
            Throw
        End Try
    End Function
    Private Function FaceAt(ByVal model As Object, ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal nx As Double, ByVal ny As Double, ByVal nz As Double) As Object
        Try
838: Dim matches As New List(Of Object)()
839: Dim faces As Object = model.Body.Faces(ApiConstant("FeatureTopologyQueryTypeConstants", "igQueryAll"))
        For i As Integer = 1 To faces.Count
841: Dim face As Object = faces.Item(i)
842: Dim low(2), high(2) As Double
843: Dim points() As Double = {x, y, z}
844: face.GetRange(low, high)
845: Dim inside As Boolean = True
            For k As Integer = 0 To 2
847: If points(k) < low(k) - 0.0000001 OrElse points(k) > high(k) + 0.0000001 Then inside = False
            Next
849: If inside Then
850: Dim guess(1), deviations(0), parameters(1), normal(2), evaluated(2) As Double
                deviations(0) = 0.0000001
852: Dim flags(0) As Integer
853: Dim onFace(0) As Boolean
854: face.GetParamAtPoint(1, points, guess, deviations, parameters, flags)
855: face.GetNormal(1, parameters, normal)
856: face.GetPointAtParam(1, parameters, evaluated)
857: face.GetParamOnFace(1, parameters, onFace)
858: Dim distance As Double = Math.Sqrt((evaluated(0)-x)^2 + (evaluated(1)-y)^2 + (evaluated(2)-z)^2)
859: If onFace(0) AndAlso flags(0) = 0 AndAlso distance < 0.0000001 AndAlso normal(0) * nx + normal(1) * ny + normal(2) * nz > 0.999999 Then matches.Add(face)
            End If
        Next
862: Return Unique(matches, "face")
        Catch ex As Exception
864: If Not ex.Data.Contains("FixtureLine") Then ex.Data("FixtureLine") = Erl()
            Throw
        End Try
    End Function
    Private Function EdgeAt(ByVal model As Object, ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal axis As Integer) As Object
        Try
870: Dim matches As New List(Of Object)()
871: Dim edges As Object = model.Body.Edges(ApiConstant("FeatureTopologyQueryTypeConstants", "igQueryAll"))
        For i As Integer = 1 To edges.Count
873: Dim edge As Object = edges.Item(i)
874: Dim low(2), high(2) As Double
875: Dim point() As Double = {x, y, z}
876: edge.GetRange(low, high)
877: Dim fits As Boolean = high(axis) - low(axis) > 0.0000001
            For k As Integer = 0 To 2
879: If point(k) < low(k) - 0.0000001 OrElse point(k) > high(k) + 0.0000001 Then fits = False
880: If k <> axis AndAlso high(k) - low(k) > 0.0000001 Then fits = False
            Next
882: If fits Then matches.Add(edge)
        Next
884: Return Unique(matches, "straight edge")
        Catch ex As Exception
886: If Not ex.Data.Contains("FixtureLine") Then ex.Data("FixtureLine") = Erl()
            Throw
        End Try
    End Function
    Private Function VertexAt(ByVal edge As Object, ByVal x As Double, ByVal y As Double, ByVal z As Double) As Object
        Try
892: Dim matches As New List(Of Object)()
        For Each vertex As Object In New Object() {edge.StartVertex, edge.EndVertex}
894: Dim p(2) As Double
895: vertex.GetPointData(p)
896: If Math.Abs(p(0)-x) + Math.Abs(p(1)-y) + Math.Abs(p(2)-z) < 0.0000001 Then matches.Add(vertex)
        Next
898: Return Unique(matches, "vertex")
        Catch ex As Exception
900: If Not ex.Data.Contains("FixtureLine") Then ex.Data("FixtureLine") = Erl()
            Throw
        End Try
    End Function
    Private Function AdjacentFaces(ByVal model As Object, ByVal edge As Object) As List(Of Object)
905: Dim matches As New List(Of Object)()
906: Dim faces As Object = model.Body.Faces(ApiConstant("FeatureTopologyQueryTypeConstants", "igQueryAll"))
        For i As Integer = 1 To faces.Count
908: Dim face As Object = faces.Item(i)
909: Dim edges As Object = face.Edges
            For j As Integer = 1 To edges.Count
911: If CStr(edges.Item(j).ID) = CStr(edge.ID) Then
                    matches.Add(face)
                    Exit For
                End If
            Next
        Next
917: Return matches
    End Function

    Private Function ChamferFace(ByVal model As Object, ByVal edge As Object, ByVal flip As Boolean) As Object
        Try
        ' Canonical order by world-space bounds, rather than transient face indices.
923: Dim faces As List(Of Object) = AdjacentFaces(model, edge)
924: If faces.Count <> 2 Then Throw New Exception("Chamfer edge must have two adjacent faces")
925: Dim a As Object = faces.Item(0), b As Object = faces.Item(1)
926: Dim sa As String = FaceKey(a), sb As String = FaceKey(b)
927: If sa = sb Then Throw New Exception("Cannot order adjacent chamfer faces")
928: Return If((String.CompareOrdinal(sa, sb) < 0) Xor flip, a, b)
        Catch ex As Exception
930: If Not ex.Data.Contains("FixtureLine") Then ex.Data("FixtureLine") = Erl()
            Throw
        End Try
    End Function
    Private Function FaceKey(ByVal face As Object) As String
        Try
936: Dim low(2), high(2) As Double
937: face.GetRange(low, high)
938: Return String.Join(",", Array.ConvertAll(low, Function(v) v.ToString("R", Globalization.CultureInfo.InvariantCulture))) & ";" & String.Join(",", Array.ConvertAll(high, Function(v) v.ToString("R", Globalization.CultureInfo.InvariantCulture)))
        Catch ex As Exception
940: If Not ex.Data.Contains("FixtureLine") Then ex.Data("FixtureLine") = Erl()
            Throw
        End Try
    End Function
    Private Function OtherFace(ByVal model As Object, ByVal edge As Object, ByVal face As Object) As Object
        Try
946: Dim faces As List(Of Object) = AdjacentFaces(model, edge)
947: If faces.Count <> 2 Then Throw New Exception("Chamfer edge must have two adjacent faces")
948: If CStr(faces.Item(0).ID) <> CStr(face.ID) AndAlso CStr(faces.Item(1).ID) <> CStr(face.ID) Then Throw New Exception("Reference face is not adjacent to chamfer edge")
        For i As Integer = 0 To 1
950: If CStr(faces.Item(i).ID) <> CStr(face.ID) Then Return faces.Item(i)
        Next
952: Throw New Exception("No opposite chamfer face")
        Catch ex As Exception
954: If Not ex.Data.Contains("FixtureLine") Then ex.Data("FixtureLine") = Erl()
            Throw
        End Try
    End Function

    Private jointRecords As New List(Of Object)()
    Private Sub CheckJoint(ByVal relation As Object, ByVal kind As String, ByVal offset As Double, ByVal angle As Double, ByVal aligned As Boolean)
961: Dim status As Integer=CInt(relation.Status), detailed As Integer=CInt(relation.DetailedStatus)
962: Dim record As New Dictionary(Of String,Object) From {{"kind",kind},{"status",status},{"detailed_status",detailed}}
        jointRecords.Add(record)
964: Dim misses As New List(Of String)()
        CompareNumber(misses,"joint status",status,ApiConstant("Relation3dStatusConstants","igRelation3dStatusSolved"),0)
        CompareNumber(misses,"joint detailed status",detailed,ApiConstant("Relation3dDetailedStatusConstants","igRelation3dDetailedStatusSolved"),0)
967: Dim topology1 As Boolean=False,topology2 As Boolean=False
968: Dim element1 As Object=relation.GetElement1(topology1),element2 As Object=relation.GetElement2(topology2)
        record("references")=New Boolean(){element1 IsNot Nothing,element2 IsNot Nothing}
970: If element1 Is Nothing OrElse element2 Is Nothing OrElse relation.Occurrence1 Is Nothing OrElse relation.Occurrence2 Is Nothing Then misses.Add("joint must retain two occurrence geometry references")
971: If kind="planar" Then
            record("offset_mm")=CDbl(relation.Offset)*1000
            record("normals_aligned")=CBool(relation.NormalsAligned)
            CompareNumber(misses,"joint offset mm",record("offset_mm"),offset*1000,LengthTolerance)
975: If CBool(record("normals_aligned"))<>aligned Then misses.Add("joint normal alignment: measured " & CStr(record("normals_aligned")) & ", expected " & CStr(aligned))
        ElseIf kind="ranged" Then
            ' offset = range low, angle = range high (metres), aligned = normals aligned; re-read after the poses.
            record("range_mm")=New Double(){CDbl(relation.RangeLow)*1000,CDbl(relation.RangeHigh)*1000}
979: If Not CBool(relation.RangedOffset) Then misses.Add("joint travel range is no longer set")
            CompareNumber(misses,"joint range low mm",CDbl(relation.RangeLow)*1000,offset*1000,LengthTolerance)
            CompareNumber(misses,"joint range high mm",CDbl(relation.RangeHigh)*1000,angle*1000,LengthTolerance)
982: If CBool(relation.NormalsAligned)<>aligned Then misses.Add("joint normal alignment: measured " & CStr(relation.NormalsAligned) & ", expected " & CStr(aligned))
        ElseIf kind="axialz" Then
            ' aligned = the turn about the axis is free
            record("fixed_rotate")=CBool(relation.FixedRotate)
986: If CBool(relation.FixedRotate)=aligned Then misses.Add("axial FixedRotate is " & CStr(relation.FixedRotate) & ", expected " & CStr(Not aligned))
        ElseIf kind="angular" Then
            record("angle_deg")=CDbl(relation.Angle)*180/Math.PI
            CompareNumber(misses,"joint angle deg",record("angle_deg"),angle*180/Math.PI,0.01)
        End If
991: If misses.Count>0 Then
992: Dim ex As New Exception(String.Join("; ",misses.ToArray()))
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
1006: Dim keep As String = currentRecipe
        Try
            DBuildPart(doc.Application, partId)
        Finally
            currentRecipe = keep
        End Try
1012: Return Dependency(partId)
    End Function
    Private Function OccurrenceFaceZ(ByVal occurrence As Object, ByVal z As Double, ByVal halfWidth As Double) As Object
1015: Dim faces As Object = occurrence.OccurrenceDocument.Models.Item(1).Body.Faces(ApiConstant("FeatureTopologyQueryTypeConstants", "igQueryAll"))
1016: Dim found As New List(Of Object)()
        For i As Integer = 1 To CInt(faces.Count)
1018: Dim f As Object = faces.Item(i)
1019: Dim lo(2), hi(2) As Double
            f.GetRange(lo, hi)
1021: If Math.Abs(hi(2) - lo(2)) < 0.0000001 AndAlso Math.Abs(lo(2) - z) < 0.000001 AndAlso (halfWidth = 0 OrElse Math.Abs(hi(0) - halfWidth) < 0.000001) Then found.Add(f)
        Next
1023: Return Unique(found, "planar face at z " & CStr(z * 1000) & " mm")
    End Function
    Private Function JointPlanar(ByVal doc As Object, ByVal a As Object, ByVal b As Object, ByVal aligned As Boolean, ByVal offset As Double, ByVal pa As Double(), ByVal pb As Double()) As Object
1026: Dim relation As Object = doc.Relations3d.AddPlanar(a, b, aligned, pa, pb)
        relation.FixedOffset = True
        relation.Offset = offset
        relation.NormalsAligned = aligned
1030: Return relation
    End Function
    Private Function PoseOf(ByVal occurrence As Object) As Double()
1033: Dim x, y, z, ax, ay, az As Double
        occurrence.GetTransform(x, y, z, ax, ay, az)
1035: Return New Double() {x, y, z, ax, ay, az}
    End Function
    Private Sub FusionJoint(ByVal doc As Object, ByVal block As Object, ByVal pin As Object, ByVal kind As String, ByVal offset As Double)
1038: stepName = "joint " & kind
1039: Dim z0 As Double = 0.01 + offset
        ' Start the pin away from the joint so the solver has to pull it in (a slider keeps its height, so it starts at the joint height).
        pin.PutTransform(0.03, 0.02, If(kind = "slider", z0, 0.05), 0, 0, 0)
1042: Dim top As Object = doc.CreateReference(block, OccurrenceFaceZ(block, 0.01, 0))
1043: Dim bottom As Object = doc.CreateReference(pin, OccurrenceFaceZ(pin, 0, 0.0025))
1044: Dim mid As Double() = {0, 0, 0.005}
1045: If kind = "revolute" Then
1046: Dim axial As Object = doc.Relations3d.AddAxial(doc.CreateReference(pin, pin.OccurrenceDocument.CoordinateSystems.Item(1).Axis(3)), doc.CreateReference(block, block.OccurrenceDocument.CoordinateSystems.Item(1).Axis(3)), True)
            axial.FixedRotate = False
            CheckJoint(axial, "axial", 0, 0, False)
        Else
            For Each name As String In New String() {"YZ", "XZ"}
                CheckJoint(JointPlanar(doc, doc.CreateReference(pin, BasePlane(pin.OccurrenceDocument, name)), doc.CreateReference(block, BasePlane(block.OccurrenceDocument, name)), True, 0, mid, mid), "planar", 0, 0, True)
            Next
        End If
1054: If kind <> "slider" Then CheckJoint(JointPlanar(doc, bottom, top, False, offset, New Double() {0, 0, 0}, New Double() {0, 0, 0.01}), "planar", offset, 0, False)
1055: Dim pose As Double() = PoseOf(pin)
1056: Dim misses As New List(Of String)()
        CompareNumber(misses, "joint pin x mm", pose(0) * 1000, 0, LengthTolerance)
        CompareNumber(misses, "joint pin y mm", pose(1) * 1000, 0, LengthTolerance)
        CompareNumber(misses, "joint pin z mm", pose(2) * 1000, z0 * 1000, LengthTolerance)
        ' name, coordinate index, delta, free for this joint
1061: Dim tests As Object()() = {New Object() {"z +7 mm", 2, 0.007, kind = "slider"}, New Object() {"x +3 mm", 0, 0.003, False}, New Object() {"y +3 mm", 1, 0.003, False},
                                   New Object() {"turn about z +40", 5, 40 * Math.PI / 180, kind = "revolute"}, New Object() {"tilt about x +10", 3, 10 * Math.PI / 180, False}}
1063: Dim freedom As New List(Of String)()
        For Each t As Object() In tests
1065: Dim k As Integer = CInt(t(1)), target As Double() = CType(pose.Clone(), Double())
            target(k) += CDbl(t(2))
            pin.PutTransform(target(0), target(1), target(2), target(3), target(4), target(5))
1068: Dim got As Double() = PoseOf(pin)
1069: Dim kept As Boolean = Math.Abs(got(k) - target(k)) < 0.000001
1070: Dim back As Boolean = Math.Abs(got(k) - pose(k)) < 0.000001
            freedom.Add(CStr(t(0)) & If(kept, " free", If(back, " locked", " moved elsewhere")))
1072: If CBool(t(3)) AndAlso Not kept Then misses.Add("joint " & kind & ": " & CStr(t(0)) & " should stay free but went to " & CStr(got(k)))
1073: If Not CBool(t(3)) AndAlso Not back Then misses.Add("joint " & kind & ": " & CStr(t(0)) & " should be locked but read " & CStr(got(k)))
            pin.PutTransform(pose(0), pose(1), pose(2), pose(3), pose(4), pose(5))
        Next
        LogMessage("joint " & kind & ": " & String.Join(", ", freedom.ToArray()))
1077: If misses.Count > 0 Then
1078: Dim ex As New Exception(String.Join("; ", misses.ToArray()))
            ex.Data("ExpectationMismatch") = True
            Throw ex
        End If
    End Sub
    ' Drive a slider (distance up from the joint) or a revolute (angle about Z) without capturing the position: the pin is
    ' moved along its free direction and must stay there (measured on z87: the relations stay solved and the pose persists).
    Private Sub DriveJoint(ByVal pin As Object, ByVal kind As String, ByVal distance As Double, ByVal angleDeg As Double)
1086: stepName = "drive joint " & kind
1087: Dim pose As Double() = PoseOf(pin)
1088: Dim k As Integer = If(kind = "slider", 2, 5)
1089: Dim target As Double = If(kind = "slider", 0.01 + distance, angleDeg * Math.PI / 180)
        pose(k) = target
        pin.PutTransform(pose(0), pose(1), pose(2), pose(3), pose(4), pose(5))
1092: Dim got As Double() = PoseOf(pin)
1093: If Math.Abs(got(k) - target) > 0.000001 Then
1094: Dim ex As New Exception("driven " & kind & " did not stay: expected " & CStr(target) & ", read " & CStr(got(k)))
            ex.Data("ExpectationMismatch") = True
            Throw ex
        End If
    End Sub
    Private Sub CheckAssembly(ByVal doc As Object, ByVal components As Integer, ByVal relations As Integer, ByVal joints As Integer)
1100: Dim misses As New List(Of String)()
1101: If components >= 0 Then CompareNumber(misses,"assembly components",doc.Occurrences.Count,components,0)
        CompareNumber(misses,"assembly relationships",doc.Relations3d.Count,relations,0)
        CompareNumber(misses,"assembly joints",jointRecords.Count,joints,0)
1104: If misses.Count>0 Then
1105: Dim ex As New Exception(String.Join("; ",misses.ToArray()))
            ex.Data("ExpectationMismatch")=True
            Throw ex
        End If
    End Sub

    Private Function CurvedEdgeAt(ByVal model As Object, ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal tx As Double, ByVal ty As Double, ByVal tz As Double) As Object
1112: Dim matches As New List(Of Object)()
1113: Dim edges As Object=model.Body.Edges(ApiConstant("FeatureTopologyQueryTypeConstants","igQueryAll"))
        For i As Integer=1 To CInt(edges.Count)
1115: Dim edge As Object=edges.Item(i)
1116: If Not CBool(edge.IsClosed) Then Continue For
1117: Dim points() As Double={x,y,z}, guess(0), deviations(0), parameters(0), evaluated(2), tangent(2) As Double
1118: Dim flags(0) As Integer
            deviations(0)=0.0000001
1120: edge.GetParamAtPoint(1,points,guess,deviations,parameters,flags)
1121: edge.GetPointAtParam(1,parameters,evaluated)
1122: edge.GetTangent(1,parameters,tangent)
1123: Dim distance As Double=Math.Sqrt((evaluated(0)-x)^2+(evaluated(1)-y)^2+(evaluated(2)-z)^2)
1124: Dim norm As Double=Math.Sqrt(tangent(0)^2+tangent(1)^2+tangent(2)^2)*Math.Sqrt(tx^2+ty^2+tz^2)
1125: If flags(0)=0 AndAlso distance<0.0000001 AndAlso norm>0 AndAlso Math.Abs(tangent(0)*tx+tangent(1)*ty+tangent(2)*tz)/norm>0.999999 Then matches.Add(edge)
        Next
1127: Return Unique(matches,"closed curved edge")
    End Function
    ' ---- Assemblies A11 and up (booklet v1.80). Every route below was measured on z87 (Solid Edge 2026, 2026-11-23, own
    ' hidden instance, probe logs seb-a9feas2..8); see builders/docs/solidedge-api.md, "Assemblies A11 and up".
    Private cardNotes As New List(Of String)()
    Private Sub CardNote(ByVal text As String)
1133: If Not cardNotes.Contains(text) Then cardNotes.Add(text)
    End Sub
    Private Function Mismatch(ByVal text As String) As Exception
1136: Dim ex As New Exception(text)
        ex.Data("ExpectationMismatch") = True
1138: Return ex
    End Function
    Private Function InvokeByRef(ByVal iface As String, ByVal target As Object, ByVal member As String, ByVal args() As Object) As Object
        ' Members with ByRef or typed array arguments (SetSuppressComponent, AssemblyPatterns.Create, MirrorParts.AddByBodies)
        ' raise a type mismatch through late binding; the installed interface takes them.
1143: Return ApiType(iface).GetMethod(member).Invoke(target, args)
    End Function
    ' A failed build must not leave a half-built file that a later design would reuse, so closing and deleting never throw here.
    Private Sub CloseQuietly(ByVal document As Object)
1147: If document Is Nothing Then Return
        Try
            document.Close(False, System.Reflection.Missing.Value, False)
        Catch ex As Exception
            LogMessage(currentRecipe & " close after failure: " & SafeError(ex))
        End Try
    End Sub
    Private Sub DeleteQuietly(ByVal filename As String)
        Try
1156: If File.Exists(filename) Then File.Delete(filename)
        Catch ex As Exception
            LogMessage(currentRecipe & " cleanup " & Path.GetFileName(filename) & ": " & SafeError(ex))
        End Try
    End Sub
    ' A subassembly: its own case <design>/<name>, saved once per run as <name>.asm beside the assembly that places it.
    Private Function SubAssemblyFile(ByVal doc As Object, ByVal caseId As String, ByVal name As String) As String
1163: Dim target As String = Path.Combine(RunFolder, name & ".asm")
1164: If File.Exists(target) Then Return target
1165: Dim keepRecipe As String = currentRecipe
1166: Dim keepJoints As New List(Of Object)(jointRecords)
1167: Dim subDoc As Object = Nothing
1168: Dim done As Boolean = False
        Try
1170: stepName = "subassembly " & name
            subDoc = doc.Application.Documents.Add("SolidEdge.AssemblyDocument")
1172: BlankProperties(subDoc)
            subDoc.SaveAs(target)
1174: BuildDesign(subDoc, caseId)
1175: BlankProperties(subDoc)
            subDoc.Save()
            done = True
        Finally
            CloseQuietly(subDoc)
1180: If Not done Then DeleteQuietly(target)
            jointRecords.Clear()
            jointRecords.AddRange(keepJoints)
            currentRecipe = keepRecipe
        End Try
1185: Return target
    End Function
    ' Family of Parts (A26): a w x d x h block plus a top step of the extra height; "Default" suppresses the step, "Tall" keeps it.
    Private Function FamilyPartFile(ByVal doc As Object, ByVal name As String, ByVal w As Double, ByVal d As Double, ByVal h As Double, ByVal extra As Double) As String
1189: Dim target As String = Path.Combine(RunFolder, name & ".par")
1190: If File.Exists(target) Then Return target
1191: Dim part As Object = Nothing
1192: Dim done As Boolean = False
        Try
1194: stepName = "family part " & name
            part = doc.Application.Documents.Add("SolidEdge.PartDocument")
            part.ModelingMode = 2
1197: Dim xy As Object = BasePlane(part, "XY")
1198: Dim stepFeature As Object = Nothing
            For Each level As Integer In New Integer() {0, 1}
1200: Dim plane As Object = If(level = 0, xy, part.RefPlanes.AddParallelByDistance(xy, h, ApiConstant("ReferenceElementConstants", "igNormalSide"), False, False, True))
1201: Dim profile As Object = part.ProfileSets.Add().Profiles.Add(plane)
1202: Dim corners As Double()() = {New Double() {-w / 2, -d / 2}, New Double() {w / 2, -d / 2}, New Double() {w / 2, d / 2}, New Double() {-w / 2, d / 2}}
1203: Dim lines(3) As Object
                For i As Integer = 0 To 3
1205: Dim a As Double() = corners(i), b As Double() = corners((i + 1) Mod 4)
                    lines(i) = profile.Lines2d.AddBy2Points(Coordinate(profile, a(0), a(1), 0, 0), Coordinate(profile, a(0), a(1), 0, 1), Coordinate(profile, b(0), b(1), 0, 0), Coordinate(profile, b(0), b(1), 0, 1))
                Next
                For i As Integer = 0 To 3
                    profile.Relations2d.AddKeypoint(lines(i), 1, lines((i + 1) Mod 4), 0)
                Next
1211: If CInt(profile.[End](1)) <> 0 Then Throw New Exception("family part profile did not close")
                profile.Visible = False
1213: If level = 0 Then
1214: Dim profiles As Array = Array.CreateInstance(ApiType("Profile"), 1)
                    profiles.SetValue(profile, 0)
                    part.Models.AddFiniteExtrudedProtrusion(1, profiles, 2, h)
                Else
                    stepFeature = part.Models.Item(1).ExtrudedProtrusions.AddFinite(profile, 2, 2, extra)
                End If
            Next
1221: BlankProperties(part)
            part.SaveAs(target)
1223: Dim members As Object = part.FamilyMembers
1224: Dim tall As Object = members.Add("Tall")
1225: Dim normal As Object = members.Add("Default")
            normal.AddSuppressedFeature(stepFeature)
1227: Dim lo(2), hi(2) As Double
            normal.Apply()
            part.Models.Item(1).Body.GetExactRange(lo, hi)
1230: If Math.Abs(hi(2) - h) > 0.0000001 Then Throw New Exception("family member Default is " & CStr(hi(2) * 1000) & " mm high, expected " & CStr(h * 1000))
            ' Each member's own file (<name>_<member>.par), written by Populate: an assembly places the member file
            ' (measured on z87: AddFamilyByFilename(master, member) places the master's active state, 12 high for Default).
            For Each member As Object In New Object() {normal, tall}
                member.DocumentName = Path.Combine(RunFolder, name & "_" & CStr(member.Name) & ".par")
                member.Populate()
1236: If Not File.Exists(CStr(member.DocumentName)) Then Throw New Exception("family member file " & CStr(member.DocumentName) & " was not written")
            Next
            tall.Apply()
            part.Models.Item(1).Body.GetExactRange(lo, hi)
1240: If Math.Abs(hi(2) - h - extra) > 0.0000001 Then Throw New Exception("family member Tall is " & CStr(hi(2) * 1000) & " mm high, expected " & CStr((h + extra) * 1000))
1241: BlankProperties(part)
            part.Save()
            done = True
        Finally
            CloseQuietly(part)
1246: If Not done Then
                DeleteQuietly(target)
                For Each member As String In New String() {"Default", "Tall"}
                    DeleteQuietly(Path.Combine(RunFolder, name & "_" & member & ".par"))
                Next
            End If
        End Try
1253: Return target
    End Function
    ' Occurrences.AddFamilyByFilename places the named member (switching an existing occurrence to the other member
    ' fails: SwapFamilyMember E_FAIL, Replace leaves it unchanged), so each twin places its member directly.
    Private Function PlaceFamilyMember(ByVal doc As Object, ByVal filename As String, ByVal member As String) As Object
1258: Dim memberFile As String = Path.Combine(Path.GetDirectoryName(filename), Path.GetFileNameWithoutExtension(filename) & "_" & member & ".par")
1259: Dim occurrence As Object = doc.Occurrences.AddByFilename(memberFile)
1260: If Not CBool(occurrence.IsFamilyOfParts) Then Throw Mismatch("placed member " & member & " is not a family member")
1261: Return occurrence
    End Function
    Private Function CopyPartFile(ByVal source As String, ByVal name As String) As String
1264: Dim target As String = Path.Combine(RunFolder, name & ".par")
        File.Copy(source, target, True)
1266: Return target
    End Function
    ' The source part edited in place after the assembly references it (A23c): its first extrusion set to the height,
    ' saved, and the assembly then shows the new height.
    Private Sub EditPartHeight(ByVal doc As Object, ByVal occurrence As Object, ByVal height As Double)
1271: stepName = "edit source part"
        doc.Save()
1273: Dim filename As String = CStr(occurrence.OccurrenceFileName)
        ' The assembly may already hold the part open; then the edit goes through that document and it is not closed here.
1275: Dim alreadyOpen As Boolean = False
        For i As Integer = 1 To CInt(doc.Application.Documents.Count)
1277: If String.Equals(CStr(doc.Application.Documents.Item(i).FullName), filename, StringComparison.OrdinalIgnoreCase) Then alreadyOpen = True
        Next
1279: Dim part As Object = doc.Application.Documents.Open(filename)
        Try
1281: Dim lo0(2), hi0(2) As Double
        part.Models.Item(1).Body.GetExactRange(lo0, hi0)
1283: Dim extrusion As Object = part.Models.Item(1).ExtrudedProtrusions.Item(1)
        ' Measured on z87: ExtrudedProtrusion has no Get/SetDistanceExtent; its finite extent is the Depth property.
        extrusion.Depth = height
        part.Models.Item(1).Recompute()
1287: Dim lo1(2), hi1(2) As Double
        part.Models.Item(1).Body.GetExactRange(lo1, hi1)
1289: If Math.Abs(hi1(2) - lo1(2) - height) > 0.0000001 Then Throw Mismatch("edited source part is " & CStr((hi1(2) - lo1(2)) * 1000) & " mm high, expected " & CStr(height * 1000))
1290: BlankProperties(part)
        part.Save()
        Finally
1293: If Not alreadyOpen Then part.Close(False, System.Reflection.Missing.Value, False)
        End Try
1295: Dim lo(2), hi(2) As Double
        occurrence.OccurrenceDocument.Models.Item(1).Body.GetExactRange(lo, hi)
1297: If Math.Abs(hi(2) - lo(2) - height) > 0.0000001 Then Throw Mismatch("the assembly still shows the source part " & CStr((hi(2) - lo(2)) * 1000) & " mm high after the edit")
    End Sub
    ' A new mirrored part file (A20c): the source design rebuilt, then Mirror Part of its body about a base plane, the original removed.
    Private Function MirroredPartFile(ByVal doc As Object, ByVal sourceId As String, ByVal name As String, ByVal plane As String) As String
1301: Dim target As String = Path.Combine(RunFolder, name & ".par")
1302: If File.Exists(target) Then Return target
1303: Dim keepRecipe As String = currentRecipe
1304: Dim keepJoints As New List(Of Object)(jointRecords)
1305: Dim part As Object = Nothing
1306: Dim done As Boolean = False
        Try
1308: stepName = "mirrored part " & name
            part = doc.Application.Documents.Add("SolidEdge.PartDocument")
            part.ModelingMode = 2
1311: BuildDesign(part, sourceId)
1312: Dim model As Object = part.Models.Item(1)
1313: Dim before As Double = ExactVolume(model.Body)
1314: Dim lo(2), hi(2) As Double
            model.Body.GetExactRange(lo, hi)
1316: Dim owner As Object = Nothing
            Try
                owner = model.MirrorParts
            Catch
                owner = part.MirrorParts
            End Try
            ' Two points just inside the source's box corners at +Y (one is cut away by a rounded corner), tested before the mirror.
1323: Dim corners As Double()() = {New Double() {hi(0) - 0.0001, hi(1) - 0.0001, (lo(2) + hi(2)) / 2}, New Double() {lo(0) + 0.0001, hi(1) - 0.0001, (lo(2) + hi(2)) / 2}}
1324: Dim sourceIn(1) As Boolean
            For c As Integer = 0 To 1
                sourceIn(c) = BodyContains(model.Body, corners(c))
            Next
1328: Dim bodies() As Object = {model.Body}
            InvokeByRef("MirrorParts", owner, "AddByBodies", New Object() {BasePlane(part, plane), 1, bodies, True})
            model = part.Models.Item(1)
1331: Dim after As Double = ExactVolume(model.Body)
1332: Dim lo2(2), hi2(2) As Double
            model.Body.GetExactRange(lo2, hi2)
1334: Dim k As Integer = If(plane = "YZ", 0, If(plane = "XZ", 1, 2))
            ' The body must be the mirror image: a point inside the source near its box corner is outside the result
            ' when the corner is rounded, and its mirror point the other way round (checked on both sides).
            For c As Integer = 0 To 1
1338: Dim mirrored As Double() = CType(corners(c).Clone(), Double())
                mirrored(k) = -corners(c)(k)
1340: If sourceIn(c) <> BodyContains(model.Body, mirrored) Then Throw Mismatch("mirrored part is not the mirror image of " & sourceId & " (corner test at " & CStr(mirrored(0) * 1000) & ", " & CStr(mirrored(1) * 1000) & " mm)")
            Next
1342: If Math.Abs(after - before) > before * 0.000001 OrElse Math.Abs(lo2(k) + hi(k)) > 0.0000001 OrElse Math.Abs(hi2(k) + lo(k)) > 0.0000001 Then
                Throw Mismatch("mirrored part: volume " & CStr(after * 1.0E9) & " (was " & CStr(before * 1.0E9) & ") mm3, range on the mirror axis " & CStr(lo2(k) * 1000) & ".." & CStr(hi2(k) * 1000) & " mm")
            End If
1345: BlankProperties(part)
            part.SaveAs(target)
1347: BlankProperties(part)
            part.SaveAs(Path.ChangeExtension(target, ".step"))
            done = True
        Finally
            CloseQuietly(part)
1352: If Not done Then
                DeleteQuietly(target)
                DeleteQuietly(Path.ChangeExtension(target, ".step"))
            End If
            jointRecords.Clear()
            jointRecords.AddRange(keepJoints)
            currentRecipe = keepRecipe
        End Try
1360: Return target
    End Function
    ' The assembly's own base plane normal to an axis (X -> the YZ plane), found by its normal like BasePlane.
    Private Function AsmBasePlane(ByVal doc As Object, ByVal axisName As String) As Object
1364: Dim axis As Integer = "XYZ".IndexOf(axisName)
1365: Dim matches As New List(Of Object)()
        Try
            For i As Integer = 1 To 3
1368: Dim candidate As Object = doc.AsmRefPlanes.Item(i)
1369: Dim normal(2), root(2) As Double
1370: candidate.GetNormal(normal)
1371: candidate.GetRootPoint(root)
1372: If Math.Abs(normal(axis)) > 0.999999 AndAlso Math.Abs(root(axis)) < 0.0000001 Then matches.Add(candidate)
            Next
        Catch ex As Exception
            ' Measured order of a new assembly's base planes: 1 = XY (top), 2 = YZ (right), 3 = XZ (front).
            matches.Clear()
            matches.Add(doc.AsmRefPlanes.Item(If(axis = 2, 1, If(axis = 0, 2, 3))))
        End Try
1379: If matches.Count <> 1 Then Throw New Exception("Expected one assembly base plane normal to " & axisName & "; found " & matches.Count)
1380: Return matches(0)
    End Function
    ' Occurrence.Mirror makes a new instance of the same file, turned 180 degrees about an axis in the plane (no
    ' reflection: AssemblyMirrors has no Add). Its box must be the original's mirrored across the plane.
    Private Function MirrorOccurrence(ByVal doc As Object, ByVal occurrence As Object, ByVal axisName As String, ByVal offset As Double) As Object
1385: Dim count As Integer = CInt(doc.Occurrences.Count)
1386: Dim basePlane As Object = AsmBasePlane(doc, axisName)
1387: Dim normal(2) As Double
1388: Dim side As Double = 1
        Try
            basePlane.GetNormal(normal)
            side = Math.Sign(normal("XYZ".IndexOf(axisName)))
        Catch
        End Try
        ' Measured on z87: the assembly XZ base plane's normal is -Y, so the offset is taken along the plane's own normal.
1395: Dim plane As Object = doc.AsmRefPlanes.AddParallelByDistance(basePlane, offset * side, ApiConstant("ReferenceElementConstants", "igNormalSide"), False, False)
        occurrence.Mirror(plane)
1397: If CInt(doc.Occurrences.Count) <> count + 1 Then Throw Mismatch("Mirror added " & CStr(CInt(doc.Occurrences.Count) - count) & " occurrences, expected 1")
1398: Dim made As Object = doc.Occurrences.Item(CInt(doc.Occurrences.Count))
1399: Dim lo(2), hi(2), lo2(2), hi2(2) As Double
        occurrence.GetRangeBox(lo, hi)
        made.GetRangeBox(lo2, hi2)
1402: Dim k As Integer = "XYZ".IndexOf(axisName)
        For i As Integer = 0 To 2
1404: Dim wantLo As Double = If(i = k, 2 * offset - hi(i), lo(i)), wantHi As Double = If(i = k, 2 * offset - lo(i), hi(i))
1405: If Math.Abs(lo2(i) - wantLo) > 0.000001 OrElse Math.Abs(hi2(i) - wantHi) > 0.000001 Then Throw Mismatch("mirrored occurrence box axis " & CStr(i) & ": " & CStr(lo2(i) * 1000) & ".." & CStr(hi2(i) * 1000) & " mm, expected " & CStr(wantLo * 1000) & ".." & CStr(wantHi * 1000))
        Next
        For i As Integer = CInt(made.Relations3d.Count) To 1 Step -1
            made.Relations3d.Item(i).Delete()
        Next
1410: Return made
    End Function
    ' Pattern Parts on an occurrence (a part or a subassembly): a Layout sketch on the assembly XY plane holds a circle at
    ' the occurrence and a rectangular or circular sketch pattern of it; AssemblyPatterns.Create copies the occurrence.
    Private Sub PatternOccurrence(ByVal doc As Object, ByVal occurrence As Object, ByVal kind As String, ByVal count As Integer, ByVal stepValue As Double, ByVal direction As String)
1415: stepName = "pattern " & kind
1416: Dim x, y, z, ax, ay, az As Double
        occurrence.GetTransform(x, y, z, ax, ay, az)
1418: Dim layout As Object = doc.Layouts.Add(AsmBasePlane(doc, "Z"))
1419: Dim profile As Object = layout.Profile
1420: Dim circle As Object
1421: Dim sketchPattern As Object
1422: Dim items(0) As Object
1423: If kind = "linear" Then
1424: Dim px As Double = Coordinate(profile, x, y, 0, 0), py As Double = Coordinate(profile, x, y, 0, 1)
            circle = profile.Circles2d.AddByCenterRadius(px, py, 0.002)
            items(0) = circle
1427: Dim span As Double = stepValue * (count - 1)
            ' Fixed offset: the spacing is used as given (fit spreads the count over the span, which lost a copy for 2 and off-origin masters).
1429: If direction = "X" Then
                sketchPattern = profile.RectangularPatterns2d.AddEx(items, 1, px, py, span, 0.01, 0, ApiConstant("PatternOffsetTypeConstants", "sePatternFixedOffset"), count, 1, stepValue, 0.01)
            Else
                sketchPattern = profile.RectangularPatterns2d.AddEx(items, 1, px, py, 0.01, span, 0, ApiConstant("PatternOffsetTypeConstants", "sePatternFixedOffset"), 1, count, 0.01, stepValue)
            End If
        Else
1435: Dim px As Double = Coordinate(profile, x, y, 0, 0), py As Double = Coordinate(profile, x, y, 0, 1)
            circle = profile.Circles2d.AddByCenterRadius(px, py, 0.002)
            items(0) = circle
            sketchPattern = profile.CircularPatterns2d.AddByCircleEx(items, 1, 0, 0, Math.Sqrt(x * x + y * y), Math.Atan2(py, px), ApiConstant("Geom2dOrientationConstants", "igGeom2dOrientCounterClockwise"), ApiConstant("PatternOffsetTypeConstants", "sePatternFixedOffset"), count, stepValue)
        End If
        Try
            profile.[End](1)
        Catch ex As Exception
            LogMessage(currentRecipe & " pattern layout End: " & SafeError(ex))
        End Try
1445: Dim masters(0) As Object
        masters(0) = occurrence
1447: Dim before As Integer = CInt(doc.AssemblyPatterns.Count)
1448: Dim occurrencesBefore As Integer = CInt(doc.Occurrences.Count)
        InvokeByRef("AssemblyPatterns", doc.AssemblyPatterns, "Create", New Object() {"Pattern" & CStr(before + 1), masters, sketchPattern, circle})
1450: Dim made As Object = doc.AssemblyPatterns.Item(before + 1)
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
1465: If attempt = 3 Then Throw
                System.Threading.Thread.Sleep(2000)
            End Try
        Next
    End Sub
    ' Move a part inside a flexible subassembly occurrence (SubOccurrence matrices are in the top assembly frame).
    Private Sub MoveSubOccurrence(ByVal occurrence As Object, ByVal index As Integer, ByVal dx As Double, ByVal dy As Double, ByVal dz As Double)
1472: stepName = "move in flexible subassembly"
1473: Dim child As Object = occurrence.SubOccurrences.Item(index)
1474: Dim m(15) As Double
        child.GetMatrix(m)
1476: Dim want As Double() = {m(12) + dx, m(13) + dy, m(14) + dz}
        m(12) = want(0) : m(13) = want(1) : m(14) = want(2)
1478: Dim got(15) As Double
        child.PutMatrix(m, True)
        occurrence.SubOccurrences.Item(index).GetMatrix(got)
        For i As Integer = 0 To 2
1482: If Math.Abs(got(12 + i) - want(i)) > 0.000001 Then Throw Mismatch("part in the flexible subassembly is at " & CStr(got(12) * 1000) & ", " & CStr(got(13) * 1000) & ", " & CStr(got(14) * 1000) & " mm after the move")
        Next
    End Sub
    Private Sub SuppressRelation(ByVal relation As Object)
        relation.Suppress = True
1487: If Not CBool(relation.Suppress) Then Throw Mismatch("relationship suppression did not stay")
    End Sub
    ' Axial align of the two parts' base coordinate-system Z axes; FixedRotate False leaves the turn about it free (it defaults to True).
    Private Function AxialZ(ByVal doc As Object, ByVal a As Object, ByVal b As Object, ByVal free As Boolean) As Object
1491: Dim relation As Object = doc.Relations3d.AddAxial(doc.CreateReference(a, a.OccurrenceDocument.CoordinateSystems.Item(1).Axis(3)), doc.CreateReference(b, b.OccurrenceDocument.CoordinateSystems.Item(1).Axis(3)), True)
        relation.FixedRotate = Not free
1493: If CBool(relation.FixedRotate) = free Then Throw Mismatch("axial FixedRotate did not stay " & CStr(Not free))
1494: Return relation
    End Function
    ' Planar align of two base reference planes, flush or opposed, at a fixed offset or with a travel range (RangedOffset,
    ' RangeLow/RangeHigh: measured to clamp the travel and to stay after reopening).
    Private Function PlaneAlign(ByVal doc As Object, ByVal a As Object, ByVal planeA As String, ByVal b As Object, ByVal planeB As String, ByVal aligned As Boolean, ByVal offset As Double, ByVal low As Double, ByVal high As Double, ByVal ranged As Boolean) As Object
1499: Dim origin As Double() = {0, 0, 0}
1500: Dim relation As Object = doc.Relations3d.AddPlanar(doc.CreateReference(a, BasePlane(a.OccurrenceDocument, planeA)), doc.CreateReference(b, BasePlane(b.OccurrenceDocument, planeB)), aligned, origin, origin)
        relation.NormalsAligned = aligned
1502: If ranged Then
            relation.FixedOffset = False
            relation.RangedOffset = True
            relation.RangeLow = low
            relation.RangeHigh = high
1507: If Not CBool(relation.RangedOffset) OrElse Math.Abs(CDbl(relation.RangeLow) - low) > 0.0000001 OrElse Math.Abs(CDbl(relation.RangeHigh) - high) > 0.0000001 Then Throw Mismatch("travel range did not stay")
        Else
            relation.FixedOffset = True
            relation.Offset = offset
        End If
1512: Return relation
    End Function
    ' Ball (A19): the pin's origin point (the centre of its bottom circle edge) held on the block's top face and on its
    ' YZ and XZ base planes: three point-on-plane connects leave the three turns free and lock the translation.
    Private Sub BallJoint(ByVal doc As Object, ByVal pin As Object, ByVal block As Object, ByVal ex As Double, ByVal ey As Double, ByVal ez As Double, ByVal px As Double, ByVal py As Double, ByVal pz As Double)
1517: stepName = "ball joint"
1518: Dim circle As Object = CurvedEdgeAt(pin.OccurrenceDocument.Models.Item(1), ex, ey, ez, 0, 1, 0)
1519: Dim centre As Object = ApiConstant("Relation3dGeometryConstants", "igRelation3dCenterPoint")
1520: Dim onPlane As Object = ApiConstant("Relation3dGeometryConstants", "igRelation3dGeometryPlane")
1521: Dim top As Object = FaceAt(block.OccurrenceDocument.Models.Item(1), px, py, pz, 0, 0, 1)
1522: Dim names As String() = {"top face", "YZ", "XZ"}
1523: Dim targets As Object() = {top, BasePlane(block.OccurrenceDocument, "YZ"), BasePlane(block.OccurrenceDocument, "XZ")}
1524: Dim assemblyPlanes As Object() = {Nothing, AsmBasePlane(doc, "X"), AsmBasePlane(doc, "Y")}
        For i As Integer = 0 To 2
1526: Dim relation As Object = Nothing
1527: Dim tries As New List(Of String)()
            ' Measured on z87 (seb-b3): AddPoint solves only with the connect key point left out (Missing); every typed
            ' value, as an enum or an integer, raises E_FAIL.
1530: Dim candidates As New List(Of Object()) From {New Object() {"part reference", doc.CreateReference(block, targets(i))}}
1531: If assemblyPlanes(i) IsNot Nothing Then candidates.Add(New Object() {"assembly plane", assemblyPlanes(i)})
            For Each candidate As Object In candidates
1533: Dim c As Object() = CType(candidate, Object())
                Try
                    relation = doc.Relations3d.AddPoint(doc.CreateReference(pin, circle), centre, c(1), System.Reflection.Missing.Value)
                    tries.Add(CStr(c(0)) & " ok")
                    Exit For
                Catch failure As Exception
                    tries.Add(CStr(c(0)) & " " & SafeError(failure))
                End Try
            Next
            LogMessage(currentRecipe & " ball " & names(i) & ": " & String.Join("; ", tries.ToArray()))
1543: If relation Is Nothing Then Throw New Exception("ball: no point-on-plane connect to the " & names(i))
            CheckJoint(relation, "point", 0, 0, False)
        Next
    End Sub
    ' Free motion, proved like the F10 joints: each coordinate of the pose is moved both ways with PutTransform; a free one
    ' keeps a new pose (a limited one at least one way), a locked one snaps back. rot/trans name the free world axes.
    Private Function SamePose(ByVal a As Double(), ByVal b As Double()) As Boolean
        For i As Integer = 0 To 5
1551: Dim d As Double = Math.Abs(a(i) - b(i))
1552: If i >= 3 Then d = Math.Min(d, Math.Abs(d - 2 * Math.PI))
1553: If d > If(i < 3, 0.000001, 0.00001) Then Return False
        Next
1555: Return True
    End Function
    Private Sub CheckFree(ByVal occurrence As Object, ByVal name As String, ByVal rot As String, ByVal trans As String)
1558: stepName = "free motion " & name
1559: Dim pose As Double() = PoseOf(occurrence)
1560: Dim original(15) As Double
        occurrence.GetMatrix(original)
        ' At a 90 degree turn about Y the X and Z turns are one Euler freedom: there a turn counts as free when the matrix changes.
1563: Dim gimbal As Boolean = Math.Abs(Math.Cos(pose(4))) < 0.000001
1564: Dim misses As New List(Of String)()
1565: Dim found As New List(Of String)()
        For k As Integer = 0 To 5
1567: Dim axisName As String = "XYZ".Substring(k Mod 3, 1)
1568: Dim free As Boolean = If(k < 3, trans, rot).Contains(axisName)
1569: Dim kept As Boolean = False
1570: Dim result As String = ""
            For Each sign As Double In New Double() {1, -1}
1572: Dim target As Double() = CType(pose.Clone(), Double())
                target(k) += sign * If(k < 3, 0.003, 10 * Math.PI / 180)
                occurrence.PutTransform(target(0), target(1), target(2), target(3), target(4), target(5))
1575: Dim got As Double() = PoseOf(occurrence)
1576: Dim now(15) As Double
                occurrence.GetMatrix(now)
1578: Dim changed As Boolean = False
                For i As Integer = 0 To 15
1580: If Math.Abs(now(i) - original(i)) * If(i >= 12, 1000, 1) > 0.001 Then changed = True
                Next
1582: If SamePose(got, target) OrElse (gimbal AndAlso k <> 4 AndAlso k >= 3 AndAlso changed) Then kept = True
                result &= If(sign > 0, "+", "-") & If(SamePose(got, target), "kept", If(changed, "elsewhere", "back")) & " "
                occurrence.PutTransform(pose(0), pose(1), pose(2), pose(3), pose(4), pose(5))
            Next
            found.Add(If(k < 3, "move ", "turn ") & axisName & If(kept, " free", " locked") & " (" & result.Trim() & ")")
1587: If kept <> free Then misses.Add(name & ": " & If(k < 3, "move along ", "turn about ") & axisName & " should be " & If(free, "free", "locked") & " but is " & If(kept, "free", "locked"))
        Next
1589: If Not SamePose(PoseOf(occurrence), pose) Then misses.Add(name & ": did not return to its saved pose after the free-motion check")
        LogMessage(currentRecipe & " " & name & ": " & String.Join(", ", found.ToArray()))
1591: If misses.Count > 0 Then Throw Mismatch(String.Join("; ", misses.ToArray()))
    End Sub
    ' Inside test of a world point (metres) against a leaf part: the point moved into the part's frame (R^T (p - t)) and
    ' asked of each shell of its body (Shell.IsPointInside; Body has no point test, measured on z87).
    Private Function LeafContains(ByVal document As Object, ByVal m As Double(), ByVal p As Double()) As Boolean
1596: Dim d As Double() = {p(0) - m(12), p(1) - m(13), p(2) - m(14)}
1597: Dim local As Double() = {m(0) * d(0) + m(1) * d(1) + m(2) * d(2), m(4) * d(0) + m(5) * d(1) + m(6) * d(2), m(8) * d(0) + m(9) * d(1) + m(10) * d(2)}
1598: Return BodyContains(document.Models.Item(1).Body, local)
    End Function
    Private Function BodyContains(ByVal body As Object, ByVal local As Double()) As Boolean
1601: Dim shells As Object = body.Shells
        For i As Integer = 1 To CInt(shells.Count)
1603: If CBool(shells.Item(i).IsPointInside(local)) Then Return True
        Next
1605: Return False
    End Function
    Private Function LeafDocument(ByVal occurrence As Object) As Object
        For Each member As String In New String() {"OccurrenceDocument", "SubOccurrenceDocument"}
            Try
1610: Return CallByName(occurrence, member, CallType.Get)
            Catch
            End Try
        Next
1614: Return occurrence.ThisAsOccurrence.OccurrenceDocument
    End Function
    ' The answer key's probe points (world mm, "in" = inside some part, "out" = in none): they see which side a mirror
    ' put the rounded corner on, and an edited source part's new height.
    Private Sub CheckProbes(ByVal doc As Object, ByVal probes As Array)
1619: stepName = "probe points"
1620: Dim leaves As New List(Of Object())()
        For i As Integer = 1 To CInt(doc.Occurrences.Count)
            CollectProbeLeaves(doc.Occurrences.Item(i), leaves)
        Next
1624: Dim misses As New List(Of String)()
        For k As Integer = 0 To probes.Length \ 4 - 1
1626: Dim p As Double() = {CDbl(probes.GetValue(k * 4)) / 1000, CDbl(probes.GetValue(k * 4 + 1)) / 1000, CDbl(probes.GetValue(k * 4 + 2)) / 1000}
1627: Dim want As Boolean = CDbl(probes.GetValue(k * 4 + 3)) <> 0
1628: Dim inside As Boolean = False
            For Each leaf As Object() In leaves
1630: If LeafContains(leaf(0), CType(leaf(1), Double()), p) Then inside = True
            Next
1632: If inside <> want Then misses.Add("point (" & CStr(p(0) * 1000) & ", " & CStr(p(1) * 1000) & ", " & CStr(p(2) * 1000) & ") is " & If(inside, "inside", "outside") & " the parts, expected " & If(want, "inside", "outside"))
        Next
        LogMessage(currentRecipe & " probes: " & CStr(probes.Length \ 4) & " checked, " & CStr(misses.Count) & " wrong")
1635: If misses.Count > 0 Then Throw Mismatch(String.Join("; ", misses.ToArray()))
    End Sub
    Private Sub CollectProbeLeaves(ByVal occurrence As Object, ByVal leaves As List(Of Object()))
1638: Dim children As Object = Nothing
        Try
            children = occurrence.SubOccurrences
        Catch
        End Try
1643: If children IsNot Nothing AndAlso CInt(children.Count) > 0 Then
            For i As Integer = 1 To CInt(children.Count)
                CollectProbeLeaves(children.Item(i), leaves)
            Next
            Return
        End If
1649: Dim m(15) As Double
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
1660: stepName = "free motion " & name
1661: Dim child As Object = occurrence.SubOccurrences.Item(index)
1662: Dim original(15) As Double
        child.GetMatrix(original)
1664: Dim misses As New List(Of String)()
1665: Dim found As New List(Of String)()
        For k As Integer = 0 To 5
1667: Dim axisName As String = "XYZ".Substring(k Mod 3, 1)
1668: Dim free As Boolean = If(k < 3, trans, rot).Contains(axisName)
1669: Dim kept As Boolean = False
            For Each sign As Double In New Double() {1, -1}
1671: Dim target As Double() = CType(original.Clone(), Double())
1672: If k < 3 Then
                    target(12 + k) += sign * 0.003
                Else
                    ' world turn about axis k-3: each column (local axis image) is rotated
1676: Dim a As Double = sign * 10 * Math.PI / 180, c As Double = Math.Cos(a), s As Double = Math.Sin(a)
1677: Dim i1 As Integer = (k - 3 + 1) Mod 3, i2 As Integer = (k - 3 + 2) Mod 3
                    For col As Integer = 0 To 2
1679: Dim u As Double = original(col * 4 + i1), v As Double = original(col * 4 + i2)
                        target(col * 4 + i1) = c * u - s * v
                        target(col * 4 + i2) = s * u + c * v
                    Next
                End If
                child.PutMatrix(target, True)
1685: Dim now(15) As Double
                occurrence.SubOccurrences.Item(index).GetMatrix(now)
1687: Dim same As Boolean = True
                For i As Integer = 0 To 15
1689: If Math.Abs(now(i) - target(i)) * If(i >= 12, 1000, 1) > 0.0001 Then same = False
                Next
1691: If same Then kept = True
                occurrence.SubOccurrences.Item(index).PutMatrix(original, True)
            Next
            found.Add(If(k < 3, "move ", "turn ") & axisName & If(kept, " free", " locked"))
1695: If kept <> free AndAlso (free OrElse Not flexible) Then misses.Add(name & ": " & If(k < 3, "move along ", "turn about ") & axisName & " should be " & If(free, "free", "locked") & " but is " & If(kept, "free", "locked"))
        Next
1697: Dim back(15) As Double
        occurrence.SubOccurrences.Item(index).GetMatrix(back)
        For i As Integer = 0 To 15
1700: If Math.Abs(back(i) - original(i)) * If(i >= 12, 1000, 1) > 0.0001 Then
                misses.Add(name & ": did not return to its saved pose after the free-motion check")
                Exit For
            End If
        Next
        LogMessage(currentRecipe & " " & name & ": " & String.Join(", ", found.ToArray()))
1706: If misses.Count > 0 Then Throw Mismatch(String.Join("; ", misses.ToArray()))
    End Sub
    ' Distinct top-level occurrences (part or subassembly name and placement): Occurrences lists pattern copies once or
    ' twice (measured), so a pattern design checks this count instead of Occurrences.Count.
    Private Sub CheckDistinctOccurrences(ByVal doc As Object, ByVal expected As Integer)
1711: Dim seen As New HashSet(Of String)()
        For i As Integer = 1 To CInt(doc.Occurrences.Count)
1713: Dim o As Object = doc.Occurrences.Item(i)
1714: Dim m(15) As Double
            o.GetMatrix(m)
1716: Dim key As String = System.Text.RegularExpressions.Regex.Replace(CStr(o.Name), ":\d+\z", "")
            For Each v As Double In m
                key &= ";" & Math.Round(v, 4).ToString("0.0000", System.Globalization.CultureInfo.InvariantCulture)
            Next
            seen.Add(key)
        Next
1722: If seen.Count <> expected Then Throw Mismatch("assembly has " & CStr(seen.Count) & " distinct occurrences, expected " & CStr(expected))
    End Sub
    Private Sub CollectLeaves(ByVal occurrence As Object, ByVal leaves As List(Of Double()), ByVal seen As HashSet(Of String))
1725: Dim children As Object = Nothing
        Try
            children = occurrence.SubOccurrences
        Catch
        End Try
1730: If children IsNot Nothing AndAlso CInt(children.Count) > 0 Then
            For i As Integer = 1 To CInt(children.Count)
                CollectLeaves(children.Item(i), leaves, seen)
            Next
            Return
        End If
1736: Dim m(15) As Double
        occurrence.GetMatrix(m)
        ' world point = R * local + t; m holds the columns of R (images of the local X, Y, Z axes), then t in metres
1739: Dim leaf As Double() = {m(12) * 1000, m(13) * 1000, m(14) * 1000, m(0), m(4), m(8), m(1), m(5), m(9), m(2), m(6), m(10)}
1740: Dim key As String = ""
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
1753: If seen.Add(key) Then leaves.Add(leaf)
    End Sub
    ' Every leaf part's placement in the top assembly against the answer key: per expected leaf t(3), R(9) row-major and
    ' two flags (check t, check R). Leaves are matched as a set (Solid Edge does not keep the recipe's names).
    Private Sub CheckPlacements(ByVal doc As Object, ByVal expected As Array)
1758: stepName = "placements"
1759: Dim leaves As New List(Of Double())()
1760: Dim seen As New HashSet(Of String)()
        For i As Integer = 1 To CInt(doc.Occurrences.Count)
            CollectLeaves(doc.Occurrences.Item(i), leaves, seen)
        Next
1764: Dim count As Integer = expected.Length \ 14
1765: Dim used(leaves.Count - 1) As Boolean
1766: Dim misses As New List(Of String)()
        ' Leaves with a scored rotation are matched first, so a leaf whose rotation is not scored (a ring or pin at the same
        ' place) cannot take the occurrence another leaf needs.
1769: Dim order As New List(Of Integer)()
        For pass As Integer = 0 To 1
            For e As Integer = 0 To count - 1
1772: If (CDbl(expected.GetValue(e * 14 + 13)) <> 0) = (pass = 0) Then order.Add(e)
            Next
        Next
        For Each e As Integer In order
1776: Dim checkT As Boolean = CDbl(expected.GetValue(e * 14 + 12)) <> 0, checkR As Boolean = CDbl(expected.GetValue(e * 14 + 13)) <> 0
1777: Dim hit As Integer = -1
            For l As Integer = 0 To leaves.Count - 1
1779: If used(l) Then Continue For
1780: Dim ok As Boolean = True
                For j As Integer = 0 To 11
1782: If (j < 3 AndAlso checkT AndAlso Math.Abs(leaves(l)(j) - CDbl(expected.GetValue(e * 14 + j))) > 0.01) OrElse (j >= 3 AndAlso checkR AndAlso Math.Abs(leaves(l)(j) - CDbl(expected.GetValue(e * 14 + j))) > 0.00001) Then ok = False
                Next
1784: If ok Then
                    hit = l
                    Exit For
                End If
            Next
1789: If hit < 0 Then
                misses.Add("no part placed at t=(" & CStr(expected.GetValue(e * 14)) & ", " & CStr(expected.GetValue(e * 14 + 1)) & ", " & CStr(expected.GetValue(e * 14 + 2)) & ")" & If(checkR, " with the expected rotation", ""))
            Else
                used(hit) = True
            End If
        Next
1795: Dim text As New List(Of String)()
        For Each leaf As Double() In leaves
1797: Dim parts As New List(Of String)()
            For Each v As Double In leaf
                parts.Add(Math.Round(v, 4).ToString(System.Globalization.CultureInfo.InvariantCulture))
            Next
            text.Add("[" & String.Join(",", parts.ToArray()) & "]")
        Next
        LogMessage(currentRecipe & " placements: " & String.Join(" ", text.ToArray()))
1804: If leaves.Count <> count Then misses.Add(CStr(leaves.Count) & " part placements, expected " & CStr(count))
1805: If misses.Count > 0 Then Throw Mismatch(String.Join("; ", misses.ToArray()))
    End Sub
    Private Sub SuppressOccurrence(ByVal occurrence As Object, ByVal suppress As Boolean)
1808: Dim variable As Object=If(CBool(occurrence.HasSuppressionVariable()),occurrence.GetSuppressionVariable(),occurrence.AddSuppressionVariable())
        variable.Suppress=suppress
1810: If CBool(variable.Suppress)<>suppress Then Throw New Exception("Occurrence suppression did not persist")
    End Sub
    Private Sub AssemblyState(ByVal doc As Object, ByVal occurrences As Array, ByVal name As String, ByVal active As String, ByVal modelState As Boolean)
1813: BlankProperties(doc)
        doc.Save()
1815: If modelState Then
            stepName="CreateFamilyFile"
            doc.CreateFamilyFile("master",name,False)
1818: Dim members As Object=doc.AssemblyFamilyMembers
            stepName="Family.ActivateMember/second"
            members.ActivateMember(name)
            For Each occurrence As Object In occurrences
                stepName="Family.ExcludeObject"
                members.Item(name).ExcludeObject(occurrence)
            Next
            stepName="Family.ActivateMember/final"
            members.ActivateMember(active)
1827: If CStr(members.ActiveMember)<>active Then Throw New Exception("Assembly member activation did not persist")
        Else
            ' Measured on Solid Edge 2026 (z87, 2026-11-23): Configurations.Apply changes the occurrences' display state only when Solid Edge
            ' has a visible window. Hidden (Application.Visible = False) every occurrence stays Visible = True after Apply, so the view
            ' representation cannot be applied and read back; the recipe is then reported as not scripted, never as built.
1832: If Not CBool(doc.Application.Visible) Then
1833: Dim hidden As New Exception("View representations need a visible Solid Edge window: with Application.Visible = False, Configurations.Apply leaves every occurrence Visible = True (measured on Solid Edge 2026), so the hidden view cannot be applied and read back. Start Solid Edge visibly to build this recipe")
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
1849: If CBool(occurrence.Visible)<>(active="Default") Then Throw New Exception("View representation visibility did not persist")
            Next
        End If
    End Sub

    Private Function MultiFlange(ByVal doc As Object, ByVal model As Object, ByVal payload As String, ByVal thickness As Double, ByVal radius As Double, ByVal neutral As Double) As Object
1855: Dim serializer As New JavaScriptSerializer(),settings As Object=serializer.DeserializeObject(payload)
1856: Dim originalLow(2),originalHigh(2) As Double:model.Body.GetExactRange(originalLow,originalHigh)
1857: If settings.ContainsKey("bend_radius") Then radius=CDbl(settings("bend_radius"))/1000
        For Each selector As Object In settings("edges")
            stepName="multi-edge MultiEdgeFlanges.Add"
1860: Dim geometry As Object=selector("edge"),point As Object=geometry("through")
1861: Dim edge As Object=EdgeAt(model,CDbl(point(0))/1000,CDbl(point(1))/1000,CDbl(point(2))/1000,"XYZ".IndexOf(CStr(geometry("dir"))))
1862: Dim before As Double=BodyVolume(doc),m As Object=System.Reflection.Missing.Value
1863: Dim feature As Object=InvokeMultiEdgeFlange(model.MultiEdgeFlanges,New Object(){1,New Object(){edge},If(CStr(settings("direction"))="+Z",2,1),CDbl(settings("height"))/1000,m,m,ApiConstant("FeaturePropertyConstants","igOutsideDimension"),m,m,m,m,m,m,m,m,CDbl(settings("angle"))*Math.PI/180,134,m,m,m,m,m,m,m,m,m})
            CheckFeature(doc,feature,before,"add","multi flange edge",False)
1865: Dim grownLow(2),grownHigh(2) As Double:model.Body.GetExactRange(grownLow,grownHigh)
1866: Dim z1 As Double=grownLow(2),z2 As Double=grownHigh(2)
1867: If CStr(settings("direction"))="+Z" AndAlso (z2<=originalHigh(2)+0.0000001 OrElse z1<originalLow(2)-0.0000001) Then Throw New Exception("Multi-edge flange direction differs from +Z")
1868: Dim relief As String=If(settings.ContainsKey("bend_relief"),CStr(settings("bend_relief")),"default")
1869: Dim width As Double=-1
1870: If settings.ContainsKey("bend_relief_width") AndAlso Not TypeOf settings("bend_relief_width") Is String Then width=CDbl(settings("bend_relief_width"))/1000
1871: If relief<>"default" OrElse width>=0 Then FlangeRelief(feature,relief,width,-1)
        Next
        stepName="CloseCorners.Add/base thickness edge"
1874: Dim input As Object=EdgeAt(model,originalHigh(0)-radius-thickness,originalHigh(1)-radius-thickness,(originalLow(2)+originalHigh(2))/2,2)
1875: Dim treatment As Integer
        Select Case CStr(settings("corner_relief"))
        Case "round":treatment=5
        Case "square":treatment=8
        Case "tear":treatment=4
        Case Else:Throw New Exception("Unknown corner relief shape")
        End Select
1882: Dim size As Double=CDbl(settings("corner_relief_size"))/1000,gap As Double=CDbl(settings("corner_gap"))/1000
1883: Dim previous As Double=BodyVolume(doc)
1884: Dim corner As Object=ApiType("CloseCorners").GetMethod("Add").Invoke(model.CloseCorners,New Object(){input,1,treatment,size,gap,0.5,0.0,size,Math.PI/4})
1885: If CInt(corner.Status)<>ApiConstant("FeatureStatusConstants","igFeatureOK") Then Throw New Exception("Corner relief Status=" & corner.Status)
        CheckFeature(doc,corner,previous,"change","corner relief",False)
1887: If CInt(corner.TreatmentType)<>treatment OrElse Math.Abs(CDbl(corner.CornerGap)-gap)>0.000000001 Then Throw New Exception("Corner relief type/gap differs from recipe")
1888: If treatment=5 AndAlso Math.Abs(CDbl(corner.TreatmentDiameter)-size)>0.000000001 Then Throw New Exception("Corner relief diameter differs from recipe")
1889: If treatment=8 AndAlso Math.Abs(CDbl(corner.SquareSize)-size)>0.000000001 Then Throw New Exception("Square corner relief size differs from recipe")
1890: Return corner
    End Function

    Private Function MakeHem(ByVal doc As Object, ByVal model As Object, ByVal kind As String, ByVal direction As String, ByVal gap As Double, ByVal length As Double, ByVal thickness As Double, ByVal neutral As Double) As Object
        stepName="Hems.Add"
1895: Dim low(2),high(2) As Double:model.Body.GetExactRange(low,high)
1896: Dim y As Double=If(direction="-Y",high(1)-thickness,high(1))
1897: Dim edge As Object=EdgeAt(model,(low(0)+high(0))/2,y,high(2),0)
1898: Dim radius As Double,straight As Double,hemType As Integer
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
1910: Throw New Exception("Unknown hem type " & kind)
        End Select
1912: If radius<=0 OrElse straight<=0 Then Throw New Exception("Invalid hem radius or straight length")
1913: Dim method As System.Reflection.MethodInfo=ApiType("Hems").GetMethod("Add")
1914: Dim args As Object()={edge,hemType,radius,straight,9,11,14,thickness/2,4*thickness,1.5*Math.PI,0.0,thickness,thickness,neutral}
1915: Dim feature As Object=method.Invoke(model.Hems,BindFlangeArguments(method,args))
1916: If CInt(feature.Status)<>ApiConstant("FeatureStatusConstants","igFeatureOK") Then Throw New Exception("Hem feature Status=" & feature.Status & "; type=" & hemType & ", radius=" & radius & ", straight=" & straight)
1917: Dim afterLow(2),afterHigh(2) As Double:model.Body.GetExactRange(afterLow,afterHigh)
1918: If direction="-Y" AndAlso afterHigh(1)>high(1)+0.0000001 Then Throw New Exception("Hem grew in +Y; expected -Y")
1919: If direction="+Y" AndAlso afterHigh(1)<=high(1)+0.0000001 Then Throw New Exception("Hem did not grow in +Y")
1920: Return feature
    End Function

    Private Function UpperFlangeBounds(ByVal model As Object) As Double()
1924: Dim bodyLow(2),bodyHigh(2) As Double
        model.Body.GetExactRange(bodyLow,bodyHigh)
1926: Dim matches As New List(Of Double())(),faces As Object=model.Body.Faces(ApiConstant("FeatureTopologyQueryTypeConstants","igQueryAll"))
        For i As Integer=1 To CInt(faces.Count)
1928: Dim low(2),high(2) As Double
            faces.Item(i).GetRange(low,high)
1930: If Math.Abs(low(1)-bodyHigh(1))<0.0000001 AndAlso Math.Abs(high(1)-bodyHigh(1))<0.0000001 AndAlso high(2)>0.01 AndAlso high(0)-low(0)>0.0000001 Then matches.Add(New Double(){low(0),high(0)})
        Next
1932: If matches.Count<>1 Then Throw New Exception("Partial flange outer face expected one match; measured " & matches.Count)
1933: Return matches(0)
    End Function
    Private Sub PartialFlange(ByVal doc As Object, ByVal model As Object, ByVal firstOffset As Double, ByVal width As Double, ByVal secondOffset As Double)
        stepName="partial flange extent"
        ' The extent was set in the MultiEdgeFlanges.Add call (this edge type has no editable width variables); read it
        ' back from the faces of the body: the flange's outer face must span the requested x range.
1939: Dim low(2),high(2) As Double:model.Body.GetExactRange(low,high)
1940: Dim span As Double=high(0)-low(0)
1941: Dim wantedHigh As Double=If(width>=0,firstOffset+width,span-secondOffset)
1942: Dim actual() As Double=UpperFlangeBounds(model)
1943: If Math.Abs(actual(0)-(low(0)+firstOffset))>0.0000001 OrElse Math.Abs(actual(1)-(low(0)+wantedHigh))>0.0000001 Then Throw New Exception("Partial flange X bounds: measured " & actual(0)*1000 & "," & actual(1)*1000 & "; expected " & (low(0)+firstOffset)*1000 & "," & (low(0)+wantedHigh)*1000 & " mm")
        ' CheckFeature already gated the Status and the volume. Installed 2026 CE sometimes raises E_FAIL when a feature's
        ' Status is read right after the add, so this second read is best effort: the face bounds above are the gate.
1946: Dim healthy As Integer = -1
        For attempt As Integer = 1 To 3
            Try
                healthy = CInt(model.MultiEdgeFlanges.Item(model.MultiEdgeFlanges.Count).Status)
                Exit For
            Catch ex As Exception
                LogMessage("Partial flange Status unreadable (attempt " & CStr(attempt) & "): " & SafeError(ex))
                System.Threading.Thread.Sleep(300)
            End Try
        Next
1956: If healthy <> -1 AndAlso healthy <> CInt(ApiConstant("FeatureStatusConstants","igFeatureOK")) Then Throw New Exception("Partial flange edit left an unhealthy feature")
    End Sub
    Private Sub MakeFlatPattern(ByVal doc As Object, ByVal model As Object)
        stepName="FlatPatternModels.Add"
1960: Dim flat As Object=doc.FlatPatternModels.Add(model)
1961: Dim edge As Object=EdgeAt(model,0.05,0,0,0)
1962: Dim face As Object=FaceAt(model,0.05,0.03,0.002,0,0,1)
1963: Dim method As System.Reflection.MethodInfo=ApiType("FlatPatterns").GetMethod("Add")
        stepName="FlatPatterns.Add"
1965: Dim feature As Object=method.Invoke(flat.FlatPatterns,New Object(){edge,face,edge.StartVertex,0})
1966: If CInt(feature.Status)<>ApiConstant("FeatureStatusConstants","igFeatureOK") Then Throw New Exception("Flat pattern feature Status=" & feature.Status)
1967: Dim low(2),high(2) As Double
        flat.Body.GetExactRange(low,high)
1969: If (high(0)-low(0))*(high(1)-low(1))*(high(2)-low(2))<=0 Then Throw New Exception("Flat pattern has no solid bounds")
        model.MakeActive()
1971: If Not CBool(model.IsModelActive) Then Throw New Exception("Folded model did not reactivate")
    End Sub

    Private contourNote As String = ""
    Private Function InvokeTyped(ByVal owner As Object, ByVal typeName As String, ByVal member As String, ByVal values As Object()) As Object
1976: Dim method As System.Reflection.MethodInfo = ApiType(typeName).GetMethod(member)
1977: If method Is Nothing Then Throw New Exception("Installed " & typeName & "." & member & " signature missing")
1978: If method.GetParameters().Length <> values.Length Then Throw New Exception(typeName & "." & member & " has " & CStr(method.GetParameters().Length) & " parameters; expected " & CStr(values.Length))
1979: Return method.Invoke(owner, BindFlangeArguments(method, values))
    End Function
    ' Contour flange as the first feature. The L profile is the outer face when the thickness goes to the inside of the
    ' corner and the inner face when it goes to the outside; both cross sections are computed here from the legs, the
    ' bend radius and the thickness, and the measured volume and bounds must equal one of them. Real z87 run
    ' (2026-11-22): thickness inside gave 6171.327 mm3 and bounds x 0..50, z 0..30; outside 6491.327 and z -2..30, x to 52.
    Private Sub CheckContourBase(ByVal doc As Object, ByVal model As Object, ByVal legA As Double, ByVal legB As Double, ByVal width As Double, ByVal thickness As Double, ByVal radius As Double)
        stepName="contour flange geometry"
1987: Dim measured As Double=ExactVolume(model.Body)
1988: Dim bend As Double=(Math.PI/2)*(radius+thickness/2)
1989: Dim inside As Double=width*thickness*((legA-radius-thickness)+(legB-radius-thickness)+bend)
1990: Dim outside As Double=width*thickness*((legA-radius)+(legB-radius)+bend)
1991: Dim low(2),high(2) As Double:model.Body.GetExactRange(low,high)
1992: Dim insideBox As Boolean=Math.Abs(low(2))<0.0000001 AndAlso Math.Abs(high(0)-legA)<0.0000001
1993: Dim outsideBox As Boolean=Math.Abs(low(2)+thickness)<0.0000001 AndAlso Math.Abs(high(0)-legA-thickness)<0.0000001
1994: If insideBox AndAlso Math.Abs(measured-inside)<=inside*0.0001 Then
            contourNote="thickness inside the corner"
        ElseIf outsideBox AndAlso Math.Abs(measured-outside)<=outside*0.0001 Then
            contourNote="thickness outside the corner"
        Else
1999: Throw New Exception("Contour flange volume " & CStr(measured*1000000000.0) & " mm3 matches neither side of the L: inside " & CStr(inside*1000000000.0) & ", outside " & CStr(outside*1000000000.0))
        End If
2001: If Math.Abs(high(1)-low(1)-width)>0.0000001 Then Throw New Exception("Contour flange width " & CStr((high(1)-low(1))*1000) & " mm; expected " & CStr(width*1000))
        LogMessage("Contour flange: " & contourNote)
    End Sub
    ' The flange's bend: the first of its two cylindrical faces (inner and outer). Unbends.Add takes one bend face and
    ' unfolds the whole bend (real run: S11a volume 15390.619, flat y to 76.953).
    Private Function BendFace(ByVal model As Object) As Object
        stepName="bend face lookup"
2008: Dim found As New List(Of Object)()
2009: Dim faces As Object=model.Body.Faces(ApiConstant("FeatureTopologyQueryTypeConstants","igQueryAll"))
        For i As Integer=1 To CInt(faces.Count)
2011: Dim face As Object=faces.Item(i)
2012: If IsBendFace(face) Then found.Add(face)
        Next
2014: If found.Count<>2 Then Throw New Exception("Expected the inner and outer bend face of one bend; found " & CStr(found.Count))
2015: Return found(0)
    End Function
    ' The flat face of an unfolded bend zone: a planar face on the top plane (z = thickness) that is narrower than 10 mm along y.
    ' Rebends.Add takes this one face and folds the whole bend back (real run on Solid Edge 2026).
    Private Function FlatBendFace(ByVal model As Object, ByVal thickness As Double) As Object
        stepName="flat bend face lookup"
2021: Dim found As New List(Of Object)()
2022: Dim faces As Object=model.Body.Faces(ApiConstant("FeatureTopologyQueryTypeConstants","igQueryAll"))
        For i As Integer=1 To CInt(faces.Count)
2024: Dim face As Object=faces.Item(i)
2025: Dim low(2),high(2) As Double
2026: face.GetRange(low,high)
2027: If high(2)-low(2)<0.0000001 AndAlso Math.Abs(low(2)-thickness)<0.0000001 AndAlso high(1)-low(1)>0.0001 AndAlso high(1)-low(1)<0.01 Then found.Add(face)
        Next
2029: If found.Count=0 Then Throw New Exception("No flat bend face on the unfolded sheet")
2030: Return found(0)
    End Function
    Private Function IsBendFace(ByVal face As Object) As Boolean
2033: Dim low(2),high(2) As Double
2034: face.GetRange(low,high)
2035: Dim spans As Integer=0
        For k As Integer=0 To 2
2037: If high(k)-low(k)>0.0000001 Then spans+=1
        Next
        ' a planar face of this part is flat in one axis; a bend face is curved in two
2040: Dim a1 As Double=high(1)-low(1),a2 As Double=high(2)-low(2),a0 As Double=high(0)-low(0)
2041: Return spans=3 OrElse (spans=2 AndAlso a0>0.0000001 AndAlso a1>0.0000001 AndAlso a2>0.0000001)
    End Function

    Private Function ParametricPlate(ByVal doc As Object, ByVal name As String, ByVal width As Double, ByVal height As Double, ByVal distance As Double, ByVal expression As String) As Object
        stepName="Variables.Add/plate_w"
2046: Dim variable As Object=doc.Variables.Add(name,width.ToString("R",Globalization.CultureInfo.InvariantCulture) & " mm",1)
2047: Dim profile As Object=doc.ProfileSets.Add().Profiles.Add(BasePlane(doc,"XY"))
2048: Dim points As Double(,)={{-width/2000,-height/2000},{width/2000,-height/2000},{width/2000,height/2000},{-width/2000,height/2000}}
2049: Dim lines(3) As Object
        For i As Integer=0 To 3
2051: Dim j As Integer=(i+1) Mod 4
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
2063: Dim dimension As Object=profile.Dimensions.AddLength(lines(0))
        dimension.Value=width/1000
        dimension.Formula=name
2066: If CInt(profile.End(1))<>0 Then Throw New Exception("Parametric rectangle invalid")
2067: Dim profiles As Array=TypedArray("Profile",New Object(){profile})
2068: Dim model As Object=doc.Models.AddFiniteExtrudedProtrusion(1,profiles,PlaneSide(profile.Plane,2,2),distance/1000)
        stepName="depth variable query"
2070: Dim variables As Object=doc.Variables.Query("*")
2071: Dim bound As Integer=0
        For i As Integer=1 To CInt(variables.Count)
2073: Dim candidate As Object=variables.Item(i)
            Try
2075: Dim variableName As String=CStr(doc.Variables.GetName(candidate))
2076: If variableName<>name AndAlso Math.Abs(CDbl(candidate.Value)-distance/1000)<0.000000001 Then
2077: candidate.Formula=expression
2078: If CStr(candidate.Formula).Replace(" ","").ToLowerInvariant()<>expression.Replace(" ","").ToLowerInvariant() Then Throw New Exception("Depth formula did not persist")
                    bound+=1
                End If
            Catch ex As System.MissingMemberException
                ' Query can include non-numeric table rows; those cannot be depth dimensions.
            End Try
        Next
2085: If bound<>1 Then Throw New Exception("Depth expression expected one dimension; bound " & bound)
2086: If Math.Abs(CDbl(variable.Value)-width/1000)>0.000000001 OrElse CStr(dimension.Formula).ToLowerInvariant()<>name.ToLowerInvariant() Then Throw New Exception("Native width parameter binding differs from recipe")
2087: Return model
    End Function

    Private Sub FlangeRelief(ByVal feature As Object, ByVal relief As String, ByVal width As Double, ByVal depth As Double)
2091: If relief<>"default" Then
2092: Dim value As Integer=ApiConstant("FlangeFeatureConstants",If(relief="round","seFlangeBendReliefRound","seFlangeBendReliefSquare"))
            stepName="FlangeRelief/Type"
            feature.BendReliefType=value
2095: If CInt(feature.BendReliefType)<>value Then Throw New Exception("Flange relief type did not persist")
        End If
2097: If width>=0 Then
            stepName="FlangeRelief/UseGlobalWidth"
            feature.UseGlobalBendReliefWidth=False
            stepName="FlangeRelief/Width"
            feature.BendReliefWidth=width
2102: If Math.Abs(CDbl(feature.BendReliefWidth)-width)>0.00000001 Then Throw New Exception("Flange relief width did not persist")
        End If
2104: If depth>=0 Then
            feature.UseGlobalBendReliefDepth=False
            stepName="FlangeRelief/Depth"
            feature.BendReliefDepth=depth
2108: If Math.Abs(CDbl(feature.BendReliefDepth)-depth)>0.00000001 Then Throw New Exception("Flange relief depth did not persist")
        End If
2110: If CInt(feature.Status)<>ApiConstant("FeatureStatusConstants","igFeatureOK") Then Throw New Exception("Flange relief edit left unhealthy feature Status=" & feature.Status)
    End Sub

    Private Sub ApplyAppearance(ByVal doc As Object, ByVal target As Object, ByVal color As String, ByVal kind As String)
        stepName="FaceStyles.Add"
2115: Dim parent As String = ""
2116: Dim style As Object=Nothing
        Try
            style=doc.FaceStyles.Item("FixtureBuilderSE_" & color)
        Catch ex As Exception
            style=doc.FaceStyles.Add("FixtureBuilderSE_" & color,parent)
        End Try
2122: Dim red As Single = If(color = "red", CSng(1), CSng(0)), blue As Single = If(color = "blue", CSng(1), CSng(0))
2123: Dim green As Single = If(color = "green", CSng(1), CSng(0))
        stepName="FaceStyle.SetDiffuse"
        style.SetDiffuse(red, green, blue)
        stepName="ApplyAppearance/" & kind
2127: If kind = "model" Then
            ApiType("Body").GetProperty("Style").SetValue(target.Body, style, Nothing)
        ElseIf kind = "occurrence" Then
            ApiType("Occurrence").GetProperty("FaceStyle").SetValue(target, style, Nothing)
        Else
            ApiType("Face").GetProperty("Style").SetValue(target, style, Nothing)
        End If
2134: Dim assigned As Object
2135: If kind="model" Then
            assigned=ApiType("Body").GetProperty("Style").GetValue(target.Body,Nothing)
        ElseIf kind="occurrence" Then
            assigned=ApiType("Occurrence").GetProperty("FaceStyle").GetValue(target,Nothing)
        Else
            assigned=ApiType("Face").GetProperty("Style").GetValue(target,Nothing)
        End If
2142: Dim r, g, b As Single
        assigned.GetDiffuse(r,g,b)
2144: If Math.Abs(r-red) > 0.00001 OrElse Math.Abs(g-green) > 0.00001 OrElse Math.Abs(b-blue) > 0.00001 Then Throw New Exception("Appearance did not retain requested RGB")
    End Sub

    Private Function Dependency(ByVal id As String) As String
        Try
2149: Dim filename As String = Path.Combine(RunFolder, id & ".par")
2150: If Not File.Exists(filename) Then Throw New Exception("Missing successful native dependency " & id)
2151: Return filename
        Catch ex As Exception
2153: If Not ex.Data.Contains("FixtureLine") Then ex.Data("FixtureLine") = Erl()
            Throw
        End Try
    End Function
    Private Sub ClearInitialRelations(ByVal occurrence As Object)
        Try
        ' Newly inserted occurrence has no user relations; remove automatic ground.
        For i As Integer = occurrence.Relations3d.Count To 1 Step -1
2161: occurrence.Relations3d.Item(i).Delete()
        Next
        Catch ex As Exception
2164: If Not ex.Data.Contains("FixtureLine") Then ex.Data("FixtureLine") = Erl()
            Throw
        End Try
    End Sub
    ' The user's profile folder (C:\Users\<name>) or a \Users\<name>\ fragment, in the file's bytes as ANSI or UTF-16 text.
    ' Returns which form was found ("" when none), never the name itself.
    Public Function UserPathIn(ByVal file As String) As String
2171: If Not System.IO.File.Exists(file) Then Return ""
2172: Dim tokens As New List(Of String)()
2173: Dim profile As String = Environment.GetFolderPath(Environment.SpecialFolder.UserProfile).TrimEnd("\"c)
2174: If profile.Length > 3 Then tokens.Add(profile)
2175: If Environment.UserName.Length > 0 Then tokens.Add("\Users\" & Environment.UserName & "\")
2176: If tokens.Count = 0 Then Return ""
2177: Dim bytes As Byte() = System.IO.File.ReadAllBytes(file)
2178: Dim texts As New List(Of KeyValuePair(Of String, String))()
        texts.Add(New KeyValuePair(Of String, String)("text", System.Text.Encoding.GetEncoding(28591).GetString(bytes)))
        texts.Add(New KeyValuePair(Of String, String)("UTF-16 text", System.Text.Encoding.Unicode.GetString(bytes)))
2181: If bytes.Length > 1 Then texts.Add(New KeyValuePair(Of String, String)("UTF-16 text", System.Text.Encoding.Unicode.GetString(bytes, 1, bytes.Length - 1)))
        For Each t As KeyValuePair(Of String, String) In texts
            For Each token As String In tokens
2184: If t.Value.IndexOf(token, StringComparison.OrdinalIgnoreCase) >= 0 Then Return "as " & t.Key
            Next
        Next
2187: Return ""
    End Function
    Private Function SafeError(ByVal ex As Exception) As String
        While ex.InnerException IsNot Nothing
            ex = ex.InnerException
        End While
2193: Dim message As String = ex.Message
        message = System.Text.RegularExpressions.Regex.Replace(message, "(?i)[A-Z]:\\[^\r\n""<>|]*|\\\\[^\r\n""<>|]+", "<path>")
        message = System.Text.RegularExpressions.Regex.Replace(message, "/(?:[^\s/]+/)+[^\s]*", "<path>")
        For Each value As String In New String() {Environment.UserName, Environment.MachineName}
2197: If value.Length > 0 Then message = System.Text.RegularExpressions.Regex.Replace(message, "(?i)\b" & System.Text.RegularExpressions.Regex.Escape(value) & "\b", "<private>")
        Next
2199: Return message
    End Function

    Private Sub BlankProperties(ByVal doc As Object)
2203: Dim sets As Object = doc.Properties
2204: Dim summary As Object = doc.SummaryInfo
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
2219: If prop Is Nothing Then Continue For
                Try
2221: Dim key As String = CStr(prop.Name).Replace(" ", "").Replace("-", "").ToLowerInvariant()
2222: If New List(Of String)(New String() {"author", "company", "lastauthor", "lastsavedby", "manager", "username", "hardware"}).Contains(key) Then prop.Value = ""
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
2234: Dim low() As Double = {Double.PositiveInfinity, Double.PositiveInfinity, Double.PositiveInfinity}
2235: Dim high() As Double = {Double.NegativeInfinity, Double.NegativeInfinity, Double.NegativeInfinity}
2236: Dim volume As Double = 0, bodies As Integer = 0, faces As Integer = 0, edges As Integer = 0
2237: Dim vertices As New SortedSet(Of String)()
2238: Dim readable As New List(Of Object)()
        For i As Integer = 1 To CInt(doc.Models.Count)
            Try
2241: Dim candidate As Object = doc.Models.Item(i).Body
2242: Dim probe(2), probe2(2) As Double
2243: candidate.GetExactRange(probe, probe2)
                readable.Add(candidate)
            Catch readFailure As System.Runtime.InteropServices.COMException
                LogMessage("model " & CStr(i) & " has no readable body; skipped in the measurement")
            End Try
        Next
        For Each body As Object In readable
2250: Dim a(2), b(2) As Double
            body.GetExactRange(a, b)
            ' Measured on z87: with several bodies the exact physical-properties call reports the whole part for each body,
            ' so each body is read with its own Body.Volume (exact for planar and cylindrical solids) instead.
            volume += If(readable.Count > 1, CDbl(body.Volume), ExactVolume(body)) * 1000000000.0
            bodies += 1
            faces += CInt(body.Faces(ApiConstant("FeatureTopologyQueryTypeConstants", "igQueryAll")).Count)
            edges += CInt(body.Edges(ApiConstant("FeatureTopologyQueryTypeConstants", "igQueryAll")).Count)
            For j As Integer=1 To CInt(body.Vertices.Count)
2259: Dim point(2) As Double
                body.Vertices.Item(j).GetPointData(point)
                vertices.Add(String.Join(",",Array.ConvertAll(point,Function(v) Math.Round(v*1000,6).ToString("F6",Globalization.CultureInfo.InvariantCulture))))
            Next
            For k As Integer = 0 To 2
                low(k) = Math.Min(low(k), a(k) * 1000.0)
                high(k) = Math.Max(high(k), b(k) * 1000.0)
            Next
        Next
2268: If bodies = 0 OrElse Double.IsNaN(volume) OrElse Double.IsInfinity(volume) OrElse volume <= 0 Then Throw New Exception("Invalid measured solid volume")
        For k As Integer = 0 To 2
2270: If Double.IsNaN(low(k)) OrElse Double.IsInfinity(low(k)) OrElse Double.IsNaN(high(k)) OrElse Double.IsInfinity(high(k)) OrElse low(k) > high(k) Then Throw New Exception("Invalid measured bounds")
        Next
2272: Dim fingerprint As String
        Using hash As System.Security.Cryptography.SHA256=System.Security.Cryptography.SHA256.Create()
            fingerprint=Convert.ToBase64String(hash.ComputeHash(System.Text.Encoding.UTF8.GetBytes(String.Join(";",vertices))))
        End Using
2276: Return New Dictionary(Of String, Object) From {{"vertex_fingerprint",fingerprint},{"volume", volume}, {"bbox", New Object() {low, high}}, {"size", New Double() {high(0)-low(0), high(1)-low(1), high(2)-low(2)}}, {"bodies", bodies}, {"faces", faces}, {"edges", edges}}
    End Function
    Private acceptedMeasurements As New Dictionary(Of String,Dictionary(Of String,Object))()
    Private Sub MeasureSheet(ByVal doc As Object, ByVal measured As Dictionary(Of String,Object))
2280: Dim settings As New Dictionary(Of String,Object)()
        For Each entry As String() In New String()(){New String(){"thickness","seSheetMetalGlobalMaterialThickness"},New String(){"bend_radius","seSheetMetalGlobalBendRadius"},New String(){"k_factor","seSheetMetalGlobalNeutralFactor"}}
2282: Dim value As Object=Nothing
            doc.GetGlobalParameter(ApiConstant("SheetMetalGlobalConstants",entry(1)),value)
            settings(entry(0))=CDbl(value)*If(entry(0)="k_factor",1,1000)
        Next
        measured("solidworks_sheet")=settings
2287: If CInt(doc.FlatPatternModels.Count)>0 Then
2288: Dim low(2),high(2) As Double
            doc.FlatPatternModels.Item(1).Body.GetExactRange(low,high)
2290: Dim sizes() As Double={(high(0)-low(0))*1000,(high(1)-low(1))*1000,(high(2)-low(2))*1000}
            Array.Sort(sizes)
            measured("flat")=New Double(){sizes(2),sizes(1)}
        End If
    End Sub
    Private Sub CompareTwin(ByVal id As String, ByVal measured As Dictionary(Of String,Object), ByVal expected As Object, ByVal misses As List(Of String))
2296: Dim baseId As String=Nothing
2297: If expected.ContainsKey("differs_from") Then baseId=id.Substring(0,id.Length-1) & CStr(expected("differs_from"))
2298: If expected.ContainsKey("manual") AndAlso (id="P05d" OrElse id="P05f") Then baseId=If(id="P05d","P05c","P05e")
2299: If baseId Is Nothing Then Return
2300: If Not acceptedMeasurements.ContainsKey(baseId) Then
            misses.Add("differs_from: measured missing successful " & baseId & ", expected own base measurement")
            Return
        End If
2304: Dim previous As Dictionary(Of String,Object)=acceptedMeasurements(baseId)
2305: Dim same As Boolean=CDbl(previous("faces"))=CDbl(measured("faces")) AndAlso Math.Abs(CDbl(previous("volume"))-CDbl(measured("volume")))<=Math.Abs(CDbl(previous("volume")))*VolumeTolerance
        For i As Integer=0 To 1
            For k As Integer=0 To 2
2308: If Math.Abs(CDbl(previous("bbox")(i)(k))-CDbl(measured("bbox")(i)(k)))>LengthTolerance Then same=False
            Next
        Next
2311: If CStr(previous("vertex_fingerprint"))<>CStr(measured("vertex_fingerprint")) Then same=False
2312: If same Then misses.Add("differs_from " & baseId & ": measured identical volume=" & measured("volume") & ", faces=" & measured("faces") & " and bounds/vertices; expected changed geometry")
    End Sub

    Private Sub CompareNumber(ByVal misses As List(Of String), ByVal label As String, ByVal actual As Object, ByVal expected As Object, ByVal tolerance As Double)
2316: If expected Is Nothing Then Return
2317: Dim a As Double = CDbl(actual), b As Double = CDbl(expected)
2318: If Double.IsNaN(a) OrElse Double.IsInfinity(a) OrElse Math.Abs(a-b) > tolerance Then misses.Add(label & ": measured " & a.ToString("R", Globalization.CultureInfo.InvariantCulture) & ", expected " & b.ToString("R", Globalization.CultureInfo.InvariantCulture))
    End Sub
    Private Function ImportTemplate(ByVal pattern As String) As String
        ' STEP import needs a template; any installed metric template of the right kind works, ANSI Metric preferred.
2322: Dim root As String = Path.Combine(Path.GetDirectoryName(programFolder), "Template")
2323: If Not Directory.Exists(root) Then Return Nothing
2324: Dim found As New List(Of String)(Directory.GetFiles(root, pattern, SearchOption.AllDirectories))
        found.Sort(StringComparer.OrdinalIgnoreCase)
        For Each candidate As String In found
2327: If candidate.IndexOf("ANSI Metric", StringComparison.OrdinalIgnoreCase) >= 0 Then Return candidate
        Next
2329: Return If(found.Count > 0, found(0), Nothing)
    End Function
    Private Function BytesContain(ByVal data As Byte(), ByVal needle As Byte()) As Boolean
        For i As Integer = 0 To data.Length - needle.Length
2333: If data(i) = needle(0) Then
2334: Dim j As Integer = 1
                While j < needle.Length AndAlso data(i + j) = needle(j)
                    j += 1
                End While
2338: If j = needle.Length Then Return True
            End If
        Next
2341: Return False
    End Function
    Private Function StepSolidCount(ByVal stepPath As String) As Integer
2344: Return System.Text.RegularExpressions.Regex.Matches(File.ReadAllText(stepPath), "=\s*MANIFOLD_SOLID_BREP\s*\(").Count
    End Function
    ' Measured on z87 (Solid Edge 2026): the STEP export of a part split into two bodies writes only one of them (E03a holds
    ' 42000 + 18000 mm3; its STEP held one 18000 solid; the Parasolid export holds both; hiding, activating, renaming or
    ' recomputing a body changes nothing). When the STEP holds fewer solids than the part has bodies, every body is exported
    ' on its own (Model.SaveBody to Parasolid, re-entered through the metric part template, saved as STEP by Solid Edge) and
    ' those solids are joined into one shape representation of one STEP file.
    Private Sub CompleteStepBodies(ByVal app As Object, ByVal doc As Object, ByVal id As String, ByVal row As Dictionary(Of String, Object))
        ' The bodies are the models MeasurePart counts: a model whose body has no readable range (the tool body an
        ' intersect consumed, E02d) is not a body of the part.
2354: Dim models As New List(Of Object)()
        For i As Integer = 1 To CInt(doc.Models.Count)
            Try
2357: Dim probe(2), probe2(2) As Double
                doc.Models.Item(i).Body.GetExactRange(probe, probe2)
                models.Add(doc.Models.Item(i))
            Catch unreadable As System.Runtime.InteropServices.COMException
            End Try
        Next
2363: Dim bodies As Integer = models.Count
2364: Dim stepPath As String = Path.Combine(RunFolder, id & ".step")
2365: If bodies <= 1 OrElse StepSolidCount(stepPath) >= bodies Then Return
2366: stepName = "STEP/each body"
2367: Dim written As Integer = StepSolidCount(stepPath)
2368: Dim template As String = ImportTemplate("*metric part.par")
2369: If template Is Nothing Then Throw New Exception("the STEP holds " & CStr(written) & " of " & CStr(bodies) & " bodies, and no installed metric part template can re-enter one body")
2370: Dim pieces As New List(Of String)()
2371: Dim scratch As New List(Of String)()
        Try
            For i As Integer = 1 To bodies
2374: Dim stem As String = Path.Combine(RunFolder, id & "-body" & CStr(i))
                models(i - 1).SaveBody(stem, System.Reflection.Missing.Value, System.Reflection.Missing.Value)
2376: Dim xt As String = stem & ".x_t"
2377: If Not File.Exists(xt) Then xt = stem
2378: If Not File.Exists(xt) Then Throw New Exception("Model.SaveBody wrote no Parasolid file for body " & CStr(i))
                scratch.Add(xt)
                scratch.Add(stem & ".log")
                scratch.Add(stem & ".step")
2382: Dim one As Object = app.Documents.OpenWithTemplate(xt, template, False)
                Try
2384: BlankProperties(one)
                    one.SaveAs(stem & ".step")
                Finally
                    one.Close(False, System.Reflection.Missing.Value, False)
                End Try
2389: If StepSolidCount(stem & ".step") <> 1 Then Throw New Exception("the STEP of body " & CStr(i) & " alone holds " & CStr(StepSolidCount(stem & ".step")) & " solids")
                pieces.Add(File.ReadAllText(stem & ".step"))
            Next
            File.WriteAllText(stepPath, MergeStepSolids(pieces), New System.Text.UTF8Encoding(False))
        Finally
            For Each f As String In scratch
                Try
2396: If File.Exists(f) Then File.Delete(f)
                Catch
                End Try
            Next
        End Try
2401: If StepSolidCount(stepPath) <> bodies Then Throw New Exception("the joined STEP holds " & CStr(StepSolidCount(stepPath)) & " solids, expected " & CStr(bodies))
        row("step_note") = "Solid Edge's STEP export wrote " & CStr(written) & " of the " & CStr(bodies) & " bodies; the STEP joins each body's own Solid Edge STEP"
        LogMessage(id & ": " & CStr(row("step_note")))
    End Sub
    ' Joins the solids of several STEP files written by Solid Edge into the first file: every entity reachable from each
    ' further MANIFOLD_SOLID_BREP is renumbered past the first file's numbers and appended, and the solids are added to the
    ' first file's ADVANCED_BREP_SHAPE_REPRESENTATION. Units and context are the first file's (every piece is a metric part).
    Private Function MergeStepSolids(ByVal texts As List(Of String)) As String
2409: Dim entityPattern As New System.Text.RegularExpressions.Regex("#(\d+)\s*=\s*(.*?);\s*(?=#\d+\s*=|ENDSEC\s*;)", System.Text.RegularExpressions.RegexOptions.Singleline)
2410: Dim refPattern As New System.Text.RegularExpressions.Regex("#(\d+)")
2411: Dim baseText As String = texts(0)
2412: Dim maxId As Integer = 0
        For Each m As System.Text.RegularExpressions.Match In entityPattern.Matches(baseText)
            maxId = Math.Max(maxId, CInt(m.Groups(1).Value))
        Next
2416: Dim added As New System.Text.StringBuilder()
2417: Dim newSolids As New List(Of String)()
        For t As Integer = 1 To texts.Count - 1
2419: Dim entities As New Dictionary(Of Integer, String)()
            For Each m As System.Text.RegularExpressions.Match In entityPattern.Matches(texts(t))
                entities(CInt(m.Groups(1).Value)) = m.Groups(2).Value
            Next
2423: Dim keep As New SortedSet(Of Integer)()
2424: Dim todo As New Stack(Of Integer)()
            For Each kv As KeyValuePair(Of Integer, String) In entities
2426: If System.Text.RegularExpressions.Regex.IsMatch(kv.Value, "^MANIFOLD_SOLID_BREP\s*\(") Then
                    todo.Push(kv.Key)
                    newSolids.Add("#" & CStr(kv.Key + maxId))
                End If
            Next
2431: If todo.Count = 0 Then Throw New Exception("a body's STEP holds no MANIFOLD_SOLID_BREP")
            While todo.Count > 0
2433: Dim n As Integer = todo.Pop()
2434: If keep.Contains(n) Then Continue While
2435: If Not entities.ContainsKey(n) Then Throw New Exception("a body's STEP refers to #" & CStr(n) & ", which it does not define")
                keep.Add(n)
                For Each r As System.Text.RegularExpressions.Match In refPattern.Matches(entities(n))
                    todo.Push(CInt(r.Groups(1).Value))
                Next
            End While
2441: Dim offset As Integer = maxId
            For Each n As Integer In keep
2443: Dim body As String = refPattern.Replace(entities(n), Function(r As System.Text.RegularExpressions.Match) "#" & CStr(CInt(r.Groups(1).Value) + offset))
                added.Append("#" & CStr(n + offset) & "=" & body & ";" & vbLf)
            Next
            For Each kv As KeyValuePair(Of Integer, String) In entities
                maxId = Math.Max(maxId, offset + kv.Key)
            Next
        Next
2450: Dim shape As New System.Text.RegularExpressions.Regex("(=\s*ADVANCED_BREP_SHAPE_REPRESENTATION\s*\(\s*'[^']*'\s*,\s*\()([^)]*)(\))")
2451: If shape.Matches(baseText).Count <> 1 Then Throw New Exception("the first body's STEP has " & CStr(shape.Matches(baseText).Count) & " ADVANCED_BREP_SHAPE_REPRESENTATION entities, expected 1")
2452: Dim merged As String = shape.Replace(baseText, Function(m As System.Text.RegularExpressions.Match) m.Groups(1).Value & m.Groups(2).Value & "," & String.Join(",", newSolids.ToArray()) & m.Groups(3).Value)
2453: Dim dataEnd As Integer = merged.LastIndexOf("ENDSEC;")
2454: If dataEnd < 0 Then Throw New Exception("the first body's STEP has no ENDSEC")
2455: Return merged.Substring(0, dataEnd) & added.ToString() & merged.Substring(dataEnd)
    End Function
    Private Sub Readback(ByVal app As Object, ByVal id As String, ByVal nativeSuffix As String, ByVal row As Dictionary(Of String, Object))
        ' Reopen what was just saved (native, then the STEP translated back in) and compare with the pre-save measurement.
2459: Dim measured As Dictionary(Of String, Object) = CType(row("measured"), Dictionary(Of String, Object))
2460: Dim report As New Dictionary(Of String, Object)()
        For Each suffix As String In New String() {nativeSuffix, ".step"}
2462: Dim doc As Object = Nothing
2463: Dim misses As New List(Of String)()
2464: Dim kind As String = If(suffix = ".step", "STEP", "native")
            Try
2466: stepName = "readback/open " & kind
2467: Dim target As String = Path.Combine(RunFolder, id & suffix)
2468: If suffix <> ".step" AndAlso nativeSuffix <> ".asm" Then
                    ' A saved part or sheet metal file always carries its solid in the PARASOLID storage (stream STREAM0.P_B, stored as UTF-16 names in the
                    ' directory). A file without it opens as an empty part (a loft once saved that way), so it never counts as built.
2471: If Not BytesContain(File.ReadAllBytes(target), System.Text.Encoding.Unicode.GetBytes("STREAM0.P_B")) Then Throw New Exception(id & " saved native file has no solid body stream (PARASOLID/STREAM0.P_B)")
                End If
2473: If suffix = ".step" Then
2474: Dim template As String = ImportTemplate(If(nativeSuffix = ".asm", "*metric assembly.asm", "*metric part.par"))
2475: If template Is Nothing Then
                        report(kind) = "skipped: no installed metric template for STEP import"
                        Continue For
                    End If
2479: doc = app.Documents.OpenWithTemplate(target, template, False)
                Else
2481: doc = app.Documents.Open(target)
                End If
2483: stepName = "readback/measure " & kind
2484: If nativeSuffix = ".asm" Then
                    ' A suppressed or excluded occurrence is not counted by the live session but is stored in the file, so a
                    ' reopened assembly may hold more occurrences, never fewer.
2487: If CInt(doc.Occurrences.Count) < CInt(measured("components")) Then misses.Add(id & " " & kind & " components: measured " & CStr(doc.Occurrences.Count) & ", expected at least " & CStr(measured("components")))
2488: If suffix <> ".step" Then CompareNumber(misses, id & " native relationships", doc.Relations3d.Count, measured("relationships"), 0)
                    report(kind) = New Dictionary(Of String, Object) From {{"components", CInt(doc.Occurrences.Count)}}
                Else
2491: Dim got As Dictionary(Of String, Object) = MeasurePart(doc)
2492: If suffix = ".step" AndAlso CInt(measured("bodies")) > 1 Then
                        ' Measured on z87: Solid Edge re-enters a STEP of several bodies as one body (Import Boolean Solids joins them), so the
                        ' reopened STEP only has to be a solid no bigger than the part; the file itself must hold one solid per body.
2495: Dim solids As Integer = StepSolidCount(target)
2496: If solids <> CInt(measured("bodies")) Then misses.Add(id & " STEP solids: " & CStr(solids) & " in the file, expected " & CStr(measured("bodies")))
2497: If CDbl(got("volume")) <= 0 OrElse CDbl(got("volume")) > CDbl(measured("volume")) * 1.0001 Then misses.Add(id & " STEP volume: measured " & CStr(got("volume")) & ", expected a solid of at most " & CStr(measured("volume")))
                        report(kind) = New Dictionary(Of String, Object) From {{"volume", got("volume")}, {"bbox", got("bbox")}, {"faces", got("faces")}, {"solids", solids}, {"note", "several-body part: the file holds one solid per body; Solid Edge re-enters it as one body, so only a size bound is checked on the reopened STEP"}}
2499: If misses.Count > 0 Then Throw New Exception("saved " & kind & " readback differs: " & String.Join("; ", misses.ToArray()))
                        Continue For
                    End If
                    CompareNumber(misses, id & " " & kind & " volume", got("volume"), measured("volume"), Math.Abs(CDbl(measured("volume"))) * 0.0001)
2503: Dim lowGot As Double() = DirectCast(DirectCast(got("bbox"), Object())(0), Double()), highGot As Double() = DirectCast(DirectCast(got("bbox"), Object())(1), Double())
2504: Dim lowWant As Double() = DirectCast(DirectCast(measured("bbox"), Object())(0), Double()), highWant As Double() = DirectCast(DirectCast(measured("bbox"), Object())(1), Double())
                    For k As Integer = 0 To 2
                        CompareNumber(misses, id & " " & kind & " bbox low[" & CStr(k) & "]", lowGot(k), lowWant(k), 0.01)
                        CompareNumber(misses, id & " " & kind & " bbox high[" & CStr(k) & "]", highGot(k), highWant(k), 0.01)
                    Next
2509: If suffix <> ".step" Then CompareNumber(misses, id & " native faces", got("faces"), measured("faces"), 0)
                    report(kind) = New Dictionary(Of String, Object) From {{"volume", got("volume")}, {"bbox", got("bbox")}, {"faces", got("faces")}}
                End If
            Finally
2513: If doc IsNot Nothing Then doc.Close(False, System.Reflection.Missing.Value, False)
            End Try
2515: If misses.Count > 0 Then Throw New Exception("saved " & kind & " readback differs: " & String.Join("; ", misses.ToArray()))
        Next
        row("readback") = report
    End Sub
    Private Function CompareExpected(ByVal measured As Dictionary(Of String, Object), ByVal expected As Object) As List(Of String)
2520: Dim misses As New List(Of String)()
2521: If expected.ContainsKey("volume") AndAlso expected("volume") IsNot Nothing Then CompareNumber(misses, "volume", measured("volume"), expected("volume"), Math.Abs(CDbl(expected("volume"))) * VolumeTolerance)
2522: If expected.ContainsKey("bbox") AndAlso expected("bbox") IsNot Nothing Then
            For i As Integer = 0 To 1
                For k As Integer = 0 To 2
                    CompareNumber(misses, "bbox[" & i & "][" & k & "]", measured("bbox")(i)(k), expected("bbox")(i)(k), LengthTolerance)
                Next
            Next
        End If
2529: If expected.ContainsKey("size") AndAlso expected("size") IsNot Nothing Then
            For k As Integer = 0 To 2
                CompareNumber(misses, "size[" & k & "]", measured("size")(k), expected("size")(k), LengthTolerance)
            Next
        End If
        For Each key As String In New String() {"bodies", "faces", "edges"}
2535: If expected.ContainsKey(key) Then CompareNumber(misses, key, measured(key), expected(key), 0)
        Next
2537: If expected.ContainsKey("solidworks_sheet") Then
2538: If Not measured.ContainsKey("solidworks_sheet") Then
                misses.Add("sheet settings: measured missing, expected native sheet settings")
            Else
                For Each key As String In New String(){"thickness","bend_radius","k_factor"}
2542: If expected("solidworks_sheet").ContainsKey(key) Then CompareNumber(misses,"sheet." & key,measured("solidworks_sheet")(key),expected("solidworks_sheet")(key),If(key="k_factor",0.00000001,LengthTolerance))
                Next
            End If
        End If
2546: If expected.ContainsKey("flat") AndAlso expected("flat") IsNot Nothing Then
2547: If Not measured.ContainsKey("flat") Then
                misses.Add("flat: measured missing, expected flat dimensions")
            Else
                For k As Integer=0 To 1
                    CompareNumber(misses,"flat[" & k & "]",measured("flat")(k),expected("flat")(k),LengthTolerance)
                Next
            End If
        End If
2555: Return misses
    End Function

    ' ---- Drawings (Draft documents). Everything below is read by the emitter from solidedge_draft.vb. Lengths are metres in the API.
    Private draftDims As New List(Of Object)()

    Private Function DNum(ByVal v As Object) As Double
2562: Return Convert.ToDouble(v, Globalization.CultureInfo.InvariantCulture)
    End Function
    Private Function DDict(ByVal v As Object) As Dictionary(Of String, Object)
2565: Return CType(v, Dictionary(Of String, Object))
    End Function
    Private Function DList(ByVal v As Object) As Object()
2568: If v Is Nothing Then Return New Object() {}
2569: Return CType(v, Object())
    End Function
    Private Function DHas(ByVal d As Dictionary(Of String, Object), ByVal key As String) As Boolean
2572: Return d.ContainsKey(key) AndAlso d(key) IsNot Nothing
    End Function
    Private Function DScale(ByVal text As Object) As Double
2575: If text Is Nothing Then Return 1.0
2576: Dim p As String() = CStr(text).Split(":"c)
2577: Return DNum(p(0)) / DNum(p(1))
    End Function
    Private Function DSheetCode(ByVal size As String, ByVal orientation As String) As Integer
2580: Dim tall As Boolean = orientation.StartsWith("portrait")
2581: If size = "A4" Then Return If(tall, 28, 29)
2582: If size = "A3" Then Return If(tall, 30, 31)
2583: If size = "Letter" Then Return If(tall, 12, 13)
2584: Throw New Exception("Sheet size " & size & " is not mapped")
    End Function
    Private Function DTemplate() As String
2587: Dim p As String = Path.Combine(Path.GetDirectoryName(programFolder), "Template", "ISO Metric", "iso metric draft.dft")
2588: If Not File.Exists(p) Then Throw New Exception("The installed Solid Edge has no ISO Metric draft template")
2589: Return p
    End Function
    Private Sub DBuildPart(ByVal app As Object, ByVal partId As String)
2592: Dim target As String = Path.Combine(RunFolder, partId & ".par")
2593: If File.Exists(target) Then Return
2594: Dim doc As Object = Nothing
        Try
2596: stepName = "draft model " & partId
            currentRecipe = partId
2598: doc = app.Documents.Add("SolidEdge.PartDocument")
2599: doc.ModelingMode = 2
            InitializeInterop(app)
2601: BuildDesign(doc, partId)
2602: BlankProperties(doc)
2603: doc.SaveAs(target)
            ' The STEP copy is the reference a reader's result is compared with, as for every other recipe.
2605: stepName = "draft model STEP " & partId
2606: BlankProperties(doc)
2607: doc.SaveAs(Path.ChangeExtension(target, ".step"))
        Finally
            currentRecipe = ""
2610: If doc IsNot Nothing Then doc.Close(False, System.Reflection.Missing.Value, False)
        End Try
    End Sub
    Private Sub DBuildModel(ByVal app As Object, ByVal model As Dictionary(Of String, Object))
        For Each part As Object In DList(model("parts"))
            DBuildPart(app, CStr(DDict(part)("id")))
        Next
2617: If CStr(model("kind")) <> "assembly" Then Return
2618: Dim target As String = Path.Combine(RunFolder, CStr(model("file")))
2619: If File.Exists(target) Then Return
2620: Dim doc As Object = Nothing
        Try
2622: stepName = "draft assembly " & CStr(model("name"))
2623: doc = app.Documents.Add("SolidEdge.AssemblyDocument")
2624: BlankProperties(doc)
2625: doc.SaveAs(target)
            For Each c As Object In DList(model("components"))
2627: Dim comp As Dictionary(Of String, Object) = DDict(c)
2628: Dim occ As Object = doc.Occurrences.AddByFilename(Dependency(Path.GetFileNameWithoutExtension(CStr(comp("file")))))
                ClearInitialRelations(occ)
2630: Dim at As Object() = DList(comp("at"))
                occ.PutTransform(DNum(at(0)) / 1000, DNum(at(1)) / 1000, DNum(at(2)) / 1000, 0, 0, 0)
2632: If CBool(comp("grounded")) Then doc.Relations3d.AddGround(occ)
            Next
2634: BlankProperties(doc)
2635: doc.SaveAs(target)
2636: stepName = "draft assembly STEP " & CStr(model("name"))
2637: BlankProperties(doc)
2638: doc.SaveAs(Path.ChangeExtension(target, ".step"))
        Finally
2640: If doc IsNot Nothing Then doc.Close(False, System.Reflection.Missing.Value, False)
        End Try
    End Sub
    Private Function DLines(ByVal view As Object) As List(Of Double())
        ' straight edges of a view: x1,y1,x2,y2 in metres in the view's own sheet frame
2645: Dim result As New List(Of Double())()
2646: Dim lines As Object = view.DVLines2d
        For i As Integer = 1 To CInt(lines.Count)
2648: Dim x1, y1, x2, y2 As Double
            lines.Item(i).GetStartPoint(x1, y1)
            lines.Item(i).GetEndPoint(x2, y2)
            result.Add(New Double() {x1, y1, x2, y2})
        Next
2653: Return result
    End Function
    Private Function DLineIndex(ByVal view As Object, ByVal horizontal As Boolean, ByVal length As Double, ByVal pick As String) As Integer
        ' index (1 based) of the horizontal or vertical edge of the wanted length; pick = min/max of the cross coordinate
2657: Dim best As Integer = 0, bestCross As Double = 0
2658: Dim all As List(Of Double()) = DLines(view)
        For i As Integer = 0 To all.Count - 1
2660: Dim l As Double() = all(i)
2661: Dim len As Double = Math.Sqrt((l(2) - l(0)) ^ 2 + (l(3) - l(1)) ^ 2)
2662: Dim isH As Boolean = Math.Abs(l(3) - l(1)) < 0.0000001
2663: Dim isV As Boolean = Math.Abs(l(2) - l(0)) < 0.0000001
2664: If Math.Abs(len - length) > 0.00001 Then Continue For
2665: If horizontal AndAlso Not isH Then Continue For
2666: If Not horizontal AndAlso Not isV Then Continue For
2667: Dim cross As Double = If(horizontal, l(1), l(0))
2668: If best = 0 OrElse (pick = "min" AndAlso cross < bestCross) OrElse (pick = "max" AndAlso cross > bestCross) Then
                best = i + 1
                bestCross = cross
            End If
        Next
2673: If best = 0 Then Throw New Exception("no " & If(horizontal, "horizontal", "vertical") & " edge of length " & CStr(Math.Round(length * 1000, 3)) & " mm in the view")
2674: Return best
    End Function
    Private Function DDump(ByVal view As Object) As String
2677: Dim parts As New List(Of String)()
        For Each l As Double() In DLines(view)
            parts.Add("(" & CStr(Math.Round(l(0) * 1000, 2)) & "," & CStr(Math.Round(l(1) * 1000, 2)) & ")-(" & CStr(Math.Round(l(2) * 1000, 2)) & "," & CStr(Math.Round(l(3) * 1000, 2)) & ")")
        Next
2681: Dim circles As Object = view.DVCircles2d
        For i As Integer = 1 To CInt(circles.Count)
2683: Dim cx, cy As Double
            circles.Item(i).GetCenterPoint(cx, cy)
            parts.Add("circle@" & CStr(Math.Round(cx * 1000, 2)) & "," & CStr(Math.Round(cy * 1000, 2)))
        Next
2687: Return String.Join(" ", parts.ToArray())
    End Function
    Private Function DDimValue(ByVal d As Object) As Double
2690: Return CDbl(d.Value)
    End Function
    Private Sub DMakeHoleCenterline(ByVal sh As Object, ByVal view As Object)
        ' The centerline of a hole seen in section: Centerlines.AddBetweenTwoParallelLines on the two wall edges (the two vertical edges closest to the view centre line).
2694: Dim all As List(Of Double()) = DLines(view)
2695: Dim first As Integer = 0, second As Integer = 0
        For i As Integer = 0 To all.Count - 1
2697: If Math.Abs(all(i)(2) - all(i)(0)) < 0.0000001 AndAlso Math.Abs(all(i)(3) - all(i)(1)) > 0.0000001 Then
2698: If first = 0 OrElse Math.Abs(all(i)(0)) < Math.Abs(all(first - 1)(0)) - 0.0000001 Then
                    second = first
                    first = i + 1
                ElseIf second = 0 OrElse Math.Abs(all(i)(0)) < Math.Abs(all(second - 1)(0)) - 0.0000001 Then
                    second = i + 1
                End If
            End If
        Next
2706: If first = 0 OrElse second = 0 Then Throw New Exception("the section view shows no pair of hole wall edges for a centerline")
        ' Measured on Solid Edge 2026: AddBetweenTwoParallelLines, AddBetweenTwoLines, AddByStart(End) and CenterMarks all raise the TabletPC
        ' inking error and leave the document unsaveable; Add with two points saves and reads back. The line runs along the hole axis (the middle
        ' of the two walls), 2 mm past the walls at both ends, in sheet coordinates (the edge lists are relative to the view origin).
2710: Dim ox, oy As Double
        view.GetOrigin(ox, oy)
2712: Dim axisX As Double = (all(first - 1)(0) + all(second - 1)(0)) / 2
2713: Dim lowY As Double = Math.Min(Math.Min(all(first - 1)(1), all(first - 1)(3)), Math.Min(all(second - 1)(1), all(second - 1)(3)))
2714: Dim highY As Double = Math.Max(Math.Max(all(first - 1)(1), all(first - 1)(3)), Math.Max(all(second - 1)(1), all(second - 1)(3)))
        sh.CenterLines.Add(ox + axisX, oy + lowY - 0.002, 0, ox + axisX, oy + highY + 0.002, 0)
    End Sub
    Private Function DMakeDimension(ByVal sh As Object, ByVal views As List(Of Object), ByVal spec As Dictionary(Of String, Object), ByVal model As String) As Dictionary(Of String, Object)
2718: Dim kind As String = CStr(spec("type"))
2719: stepName = "dimension " & kind & If(DHas(spec, "across"), " across the hole", If(DHas(spec, "between"), " between points", ""))
2720: Dim want As Double = If(DHas(spec, "value"), DNum(spec("value")), 0.0)
2721: Dim view As Object = views(0)
2722: Dim d As Object = Nothing
2723: Dim record As New Dictionary(Of String, Object) From {{"type", kind}, {"want", want}}
2724: If DHas(spec, "view") AndAlso views.Count > 1 Then view = views(views.Count - 1)
2725: If DHas(spec, "across") Then
            ' distance between the two wall edges of the hole in the section view
2727: Dim verticals As New List(Of Integer)()
2728: Dim all As List(Of Double()) = DLines(view)
            For i As Integer = 0 To all.Count - 1
2730: If Math.Abs(all(i)(2) - all(i)(0)) < 0.0000001 AndAlso Math.Abs(Math.Abs(all(i)(3) - all(i)(1)) - 0.01) < 0.00001 AndAlso Math.Abs(all(i)(0)) < want / 1000 * 0.51 Then verticals.Add(i + 1)
            Next
2732: If verticals.Count < 2 Then Throw New Exception("the section view shows " & CStr(verticals.Count) & " hole wall edges, expected 2")
2733: Dim a As Object = view.DVLines2d.Item(verticals(0)), b As Object = view.DVLines2d.Item(verticals(1))
            ' Measured on Solid Edge 2026: with keyPoint False the call reads the whole 10 mm height of the walls, not the gap between them;
            ' with keyPoint True on the lower end point of each wall it reads the gap (5 mm).
2736: Dim xa, ya, xb, yb, xe, ye As Double
            a.GetStartPoint(xa, ya)
            a.GetEndPoint(xe, ye)
2739: If ye < ya Then
                xa = xe
                ya = ye
            End If
            b.GetStartPoint(xb, yb)
            b.GetEndPoint(xe, ye)
2745: If ye < yb Then
                xb = xe
                yb = ye
            End If
            d = sh.Dimensions.AddDistanceBetweenObjects(a, xa, ya, 0, True, b, xb, yb, 0, True)
        ElseIf kind = "radius" Then
            For Each candidate As Object In views
2752: If CInt(candidate.DVCircles2d.Count) > 0 Then view = candidate
            Next
2754: Dim circles As Object = view.DVCircles2d
2755: If CInt(circles.Count) < 1 Then Throw New Exception("the view shows no circle for a radius dimension")
            d = sh.Dimensions.AddRadius(circles.Item(1))
        ElseIf kind = "angle" Then
2758: Dim all As List(Of Double()) = DLines(view)
2759: Dim topIdx As Integer = 0, slopeIdx As Integer = 0
            For i As Integer = 0 To all.Count - 1
2761: Dim l As Double() = all(i)
2762: If Math.Abs(l(3) - l(1)) < 0.0000001 AndAlso (topIdx = 0 OrElse l(1) > all(topIdx - 1)(1)) Then topIdx = i + 1
2763: If Math.Abs(l(3) - l(1)) > 0.0000001 AndAlso Math.Abs(l(2) - l(0)) > 0.0000001 Then slopeIdx = i + 1
            Next
2765: If topIdx = 0 OrElse slopeIdx = 0 Then Throw New Exception("the view has no sloped edge or top edge for an angle")
2766: Dim t As Object = view.DVLines2d.Item(topIdx), s As Object = view.DVLines2d.Item(slopeIdx)
2767: Dim tx, ty, sx, sy As Double
            t.GetStartPoint(tx, ty)
            s.GetEndPoint(sx, sy)
            d = sh.Dimensions.AddAngleBetweenObjects(t, tx, ty, 0, False, s, sx, sy, 0, False)
        ElseIf kind = "aligned" Then
2772: Dim all As List(Of Double()) = DLines(view)
2773: Dim idx As Integer = 0
            For i As Integer = 0 To all.Count - 1
2775: Dim l As Double() = all(i)
2776: If Math.Abs(l(3) - l(1)) > 0.0000001 AndAlso Math.Abs(l(2) - l(0)) > 0.0000001 Then idx = i + 1
            Next
2778: If idx = 0 Then Throw New Exception("the view shows no sloped edge")
            d = sh.Dimensions.AddLength(view.DVLines2d.Item(idx))
        ElseIf DHas(spec, "between") Then
2781: Dim p As Object() = DList(spec("between"))
2782: Dim p0 As Object() = DList(p(0)), p1 As Object() = DList(p(1))
2783: Dim dx As Double = Math.Abs(DNum(p1(0)) - DNum(p0(0))), dy As Double = Math.Abs(DNum(p1(1)) - DNum(p0(1))), dz As Double = Math.Abs(DNum(p1(2)) - DNum(p0(2)))
2784: If model = "D04a" AndAlso Math.Abs(DNum(p0(1)) - 15) < 0.001 AndAlso Math.Abs(DNum(p1(1)) - 15) < 0.001 Then
                For Each candidate As Object In views
2786: If CInt(candidate.DVCircles2d.Count) > 0 Then view = candidate
                Next
                ' hole centre from the back face (x = 0): in the top view, the left edge to the circle centre. Measured on Solid Edge 2026: keyPoint True on both
                ' objects reads the horizontal distance (25); keyPoint False on the edge reads 15 (the distance to the far edge).
2790: Dim circles As Object = view.DVCircles2d
2791: If CInt(circles.Count) < 1 Then Throw New Exception("the view shows no hole circle")
2792: Dim cx, cy As Double
                circles.Item(1).GetCenterPoint(cx, cy)
2794: Dim all As List(Of Double()) = DLines(view)
2795: Dim li As Integer = 0
                For i As Integer = 0 To all.Count - 1
2797: If Math.Abs(all(i)(2) - all(i)(0)) < 0.0000001 AndAlso (li = 0 OrElse all(i)(0) < all(li - 1)(0)) Then li = i + 1
                Next
2799: Dim le As Object = view.DVLines2d.Item(li)
2800: Dim lx, ly As Double
                le.GetStartPoint(lx, ly)
                d = sh.Dimensions.AddDistanceBetweenObjects(le, lx, cy, 0, True, circles.Item(1), cx, cy, 0, True)
            Else
                ' an edge of the model: pick the horizontal / vertical edge of that length, in the view that shows it
2805: Dim horizontal As Boolean = (dx > dz)
2806: Dim length As Double = Math.Max(Math.Max(dx, dy), dz) / 1000
2807: Dim pickView As Object = view
2808: Dim index As Integer = 0
                For Each candidate As Object In views
                    ' the view that shows the edge: a length along y is a horizontal or vertical edge of the top or right view
                    For Each orient As Boolean In New Boolean() {horizontal, Not horizontal}
                        Try
                            index = DLineIndex(candidate, orient, length, If(orient, "min", If(dz > 0 AndAlso Math.Abs(DNum(p0(0))) < 0.001, "min", "max")))
                            pickView = candidate
                            Exit For
                        Catch
                        End Try
                    Next
2819: If index <> 0 Then Exit For
                Next
2821: If index = 0 Then Throw New Exception("no view shows an edge of " & CStr(Math.Max(Math.Max(dx, dy), dz)) & " mm")
                d = sh.Dimensions.AddLength(pickView.DVLines2d.Item(index))
            End If
        Else
            ' linear: width (horizontal) or height (vertical) of the view; without an axis, the bottom horizontal edge of that length
2826: Dim horizontal As Boolean = (Not DHas(spec, "axis")) OrElse (CStr(spec("axis")) = "width")
2827: Dim index As Integer = DLineIndex(view, horizontal, want / 1000, "min")
            d = sh.Dimensions.AddLength(view.DVLines2d.Item(index))
        End If
2830: Dim got As Double = DDimValue(d)
2831: If kind = "angle" Then
            record("got") = got * 180.0 / Math.PI
            record("unit") = "deg"
        Else
            record("got") = got * 1000
            record("unit") = "mm"
        End If
2838: Dim wantCmp As Double = want
2839: If kind = "angle" Then
            ' between the top edge and the sloped edge of the plate: 135 degrees inside the part (45 as the supplement)
2841: Dim g As Double = CDbl(record("got"))
            record("want") = 135.0
2843: If Math.Abs(g - 135.0) > 0.05 AndAlso Math.Abs(g - 45.0) > 0.05 Then Throw New Exception("angle dimension reads " & CStr(Math.Round(g, 4)) & " degrees, expected 135 (or 45)")
        Else
2845: If Math.Abs(CDbl(record("got")) - want) > 0.01 Then Throw New Exception(kind & " dimension reads " & CStr(Math.Round(CDbl(record("got")), 4)) & " mm, expected " & CStr(want) & "; view edges " & DDump(view))
        End If
2847: Return record
    End Function

    Private Sub DDraftRun(ByVal app As Object, ByVal id As String, ByVal data As Dictionary(Of String, Object), ByVal row As Dictionary(Of String, Object))
2851: Dim notes As New List(Of String)()
2852: Dim models As New Dictionary(Of String, Dictionary(Of String, Object))()
        For Each m As Object In DList(data("models"))
2854: Dim md As Dictionary(Of String, Object) = DDict(m)
            models(CStr(md("name"))) = md
            DBuildModel(app, md)
        Next
2858: Dim dft As Object = Nothing
2859: Dim sheetsData As Object() = DList(data("sheets"))
2860: Dim dftPath As String = Path.Combine(RunFolder, id & ".dft")
2861: Dim pdfPath As String = Path.Combine(RunFolder, id & ".pdf")
2862: Dim files As New List(Of String)()
2863: Dim dimRecords As New List(Of Object)()
2864: Dim viewCounts As New List(Of Object)()
2865: Dim extentBefore As String = ""
        Try
2867: stepName = "Documents.Add draft"
            dft = app.Documents.Add("SolidEdge.DraftDocument", DTemplate())
2869: Dim links As New Dictionary(Of String, Object)()
2870: Dim projection As String = ""
            Try
2872: Dim pv As Integer = CInt(dft.FilePreferences.DVProjectionAngle)
                projection = Convert.ToString([Enum].GetName(ApiType("DrawingViewProjectionAngleConstants"), pv)) & "=" & CStr(pv)
            Catch ex As Exception
                projection = "unknown"
            End Try
            notes.Add("projection angle " & projection)
2878: Dim firstAngle As Boolean = projection.ToLowerInvariant().Contains("first")
2879: Dim number As Integer = 0
            For Each s As Object In sheetsData
                number += 1
2882: Dim sd As Dictionary(Of String, Object) = DDict(s)
2883: stepName = "sheet " & CStr(number)
2884: Dim sh As Object
2885: If number = 1 Then
                    sh = dft.ActiveSheet
                Else
                    sh = dft.Sheets.Add("Sheet" & CStr(number), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value)
                    sh.Activate()
                End If
                sh.SheetSetup.SheetSizeOption = DSheetCode(CStr(sd("size")), CStr(sd("orientation")))
2892: Dim w As Double = CDbl(sh.SheetSetup.SheetWidth), h As Double = CDbl(sh.SheetSetup.SheetHeight)
2893: Dim modelName As String = CStr(sd("model"))
2894: Dim model As Dictionary(Of String, Object) = models(modelName)
2895: Dim modelPath As String = Path.Combine(RunFolder, CStr(model("file")))
2896: If Not links.ContainsKey(modelPath) Then links(modelPath) = dft.ModelLinks.Add(modelPath)
2897: Dim ml As Object = links(modelPath)
2898: Dim isAssembly As Boolean = (CStr(model("kind")) = "assembly")
2899: Dim viewObjs As New List(Of Object)()
2900: Dim baseView As Object = Nothing
2901: Dim baseScale As Double = 1.0
2902: Dim bw As Double = 0, bh As Double = 0
2903: Dim bx As Double = 0, by As Double = h * 0.5
                For Each vv As Object In DList(sd("views"))
2905: Dim v As Dictionary(Of String, Object) = DDict(vv)
2906: Dim t As String = CStr(v("type"))
2907: stepName = "sheet " & CStr(number) & " view " & t
2908: Dim scale As Double = If(DHas(v, "scale"), DScale(v("scale")), baseScale)
2909: Dim dv As Object = Nothing
2910: If t = "base" Then
2911: Dim orient As Integer = 4
2912: If DHas(v, "orientation") Then
2913: Dim o As String = CStr(v("orientation"))
2914: If o = "Top" Then orient = 1
2915: If o = "Front" Then orient = 4
                        ElseIf modelName = "D06a" Then
                            orient = 1
                        End If
                        bx = 0.05 + 0.04
2920: If baseView Is Nothing AndAlso viewObjs.Count = 0 Then
                            bx = If(w > 0.25, w * 0.30, w * 0.38)
                        End If
2923: If isAssembly Then
                            dv = sh.DrawingViews.AddAssemblyView(ml, orient, scale, bx, by, 0, "", False, 0)
                        Else
                            dv = sh.DrawingViews.AddPartView(ml, orient, scale, bx, by, 0)
                        End If
2928: If baseView Is Nothing Then
                            baseView = dv
                            baseScale = scale
                        End If
2932: Dim x0, y0, x1, y1 As Double
                        dv.Range(x0, y0, x1, y1)
                        bw = x1 - x0
                        bh = y1 - y0
                    ElseIf t = "projected" OrElse t = "iso" Then
2937: If baseView Is Nothing Then Throw New Exception("a projected view needs a base view")
2938: Dim ratio As Double = scale / baseScale
2939: Dim fold As Integer
2940: Dim px As Double, py As Double
2941: Dim dir As String = If(t = "iso", "iso", If(DHas(v, "direction"), CStr(v("direction")), If(CStr(v("orientation")) = "Top", "vertical", If(CStr(v("orientation")) = "Right", "beside", "iso"))))
2942: If dir = "iso" Then
                            ' the isometric view (view orientation 9) of the whole model, at its own scale, a view of its own beside the others
2944: If isAssembly Then
                                dv = sh.DrawingViews.AddAssemblyView(ml, 9, scale, w * 0.75, h * 0.62, 0, "", False, 0)
                            Else
                                dv = sh.DrawingViews.AddPartView(ml, 9, scale, w * 0.75, h * 0.62, 0)
                            End If
                        Else
2950: Dim wantTop As Boolean = (dir = "vertical")
2951: If wantTop Then
                                fold = If(firstAngle AndAlso DHas(v, "orientation"), 2, 1)
                                px = bx
                                py = by + If(fold = 1, 1, -1) * (bh / 2 + Math.Max(bw, bh) * ratio / 2 + 0.02)
                            Else
                                fold = If(firstAngle AndAlso DHas(v, "orientation"), 4, 3)
                                px = bx + If(fold = 3, 1, -1) * (bw / 2 + Math.Max(bw, bh) * ratio / 2 + 0.02)
                                py = by
                            End If
                            dv = sh.DrawingViews.AddByFold(baseView, fold, px, py)
2961: If Math.Abs(ratio - 1.0) > 0.000001 Then
                                dv.ScaleFactor = scale
                            End If
                        End If
                    ElseIf t = "section" Then
2966: Dim cp As Object = baseView.CuttingPlanes.Add()
2967: Dim bx0, by0 As Double
                        baseView.GetOrigin(bx0, by0)
2969: Dim lx As Double = bx0 + DNum(DDict(v("line"))("x")) / 1000 * baseScale
2970: If DHas(sd, "x_min") Then
                            ' A part not centred on x = 0: measure the cut from the left edge of the base view, which is the part's lowest x.
2972: Dim rx0, ry0, rx1, ry1 As Double
                            baseView.Range(rx0, ry0, rx1, ry1)
                            lx = rx0 + (DNum(DDict(v("line"))("x")) - DNum(sd("x_min"))) / 1000 * baseScale
                        End If
                        cp.Profile.Lines2d.AddBy2Points(lx, by0 - bh / 2 - 0.01, lx, by0 + bh / 2 + 0.01)
                        cp.Caption = "A"
                        dv = cp.CreateView(0)
                        dv.SetOrigin(bx0 + bw / 2 + 0.04 + bw / 2, by0)
                    ElseIf t = "detail" Then
2981: Dim bx0, by0 As Double
                        baseView.GetOrigin(bx0, by0)
2983: Dim radius As Double = DNum(v("diameter")) / 2000 * baseScale
2984: Dim cx As Double = bx0 + bw / 2, cy As Double = by0 + bh / 2
                        dv = sh.DrawingViews.AddDetailView(baseView, cx, cy, radius, scale, bx0 + bw / 2 + 0.05, by0 + bh / 2 + 0.03, False)
                    Else
2987: Throw New Exception("view type " & t)
                    End If
                    viewObjs.Add(dv)
2990: If DHas(v, "labels") AndAlso CBool(v("labels")) Then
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
3005: stepName = "sheet " & CStr(number) & " dimension"
3006: Dim spec As Dictionary(Of String, Object) = DDict(dd)
3007: Dim target As New List(Of Object)()
3008: If DHas(spec, "view") AndAlso viewObjs.Count > 1 Then target.Add(viewObjs(0))
                    target.Add(viewObjs(If(DHas(spec, "view") AndAlso viewObjs.Count > 1, viewObjs.Count - 1, 0)))
3010: If Not DHas(spec, "view") Then
                        target.Clear()
                        For Each vo As Object In viewObjs
                            target.Add(vo)
                        Next
                    End If
                    dimRecords.Add(DMakeDimension(sh, target, spec, modelName))
                Next
                For Each cc As Object In DList(sd("centerlines"))
3019: stepName = "sheet " & CStr(number) & " centerline"
3020: Dim cview As Object = viewObjs(viewObjs.Count - 1)
                    DMakeHoleCenterline(sh, cview)
                Next
3023: If DHas(sd, "note") Then
3024: stepName = "sheet " & CStr(number) & " note"
3025: Dim note As Dictionary(Of String, Object) = DDict(sd("note"))
3026: Dim x0, y0, x1, y1 As Double
                    baseView.Range(x0, y0, x1, y1)
3028: Dim topIdx As Integer = 0
3029: Dim allLines As List(Of Double()) = DLines(baseView)
                    For i As Integer = 0 To allLines.Count - 1
3031: If Math.Abs(allLines(i)(3) - allLines(i)(1)) < 0.0000001 AndAlso (topIdx = 0 OrElse allLines(i)(1) > allLines(topIdx - 1)(1)) Then topIdx = i + 1
                    Next
3033: If topIdx = 0 Then Throw New Exception("the base view has no horizontal top edge")
3034: Dim tl As Object = baseView.DVLines2d.Item(topIdx)
3035: Dim tx, ty As Double
                    tl.GetStartPoint(tx, ty)
                    ' The note: a rectangle balloon whose text is the note and whose leader ends on the top edge. Measured on Solid Edge 2026:
                    ' Leaders.Add leaves the document unsaveable (TabletPC inking error), the rectangle balloon saves, exports to PDF and reads back.
3039: Dim balloonTypes As Type = ApiType("DimBalloonTypeConstants")
3040: Dim calloutType As Object = [Enum].Parse(balloonTypes, "igDimBalloonRectangle")
                    notes.Add("note drawn as a rectangle balloon with a leader to the top edge")
3042: Dim bal As Object = sh.Balloons.AddByTerminator(tl, (x0 + x1) / 2, ty, 0, True)
                    bal.BalloonType = CInt(calloutType)
                    bal.BalloonText = CStr(note("text"))
                    bal.SetFreeSpacePoint(x1 + 0.03, y1 + 0.02, 0)
                End If
3047: If DHas(sd, "parts_list") Then
3048: stepName = "sheet " & CStr(number) & " parts list"
3049: Dim pls As Object = Nothing
3050: Dim last As String = ""
                    For Each holder As Object In New Object() {dft, sh, baseView}
                        Try
                            pls = holder.PartsLists
3054: If pls IsNot Nothing Then Exit For
                        Catch ex As Exception
                            last = ex.Message
                        End Try
                    Next
3059: If pls Is Nothing Then Throw New Exception("no PartsLists collection on the draft document, sheet or view: " & last)
3060: Dim balloons As Integer = If(DList(sd("balloons")).Length > 0, 1, 0)
3061: Dim pl As Object = pls.Add(baseView, "", balloons, 1)
                    pl.SetOrigin(w - 0.12, h - 0.03)
                    pl.Update()
                End If
            Next
3066: If DHas(data, "edit") Then
3067: stepName = "edit the part and update the drawing"
3068: Dim edit As Dictionary(Of String, Object) = DDict(data("edit"))
3069: Dim v1 As Object = dft.Sheets.Item(1).DrawingViews.Item(1)
3070: Dim a0, b0, a1, b1 As Double
                v1.Range(a0, b0, a1, b1)
                extentBefore = CStr(Math.Round((a1 - a0) * 1000, 3)) & " x " & CStr(Math.Round((b1 - b0) * 1000, 3))
3073: Dim partFile As String = Path.Combine(RunFolder, CStr(DDict(DList(data("models"))(0))("file")))
3074: Dim partDoc As Object = app.Documents.Open(partFile)
                Try
3076: Dim ext As Object = partDoc.Models.Item(1).ExtrudedProtrusions.Item(1)
                    Try
                        ext.Depth = DNum(edit("distance")) / 1000
                    Catch ex As Exception
3080: Dim names As New List(Of String)()
                        For Each mi As System.Reflection.MemberInfo In ApiType("ExtrudedProtrusion").GetMembers()
3082: If System.Text.RegularExpressions.Regex.IsMatch(mi.Name, "Depth|Length|Distance|Extent|Dimension|Offset") Then names.Add(mi.Name)
                        Next
3084: Throw New Exception("ExtrudedProtrusion length not settable (" & ex.Message & "); members: " & String.Join(" ", names.ToArray()))
                    End Try
3086: BlankProperties(partDoc)
                    partDoc.Save()
                    ' The part's STEP copy follows the edit, so it stays the reference for the saved part.
3089: BlankProperties(partDoc)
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
3102: Dim extentAfter As String = CStr(Math.Round((a1 - a0) * 1000, 3)) & " x " & CStr(Math.Round((b1 - b0) * 1000, 3))
                notes.Add("view extent before the part edit " & extentBefore & " mm, after " & extentAfter & " mm")
3104: If extentBefore = extentAfter Then Throw New Exception("the drawing view did not change when its part was edited (" & extentBefore & " mm)")
            End If
            ' title block fields: the recipe's own values; author and company are the fixed builder identity
3107: stepName = "title block"
3108: BlankProperties(dft)
            dft.SummaryInfo.Author = "Fixture Builder"
            dft.SummaryInfo.Company = "Fixture Builder"
3111: Dim tb2 As Object = data("title_block")
3112: If TypeOf tb2 Is Dictionary(Of String, Object) Then
3113: Dim t2 As Dictionary(Of String, Object) = DDict(tb2)
3114: If DHas(t2, "title") Then dft.SummaryInfo.Title = CStr(t2("title"))
3115: If DHas(t2, "part_number") Then dft.SummaryInfo.DocumentNumber = CStr(t2("part_number"))
3116: If DHas(t2, "designer") Then dft.SummaryInfo.Manager = CStr(t2("designer"))
            End If
3118: stepName = "SaveAs draft"
            dft.SaveAs(dftPath)
            files.Add(id & ".dft")
3121: stepName = "SaveAs PDF"
            dft.SaveAs(pdfPath)
            files.Add(id & ".pdf")
3124: If DHas(data, "export") Then
3125: stepName = "export DXF"
                files.AddRange(DExportDxf(dft, id, sheetsData.Length))
            End If
        Finally
3129: If dft IsNot Nothing Then dft.Close(False, System.Reflection.Missing.Value, False)
        End Try
3131: stepName = "draft readback"
3132: Dim problems As List(Of String) = DReadback(app, id, dftPath, data, dimRecords, notes, pdfPath)
3133: Dim pdfInfo As New FileInfo(pdfPath)
3134: If Not pdfInfo.Exists OrElse pdfInfo.Length < 600 Then problems.Add("the exported PDF is empty (" & CStr(If(pdfInfo.Exists, pdfInfo.Length, -1)) & " bytes)")
        row("measured") = New Dictionary(Of String, Object) From {{"sheets", sheetsData.Length}, {"views", viewCounts.ToArray()}, {"dimensions", dimRecords.ToArray()}, {"pdf_bytes", pdfInfo.Length}}
        row("observations") = notes.ToArray()
3137: If problems.Count > 0 Then
            row("status") = "fail"
            row("mismatches") = problems
3140: Throw New Exception(String.Join("; ", problems.ToArray()))
        End If
        For Each m As Object In DList(data("models"))
3143: Dim md As Dictionary(Of String, Object) = DDict(m)
            For Each part As Object In DList(md("parts"))
                files.Add(CStr(DDict(part)("id")) & ".par")
3146: If File.Exists(Path.Combine(RunFolder, CStr(DDict(part)("id")) & ".step")) Then files.Add(CStr(DDict(part)("id")) & ".step")
            Next
3148: If CStr(md("kind")) = "assembly" Then
                files.Add(CStr(md("file")))
3150: If File.Exists(Path.Combine(RunFolder, Path.ChangeExtension(CStr(md("file")), ".step"))) Then files.Add(Path.ChangeExtension(CStr(md("file")), ".step"))
            End If
        Next
        row("files") = files.ToArray()
    End Sub
    Private Function DExportDxf(ByVal dft As Object, ByVal id As String, ByVal sheetCount As Integer) As List(Of String)
3156: Dim made As New List(Of String)()
3157: If sheetCount <= 1 Then
            dft.SaveCopyAs(Path.Combine(RunFolder, id & ".dxf"))
            made.Add(id & ".dxf")
        Else
3161: Dim folder As String = Path.Combine(RunFolder, id & "-dxf")
            Directory.CreateDirectory(folder)
            For n As Integer = 1 To sheetCount
                dft.Sheets.Item(n).Activate()
                dft.SaveCopyAs(Path.Combine(folder, id & "-sheet" & CStr(n) & ".dxf"))
            Next
3167: Dim asm As System.Reflection.Assembly = System.Reflection.Assembly.Load("System.IO.Compression.FileSystem, Version=4.0.0.0, Culture=neutral, PublicKeyToken=b77a5c561934e089")
3168: Dim zipType As Type = asm.GetType("System.IO.Compression.ZipFile")
            zipType.GetMethod("CreateFromDirectory", New Type() {GetType(String), GetType(String)}).Invoke(Nothing, New Object() {folder, Path.Combine(RunFolder, id & ".zip")})
            made.Add(id & ".zip")
        End If
        For Each f As String In made
3173: If New FileInfo(Path.Combine(RunFolder, f)).Length = 0 Then Throw New Exception("export " & f & " is empty")
        Next
3175: Return made
    End Function
    Private Function DReadback(ByVal app As Object, ByVal id As String, ByVal path As String, ByVal data As Dictionary(Of String, Object), ByVal dimRecords As List(Of Object), ByVal notes As List(Of String), ByVal pdfPath As String) As List(Of String)
3178: Dim problems As New List(Of String)()
3179: Dim doc As Object = Nothing
        Try
3181: doc = app.Documents.Open(path)
3182: Dim sheetsData As Object() = DList(data("sheets"))
3183: Dim sheetCount As Integer = CInt(doc.Sheets.Count)
3184: Dim workSheets As New List(Of Object)()
            For i As Integer = 1 To sheetCount
3186: Dim sh As Object = doc.Sheets.Item(i)
3187: If CInt(sh.SectionType) = 0 Then workSheets.Add(sh)
            Next
3189: If workSheets.Count <> sheetsData.Length Then problems.Add("sheets: read back " & CStr(workSheets.Count) & ", expected " & CStr(sheetsData.Length))
3190: Dim dimsTotal As Integer = 0
            For i As Integer = 0 To Math.Min(workSheets.Count, sheetsData.Length) - 1
3192: Dim sh As Object = workSheets(i)
3193: Dim sd As Dictionary(Of String, Object) = DDict(sheetsData(i))
3194: Dim expectViews As Integer = DList(sd("views")).Length
3195: Dim gotViews As Integer = CInt(sh.DrawingViews.Count)
3196: If gotViews <> expectViews Then problems.Add("sheet " & CStr(i + 1) & " views: read back " & CStr(gotViews) & ", expected " & CStr(expectViews))
3197: Dim code As Integer = DSheetCode(CStr(sd("size")), CStr(sd("orientation")))
3198: If CInt(sh.SheetSetup.SheetSizeOption) <> code Then problems.Add("sheet " & CStr(i + 1) & " size code: read back " & CStr(sh.SheetSetup.SheetSizeOption) & ", expected " & CStr(code))
3199: Dim types As New List(Of String)()
                For k As Integer = 1 To gotViews
3201: Dim vw As Object = sh.DrawingViews.Item(k)
3202: Dim cap As String = ""
3203: If CInt(vw.DrawingViewType) = 4 Then
                        Try
                            cap = " caption " & CStr(vw.CaptionDisplayedTextPrimary)
                        Catch ex As Exception
                        End Try
                    End If
                    types.Add(CStr(CInt(vw.DrawingViewType)) & "@" & CStr(Math.Round(CDbl(vw.ScaleFactor), 4)) & cap)
                Next
                notes.Add("sheet " & CStr(i + 1) & " " & CStr(sd("size")) & " " & CStr(sd("orientation")) & " " & CStr(Math.Round(CDbl(sh.SheetSetup.SheetWidth) * 1000, 1)) & "x" & CStr(Math.Round(CDbl(sh.SheetSetup.SheetHeight) * 1000, 1)) & " mm, view type@scale: " & String.Join(", ", types.ToArray()))
3212: Dim expectScales As New List(Of Double)()
3213: Dim baseScale As Double = 1.0
                For Each vv As Object In DList(sd("views"))
3215: Dim v As Dictionary(Of String, Object) = DDict(vv)
3216: If DHas(v, "scale") Then
                        expectScales.Add(DScale(v("scale")))
3218: If CStr(v("type")) = "base" Then baseScale = DScale(v("scale"))
                    ElseIf CStr(v("type")) = "projected" OrElse CStr(v("type")) = "section" Then
                        expectScales.Add(baseScale)
                    End If
                Next
3223: Dim expectCenterlines As Integer = DList(sd("centerlines")).Length
3224: If expectCenterlines > 0 AndAlso CInt(sh.CenterLines.Count) <> expectCenterlines Then problems.Add("sheet " & CStr(i + 1) & " centerlines: read back " & CStr(sh.CenterLines.Count) & ", expected " & CStr(expectCenterlines))
3225: Dim gotDims As Integer = CInt(sh.Dimensions.Count)
                dimsTotal += gotDims
3227: Dim expectDims As Integer = DList(sd("dimensions")).Length
3228: If gotDims <> expectDims Then problems.Add("sheet " & CStr(i + 1) & " dimensions: read back " & CStr(gotDims) & ", expected " & CStr(expectDims))
3229: If DHas(sd, "note") Then
3230: Dim found As Boolean = False
                    For k As Integer = 1 To CInt(sh.Balloons.Count)
3232: If CStr(sh.Balloons.Item(k).BalloonText).Contains(CStr(DDict(sd("note"))("text"))) Then found = True
                    Next
3234: If Not found Then problems.Add("note text " & CStr(DDict(sd("note"))("text")) & " not found on the reopened sheet")
                End If
3236: If DHas(sd, "parts_list") Then
3237: Dim plc As Integer = 0
                    For Each holder As Object In New Object() {doc, sh}
                        Try
                            plc = Math.Max(plc, CInt(holder.PartsLists.Count))
                        Catch ex As Exception
                        End Try
                    Next
3244: If plc < 1 Then problems.Add("parts list missing after reopen")
3245: Dim expectBalloons As Integer = DList(sd("balloons")).Length
3246: If expectBalloons > 0 Then
3247: Dim bc As Integer = CInt(sh.Balloons.Count)
3248: If bc < expectBalloons Then problems.Add("balloons: read back " & CStr(bc) & ", expected " & CStr(expectBalloons))
                    End If
                End If
                ' dimension values as stored
3252: Dim stored As New List(Of String)()
                For k As Integer = 1 To gotDims
3254: Dim dm As Object = sh.Dimensions.Item(k)
                    stored.Add(CStr(Math.Round(CDbl(dm.Value) * 1000, 4)))
                Next
                notes.Add("sheet " & CStr(i + 1) & " dimension values as stored (m x 1000; an angle is in radians x 1000): " & String.Join(", ", stored.ToArray()))
3258: Dim recorded As Integer = 0
                For Each rec As Object In dimRecords
                    recorded += 1
                Next
            Next
3263: Dim tbd As Object = data("title_block")
3264: If TypeOf tbd Is Dictionary(Of String, Object) Then
3265: Dim t2 As Dictionary(Of String, Object) = DDict(tbd)
3266: If DHas(t2, "title") AndAlso CStr(doc.SummaryInfo.Title) <> CStr(t2("title")) Then problems.Add("title: read back " & CStr(doc.SummaryInfo.Title) & ", expected " & CStr(t2("title")))
3267: If DHas(t2, "part_number") AndAlso CStr(doc.SummaryInfo.DocumentNumber) <> CStr(t2("part_number")) Then problems.Add("part number: read back " & CStr(doc.SummaryInfo.DocumentNumber) & ", expected " & CStr(t2("part_number")))
3268: If DHas(t2, "designer") AndAlso CStr(doc.SummaryInfo.Manager) <> CStr(t2("designer")) Then problems.Add("designer: read back " & CStr(doc.SummaryInfo.Manager) & ", expected " & CStr(t2("designer")))
            End If
            notes.Add("author/company read back: " & CStr(doc.SummaryInfo.Author) & " / " & CStr(doc.SummaryInfo.Company))
3271: If DHas(data, "edit") Then
                ' Measured on Solid Edge 2026: a PDF saved from the drawing in the session that updated it after a part edit is 16 bytes;
                ' the same export from the reopened drawing is the full page.
                doc.UpdateAll(True)
3275: doc.SaveAs(pdfPath)
            End If
        Finally
3278: If doc IsNot Nothing Then doc.Close(False, System.Reflection.Missing.Value, False)
        End Try
3280: Return problems
    End Function

    Public Sub Run(ByVal output As String, ByVal payload As String)
3284: Dim app As Object = System.Runtime.InteropServices.Marshal.GetActiveObject("SolidEdge.Application")
3285: Dim oldAlerts As Boolean = CBool(app.DisplayAlerts)
3286: Dim serializer As New JavaScriptSerializer()
        serializer.MaxJsonLength = Integer.MaxValue
3288: Dim rows As New List(Of Object)()
        acceptedMeasurements.Clear()
        Try
            app.DisplayAlerts = False
3292: Dim version As String = CStr(app.Version)
3293: Dim parts As String() = version.Split("."c)
3294: If parts.Length <> 4 Then Throw New Exception("Expected Solid Edge aa.bb.cc.dd version")
3295: Dim build As String = parts(2) & "." & parts(3)
            ' Never reuse, empty or overwrite an existing folder: take the first free build_solidedge-<version>[-n].
3297: Dim stem As String = "build_solidedge-SolidEdge-" & BuilderVersion
3298: Dim attempt As Integer = 1
            Do
                RunFolder = Path.Combine(output, If(attempt = 1, stem, stem & "-" & CStr(attempt)))
3301: If Not Directory.Exists(RunFolder) AndAlso Not File.Exists(RunFolder) AndAlso Not File.Exists(RunFolder & ".zip") Then Exit Do
                attempt += 1
            Loop
            Directory.CreateDirectory(RunFolder)
            RunFolder = Path.GetFullPath(RunFolder)
            LogMessage("Output folder: " & RunFolder)
            For Each design As Object In CType(serializer.DeserializeObject(payload), Object())
3308: Dim id As String = CStr(design("id"))
                currentRecipe=id
                cardNotes.Clear()
3311: Dim row As New Dictionary(Of String, Object) From {{"id", id}, {"app", "SolidEdge"}, {"version", version}, {"build", build}, {"output", System.IO.Path.GetFileName(RunFolder)}, {"status", "not_scripted"}, {"error", CStr(design("why_not"))}, {"files", New String() {}}, {"seconds", 0.0}}
3312: Dim nativeSuffix As String = CStr(design("suffix"))
3313: Dim clock As System.Diagnostics.Stopwatch = System.Diagnostics.Stopwatch.StartNew()
3314: Dim doc As Object = Nothing
                Try
3316: If CBool(design("scripted")) AndAlso design.ContainsKey("draft") Then
                        DDraftRun(app, id, CType(design("draft"), Dictionary(Of String, Object)), row)
                        row("status") = "ok"
                        row("error") = ""
                    ElseIf CBool(design("scripted")) Then
3321: stepName = "Documents.Add"
3322: doc = app.Documents.Add(CStr(design("progid")))
3323: stepName = "ModelingMode"
3324: If CStr(design("suffix")) <> ".asm" Then doc.ModelingMode = 2
3325: stepName = "runtime interop"
                        InitializeInterop(app)
3327: If nativeSuffix=".asm" Then
                            stepName="privacy/initial assembly save"
3329: BlankProperties(doc)
3330: doc.SaveAs(Path.Combine(RunFolder,id & nativeSuffix))
                        End If
3332: BuildDesign(doc, id)
3333: If nativeSuffix=".asm" Then row("measured")=New Dictionary(Of String,Object) From {{"components",CInt(doc.Occurrences.Count)},{"relationships",CInt(doc.Relations3d.Count)},{"joints",jointRecords.ToArray()}}
3334: If cardNotes.Count>0 Then row("notes")=cardNotes.ToArray()
3335: stepName = "measure/expect"
3336: If nativeSuffix <> ".asm" Then
3337: Dim measured As Dictionary(Of String, Object) = MeasurePart(doc)
3338: If nativeSuffix=".psm" Then MeasureSheet(doc,measured)
                            row("measured") = measured
3340: Dim misses As List(Of String) = CompareExpected(measured, design("expect"))
                            CompareTwin(id,measured,design("expect"),misses)
                            row("mismatches") = misses
3343: If misses.Count > 0 Then
                                row("status") = "fail"
3345: Throw New Exception(String.Join("; ", misses.ToArray()))
                            End If
                        End If
3348: stepName = "privacy/native"
3349: BlankProperties(doc)
3350: stepName = "SaveAs/native"
3351: doc.SaveAs(Path.Combine(RunFolder, id & nativeSuffix))
3352: stepName = "privacy/STEP"
3353: BlankProperties(doc)
3354: stepName = "SaveAs/STEP"
3355: doc.SaveAs(Path.Combine(RunFolder, id & ".step"))
3356: If nativeSuffix <> ".asm" Then CompleteStepBodies(app, doc, id, row)
                        For Each suffix As String In New String() {nativeSuffix, ".step"}
3358: Dim saved As New FileInfo(Path.Combine(RunFolder, id & suffix))
3359: If Not saved.Exists OrElse saved.Length = 0 Then Throw New Exception("Save did not produce " & id & suffix)
                        Next
                        row("status") = "ok"
                        row("error") = ""
                        row("files") = New String() {id & nativeSuffix, id & ".step"}
3364: If nativeSuffix<>".asm" Then acceptedMeasurements(id)=CType(row("measured"),Dictionary(Of String,Object))
                    End If
                Catch ex As Exception
                    LogDispatchFailure(ex, stepName)
3368: Dim location As Integer = Erl()
3369: If ex.Data.Contains("FixtureLine") Then location = CInt(ex.Data("FixtureLine"))
3370: Dim errorText As String = id & ": " & stepName & ": line " & CStr(location) & ": " & SafeError(ex)
                    File.AppendAllText(Path.Combine(RunFolder, "FixtureBuilder.log"), errorText & Environment.NewLine)
3372: If CStr(row("status")) <> "fail" Then row("status") = If(ex.Data.Contains("ExpectationMismatch"),"fail",If(ex.Data.Contains("NotScripted"),"not_scripted","failed"))
3373: If nativeSuffix=".asm" Then row("joints")=jointRecords.ToArray()
                    row("error") = If(ex.Data.Contains("NotScripted"), SafeError(ex), errorText)
                Finally
3376: If doc IsNot Nothing Then
                        Try
3378: stepName = "Close"
3379: doc.Close(False, System.Reflection.Missing.Value, False)
                        Catch ex As Exception
3381: Dim errorText As String = id & ": Close: line " & CStr(Erl()) & ": " & SafeError(ex)
                            File.AppendAllText(Path.Combine(RunFolder, "FixtureBuilder.log"), errorText & Environment.NewLine)
                            row("status") = "failed"
                            row("error") = If(CStr(row("error")) = "", errorText, CStr(row("error")) & "; " & errorText)
                        End Try
                    End If
3387: If CStr(row("status")) = "ok" AndAlso nativeSuffix <> ".dft" Then
                        Try
                            Readback(app, id, nativeSuffix, row)
                        Catch ex As Exception
3391: Dim location As Integer = Erl()
3392: If ex.Data.Contains("FixtureLine") Then location = CInt(ex.Data("FixtureLine"))
3393: Dim errorText As String = id & ": " & stepName & ": line " & CStr(location) & ": " & SafeError(ex)
                            File.AppendAllText(Path.Combine(RunFolder, "FixtureBuilder.log"), errorText & Environment.NewLine)
                            row("status") = "failed"
                            row("error") = errorText
                        End Try
                    End If
3399: If CStr(row("status")) = "ok" Then
                        ' Linked documents (assembly occurrences, a drawing's model, inter-part copies) store the absolute path of what
                        ' they link to. Under the Windows user folder that path names the person, so such a file is never kept.
                        For Each f As String In CType(row("files"), String())
3403: Dim leak As String = UserPathIn(Path.Combine(RunFolder, f))
3404: If leak <> "" Then
3405: Dim errorText As String = id & ": privacy: " & f & " holds the path of your Windows user folder (" & leak & "); run with an -OutputFolder outside it, such as the default C:\Users\Public\FixtureOut"
                                File.AppendAllText(Path.Combine(RunFolder, "FixtureBuilder.log"), errorText & Environment.NewLine)
                                row("status") = "failed"
                                row("error") = errorText
                                Exit For
                            End If
                        Next
3412: If CStr(row("status")) = "failed" Then
                            For Each f As String In CType(row("files"), String())
                                Try
                                    File.Delete(Path.Combine(RunFolder, f))
                                Catch ex As Exception
                                End Try
                            Next
                        End If
                    End If
3421: If CStr(row("status")) = "failed" OrElse CStr(row("status")) = "fail" OrElse (CStr(row("status")) = "not_scripted" AndAlso CBool(design("scripted"))) Then
                        ' Close first: Windows may lock a partially saved document.
                        For Each suffix As String In New String() {nativeSuffix, ".step", ".pdf", ".dxf", ".zip"}
                            Try
                                File.Delete(Path.Combine(RunFolder, id & suffix))
                            Catch ex As Exception
3427: Dim errorText As String = id & ": cleanup: line " & CStr(Erl()) & ": " & SafeError(ex)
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
3449: Dim arc10, arc6, arc8, axial18, axial6, axis12, axis7, axisline11, axisline6, bend18, bend21, bend34, chamfer14, chamfer15, chamfer16, circle10, circle14, circle15, circle16, circle4, circle5, componentmodel10, componentmodel12, componentmodel13, componentmodel15, componentmodel16, componentmodel19, componentmodel20, componentmodel22, componentmodel23, componentmodel6, componentmodel7, componentmodel9, corner13, diagnostic13, diagnostic16, dimension11, dimension12, dimension13, dimension14, dimension15, dimension16, dimension17, dimension18, dimension19, dimension20, dimension21, dimension22, dimension24, dimension25, dimension28, dimension29, dimension5, dimension6, dimension7, dimension8, dimension9, edge10, edge12, edge13, edge14, edge15, edge16, edge23, edge26, edge27, edge28, edge29, edge7, extent13, face10, face11, face12, face13, face14, face15, face16, face17, face19, face20, face21, face22, face23, face24, face7, face8, face9, feature10, feature12, feature14, feature16, feature18, feature19, feature20, feature22, feature24, feature25, feature27, feature31, feature7, feature8, feature9, filename1, filename13, filename2, filename4, filename5, flange14, flange17, ground15, ground3, ground4, ground5, ground6, hem17, hole16, hole19, hole20, hole24, hole26, holedata15, holedata18, holedata19, holedata23, holedata25, line10, line11, line12, line13, line14, line15, line16, line17, line18, line19, line20, line21, line22, line23, line24, line25, line26, line27, line4, line5, line6, line7, line8, line9, mirror20, mirror27, mirror28, mirror33, model, occurrence14, occurrence2, occurrence3, occurrence4, occurrence5, occurrence6, path1, pattern19, pattern22, pattern23, plane1, plane10, plane11, plane12, plane13, plane14, plane15, plane16, plane17, plane18, plane19, plane2, plane20, plane21, plane22, plane24, plane25, plane26, plane27, plane3, plane32, plane4, plane5, point13, point16, point17, point21, point23, profile12, profile13, profile14, profile15, profile16, profile17, profile19, profile20, profile22, profile23, profile3, profile4, profile7, ps11, ps12, ps13, ps14, ps15, ps16, ps18, ps19, ps2, ps21, ps22, ps3, ps6, rebend20, rebend33, reference11, reference12, reference14, reference15, reference17, reference18, reference21, reference22, reference24, reference25, reference8, reference9, relation12, relation13, relation14, relation19, relation25, relation26, relation7, round13, round14, round15, round16, round17, round30, spline4, surface21, thinwall13, unbend16, validation10, validation12, validation14, validation16, validation17, validation18, validation20, validation21, validation22, validation23, validation24, validation26, validation30, validation5, validation6, validation7, validation8, vertex14, vertex15, volume11, volume12, volume13, volume14, volume15, volume16, volume17, volume18, volume19, volume20, volume21, volume22, volume23, volume24, volume25, volume26, volume27, volume28, volume29, volume31, volume32, volume34, volume35, volume6, volume7, volume8, volume9, width114, width215 As Object
3450: Dim array1, array10, array100, array101, array102, array103, array104, array105, array106, array107, array108, array109, array11, array110, array111, array112, array113, array114, array115, array116, array117, array118, array119, array12, array120, array121, array122, array123, array124, array125, array126, array127, array128, array129, array13, array130, array131, array132, array133, array134, array135, array136, array137, array138, array139, array14, array140, array141, array142, array143, array144, array145, array146, array147, array148, array149, array15, array150, array151, array152, array153, array154, array155, array156, array157, array158, array159, array16, array160, array161, array162, array163, array164, array165, array166, array167, array168, array169, array17, array170, array171, array172, array173, array174, array175, array176, array177, array178, array179, array18, array180, array181, array182, array183, array184, array185, array186, array187, array188, array189, array19, array190, array191, array192, array193, array194, array195, array196, array197, array198, array199, array2, array20, array200, array201, array202, array203, array204, array205, array206, array207, array208, array209, array21, array210, array211, array212, array213, array214, array215, array216, array217, array218, array219, array22, array220, array221, array222, array223, array224, array225, array226, array227, array228, array229, array23, array230, array231, array232, array233, array234, array235, array236, array237, array238, array239, array24, array240, array241, array242, array243, array244, array245, array246, array247, array248, array249, array25, array250, array251, array252, array253, array254, array255, array256, array257, array258, array259, array26, array260, array261, array262, array263, array264, array265, array266, array267, array268, array269, array27, array270, array271, array272, array273, array274, array275, array276, array277, array278, array279, array28, array280, array281, array282, array283, array284, array285, array286, array287, array288, array289, array29, array290, array291, array292, array293, array294, array295, array296, array297, array298, array299, array3, array30, array300, array301, array302, array303, array304, array305, array306, array307, array308, array309, array31, array310, array311, array312, array313, array314, array315, array316, array317, array318, array319, array32, array320, array321, array322, array323, array324, array325, array326, array327, array328, array329, array33, array330, array331, array332, array333, array334, array335, array34, array35, array36, array37, array38, array39, array4, array40, array41, array42, array43, array44, array45, array46, array47, array48, array49, array5, array50, array51, array52, array53, array54, array55, array56, array57, array58, array59, array6, array60, array61, array62, array63, array64, array65, array66, array67, array68, array69, array7, array70, array71, array72, array73, array74, array75, array76, array77, array78, array79, array8, array80, array81, array82, array83, array84, array85, array86, array87, array88, array89, array9, array90, array91, array92, array93, array94, array95, array96, array97, array98, array99 As Array
        Try
        flangeDiagnosticText = ""
        jointRecords.Clear()
        Select Case id
            Case "P01a"
3456: stepName = "helpers.BasePlane"
3457: plane1 = BasePlane(doc, "XY")
3458: stepName = "doc.ProfileSets.Add"
3459: ps2 = doc.ProfileSets.Add()
3460: stepName = "ps2.Profiles.Add"
3461: profile3 = ps2.Profiles.Add(plane1)
3462: stepName = "profile3.Lines2d.AddBy2Points"
3463: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
3464: stepName = "profile3.Lines2d.AddBy2Points"
3465: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
3466: stepName = "profile3.Lines2d.AddBy2Points"
3467: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
3468: stepName = "profile3.Lines2d.AddBy2Points"
3469: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
3470: stepName = "profile3.Relations2d.AddKeypoint"
3471: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
3472: stepName = "profile3.Relations2d.AddKeypoint"
3473: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
3474: stepName = "profile3.Relations2d.AddKeypoint"
3475: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
3476: stepName = "profile3.Relations2d.AddKeypoint"
3477: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
3478: stepName = "profile3.Relations2d.AddFix"
3479: profile3.Relations2d.AddFix(line4)
3480: stepName = "profile3.Relations2d.AddFix"
3481: profile3.Relations2d.AddFix(line6)
3482: stepName = "profile3.Dimensions.Constraint"
3483: profile3.Dimensions.Constraint = False
3484: stepName = "profile3.Dimensions.AddLength"
3485: dimension8 = profile3.Dimensions.AddLength(line4)
3486: stepName = "profile3.Dimensions.AddLength"
3487: dimension9 = profile3.Dimensions.AddLength(line5)
3488: stepName = "profile3.End"
3489: validation10 = profile3.[End](12)
3490: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
3491: stepName = "profile3.Visible"
3492: profile3.Visible = False
3493: stepName = "helpers.BodyVolume"
3494: volume11 = BodyVolume(doc)
3495: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
3496: array1 = TypedArray("Profile", New Object() {profile3})
3497: model = doc.Models.AddFiniteExtrudedProtrusion(1, array1, PlaneSide(plane1, 2, 2), 0.01)
3498: stepName = "helpers.CheckFeature"
3499: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
3500: stepName = "model.ExtrudedProtrusions.Item"
3501: feature12 = model.ExtrudedProtrusions.Item(1)
            Case "P01b"
3503: stepName = "helpers.BasePlane"
3504: plane1 = BasePlane(doc, "XY")
3505: stepName = "doc.ProfileSets.Add"
3506: ps2 = doc.ProfileSets.Add()
3507: stepName = "ps2.Profiles.Add"
3508: profile3 = ps2.Profiles.Add(plane1)
3509: stepName = "profile3.Lines2d.AddBy2Points"
3510: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
3511: stepName = "profile3.Lines2d.AddBy2Points"
3512: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
3513: stepName = "profile3.Lines2d.AddBy2Points"
3514: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
3515: stepName = "profile3.Lines2d.AddBy2Points"
3516: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
3517: stepName = "profile3.Relations2d.AddKeypoint"
3518: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
3519: stepName = "profile3.Relations2d.AddKeypoint"
3520: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
3521: stepName = "profile3.Relations2d.AddKeypoint"
3522: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
3523: stepName = "profile3.Relations2d.AddKeypoint"
3524: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
3525: stepName = "profile3.Relations2d.AddFix"
3526: profile3.Relations2d.AddFix(line4)
3527: stepName = "profile3.Relations2d.AddFix"
3528: profile3.Relations2d.AddFix(line6)
3529: stepName = "profile3.Dimensions.Constraint"
3530: profile3.Dimensions.Constraint = False
3531: stepName = "profile3.Dimensions.AddLength"
3532: dimension8 = profile3.Dimensions.AddLength(line4)
3533: stepName = "profile3.Dimensions.AddLength"
3534: dimension9 = profile3.Dimensions.AddLength(line5)
3535: stepName = "profile3.End"
3536: validation10 = profile3.[End](12)
3537: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
3538: stepName = "profile3.Visible"
3539: profile3.Visible = False
3540: stepName = "helpers.BodyVolume"
3541: volume11 = BodyVolume(doc)
3542: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
3543: array2 = TypedArray("Profile", New Object() {profile3})
3544: model = doc.Models.AddFiniteExtrudedProtrusion(1, array2, PlaneSide(plane1, 2, 2), 0.012)
3545: stepName = "helpers.CheckFeature"
3546: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
3547: stepName = "model.ExtrudedProtrusions.Item"
3548: feature12 = model.ExtrudedProtrusions.Item(1)
            Case "P02a"
3550: stepName = "helpers.BasePlane"
3551: plane1 = BasePlane(doc, "XZ")
3552: stepName = "doc.ProfileSets.Add"
3553: ps2 = doc.ProfileSets.Add()
3554: stepName = "ps2.Profiles.Add"
3555: profile3 = ps2.Profiles.Add(plane1)
3556: stepName = "profile3.Lines2d.AddBy2Points"
3557: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1))
3558: stepName = "profile3.Lines2d.AddBy2Points"
3559: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.04, 0), Coordinate(profile3, 0.03, 0.0, 0.04, 1))
3560: stepName = "profile3.Lines2d.AddBy2Points"
3561: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.0, 0.04, 0), Coordinate(profile3, 0.03, 0.0, 0.04, 1), Coordinate(profile3, 0.02, 0.0, 0.04, 0), Coordinate(profile3, 0.02, 0.0, 0.04, 1))
3562: stepName = "profile3.Lines2d.AddBy2Points"
3563: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.0, 0.04, 0), Coordinate(profile3, 0.02, 0.0, 0.04, 1), Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1))
3564: stepName = "profile3.Relations2d.AddKeypoint"
3565: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
3566: stepName = "profile3.Relations2d.AddKeypoint"
3567: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
3568: stepName = "profile3.Relations2d.AddKeypoint"
3569: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
3570: stepName = "profile3.Relations2d.AddKeypoint"
3571: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
3572: stepName = "profile3.Relations2d.AddFix"
3573: profile3.Relations2d.AddFix(line4)
3574: stepName = "profile3.Relations2d.AddFix"
3575: profile3.Relations2d.AddFix(line6)
3576: stepName = "profile3.Dimensions.Constraint"
3577: profile3.Dimensions.Constraint = False
3578: stepName = "profile3.Dimensions.AddLength"
3579: dimension8 = profile3.Dimensions.AddLength(line4)
3580: stepName = "profile3.Dimensions.AddLength"
3581: dimension9 = profile3.Dimensions.AddLength(line5)
3582: stepName = "profile3.End"
3583: validation10 = profile3.[End](12)
3584: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
3585: stepName = "profile3.Visible"
3586: profile3.Visible = False
3587: stepName = "profile3.Lines2d.AddBy2Points"
3588: axisline11 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.1, 0), Coordinate(profile3, 0.0, 0.0, 0.1, 1))
3589: stepName = "profile3.SetAxisOfRevolution"
3590: axis12 = profile3.SetAxisOfRevolution(axisline11)
3591: stepName = "helpers.BodyVolume"
3592: volume13 = BodyVolume(doc)
3593: stepName = "doc.Models.AddFiniteRevolvedProtrusion"
3594: array3 = TypedArray("Profile", New Object() {profile3})
3595: model = doc.Models.AddFiniteRevolvedProtrusion(1, array3, axis12, 2, 6.283185307179586)
3596: stepName = "helpers.CheckFeature"
3597: CheckFeature(doc, model, volume13, "add", "doc.Models.AddFiniteRevolvedProtrusion", True)
3598: stepName = "model.RevolvedProtrusions.Item"
3599: feature14 = model.RevolvedProtrusions.Item(1)
            Case "P02b"
3601: stepName = "helpers.BasePlane"
3602: plane1 = BasePlane(doc, "XZ")
3603: stepName = "doc.ProfileSets.Add"
3604: ps2 = doc.ProfileSets.Add()
3605: stepName = "ps2.Profiles.Add"
3606: profile3 = ps2.Profiles.Add(plane1)
3607: stepName = "profile3.Lines2d.AddBy2Points"
3608: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1))
3609: stepName = "profile3.Lines2d.AddBy2Points"
3610: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.04, 0), Coordinate(profile3, 0.03, 0.0, 0.04, 1))
3611: stepName = "profile3.Lines2d.AddBy2Points"
3612: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.0, 0.04, 0), Coordinate(profile3, 0.03, 0.0, 0.04, 1), Coordinate(profile3, 0.02, 0.0, 0.04, 0), Coordinate(profile3, 0.02, 0.0, 0.04, 1))
3613: stepName = "profile3.Lines2d.AddBy2Points"
3614: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.0, 0.04, 0), Coordinate(profile3, 0.02, 0.0, 0.04, 1), Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1))
3615: stepName = "profile3.Relations2d.AddKeypoint"
3616: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
3617: stepName = "profile3.Relations2d.AddKeypoint"
3618: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
3619: stepName = "profile3.Relations2d.AddKeypoint"
3620: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
3621: stepName = "profile3.Relations2d.AddKeypoint"
3622: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
3623: stepName = "profile3.Relations2d.AddFix"
3624: profile3.Relations2d.AddFix(line4)
3625: stepName = "profile3.Relations2d.AddFix"
3626: profile3.Relations2d.AddFix(line6)
3627: stepName = "profile3.Dimensions.Constraint"
3628: profile3.Dimensions.Constraint = False
3629: stepName = "profile3.Dimensions.AddLength"
3630: dimension8 = profile3.Dimensions.AddLength(line4)
3631: stepName = "profile3.Dimensions.AddLength"
3632: dimension9 = profile3.Dimensions.AddLength(line5)
3633: stepName = "profile3.End"
3634: validation10 = profile3.[End](12)
3635: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
3636: stepName = "profile3.Visible"
3637: profile3.Visible = False
3638: stepName = "profile3.Lines2d.AddBy2Points"
3639: axisline11 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.1, 0), Coordinate(profile3, 0.0, 0.0, 0.1, 1))
3640: stepName = "profile3.SetAxisOfRevolution"
3641: axis12 = profile3.SetAxisOfRevolution(axisline11)
3642: stepName = "helpers.BodyVolume"
3643: volume13 = BodyVolume(doc)
3644: stepName = "doc.Models.AddFiniteRevolvedProtrusion"
3645: array4 = TypedArray("Profile", New Object() {profile3})
3646: model = doc.Models.AddFiniteRevolvedProtrusion(1, array4, axis12, 2, 4.71238898038469)
3647: stepName = "helpers.CheckFeature"
3648: CheckFeature(doc, model, volume13, "add", "doc.Models.AddFiniteRevolvedProtrusion", True)
3649: stepName = "model.RevolvedProtrusions.Item"
3650: feature14 = model.RevolvedProtrusions.Item(1)
            Case "P03a"
3652: stepName = "helpers.BasePlane"
3653: plane1 = BasePlane(doc, "XY")
3654: stepName = "doc.ProfileSets.Add"
3655: ps2 = doc.ProfileSets.Add()
3656: stepName = "ps2.Profiles.Add"
3657: profile3 = ps2.Profiles.Add(plane1)
3658: stepName = "profile3.Lines2d.AddBy2Points"
3659: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
3660: stepName = "profile3.Lines2d.AddBy2Points"
3661: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
3662: stepName = "profile3.Lines2d.AddBy2Points"
3663: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
3664: stepName = "profile3.Lines2d.AddBy2Points"
3665: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
3666: stepName = "profile3.Relations2d.AddKeypoint"
3667: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
3668: stepName = "profile3.Relations2d.AddKeypoint"
3669: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
3670: stepName = "profile3.Relations2d.AddKeypoint"
3671: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
3672: stepName = "profile3.Relations2d.AddKeypoint"
3673: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
3674: stepName = "profile3.Relations2d.AddFix"
3675: profile3.Relations2d.AddFix(line4)
3676: stepName = "profile3.Relations2d.AddFix"
3677: profile3.Relations2d.AddFix(line6)
3678: stepName = "profile3.Dimensions.Constraint"
3679: profile3.Dimensions.Constraint = False
3680: stepName = "profile3.Dimensions.AddLength"
3681: dimension8 = profile3.Dimensions.AddLength(line4)
3682: stepName = "profile3.Dimensions.AddLength"
3683: dimension9 = profile3.Dimensions.AddLength(line5)
3684: stepName = "profile3.End"
3685: validation10 = profile3.[End](12)
3686: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
3687: stepName = "profile3.Visible"
3688: profile3.Visible = False
3689: stepName = "helpers.BodyVolume"
3690: volume11 = BodyVolume(doc)
3691: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
3692: array5 = TypedArray("Profile", New Object() {profile3})
3693: model = doc.Models.AddFiniteExtrudedProtrusion(1, array5, PlaneSide(plane1, 2, 2), 0.01)
3694: stepName = "helpers.CheckFeature"
3695: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
3696: stepName = "model.ExtrudedProtrusions.Item"
3697: feature12 = model.ExtrudedProtrusions.Item(1)
3698: stepName = "helpers.FaceAt"
3699: face13 = FaceAt(model, 0.0, 0.0, 0.01, 0, 0, 1)
3700: stepName = "doc.RefPlanes.AddParallelByDistance"
3701: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
3702: stepName = "doc.ProfileSets.Add"
3703: ps15 = doc.ProfileSets.Add()
3704: stepName = "ps15.Profiles.Add"
3705: profile16 = ps15.Profiles.Add(plane14)
3706: stepName = "profile16.Holes2d.Add"
3707: point17 = profile16.Holes2d.Add(Coordinate(profile16, 0.0, 0.0, 0.01, 0), Coordinate(profile16, 0.0, 0.0, 0.01, 1))
3708: stepName = "profile16.End"
3709: validation18 = profile16.[End](1)
3710: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
3711: stepName = "profile16.Visible"
3712: profile16.Visible = False
3713: stepName = "doc.HoleDataCollection.Add"
3714: holedata19 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.005, 0.0, 0.0, 0.0, 0.0, 0)
3715: stepName = "helpers.BodyVolume"
3716: volume21 = BodyVolume(doc)
3717: stepName = "model.Holes.AddThroughAll"
3718: hole20 = model.Holes.AddThroughAll(profile16, 1, holedata19)
3719: stepName = "helpers.CheckFeature"
3720: CheckFeature(doc, hole20, volume21, "change", "model.Holes.AddThroughAll", False)
            Case "P03b"
3722: stepName = "helpers.BasePlane"
3723: plane1 = BasePlane(doc, "XY")
3724: stepName = "doc.ProfileSets.Add"
3725: ps2 = doc.ProfileSets.Add()
3726: stepName = "ps2.Profiles.Add"
3727: profile3 = ps2.Profiles.Add(plane1)
3728: stepName = "profile3.Lines2d.AddBy2Points"
3729: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
3730: stepName = "profile3.Lines2d.AddBy2Points"
3731: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
3732: stepName = "profile3.Lines2d.AddBy2Points"
3733: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
3734: stepName = "profile3.Lines2d.AddBy2Points"
3735: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
3736: stepName = "profile3.Relations2d.AddKeypoint"
3737: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
3738: stepName = "profile3.Relations2d.AddKeypoint"
3739: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
3740: stepName = "profile3.Relations2d.AddKeypoint"
3741: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
3742: stepName = "profile3.Relations2d.AddKeypoint"
3743: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
3744: stepName = "profile3.Relations2d.AddFix"
3745: profile3.Relations2d.AddFix(line4)
3746: stepName = "profile3.Relations2d.AddFix"
3747: profile3.Relations2d.AddFix(line6)
3748: stepName = "profile3.Dimensions.Constraint"
3749: profile3.Dimensions.Constraint = False
3750: stepName = "profile3.Dimensions.AddLength"
3751: dimension8 = profile3.Dimensions.AddLength(line4)
3752: stepName = "profile3.Dimensions.AddLength"
3753: dimension9 = profile3.Dimensions.AddLength(line5)
3754: stepName = "profile3.End"
3755: validation10 = profile3.[End](12)
3756: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
3757: stepName = "profile3.Visible"
3758: profile3.Visible = False
3759: stepName = "helpers.BodyVolume"
3760: volume11 = BodyVolume(doc)
3761: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
3762: array6 = TypedArray("Profile", New Object() {profile3})
3763: model = doc.Models.AddFiniteExtrudedProtrusion(1, array6, PlaneSide(plane1, 2, 2), 0.01)
3764: stepName = "helpers.CheckFeature"
3765: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
3766: stepName = "model.ExtrudedProtrusions.Item"
3767: feature12 = model.ExtrudedProtrusions.Item(1)
3768: stepName = "helpers.FaceAt"
3769: face13 = FaceAt(model, 0.0, 0.0, 0.01, 0, 0, 1)
3770: stepName = "doc.RefPlanes.AddParallelByDistance"
3771: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
3772: stepName = "doc.ProfileSets.Add"
3773: ps15 = doc.ProfileSets.Add()
3774: stepName = "ps15.Profiles.Add"
3775: profile16 = ps15.Profiles.Add(plane14)
3776: stepName = "profile16.Holes2d.Add"
3777: point17 = profile16.Holes2d.Add(Coordinate(profile16, 0.0, 0.0, 0.01, 0), Coordinate(profile16, 0.0, 0.0, 0.01, 1))
3778: stepName = "profile16.End"
3779: validation18 = profile16.[End](1)
3780: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
3781: stepName = "profile16.Visible"
3782: profile16.Visible = False
3783: stepName = "doc.HoleDataCollection.Add"
3784: holedata19 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igCounterboreHole"), 0.005, 0.009, 0.003, 0.0, 0.0, 0)
3785: stepName = "helpers.BodyVolume"
3786: volume21 = BodyVolume(doc)
3787: stepName = "model.Holes.AddThroughAll"
3788: hole20 = model.Holes.AddThroughAll(profile16, 1, holedata19)
3789: stepName = "helpers.CheckFeature"
3790: CheckFeature(doc, hole20, volume21, "change", "model.Holes.AddThroughAll", False)
            Case "P04a"
3792: stepName = "helpers.BasePlane"
3793: plane1 = BasePlane(doc, "XY")
3794: stepName = "doc.ProfileSets.Add"
3795: ps2 = doc.ProfileSets.Add()
3796: stepName = "ps2.Profiles.Add"
3797: profile3 = ps2.Profiles.Add(plane1)
3798: stepName = "profile3.Lines2d.AddBy2Points"
3799: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
3800: stepName = "profile3.Lines2d.AddBy2Points"
3801: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
3802: stepName = "profile3.Lines2d.AddBy2Points"
3803: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
3804: stepName = "profile3.Lines2d.AddBy2Points"
3805: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
3806: stepName = "profile3.Relations2d.AddKeypoint"
3807: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
3808: stepName = "profile3.Relations2d.AddKeypoint"
3809: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
3810: stepName = "profile3.Relations2d.AddKeypoint"
3811: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
3812: stepName = "profile3.Relations2d.AddKeypoint"
3813: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
3814: stepName = "profile3.Relations2d.AddFix"
3815: profile3.Relations2d.AddFix(line4)
3816: stepName = "profile3.Relations2d.AddFix"
3817: profile3.Relations2d.AddFix(line6)
3818: stepName = "profile3.Dimensions.Constraint"
3819: profile3.Dimensions.Constraint = False
3820: stepName = "profile3.Dimensions.AddLength"
3821: dimension8 = profile3.Dimensions.AddLength(line4)
3822: stepName = "profile3.Dimensions.AddLength"
3823: dimension9 = profile3.Dimensions.AddLength(line5)
3824: stepName = "profile3.End"
3825: validation10 = profile3.[End](12)
3826: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
3827: stepName = "profile3.Visible"
3828: profile3.Visible = False
3829: stepName = "helpers.BodyVolume"
3830: volume11 = BodyVolume(doc)
3831: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
3832: array7 = TypedArray("Profile", New Object() {profile3})
3833: model = doc.Models.AddFiniteExtrudedProtrusion(1, array7, PlaneSide(plane1, 2, 2), 0.01)
3834: stepName = "helpers.CheckFeature"
3835: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
3836: stepName = "model.ExtrudedProtrusions.Item"
3837: feature12 = model.ExtrudedProtrusions.Item(1)
3838: stepName = "helpers.EdgeAt"
3839: edge13 = EdgeAt(model, 0.01, 0.015, 0.005, 2)
3840: stepName = "helpers.BodyVolume"
3841: volume15 = BodyVolume(doc)
3842: stepName = "model.Rounds.Add"
3843: array8 = TypedArray("Edge", New Object() {edge13})
3844: array9 = TypedArray("Double", New Object() {0.002})
3845: round14 = model.Rounds.Add(1, array8, array9)
3846: stepName = "helpers.CheckFeature"
3847: CheckFeature(doc, round14, volume15, "change", "model.Rounds.Add", False)
            Case "P04b"
3849: stepName = "helpers.BasePlane"
3850: plane1 = BasePlane(doc, "XY")
3851: stepName = "doc.ProfileSets.Add"
3852: ps2 = doc.ProfileSets.Add()
3853: stepName = "ps2.Profiles.Add"
3854: profile3 = ps2.Profiles.Add(plane1)
3855: stepName = "profile3.Lines2d.AddBy2Points"
3856: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
3857: stepName = "profile3.Lines2d.AddBy2Points"
3858: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
3859: stepName = "profile3.Lines2d.AddBy2Points"
3860: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
3861: stepName = "profile3.Lines2d.AddBy2Points"
3862: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
3863: stepName = "profile3.Relations2d.AddKeypoint"
3864: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
3865: stepName = "profile3.Relations2d.AddKeypoint"
3866: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
3867: stepName = "profile3.Relations2d.AddKeypoint"
3868: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
3869: stepName = "profile3.Relations2d.AddKeypoint"
3870: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
3871: stepName = "profile3.Relations2d.AddFix"
3872: profile3.Relations2d.AddFix(line4)
3873: stepName = "profile3.Relations2d.AddFix"
3874: profile3.Relations2d.AddFix(line6)
3875: stepName = "profile3.Dimensions.Constraint"
3876: profile3.Dimensions.Constraint = False
3877: stepName = "profile3.Dimensions.AddLength"
3878: dimension8 = profile3.Dimensions.AddLength(line4)
3879: stepName = "profile3.Dimensions.AddLength"
3880: dimension9 = profile3.Dimensions.AddLength(line5)
3881: stepName = "profile3.End"
3882: validation10 = profile3.[End](12)
3883: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
3884: stepName = "profile3.Visible"
3885: profile3.Visible = False
3886: stepName = "helpers.BodyVolume"
3887: volume11 = BodyVolume(doc)
3888: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
3889: array10 = TypedArray("Profile", New Object() {profile3})
3890: model = doc.Models.AddFiniteExtrudedProtrusion(1, array10, PlaneSide(plane1, 2, 2), 0.01)
3891: stepName = "helpers.CheckFeature"
3892: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
3893: stepName = "model.ExtrudedProtrusions.Item"
3894: feature12 = model.ExtrudedProtrusions.Item(1)
3895: stepName = "helpers.EdgeAt"
3896: edge13 = EdgeAt(model, 0.01, 0.015, 0.005, 2)
3897: stepName = "helpers.BodyVolume"
3898: volume15 = BodyVolume(doc)
3899: stepName = "model.Rounds.Add"
3900: array11 = TypedArray("Edge", New Object() {edge13})
3901: array12 = TypedArray("Double", New Object() {0.003})
3902: round14 = model.Rounds.Add(1, array11, array12)
3903: stepName = "helpers.CheckFeature"
3904: CheckFeature(doc, round14, volume15, "change", "model.Rounds.Add", False)
            Case "P04c"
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
3946: array13 = TypedArray("Profile", New Object() {profile3})
3947: model = doc.Models.AddFiniteExtrudedProtrusion(1, array13, PlaneSide(plane1, 2, 2), 0.01)
3948: stepName = "helpers.CheckFeature"
3949: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
3950: stepName = "model.ExtrudedProtrusions.Item"
3951: feature12 = model.ExtrudedProtrusions.Item(1)
3952: stepName = "helpers.EdgeAt"
3953: edge13 = EdgeAt(model, 0.01, 0.015, 0.005, 2)
3954: stepName = "helpers.EdgeAt"
3955: edge14 = EdgeAt(model, -0.01, 0.015, 0.005, 2)
3956: stepName = "helpers.BodyVolume"
3957: volume16 = BodyVolume(doc)
3958: stepName = "model.Rounds.Add"
3959: array14 = TypedArray("Edge", New Object() {edge13, edge14})
3960: array15 = TypedArray("Double", New Object() {0.002, 0.002})
3961: round15 = model.Rounds.Add(2, array14, array15)
3962: stepName = "helpers.CheckFeature"
3963: CheckFeature(doc, round15, volume16, "change", "model.Rounds.Add", False)
            Case "P04d"
3965: stepName = "helpers.BasePlane"
3966: plane1 = BasePlane(doc, "XY")
3967: stepName = "doc.ProfileSets.Add"
3968: ps2 = doc.ProfileSets.Add()
3969: stepName = "ps2.Profiles.Add"
3970: profile3 = ps2.Profiles.Add(plane1)
3971: stepName = "profile3.Lines2d.AddBy2Points"
3972: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
3973: stepName = "profile3.Lines2d.AddBy2Points"
3974: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
3975: stepName = "profile3.Lines2d.AddBy2Points"
3976: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
3977: stepName = "profile3.Lines2d.AddBy2Points"
3978: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
3979: stepName = "profile3.Relations2d.AddKeypoint"
3980: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
3981: stepName = "profile3.Relations2d.AddKeypoint"
3982: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
3983: stepName = "profile3.Relations2d.AddKeypoint"
3984: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
3985: stepName = "profile3.Relations2d.AddKeypoint"
3986: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
3987: stepName = "profile3.Relations2d.AddFix"
3988: profile3.Relations2d.AddFix(line4)
3989: stepName = "profile3.Relations2d.AddFix"
3990: profile3.Relations2d.AddFix(line6)
3991: stepName = "profile3.Dimensions.Constraint"
3992: profile3.Dimensions.Constraint = False
3993: stepName = "profile3.Dimensions.AddLength"
3994: dimension8 = profile3.Dimensions.AddLength(line4)
3995: stepName = "profile3.Dimensions.AddLength"
3996: dimension9 = profile3.Dimensions.AddLength(line5)
3997: stepName = "profile3.End"
3998: validation10 = profile3.[End](12)
3999: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
4000: stepName = "profile3.Visible"
4001: profile3.Visible = False
4002: stepName = "helpers.BodyVolume"
4003: volume11 = BodyVolume(doc)
4004: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
4005: array16 = TypedArray("Profile", New Object() {profile3})
4006: model = doc.Models.AddFiniteExtrudedProtrusion(1, array16, PlaneSide(plane1, 2, 2), 0.01)
4007: stepName = "helpers.CheckFeature"
4008: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
4009: stepName = "model.ExtrudedProtrusions.Item"
4010: feature12 = model.ExtrudedProtrusions.Item(1)
4011: stepName = "helpers.EdgeAt"
4012: edge13 = EdgeAt(model, 0.01, 0.015, 0.005, 2)
4013: stepName = "helpers.VertexAt"
4014: vertex14 = VertexAt(edge13, 0.01, 0.015, 0.0)
4015: stepName = "helpers.VertexAt"
4016: vertex15 = VertexAt(edge13, 0.01, 0.015, 0.01)
4017: stepName = "helpers.BodyVolume"
4018: volume17 = BodyVolume(doc)
4019: stepName = "model.Rounds.AddVariable"
4020: array17 = TypedArray("Edge", New Object() {edge13})
4021: array18 = TypedArray("Vertex", New Object() {vertex14, vertex15})
4022: array19 = TypedArray("Double", New Object() {0.001, 0.003})
4023: round16 = model.Rounds.AddVariable(1, array17, 2, array18, array19)
4024: stepName = "helpers.CheckFeature"
4025: CheckFeature(doc, round16, volume17, "change", "model.Rounds.AddVariable", False)
            Case "P04e"
4027: stepName = "helpers.BasePlane"
4028: plane1 = BasePlane(doc, "XY")
4029: stepName = "doc.ProfileSets.Add"
4030: ps2 = doc.ProfileSets.Add()
4031: stepName = "ps2.Profiles.Add"
4032: profile3 = ps2.Profiles.Add(plane1)
4033: stepName = "profile3.Lines2d.AddBy2Points"
4034: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
4035: stepName = "profile3.Lines2d.AddBy2Points"
4036: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
4037: stepName = "profile3.Lines2d.AddBy2Points"
4038: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
4039: stepName = "profile3.Lines2d.AddBy2Points"
4040: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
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
4064: stepName = "helpers.BodyVolume"
4065: volume11 = BodyVolume(doc)
4066: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
4067: array20 = TypedArray("Profile", New Object() {profile3})
4068: model = doc.Models.AddFiniteExtrudedProtrusion(1, array20, PlaneSide(plane1, 2, 2), 0.01)
4069: stepName = "helpers.CheckFeature"
4070: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
4071: stepName = "model.ExtrudedProtrusions.Item"
4072: feature12 = model.ExtrudedProtrusions.Item(1)
4073: stepName = "helpers.EdgeAt"
4074: edge13 = EdgeAt(model, 0.01, 0.015, 0.005, 2)
4075: stepName = "helpers.VertexAt"
4076: vertex14 = VertexAt(edge13, 0.01, 0.015, 0.0)
4077: stepName = "helpers.VertexAt"
4078: vertex15 = VertexAt(edge13, 0.01, 0.015, 0.01)
4079: stepName = "helpers.BodyVolume"
4080: volume17 = BodyVolume(doc)
4081: stepName = "model.Rounds.AddVariable"
4082: array21 = TypedArray("Edge", New Object() {edge13})
4083: array22 = TypedArray("Vertex", New Object() {vertex14, vertex15})
4084: array23 = TypedArray("Double", New Object() {0.003, 0.001})
4085: round16 = model.Rounds.AddVariable(1, array21, 2, array22, array23)
4086: stepName = "helpers.CheckFeature"
4087: CheckFeature(doc, round16, volume17, "change", "model.Rounds.AddVariable", False)
            Case "P05a"
4089: stepName = "helpers.BasePlane"
4090: plane1 = BasePlane(doc, "XY")
4091: stepName = "doc.ProfileSets.Add"
4092: ps2 = doc.ProfileSets.Add()
4093: stepName = "ps2.Profiles.Add"
4094: profile3 = ps2.Profiles.Add(plane1)
4095: stepName = "profile3.Lines2d.AddBy2Points"
4096: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
4097: stepName = "profile3.Lines2d.AddBy2Points"
4098: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
4099: stepName = "profile3.Lines2d.AddBy2Points"
4100: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
4101: stepName = "profile3.Lines2d.AddBy2Points"
4102: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
4103: stepName = "profile3.Relations2d.AddKeypoint"
4104: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
4105: stepName = "profile3.Relations2d.AddKeypoint"
4106: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
4107: stepName = "profile3.Relations2d.AddKeypoint"
4108: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
4109: stepName = "profile3.Relations2d.AddKeypoint"
4110: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
4111: stepName = "profile3.Relations2d.AddFix"
4112: profile3.Relations2d.AddFix(line4)
4113: stepName = "profile3.Relations2d.AddFix"
4114: profile3.Relations2d.AddFix(line6)
4115: stepName = "profile3.Dimensions.Constraint"
4116: profile3.Dimensions.Constraint = False
4117: stepName = "profile3.Dimensions.AddLength"
4118: dimension8 = profile3.Dimensions.AddLength(line4)
4119: stepName = "profile3.Dimensions.AddLength"
4120: dimension9 = profile3.Dimensions.AddLength(line5)
4121: stepName = "profile3.End"
4122: validation10 = profile3.[End](12)
4123: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
4124: stepName = "profile3.Visible"
4125: profile3.Visible = False
4126: stepName = "helpers.BodyVolume"
4127: volume11 = BodyVolume(doc)
4128: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
4129: array24 = TypedArray("Profile", New Object() {profile3})
4130: model = doc.Models.AddFiniteExtrudedProtrusion(1, array24, PlaneSide(plane1, 2, 2), 0.01)
4131: stepName = "helpers.CheckFeature"
4132: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
4133: stepName = "model.ExtrudedProtrusions.Item"
4134: feature12 = model.ExtrudedProtrusions.Item(1)
4135: stepName = "helpers.EdgeAt"
4136: edge13 = EdgeAt(model, 0.0, 0.015, 0.01, 0)
4137: stepName = "helpers.BodyVolume"
4138: volume15 = BodyVolume(doc)
4139: stepName = "model.Chamfers.AddEqualSetback"
4140: array25 = TypedArray("Edge", New Object() {edge13})
4141: chamfer14 = model.Chamfers.AddEqualSetback(1, array25, 0.001)
4142: stepName = "helpers.CheckFeature"
4143: CheckFeature(doc, chamfer14, volume15, "change", "model.Chamfers.AddEqualSetback", False)
            Case "P05b"
4145: stepName = "helpers.BasePlane"
4146: plane1 = BasePlane(doc, "XY")
4147: stepName = "doc.ProfileSets.Add"
4148: ps2 = doc.ProfileSets.Add()
4149: stepName = "ps2.Profiles.Add"
4150: profile3 = ps2.Profiles.Add(plane1)
4151: stepName = "profile3.Lines2d.AddBy2Points"
4152: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
4153: stepName = "profile3.Lines2d.AddBy2Points"
4154: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
4155: stepName = "profile3.Lines2d.AddBy2Points"
4156: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
4157: stepName = "profile3.Lines2d.AddBy2Points"
4158: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
4159: stepName = "profile3.Relations2d.AddKeypoint"
4160: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
4161: stepName = "profile3.Relations2d.AddKeypoint"
4162: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
4163: stepName = "profile3.Relations2d.AddKeypoint"
4164: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
4165: stepName = "profile3.Relations2d.AddKeypoint"
4166: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
4167: stepName = "profile3.Relations2d.AddFix"
4168: profile3.Relations2d.AddFix(line4)
4169: stepName = "profile3.Relations2d.AddFix"
4170: profile3.Relations2d.AddFix(line6)
4171: stepName = "profile3.Dimensions.Constraint"
4172: profile3.Dimensions.Constraint = False
4173: stepName = "profile3.Dimensions.AddLength"
4174: dimension8 = profile3.Dimensions.AddLength(line4)
4175: stepName = "profile3.Dimensions.AddLength"
4176: dimension9 = profile3.Dimensions.AddLength(line5)
4177: stepName = "profile3.End"
4178: validation10 = profile3.[End](12)
4179: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
4180: stepName = "profile3.Visible"
4181: profile3.Visible = False
4182: stepName = "helpers.BodyVolume"
4183: volume11 = BodyVolume(doc)
4184: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
4185: array26 = TypedArray("Profile", New Object() {profile3})
4186: model = doc.Models.AddFiniteExtrudedProtrusion(1, array26, PlaneSide(plane1, 2, 2), 0.01)
4187: stepName = "helpers.CheckFeature"
4188: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
4189: stepName = "model.ExtrudedProtrusions.Item"
4190: feature12 = model.ExtrudedProtrusions.Item(1)
4191: stepName = "helpers.EdgeAt"
4192: edge13 = EdgeAt(model, 0.0, 0.015, 0.01, 0)
4193: stepName = "helpers.BodyVolume"
4194: volume15 = BodyVolume(doc)
4195: stepName = "model.Chamfers.AddEqualSetback"
4196: array27 = TypedArray("Edge", New Object() {edge13})
4197: chamfer14 = model.Chamfers.AddEqualSetback(1, array27, 0.0015)
4198: stepName = "helpers.CheckFeature"
4199: CheckFeature(doc, chamfer14, volume15, "change", "model.Chamfers.AddEqualSetback", False)
            Case "P05c"
4201: stepName = "helpers.BasePlane"
4202: plane1 = BasePlane(doc, "XY")
4203: stepName = "doc.ProfileSets.Add"
4204: ps2 = doc.ProfileSets.Add()
4205: stepName = "ps2.Profiles.Add"
4206: profile3 = ps2.Profiles.Add(plane1)
4207: stepName = "profile3.Lines2d.AddBy2Points"
4208: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
4209: stepName = "profile3.Lines2d.AddBy2Points"
4210: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
4211: stepName = "profile3.Lines2d.AddBy2Points"
4212: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
4213: stepName = "profile3.Lines2d.AddBy2Points"
4214: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
4215: stepName = "profile3.Relations2d.AddKeypoint"
4216: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
4217: stepName = "profile3.Relations2d.AddKeypoint"
4218: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
4219: stepName = "profile3.Relations2d.AddKeypoint"
4220: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
4221: stepName = "profile3.Relations2d.AddKeypoint"
4222: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
4223: stepName = "profile3.Relations2d.AddFix"
4224: profile3.Relations2d.AddFix(line4)
4225: stepName = "profile3.Relations2d.AddFix"
4226: profile3.Relations2d.AddFix(line6)
4227: stepName = "profile3.Dimensions.Constraint"
4228: profile3.Dimensions.Constraint = False
4229: stepName = "profile3.Dimensions.AddLength"
4230: dimension8 = profile3.Dimensions.AddLength(line4)
4231: stepName = "profile3.Dimensions.AddLength"
4232: dimension9 = profile3.Dimensions.AddLength(line5)
4233: stepName = "profile3.End"
4234: validation10 = profile3.[End](12)
4235: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
4236: stepName = "profile3.Visible"
4237: profile3.Visible = False
4238: stepName = "helpers.BodyVolume"
4239: volume11 = BodyVolume(doc)
4240: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
4241: array28 = TypedArray("Profile", New Object() {profile3})
4242: model = doc.Models.AddFiniteExtrudedProtrusion(1, array28, PlaneSide(plane1, 2, 2), 0.01)
4243: stepName = "helpers.CheckFeature"
4244: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
4245: stepName = "model.ExtrudedProtrusions.Item"
4246: feature12 = model.ExtrudedProtrusions.Item(1)
4247: stepName = "helpers.EdgeAt"
4248: edge13 = EdgeAt(model, 0.0, 0.015, 0.01, 0)
4249: stepName = "helpers.ChamferFace"
4250: face14 = ChamferFace(model, edge13, False)
4251: stepName = "helpers.BodyVolume"
4252: volume16 = BodyVolume(doc)
4253: stepName = "model.Chamfers.AddUnequalSetback"
4254: array29 = TypedArray("Edge", New Object() {edge13})
4255: chamfer15 = model.Chamfers.AddUnequalSetback(face14, 1, array29, 0.001, 0.002)
4256: stepName = "helpers.CheckFeature"
4257: CheckFeature(doc, chamfer15, volume16, "change", "model.Chamfers.AddUnequalSetback", False)
            Case "P05d"
4259: stepName = "helpers.BasePlane"
4260: plane1 = BasePlane(doc, "XY")
4261: stepName = "doc.ProfileSets.Add"
4262: ps2 = doc.ProfileSets.Add()
4263: stepName = "ps2.Profiles.Add"
4264: profile3 = ps2.Profiles.Add(plane1)
4265: stepName = "profile3.Lines2d.AddBy2Points"
4266: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
4267: stepName = "profile3.Lines2d.AddBy2Points"
4268: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
4269: stepName = "profile3.Lines2d.AddBy2Points"
4270: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
4271: stepName = "profile3.Lines2d.AddBy2Points"
4272: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
4273: stepName = "profile3.Relations2d.AddKeypoint"
4274: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
4275: stepName = "profile3.Relations2d.AddKeypoint"
4276: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
4277: stepName = "profile3.Relations2d.AddKeypoint"
4278: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
4279: stepName = "profile3.Relations2d.AddKeypoint"
4280: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
4281: stepName = "profile3.Relations2d.AddFix"
4282: profile3.Relations2d.AddFix(line4)
4283: stepName = "profile3.Relations2d.AddFix"
4284: profile3.Relations2d.AddFix(line6)
4285: stepName = "profile3.Dimensions.Constraint"
4286: profile3.Dimensions.Constraint = False
4287: stepName = "profile3.Dimensions.AddLength"
4288: dimension8 = profile3.Dimensions.AddLength(line4)
4289: stepName = "profile3.Dimensions.AddLength"
4290: dimension9 = profile3.Dimensions.AddLength(line5)
4291: stepName = "profile3.End"
4292: validation10 = profile3.[End](12)
4293: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
4294: stepName = "profile3.Visible"
4295: profile3.Visible = False
4296: stepName = "helpers.BodyVolume"
4297: volume11 = BodyVolume(doc)
4298: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
4299: array30 = TypedArray("Profile", New Object() {profile3})
4300: model = doc.Models.AddFiniteExtrudedProtrusion(1, array30, PlaneSide(plane1, 2, 2), 0.01)
4301: stepName = "helpers.CheckFeature"
4302: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
4303: stepName = "model.ExtrudedProtrusions.Item"
4304: feature12 = model.ExtrudedProtrusions.Item(1)
4305: stepName = "helpers.EdgeAt"
4306: edge13 = EdgeAt(model, 0.0, 0.015, 0.01, 0)
4307: stepName = "helpers.ChamferFace"
4308: face14 = ChamferFace(model, edge13, True)
4309: stepName = "helpers.BodyVolume"
4310: volume16 = BodyVolume(doc)
4311: stepName = "model.Chamfers.AddUnequalSetback"
4312: array31 = TypedArray("Edge", New Object() {edge13})
4313: chamfer15 = model.Chamfers.AddUnequalSetback(face14, 1, array31, 0.001, 0.002)
4314: stepName = "helpers.CheckFeature"
4315: CheckFeature(doc, chamfer15, volume16, "change", "model.Chamfers.AddUnequalSetback", False)
            Case "P05e"
4317: stepName = "helpers.BasePlane"
4318: plane1 = BasePlane(doc, "XY")
4319: stepName = "doc.ProfileSets.Add"
4320: ps2 = doc.ProfileSets.Add()
4321: stepName = "ps2.Profiles.Add"
4322: profile3 = ps2.Profiles.Add(plane1)
4323: stepName = "profile3.Lines2d.AddBy2Points"
4324: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
4325: stepName = "profile3.Lines2d.AddBy2Points"
4326: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
4327: stepName = "profile3.Lines2d.AddBy2Points"
4328: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
4329: stepName = "profile3.Lines2d.AddBy2Points"
4330: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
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
4354: stepName = "helpers.BodyVolume"
4355: volume11 = BodyVolume(doc)
4356: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
4357: array32 = TypedArray("Profile", New Object() {profile3})
4358: model = doc.Models.AddFiniteExtrudedProtrusion(1, array32, PlaneSide(plane1, 2, 2), 0.01)
4359: stepName = "helpers.CheckFeature"
4360: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
4361: stepName = "model.ExtrudedProtrusions.Item"
4362: feature12 = model.ExtrudedProtrusions.Item(1)
4363: stepName = "helpers.EdgeAt"
4364: edge13 = EdgeAt(model, 0.0, 0.015, 0.01, 0)
4365: stepName = "helpers.FaceAt"
4366: face14 = FaceAt(model, 0.0, 0.0, 0.01, 0, 0, 1)
4367: stepName = "helpers.BodyVolume"
4368: volume16 = BodyVolume(doc)
4369: stepName = "model.Chamfers.AddSetbackAngle"
4370: array33 = TypedArray("Edge", New Object() {edge13})
4371: chamfer15 = model.Chamfers.AddSetbackAngle(face14, 1, array33, 0.002, 0.5235987755982988)
4372: stepName = "helpers.CheckFeature"
4373: CheckFeature(doc, chamfer15, volume16, "change", "model.Chamfers.AddSetbackAngle", False)
            Case "P05f"
4375: stepName = "helpers.BasePlane"
4376: plane1 = BasePlane(doc, "XY")
4377: stepName = "doc.ProfileSets.Add"
4378: ps2 = doc.ProfileSets.Add()
4379: stepName = "ps2.Profiles.Add"
4380: profile3 = ps2.Profiles.Add(plane1)
4381: stepName = "profile3.Lines2d.AddBy2Points"
4382: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
4383: stepName = "profile3.Lines2d.AddBy2Points"
4384: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
4385: stepName = "profile3.Lines2d.AddBy2Points"
4386: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
4387: stepName = "profile3.Lines2d.AddBy2Points"
4388: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
4389: stepName = "profile3.Relations2d.AddKeypoint"
4390: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
4391: stepName = "profile3.Relations2d.AddKeypoint"
4392: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
4393: stepName = "profile3.Relations2d.AddKeypoint"
4394: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
4395: stepName = "profile3.Relations2d.AddKeypoint"
4396: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
4397: stepName = "profile3.Relations2d.AddFix"
4398: profile3.Relations2d.AddFix(line4)
4399: stepName = "profile3.Relations2d.AddFix"
4400: profile3.Relations2d.AddFix(line6)
4401: stepName = "profile3.Dimensions.Constraint"
4402: profile3.Dimensions.Constraint = False
4403: stepName = "profile3.Dimensions.AddLength"
4404: dimension8 = profile3.Dimensions.AddLength(line4)
4405: stepName = "profile3.Dimensions.AddLength"
4406: dimension9 = profile3.Dimensions.AddLength(line5)
4407: stepName = "profile3.End"
4408: validation10 = profile3.[End](12)
4409: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
4410: stepName = "profile3.Visible"
4411: profile3.Visible = False
4412: stepName = "helpers.BodyVolume"
4413: volume11 = BodyVolume(doc)
4414: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
4415: array34 = TypedArray("Profile", New Object() {profile3})
4416: model = doc.Models.AddFiniteExtrudedProtrusion(1, array34, PlaneSide(plane1, 2, 2), 0.01)
4417: stepName = "helpers.CheckFeature"
4418: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
4419: stepName = "model.ExtrudedProtrusions.Item"
4420: feature12 = model.ExtrudedProtrusions.Item(1)
4421: stepName = "helpers.EdgeAt"
4422: edge13 = EdgeAt(model, 0.0, 0.015, 0.01, 0)
4423: stepName = "helpers.FaceAt"
4424: face14 = FaceAt(model, 0.0, 0.0, 0.01, 0, 0, 1)
4425: stepName = "helpers.OtherFace"
4426: face15 = OtherFace(model, edge13, face14)
4427: stepName = "helpers.BodyVolume"
4428: volume17 = BodyVolume(doc)
4429: stepName = "model.Chamfers.AddSetbackAngle"
4430: array35 = TypedArray("Edge", New Object() {edge13})
4431: chamfer16 = model.Chamfers.AddSetbackAngle(face15, 1, array35, 0.002, 0.5235987755982988)
4432: stepName = "helpers.CheckFeature"
4433: CheckFeature(doc, chamfer16, volume17, "change", "model.Chamfers.AddSetbackAngle", False)
            Case "P06a"
4435: stepName = "helpers.BasePlane"
4436: plane1 = BasePlane(doc, "XY")
4437: stepName = "doc.ProfileSets.Add"
4438: ps2 = doc.ProfileSets.Add()
4439: stepName = "ps2.Profiles.Add"
4440: profile3 = ps2.Profiles.Add(plane1)
4441: stepName = "profile3.Lines2d.AddBy2Points"
4442: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
4443: stepName = "profile3.Lines2d.AddBy2Points"
4444: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
4445: stepName = "profile3.Lines2d.AddBy2Points"
4446: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
4447: stepName = "profile3.Lines2d.AddBy2Points"
4448: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
4449: stepName = "profile3.Relations2d.AddKeypoint"
4450: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
4451: stepName = "profile3.Relations2d.AddKeypoint"
4452: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
4453: stepName = "profile3.Relations2d.AddKeypoint"
4454: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
4455: stepName = "profile3.Relations2d.AddKeypoint"
4456: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
4457: stepName = "profile3.Relations2d.AddFix"
4458: profile3.Relations2d.AddFix(line4)
4459: stepName = "profile3.Relations2d.AddFix"
4460: profile3.Relations2d.AddFix(line6)
4461: stepName = "profile3.Dimensions.Constraint"
4462: profile3.Dimensions.Constraint = False
4463: stepName = "profile3.Dimensions.AddLength"
4464: dimension8 = profile3.Dimensions.AddLength(line4)
4465: stepName = "profile3.Dimensions.AddLength"
4466: dimension9 = profile3.Dimensions.AddLength(line5)
4467: stepName = "profile3.End"
4468: validation10 = profile3.[End](12)
4469: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
4470: stepName = "profile3.Visible"
4471: profile3.Visible = False
4472: stepName = "helpers.BodyVolume"
4473: volume11 = BodyVolume(doc)
4474: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
4475: array36 = TypedArray("Profile", New Object() {profile3})
4476: model = doc.Models.AddFiniteExtrudedProtrusion(1, array36, PlaneSide(plane1, 2, 2), 0.01)
4477: stepName = "helpers.CheckFeature"
4478: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
4479: stepName = "model.ExtrudedProtrusions.Item"
4480: feature12 = model.ExtrudedProtrusions.Item(1)
4481: stepName = "helpers.FaceAt"
4482: face14 = FaceAt(model, 0.0, 0.0, 0.01, 0, 0, 1)
4483: stepName = "helpers.BodyVolume"
4484: volume15 = BodyVolume(doc)
4485: stepName = "model.Thinwalls.Add"
4486: array37 = TypedArray("Face", New Object() {face14})
4487: thinwall13 = model.Thinwalls.Add(ApiConstant("FeaturePropertyConstants", "igInside"), 0.0015, array37)
4488: stepName = "helpers.CheckFeature"
4489: CheckFeature(doc, thinwall13, volume15, "change", "model.Thinwalls.Add", False)
            Case "P06b"
4491: stepName = "helpers.BasePlane"
4492: plane1 = BasePlane(doc, "XY")
4493: stepName = "doc.ProfileSets.Add"
4494: ps2 = doc.ProfileSets.Add()
4495: stepName = "ps2.Profiles.Add"
4496: profile3 = ps2.Profiles.Add(plane1)
4497: stepName = "profile3.Lines2d.AddBy2Points"
4498: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
4499: stepName = "profile3.Lines2d.AddBy2Points"
4500: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
4501: stepName = "profile3.Lines2d.AddBy2Points"
4502: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
4503: stepName = "profile3.Lines2d.AddBy2Points"
4504: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
4505: stepName = "profile3.Relations2d.AddKeypoint"
4506: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
4507: stepName = "profile3.Relations2d.AddKeypoint"
4508: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
4509: stepName = "profile3.Relations2d.AddKeypoint"
4510: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
4511: stepName = "profile3.Relations2d.AddKeypoint"
4512: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
4513: stepName = "profile3.Relations2d.AddFix"
4514: profile3.Relations2d.AddFix(line4)
4515: stepName = "profile3.Relations2d.AddFix"
4516: profile3.Relations2d.AddFix(line6)
4517: stepName = "profile3.Dimensions.Constraint"
4518: profile3.Dimensions.Constraint = False
4519: stepName = "profile3.Dimensions.AddLength"
4520: dimension8 = profile3.Dimensions.AddLength(line4)
4521: stepName = "profile3.Dimensions.AddLength"
4522: dimension9 = profile3.Dimensions.AddLength(line5)
4523: stepName = "profile3.End"
4524: validation10 = profile3.[End](12)
4525: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
4526: stepName = "profile3.Visible"
4527: profile3.Visible = False
4528: stepName = "helpers.BodyVolume"
4529: volume11 = BodyVolume(doc)
4530: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
4531: array38 = TypedArray("Profile", New Object() {profile3})
4532: model = doc.Models.AddFiniteExtrudedProtrusion(1, array38, PlaneSide(plane1, 2, 2), 0.01)
4533: stepName = "helpers.CheckFeature"
4534: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
4535: stepName = "model.ExtrudedProtrusions.Item"
4536: feature12 = model.ExtrudedProtrusions.Item(1)
4537: stepName = "helpers.FaceAt"
4538: face14 = FaceAt(model, 0.0, 0.0, 0.01, 0, 0, 1)
4539: stepName = "helpers.BodyVolume"
4540: volume15 = BodyVolume(doc)
4541: stepName = "model.Thinwalls.Add"
4542: array39 = TypedArray("Face", New Object() {face14})
4543: thinwall13 = model.Thinwalls.Add(ApiConstant("FeaturePropertyConstants", "igInside"), 0.002, array39)
4544: stepName = "helpers.CheckFeature"
4545: CheckFeature(doc, thinwall13, volume15, "change", "model.Thinwalls.Add", False)
            Case "P07a"
4547: stepName = "helpers.BasePlane"
4548: plane1 = BasePlane(doc, "XY")
4549: stepName = "doc.ProfileSets.Add"
4550: ps2 = doc.ProfileSets.Add()
4551: stepName = "ps2.Profiles.Add"
4552: profile3 = ps2.Profiles.Add(plane1)
4553: stepName = "profile3.Lines2d.AddBy2Points"
4554: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.06, 0.0, 0.0, 0), Coordinate(profile3, 0.06, 0.0, 0.0, 1))
4555: stepName = "profile3.Lines2d.AddBy2Points"
4556: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.06, 0.0, 0.0, 0), Coordinate(profile3, 0.06, 0.0, 0.0, 1), Coordinate(profile3, 0.06, 0.04, 0.0, 0), Coordinate(profile3, 0.06, 0.04, 0.0, 1))
4557: stepName = "profile3.Lines2d.AddBy2Points"
4558: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.06, 0.04, 0.0, 0), Coordinate(profile3, 0.06, 0.04, 0.0, 1), Coordinate(profile3, 0.0, 0.04, 0.0, 0), Coordinate(profile3, 0.0, 0.04, 0.0, 1))
4559: stepName = "profile3.Lines2d.AddBy2Points"
4560: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.04, 0.0, 0), Coordinate(profile3, 0.0, 0.04, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
4561: stepName = "profile3.Relations2d.AddKeypoint"
4562: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
4563: stepName = "profile3.Relations2d.AddKeypoint"
4564: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
4565: stepName = "profile3.Relations2d.AddKeypoint"
4566: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
4567: stepName = "profile3.Relations2d.AddKeypoint"
4568: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
4569: stepName = "profile3.Relations2d.AddFix"
4570: profile3.Relations2d.AddFix(line4)
4571: stepName = "profile3.Relations2d.AddFix"
4572: profile3.Relations2d.AddFix(line6)
4573: stepName = "profile3.Dimensions.Constraint"
4574: profile3.Dimensions.Constraint = False
4575: stepName = "profile3.Dimensions.AddLength"
4576: dimension8 = profile3.Dimensions.AddLength(line4)
4577: stepName = "profile3.Dimensions.AddLength"
4578: dimension9 = profile3.Dimensions.AddLength(line5)
4579: stepName = "profile3.End"
4580: validation10 = profile3.[End](12)
4581: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
4582: stepName = "profile3.Visible"
4583: profile3.Visible = False
4584: stepName = "helpers.BodyVolume"
4585: volume11 = BodyVolume(doc)
4586: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
4587: array40 = TypedArray("Profile", New Object() {profile3})
4588: model = doc.Models.AddFiniteExtrudedProtrusion(1, array40, PlaneSide(plane1, 2, 2), 0.005)
4589: stepName = "helpers.CheckFeature"
4590: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
4591: stepName = "model.ExtrudedProtrusions.Item"
4592: feature12 = model.ExtrudedProtrusions.Item(1)
4593: stepName = "helpers.FaceAt"
4594: face13 = FaceAt(model, 0.005, 0.005, 0.005, 0, 0, 1)
4595: stepName = "doc.RefPlanes.AddParallelByDistance"
4596: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
4597: stepName = "doc.ProfileSets.Add"
4598: ps15 = doc.ProfileSets.Add()
4599: stepName = "ps15.Profiles.Add"
4600: profile16 = ps15.Profiles.Add(plane14)
4601: stepName = "profile16.Holes2d.Add"
4602: point17 = profile16.Holes2d.Add(Coordinate(profile16, 0.005, 0.005, 0.005, 0), Coordinate(profile16, 0.005, 0.005, 0.005, 1))
4603: stepName = "profile16.End"
4604: validation18 = profile16.[End](1)
4605: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
4606: stepName = "profile16.Visible"
4607: profile16.Visible = False
4608: stepName = "doc.HoleDataCollection.Add"
4609: holedata19 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.004, 0.0, 0.0, 0.0, 0.0, 0)
4610: stepName = "helpers.BodyVolume"
4611: volume21 = BodyVolume(doc)
4612: stepName = "model.Holes.AddThroughAll"
4613: hole20 = model.Holes.AddThroughAll(profile16, 1, holedata19)
4614: stepName = "helpers.CheckFeature"
4615: CheckFeature(doc, hole20, volume21, "change", "model.Holes.AddThroughAll", False)
4616: stepName = "helpers.BasePlane"
4617: plane22 = BasePlane(doc, "XY")
4618: stepName = "helpers.BodyVolume"
4619: volume24 = BodyVolume(doc)
4620: stepName = "model.Patterns.AddByRectangular"
4621: array41 = TypedArray("Hole", New Object() {hole20})
4622: pattern23 = model.Patterns.AddByRectangular(1, array41, plane22, 3, 2, 0.01, 0.01, 0, ApiConstant("PatternOffsetTypeConstants", "sePatternFixedOffset"), 0)
4623: stepName = "helpers.CheckFeature"
4624: CheckFeature(doc, pattern23, volume24, "change", "model.Patterns.AddByRectangular", False)
            Case "P07b"
4626: stepName = "helpers.BasePlane"
4627: plane1 = BasePlane(doc, "XY")
4628: stepName = "doc.ProfileSets.Add"
4629: ps2 = doc.ProfileSets.Add()
4630: stepName = "ps2.Profiles.Add"
4631: profile3 = ps2.Profiles.Add(plane1)
4632: stepName = "profile3.Lines2d.AddBy2Points"
4633: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.06, 0.0, 0.0, 0), Coordinate(profile3, 0.06, 0.0, 0.0, 1))
4634: stepName = "profile3.Lines2d.AddBy2Points"
4635: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.06, 0.0, 0.0, 0), Coordinate(profile3, 0.06, 0.0, 0.0, 1), Coordinate(profile3, 0.06, 0.04, 0.0, 0), Coordinate(profile3, 0.06, 0.04, 0.0, 1))
4636: stepName = "profile3.Lines2d.AddBy2Points"
4637: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.06, 0.04, 0.0, 0), Coordinate(profile3, 0.06, 0.04, 0.0, 1), Coordinate(profile3, 0.0, 0.04, 0.0, 0), Coordinate(profile3, 0.0, 0.04, 0.0, 1))
4638: stepName = "profile3.Lines2d.AddBy2Points"
4639: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.04, 0.0, 0), Coordinate(profile3, 0.0, 0.04, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
4640: stepName = "profile3.Relations2d.AddKeypoint"
4641: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
4642: stepName = "profile3.Relations2d.AddKeypoint"
4643: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
4644: stepName = "profile3.Relations2d.AddKeypoint"
4645: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
4646: stepName = "profile3.Relations2d.AddKeypoint"
4647: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
4648: stepName = "profile3.Relations2d.AddFix"
4649: profile3.Relations2d.AddFix(line4)
4650: stepName = "profile3.Relations2d.AddFix"
4651: profile3.Relations2d.AddFix(line6)
4652: stepName = "profile3.Dimensions.Constraint"
4653: profile3.Dimensions.Constraint = False
4654: stepName = "profile3.Dimensions.AddLength"
4655: dimension8 = profile3.Dimensions.AddLength(line4)
4656: stepName = "profile3.Dimensions.AddLength"
4657: dimension9 = profile3.Dimensions.AddLength(line5)
4658: stepName = "profile3.End"
4659: validation10 = profile3.[End](12)
4660: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
4661: stepName = "profile3.Visible"
4662: profile3.Visible = False
4663: stepName = "helpers.BodyVolume"
4664: volume11 = BodyVolume(doc)
4665: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
4666: array42 = TypedArray("Profile", New Object() {profile3})
4667: model = doc.Models.AddFiniteExtrudedProtrusion(1, array42, PlaneSide(plane1, 2, 2), 0.005)
4668: stepName = "helpers.CheckFeature"
4669: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
4670: stepName = "model.ExtrudedProtrusions.Item"
4671: feature12 = model.ExtrudedProtrusions.Item(1)
4672: stepName = "helpers.FaceAt"
4673: face13 = FaceAt(model, 0.005, 0.005, 0.005, 0, 0, 1)
4674: stepName = "doc.RefPlanes.AddParallelByDistance"
4675: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
4676: stepName = "doc.ProfileSets.Add"
4677: ps15 = doc.ProfileSets.Add()
4678: stepName = "ps15.Profiles.Add"
4679: profile16 = ps15.Profiles.Add(plane14)
4680: stepName = "profile16.Holes2d.Add"
4681: point17 = profile16.Holes2d.Add(Coordinate(profile16, 0.005, 0.005, 0.005, 0), Coordinate(profile16, 0.005, 0.005, 0.005, 1))
4682: stepName = "profile16.End"
4683: validation18 = profile16.[End](1)
4684: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
4685: stepName = "profile16.Visible"
4686: profile16.Visible = False
4687: stepName = "doc.HoleDataCollection.Add"
4688: holedata19 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.004, 0.0, 0.0, 0.0, 0.0, 0)
4689: stepName = "helpers.BodyVolume"
4690: volume21 = BodyVolume(doc)
4691: stepName = "model.Holes.AddThroughAll"
4692: hole20 = model.Holes.AddThroughAll(profile16, 1, holedata19)
4693: stepName = "helpers.CheckFeature"
4694: CheckFeature(doc, hole20, volume21, "change", "model.Holes.AddThroughAll", False)
4695: stepName = "helpers.BasePlane"
4696: plane22 = BasePlane(doc, "XY")
4697: stepName = "helpers.BodyVolume"
4698: volume24 = BodyVolume(doc)
4699: stepName = "model.Patterns.AddByRectangular"
4700: array43 = TypedArray("Hole", New Object() {hole20})
4701: pattern23 = model.Patterns.AddByRectangular(1, array43, plane22, 4, 2, 0.01, 0.01, 0, ApiConstant("PatternOffsetTypeConstants", "sePatternFixedOffset"), 0)
4702: stepName = "helpers.CheckFeature"
4703: CheckFeature(doc, pattern23, volume24, "change", "model.Patterns.AddByRectangular", False)
            Case "P08a"
4705: stepName = "helpers.BasePlane"
4706: plane1 = BasePlane(doc, "XY")
4707: stepName = "doc.ProfileSets.Add"
4708: ps2 = doc.ProfileSets.Add()
4709: stepName = "ps2.Profiles.Add"
4710: profile3 = ps2.Profiles.Add(plane1)
4711: stepName = "profile3.Circles2d.AddByCenterRadius"
4712: circle4 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), 0.03)
4713: stepName = "profile3.Relations2d.AddFix"
4714: profile3.Relations2d.AddFix(circle4)
4715: stepName = "profile3.Dimensions.Constraint"
4716: profile3.Dimensions.Constraint = False
4717: stepName = "profile3.Dimensions.AddCircularDiameter"
4718: dimension5 = profile3.Dimensions.AddCircularDiameter(circle4)
4719: stepName = "profile3.End"
4720: validation6 = profile3.[End](12)
4721: If CInt(validation6) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation6))
4722: stepName = "profile3.Visible"
4723: profile3.Visible = False
4724: stepName = "helpers.BodyVolume"
4725: volume7 = BodyVolume(doc)
4726: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
4727: array44 = TypedArray("Profile", New Object() {profile3})
4728: model = doc.Models.AddFiniteExtrudedProtrusion(1, array44, PlaneSide(plane1, 2, 2), 0.005)
4729: stepName = "helpers.CheckFeature"
4730: CheckFeature(doc, model, volume7, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
4731: stepName = "model.ExtrudedProtrusions.Item"
4732: feature8 = model.ExtrudedProtrusions.Item(1)
4733: stepName = "helpers.FaceAt"
4734: face9 = FaceAt(model, 0.02, 0.0, 0.005, 0, 0, 1)
4735: stepName = "doc.RefPlanes.AddParallelByDistance"
4736: plane10 = doc.RefPlanes.AddParallelByDistance(face9, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
4737: stepName = "doc.ProfileSets.Add"
4738: ps11 = doc.ProfileSets.Add()
4739: stepName = "ps11.Profiles.Add"
4740: profile12 = ps11.Profiles.Add(plane10)
4741: stepName = "profile12.Holes2d.Add"
4742: point13 = profile12.Holes2d.Add(Coordinate(profile12, 0.02, 0.0, 0.005, 0), Coordinate(profile12, 0.02, 0.0, 0.005, 1))
4743: stepName = "profile12.End"
4744: validation14 = profile12.[End](1)
4745: If CInt(validation14) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation14))
4746: stepName = "profile12.Visible"
4747: profile12.Visible = False
4748: stepName = "doc.HoleDataCollection.Add"
4749: holedata15 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.006, 0.0, 0.0, 0.0, 0.0, 0)
4750: stepName = "helpers.BodyVolume"
4751: volume17 = BodyVolume(doc)
4752: stepName = "model.Holes.AddThroughAll"
4753: hole16 = model.Holes.AddThroughAll(profile12, 1, holedata15)
4754: stepName = "helpers.CheckFeature"
4755: CheckFeature(doc, hole16, volume17, "change", "model.Holes.AddThroughAll", False)
4756: stepName = "helpers.BasePlane"
4757: plane18 = BasePlane(doc, "XY")
4758: stepName = "helpers.BodyVolume"
4759: volume20 = BodyVolume(doc)
4760: stepName = "model.Patterns.AddByCircular"
4761: array45 = TypedArray("Hole", New Object() {hole16})
4762: array46 = TypedArray("Double", New Object() {0, 0, 0})
4763: pattern19 = model.Patterns.AddByCircular(1, array45, plane18, 6, 1.0471975511965976, array46, ApiConstant("PatternOffsetTypeConstants", "sePatternFixedOffset"), ApiConstant("PatternCurveAnchorSideConstants", "sePatternCurveLeftSide"), False)
4764: stepName = "helpers.CheckFeature"
4765: CheckFeature(doc, pattern19, volume20, "change", "model.Patterns.AddByCircular", False)
            Case "P08b"
4767: stepName = "helpers.BasePlane"
4768: plane1 = BasePlane(doc, "XY")
4769: stepName = "doc.ProfileSets.Add"
4770: ps2 = doc.ProfileSets.Add()
4771: stepName = "ps2.Profiles.Add"
4772: profile3 = ps2.Profiles.Add(plane1)
4773: stepName = "profile3.Circles2d.AddByCenterRadius"
4774: circle4 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), 0.03)
4775: stepName = "profile3.Relations2d.AddFix"
4776: profile3.Relations2d.AddFix(circle4)
4777: stepName = "profile3.Dimensions.Constraint"
4778: profile3.Dimensions.Constraint = False
4779: stepName = "profile3.Dimensions.AddCircularDiameter"
4780: dimension5 = profile3.Dimensions.AddCircularDiameter(circle4)
4781: stepName = "profile3.End"
4782: validation6 = profile3.[End](12)
4783: If CInt(validation6) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation6))
4784: stepName = "profile3.Visible"
4785: profile3.Visible = False
4786: stepName = "helpers.BodyVolume"
4787: volume7 = BodyVolume(doc)
4788: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
4789: array47 = TypedArray("Profile", New Object() {profile3})
4790: model = doc.Models.AddFiniteExtrudedProtrusion(1, array47, PlaneSide(plane1, 2, 2), 0.005)
4791: stepName = "helpers.CheckFeature"
4792: CheckFeature(doc, model, volume7, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
4793: stepName = "model.ExtrudedProtrusions.Item"
4794: feature8 = model.ExtrudedProtrusions.Item(1)
4795: stepName = "helpers.FaceAt"
4796: face9 = FaceAt(model, 0.02, 0.0, 0.005, 0, 0, 1)
4797: stepName = "doc.RefPlanes.AddParallelByDistance"
4798: plane10 = doc.RefPlanes.AddParallelByDistance(face9, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
4799: stepName = "doc.ProfileSets.Add"
4800: ps11 = doc.ProfileSets.Add()
4801: stepName = "ps11.Profiles.Add"
4802: profile12 = ps11.Profiles.Add(plane10)
4803: stepName = "profile12.Holes2d.Add"
4804: point13 = profile12.Holes2d.Add(Coordinate(profile12, 0.02, 0.0, 0.005, 0), Coordinate(profile12, 0.02, 0.0, 0.005, 1))
4805: stepName = "profile12.End"
4806: validation14 = profile12.[End](1)
4807: If CInt(validation14) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation14))
4808: stepName = "profile12.Visible"
4809: profile12.Visible = False
4810: stepName = "doc.HoleDataCollection.Add"
4811: holedata15 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.006, 0.0, 0.0, 0.0, 0.0, 0)
4812: stepName = "helpers.BodyVolume"
4813: volume17 = BodyVolume(doc)
4814: stepName = "model.Holes.AddThroughAll"
4815: hole16 = model.Holes.AddThroughAll(profile12, 1, holedata15)
4816: stepName = "helpers.CheckFeature"
4817: CheckFeature(doc, hole16, volume17, "change", "model.Holes.AddThroughAll", False)
4818: stepName = "helpers.BasePlane"
4819: plane18 = BasePlane(doc, "XY")
4820: stepName = "helpers.BodyVolume"
4821: volume20 = BodyVolume(doc)
4822: stepName = "model.Patterns.AddByCircular"
4823: array48 = TypedArray("Hole", New Object() {hole16})
4824: array49 = TypedArray("Double", New Object() {0, 0, 0})
4825: pattern19 = model.Patterns.AddByCircular(1, array48, plane18, 8, 0.7853981633974483, array49, ApiConstant("PatternOffsetTypeConstants", "sePatternFixedOffset"), ApiConstant("PatternCurveAnchorSideConstants", "sePatternCurveLeftSide"), False)
4826: stepName = "helpers.CheckFeature"
4827: CheckFeature(doc, pattern19, volume20, "change", "model.Patterns.AddByCircular", False)
            Case "P09a"
4829: stepName = "helpers.BasePlane"
4830: plane1 = BasePlane(doc, "XY")
4831: stepName = "doc.ProfileSets.Add"
4832: ps2 = doc.ProfileSets.Add()
4833: stepName = "ps2.Profiles.Add"
4834: profile3 = ps2.Profiles.Add(plane1)
4835: stepName = "profile3.Lines2d.AddBy2Points"
4836: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
4837: stepName = "profile3.Lines2d.AddBy2Points"
4838: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
4839: stepName = "profile3.Lines2d.AddBy2Points"
4840: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
4841: stepName = "profile3.Lines2d.AddBy2Points"
4842: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
4843: stepName = "profile3.Relations2d.AddKeypoint"
4844: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
4845: stepName = "profile3.Relations2d.AddKeypoint"
4846: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
4847: stepName = "profile3.Relations2d.AddKeypoint"
4848: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
4849: stepName = "profile3.Relations2d.AddKeypoint"
4850: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
4851: stepName = "profile3.Relations2d.AddFix"
4852: profile3.Relations2d.AddFix(line4)
4853: stepName = "profile3.Relations2d.AddFix"
4854: profile3.Relations2d.AddFix(line6)
4855: stepName = "profile3.Dimensions.Constraint"
4856: profile3.Dimensions.Constraint = False
4857: stepName = "profile3.Dimensions.AddLength"
4858: dimension8 = profile3.Dimensions.AddLength(line4)
4859: stepName = "profile3.Dimensions.AddLength"
4860: dimension9 = profile3.Dimensions.AddLength(line5)
4861: stepName = "profile3.End"
4862: validation10 = profile3.[End](12)
4863: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
4864: stepName = "profile3.Visible"
4865: profile3.Visible = False
4866: stepName = "helpers.BodyVolume"
4867: volume11 = BodyVolume(doc)
4868: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
4869: array50 = TypedArray("Profile", New Object() {profile3})
4870: model = doc.Models.AddFiniteExtrudedProtrusion(1, array50, PlaneSide(plane1, 2, 2), 0.01)
4871: stepName = "helpers.CheckFeature"
4872: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
4873: stepName = "model.ExtrudedProtrusions.Item"
4874: feature12 = model.ExtrudedProtrusions.Item(1)
4875: stepName = "helpers.FaceAt"
4876: face13 = FaceAt(model, 0.0, 0.015, 0.005, 0, 1, 0)
4877: stepName = "doc.RefPlanes.AddParallelByDistance"
4878: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
4879: stepName = "doc.ProfileSets.Add"
4880: ps15 = doc.ProfileSets.Add()
4881: stepName = "ps15.Profiles.Add"
4882: profile16 = ps15.Profiles.Add(plane14)
4883: stepName = "profile16.Lines2d.AddBy2Points"
4884: line17 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, -0.0025, 0.015, 0.0025, 0), Coordinate(profile16, -0.0025, 0.015, 0.0025, 1), Coordinate(profile16, 0.0025, 0.015, 0.0025, 0), Coordinate(profile16, 0.0025, 0.015, 0.0025, 1))
4885: stepName = "profile16.Lines2d.AddBy2Points"
4886: line18 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, 0.0025, 0.015, 0.0025, 0), Coordinate(profile16, 0.0025, 0.015, 0.0025, 1), Coordinate(profile16, 0.0025, 0.015, 0.0075, 0), Coordinate(profile16, 0.0025, 0.015, 0.0075, 1))
4887: stepName = "profile16.Lines2d.AddBy2Points"
4888: line19 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, 0.0025, 0.015, 0.0075, 0), Coordinate(profile16, 0.0025, 0.015, 0.0075, 1), Coordinate(profile16, -0.0025, 0.015, 0.0075, 0), Coordinate(profile16, -0.0025, 0.015, 0.0075, 1))
4889: stepName = "profile16.Lines2d.AddBy2Points"
4890: line20 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, -0.0025, 0.015, 0.0075, 0), Coordinate(profile16, -0.0025, 0.015, 0.0075, 1), Coordinate(profile16, -0.0025, 0.015, 0.0025, 0), Coordinate(profile16, -0.0025, 0.015, 0.0025, 1))
4891: stepName = "profile16.Relations2d.AddKeypoint"
4892: profile16.Relations2d.AddKeypoint(line17, 1, line18, 0)
4893: stepName = "profile16.Relations2d.AddKeypoint"
4894: profile16.Relations2d.AddKeypoint(line18, 1, line19, 0)
4895: stepName = "profile16.Relations2d.AddKeypoint"
4896: profile16.Relations2d.AddKeypoint(line19, 1, line20, 0)
4897: stepName = "profile16.Relations2d.AddKeypoint"
4898: profile16.Relations2d.AddKeypoint(line20, 1, line17, 0)
4899: stepName = "profile16.Relations2d.AddFix"
4900: profile16.Relations2d.AddFix(line17)
4901: stepName = "profile16.Relations2d.AddFix"
4902: profile16.Relations2d.AddFix(line19)
4903: stepName = "profile16.Dimensions.Constraint"
4904: profile16.Dimensions.Constraint = False
4905: stepName = "profile16.Dimensions.AddLength"
4906: dimension21 = profile16.Dimensions.AddLength(line17)
4907: stepName = "profile16.Dimensions.AddLength"
4908: dimension22 = profile16.Dimensions.AddLength(line18)
4909: stepName = "profile16.End"
4910: validation23 = profile16.[End](1)
4911: If CInt(validation23) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation23))
4912: stepName = "profile16.Visible"
4913: profile16.Visible = False
4914: stepName = "helpers.BodyVolume"
4915: volume25 = BodyVolume(doc)
4916: stepName = "model.ExtrudedProtrusions.AddFinite"
4917: feature24 = model.ExtrudedProtrusions.AddFinite(profile16, 1, PlaneSide(plane14, 1, 2), 0.005)
4918: stepName = "helpers.CheckFeature"
4919: CheckFeature(doc, feature24, volume25, "add", "model.ExtrudedProtrusions.AddFinite", False)
4920: stepName = "helpers.BasePlane"
4921: plane26 = BasePlane(doc, "XZ")
4922: stepName = "helpers.BodyVolume"
4923: volume28 = BodyVolume(doc)
4924: stepName = "model.MirrorCopies.Add"
4925: array51 = TypedArray("ExtrudedProtrusion", New Object() {feature24})
4926: mirror27 = model.MirrorCopies.Add(plane26, 1, array51)
4927: stepName = "helpers.CheckFeature"
4928: CheckFeature(doc, mirror27, volume28, "add", "model.MirrorCopies.Add", False)
            Case "P09b"
4930: stepName = "helpers.BasePlane"
4931: plane1 = BasePlane(doc, "XY")
4932: stepName = "doc.ProfileSets.Add"
4933: ps2 = doc.ProfileSets.Add()
4934: stepName = "ps2.Profiles.Add"
4935: profile3 = ps2.Profiles.Add(plane1)
4936: stepName = "profile3.Lines2d.AddBy2Points"
4937: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
4938: stepName = "profile3.Lines2d.AddBy2Points"
4939: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
4940: stepName = "profile3.Lines2d.AddBy2Points"
4941: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
4942: stepName = "profile3.Lines2d.AddBy2Points"
4943: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
4944: stepName = "profile3.Relations2d.AddKeypoint"
4945: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
4946: stepName = "profile3.Relations2d.AddKeypoint"
4947: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
4948: stepName = "profile3.Relations2d.AddKeypoint"
4949: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
4950: stepName = "profile3.Relations2d.AddKeypoint"
4951: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
4952: stepName = "profile3.Relations2d.AddFix"
4953: profile3.Relations2d.AddFix(line4)
4954: stepName = "profile3.Relations2d.AddFix"
4955: profile3.Relations2d.AddFix(line6)
4956: stepName = "profile3.Dimensions.Constraint"
4957: profile3.Dimensions.Constraint = False
4958: stepName = "profile3.Dimensions.AddLength"
4959: dimension8 = profile3.Dimensions.AddLength(line4)
4960: stepName = "profile3.Dimensions.AddLength"
4961: dimension9 = profile3.Dimensions.AddLength(line5)
4962: stepName = "profile3.End"
4963: validation10 = profile3.[End](12)
4964: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
4965: stepName = "profile3.Visible"
4966: profile3.Visible = False
4967: stepName = "helpers.BodyVolume"
4968: volume11 = BodyVolume(doc)
4969: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
4970: array52 = TypedArray("Profile", New Object() {profile3})
4971: model = doc.Models.AddFiniteExtrudedProtrusion(1, array52, PlaneSide(plane1, 2, 2), 0.01)
4972: stepName = "helpers.CheckFeature"
4973: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
4974: stepName = "model.ExtrudedProtrusions.Item"
4975: feature12 = model.ExtrudedProtrusions.Item(1)
4976: stepName = "helpers.FaceAt"
4977: face13 = FaceAt(model, 0.0, 0.015, 0.005, 0, 1, 0)
4978: stepName = "doc.RefPlanes.AddParallelByDistance"
4979: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
4980: stepName = "doc.ProfileSets.Add"
4981: ps15 = doc.ProfileSets.Add()
4982: stepName = "ps15.Profiles.Add"
4983: profile16 = ps15.Profiles.Add(plane14)
4984: stepName = "profile16.Lines2d.AddBy2Points"
4985: line17 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, -0.003, 0.015, 0.0025, 0), Coordinate(profile16, -0.003, 0.015, 0.0025, 1), Coordinate(profile16, 0.003, 0.015, 0.0025, 0), Coordinate(profile16, 0.003, 0.015, 0.0025, 1))
4986: stepName = "profile16.Lines2d.AddBy2Points"
4987: line18 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, 0.003, 0.015, 0.0025, 0), Coordinate(profile16, 0.003, 0.015, 0.0025, 1), Coordinate(profile16, 0.003, 0.015, 0.0075, 0), Coordinate(profile16, 0.003, 0.015, 0.0075, 1))
4988: stepName = "profile16.Lines2d.AddBy2Points"
4989: line19 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, 0.003, 0.015, 0.0075, 0), Coordinate(profile16, 0.003, 0.015, 0.0075, 1), Coordinate(profile16, -0.003, 0.015, 0.0075, 0), Coordinate(profile16, -0.003, 0.015, 0.0075, 1))
4990: stepName = "profile16.Lines2d.AddBy2Points"
4991: line20 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, -0.003, 0.015, 0.0075, 0), Coordinate(profile16, -0.003, 0.015, 0.0075, 1), Coordinate(profile16, -0.003, 0.015, 0.0025, 0), Coordinate(profile16, -0.003, 0.015, 0.0025, 1))
4992: stepName = "profile16.Relations2d.AddKeypoint"
4993: profile16.Relations2d.AddKeypoint(line17, 1, line18, 0)
4994: stepName = "profile16.Relations2d.AddKeypoint"
4995: profile16.Relations2d.AddKeypoint(line18, 1, line19, 0)
4996: stepName = "profile16.Relations2d.AddKeypoint"
4997: profile16.Relations2d.AddKeypoint(line19, 1, line20, 0)
4998: stepName = "profile16.Relations2d.AddKeypoint"
4999: profile16.Relations2d.AddKeypoint(line20, 1, line17, 0)
5000: stepName = "profile16.Relations2d.AddFix"
5001: profile16.Relations2d.AddFix(line17)
5002: stepName = "profile16.Relations2d.AddFix"
5003: profile16.Relations2d.AddFix(line19)
5004: stepName = "profile16.Dimensions.Constraint"
5005: profile16.Dimensions.Constraint = False
5006: stepName = "profile16.Dimensions.AddLength"
5007: dimension21 = profile16.Dimensions.AddLength(line17)
5008: stepName = "profile16.Dimensions.AddLength"
5009: dimension22 = profile16.Dimensions.AddLength(line18)
5010: stepName = "profile16.End"
5011: validation23 = profile16.[End](1)
5012: If CInt(validation23) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation23))
5013: stepName = "profile16.Visible"
5014: profile16.Visible = False
5015: stepName = "helpers.BodyVolume"
5016: volume25 = BodyVolume(doc)
5017: stepName = "model.ExtrudedProtrusions.AddFinite"
5018: feature24 = model.ExtrudedProtrusions.AddFinite(profile16, 1, PlaneSide(plane14, 1, 2), 0.005)
5019: stepName = "helpers.CheckFeature"
5020: CheckFeature(doc, feature24, volume25, "add", "model.ExtrudedProtrusions.AddFinite", False)
5021: stepName = "helpers.BasePlane"
5022: plane26 = BasePlane(doc, "XZ")
5023: stepName = "helpers.BodyVolume"
5024: volume28 = BodyVolume(doc)
5025: stepName = "model.MirrorCopies.Add"
5026: array53 = TypedArray("ExtrudedProtrusion", New Object() {feature24})
5027: mirror27 = model.MirrorCopies.Add(plane26, 1, array53)
5028: stepName = "helpers.CheckFeature"
5029: CheckFeature(doc, mirror27, volume28, "add", "model.MirrorCopies.Add", False)
            Case "P10a"
5031: stepName = "helpers.BasePlane"
5032: plane1 = BasePlane(doc, "XY")
5033: stepName = "doc.ProfileSets.Add"
5034: ps2 = doc.ProfileSets.Add()
5035: stepName = "ps2.Profiles.Add"
5036: profile3 = ps2.Profiles.Add(plane1)
5037: stepName = "profile3.Lines2d.AddBy2Points"
5038: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1))
5039: stepName = "profile3.Dimensions.Constraint"
5040: profile3.Dimensions.Constraint = False
5041: stepName = "profile3.Dimensions.AddLength"
5042: dimension5 = profile3.Dimensions.AddLength(line4)
5043: stepName = "profile3.Arcs2d.AddByCenterStartEnd"
5044: arc6 = profile3.Arcs2d.AddByCenterStartEnd(Coordinate(profile3, 0.03, 0.01, 0.0, 0), Coordinate(profile3, 0.03, 0.01, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1), Coordinate(profile3, 0.04, 0.01, 0.0, 0), Coordinate(profile3, 0.04, 0.01, 0.0, 1))
5045: stepName = "profile3.Dimensions.Constraint"
5046: profile3.Dimensions.Constraint = False
5047: stepName = "profile3.Dimensions.AddCircularDiameter"
5048: dimension7 = profile3.Dimensions.AddCircularDiameter(arc6)
5049: stepName = "profile3.Lines2d.AddBy2Points"
5050: line8 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.04, 0.01, 0.0, 0), Coordinate(profile3, 0.04, 0.01, 0.0, 1), Coordinate(profile3, 0.04, 0.03, 0.0, 0), Coordinate(profile3, 0.04, 0.03, 0.0, 1))
5051: stepName = "profile3.Dimensions.Constraint"
5052: profile3.Dimensions.Constraint = False
5053: stepName = "profile3.Dimensions.AddLength"
5054: dimension9 = profile3.Dimensions.AddLength(line8)
5055: stepName = "profile3.Relations2d.AddKeypoint"
5056: profile3.Relations2d.AddKeypoint(line4, 1, arc6, 1)
5057: stepName = "profile3.Relations2d.AddKeypoint"
5058: profile3.Relations2d.AddKeypoint(arc6, 2, line8, 0)
5059: stepName = "profile3.Relations2d.AddFix"
5060: profile3.Relations2d.AddFix(line4)
5061: stepName = "profile3.End"
5062: validation10 = profile3.[End](12)
5063: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
5064: stepName = "profile3.Visible"
5065: profile3.Visible = False
5066: stepName = "helpers.BasePlane"
5067: plane11 = BasePlane(doc, "YZ")
5068: stepName = "doc.ProfileSets.Add"
5069: ps12 = doc.ProfileSets.Add()
5070: stepName = "ps12.Profiles.Add"
5071: profile13 = ps12.Profiles.Add(plane11)
5072: stepName = "profile13.Circles2d.AddByCenterRadius"
5073: circle14 = profile13.Circles2d.AddByCenterRadius(Coordinate(profile13, 0.0, 0.0, 0.0, 0), Coordinate(profile13, 0.0, 0.0, 0.0, 1), 0.002)
5074: stepName = "profile13.Relations2d.AddFix"
5075: profile13.Relations2d.AddFix(circle14)
5076: stepName = "profile13.Dimensions.Constraint"
5077: profile13.Dimensions.Constraint = False
5078: stepName = "profile13.Dimensions.AddCircularDiameter"
5079: dimension15 = profile13.Dimensions.AddCircularDiameter(circle14)
5080: stepName = "profile13.End"
5081: validation16 = profile13.[End](1)
5082: If CInt(validation16) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation16))
5083: stepName = "profile13.Visible"
5084: profile13.Visible = False
5085: stepName = "helpers.BodyVolume"
5086: volume17 = BodyVolume(doc)
5087: stepName = "doc.Models.AddSweptProtrusion"
5088: array54 = TypedArray("Profile", New Object() {profile3})
5089: array55 = TypedArray("Int32", New Object() {ApiConstant("FeaturePropertyConstants", "igProfileBasedCrossSection")})
5090: array56 = TypedArray("Profile", New Object() {profile13})
5091: array57 = TypedArray("Int32", New Object() {ApiConstant("FeaturePropertyConstants", "igProfileBasedCrossSection")})
5092: array58 = TypedArray("Object", New Object() {TypedArray("Double", New Object() {0, 0})})
5093: model = TrySectionShapes(doc.Models, "AddSweptProtrusion", New Object() {1, array54, array55, 1, array56, array57, array58, Nothing, ApiConstant("FeaturePropertyConstants", "igLeft"), ApiConstant("FeaturePropertyConstants", "igNone"), 0, Nothing, ApiConstant("FeaturePropertyConstants", "igNone"), 0, Nothing})
5094: stepName = "helpers.CheckFeature"
5095: CheckFeature(doc, model, volume17, "add", "doc.Models.AddSweptProtrusion", True)
5096: stepName = "model.SweptProtrusions.Item"
5097: feature18 = model.SweptProtrusions.Item(1)
            Case "P10b"
5099: stepName = "helpers.BasePlane"
5100: plane1 = BasePlane(doc, "XY")
5101: stepName = "doc.ProfileSets.Add"
5102: ps2 = doc.ProfileSets.Add()
5103: stepName = "ps2.Profiles.Add"
5104: profile3 = ps2.Profiles.Add(plane1)
5105: stepName = "profile3.Lines2d.AddBy2Points"
5106: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1))
5107: stepName = "profile3.Dimensions.Constraint"
5108: profile3.Dimensions.Constraint = False
5109: stepName = "profile3.Dimensions.AddLength"
5110: dimension5 = profile3.Dimensions.AddLength(line4)
5111: stepName = "profile3.Arcs2d.AddByCenterStartEnd"
5112: arc6 = profile3.Arcs2d.AddByCenterStartEnd(Coordinate(profile3, 0.03, 0.01, 0.0, 0), Coordinate(profile3, 0.03, 0.01, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1), Coordinate(profile3, 0.04, 0.01, 0.0, 0), Coordinate(profile3, 0.04, 0.01, 0.0, 1))
5113: stepName = "profile3.Dimensions.Constraint"
5114: profile3.Dimensions.Constraint = False
5115: stepName = "profile3.Dimensions.AddCircularDiameter"
5116: dimension7 = profile3.Dimensions.AddCircularDiameter(arc6)
5117: stepName = "profile3.Lines2d.AddBy2Points"
5118: line8 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.04, 0.01, 0.0, 0), Coordinate(profile3, 0.04, 0.01, 0.0, 1), Coordinate(profile3, 0.04, 0.03, 0.0, 0), Coordinate(profile3, 0.04, 0.03, 0.0, 1))
5119: stepName = "profile3.Dimensions.Constraint"
5120: profile3.Dimensions.Constraint = False
5121: stepName = "profile3.Dimensions.AddLength"
5122: dimension9 = profile3.Dimensions.AddLength(line8)
5123: stepName = "profile3.Relations2d.AddKeypoint"
5124: profile3.Relations2d.AddKeypoint(line4, 1, arc6, 1)
5125: stepName = "profile3.Relations2d.AddKeypoint"
5126: profile3.Relations2d.AddKeypoint(arc6, 2, line8, 0)
5127: stepName = "profile3.Relations2d.AddFix"
5128: profile3.Relations2d.AddFix(line4)
5129: stepName = "profile3.End"
5130: validation10 = profile3.[End](12)
5131: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
5132: stepName = "profile3.Visible"
5133: profile3.Visible = False
5134: stepName = "helpers.BasePlane"
5135: plane11 = BasePlane(doc, "YZ")
5136: stepName = "doc.ProfileSets.Add"
5137: ps12 = doc.ProfileSets.Add()
5138: stepName = "ps12.Profiles.Add"
5139: profile13 = ps12.Profiles.Add(plane11)
5140: stepName = "profile13.Circles2d.AddByCenterRadius"
5141: circle14 = profile13.Circles2d.AddByCenterRadius(Coordinate(profile13, 0.0, 0.0, 0.0, 0), Coordinate(profile13, 0.0, 0.0, 0.0, 1), 0.0025)
5142: stepName = "profile13.Relations2d.AddFix"
5143: profile13.Relations2d.AddFix(circle14)
5144: stepName = "profile13.Dimensions.Constraint"
5145: profile13.Dimensions.Constraint = False
5146: stepName = "profile13.Dimensions.AddCircularDiameter"
5147: dimension15 = profile13.Dimensions.AddCircularDiameter(circle14)
5148: stepName = "profile13.End"
5149: validation16 = profile13.[End](1)
5150: If CInt(validation16) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation16))
5151: stepName = "profile13.Visible"
5152: profile13.Visible = False
5153: stepName = "helpers.BodyVolume"
5154: volume17 = BodyVolume(doc)
5155: stepName = "doc.Models.AddSweptProtrusion"
5156: array59 = TypedArray("Profile", New Object() {profile3})
5157: array60 = TypedArray("Int32", New Object() {ApiConstant("FeaturePropertyConstants", "igProfileBasedCrossSection")})
5158: array61 = TypedArray("Profile", New Object() {profile13})
5159: array62 = TypedArray("Int32", New Object() {ApiConstant("FeaturePropertyConstants", "igProfileBasedCrossSection")})
5160: array63 = TypedArray("Object", New Object() {TypedArray("Double", New Object() {0, 0})})
5161: model = TrySectionShapes(doc.Models, "AddSweptProtrusion", New Object() {1, array59, array60, 1, array61, array62, array63, Nothing, ApiConstant("FeaturePropertyConstants", "igLeft"), ApiConstant("FeaturePropertyConstants", "igNone"), 0, Nothing, ApiConstant("FeaturePropertyConstants", "igNone"), 0, Nothing})
5162: stepName = "helpers.CheckFeature"
5163: CheckFeature(doc, model, volume17, "add", "doc.Models.AddSweptProtrusion", True)
5164: stepName = "model.SweptProtrusions.Item"
5165: feature18 = model.SweptProtrusions.Item(1)
            Case "P11a"
5167: stepName = "helpers.BasePlane"
5168: plane1 = BasePlane(doc, "XY")
5169: stepName = "doc.ProfileSets.Add"
5170: ps2 = doc.ProfileSets.Add()
5171: stepName = "ps2.Profiles.Add"
5172: profile3 = ps2.Profiles.Add(plane1)
5173: stepName = "profile3.Lines2d.AddBy2Points"
5174: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.01, 0.0, 0), Coordinate(profile3, -0.01, -0.01, 0.0, 1), Coordinate(profile3, 0.01, -0.01, 0.0, 0), Coordinate(profile3, 0.01, -0.01, 0.0, 1))
5175: stepName = "profile3.Lines2d.AddBy2Points"
5176: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.01, 0.0, 0), Coordinate(profile3, 0.01, -0.01, 0.0, 1), Coordinate(profile3, 0.01, 0.01, 0.0, 0), Coordinate(profile3, 0.01, 0.01, 0.0, 1))
5177: stepName = "profile3.Lines2d.AddBy2Points"
5178: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.01, 0.0, 0), Coordinate(profile3, 0.01, 0.01, 0.0, 1), Coordinate(profile3, -0.01, 0.01, 0.0, 0), Coordinate(profile3, -0.01, 0.01, 0.0, 1))
5179: stepName = "profile3.Lines2d.AddBy2Points"
5180: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.01, 0.0, 0), Coordinate(profile3, -0.01, 0.01, 0.0, 1), Coordinate(profile3, -0.01, -0.01, 0.0, 0), Coordinate(profile3, -0.01, -0.01, 0.0, 1))
5181: stepName = "profile3.Relations2d.AddKeypoint"
5182: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
5183: stepName = "profile3.Relations2d.AddKeypoint"
5184: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
5185: stepName = "profile3.Relations2d.AddKeypoint"
5186: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
5187: stepName = "profile3.Relations2d.AddKeypoint"
5188: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
5189: stepName = "profile3.Relations2d.AddFix"
5190: profile3.Relations2d.AddFix(line4)
5191: stepName = "profile3.Relations2d.AddFix"
5192: profile3.Relations2d.AddFix(line6)
5193: stepName = "profile3.Dimensions.Constraint"
5194: profile3.Dimensions.Constraint = False
5195: stepName = "profile3.Dimensions.AddLength"
5196: dimension8 = profile3.Dimensions.AddLength(line4)
5197: stepName = "profile3.Dimensions.AddLength"
5198: dimension9 = profile3.Dimensions.AddLength(line5)
5199: stepName = "profile3.End"
5200: validation10 = profile3.[End](1)
5201: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
5202: stepName = "profile3.Visible"
5203: profile3.Visible = False
5204: stepName = "helpers.BasePlane"
5205: plane11 = BasePlane(doc, "XY")
5206: stepName = "doc.RefPlanes.AddParallelByDistance"
5207: plane12 = doc.RefPlanes.AddParallelByDistance(plane11, 0.03, PlaneSide(plane11, 2, 2))
5208: stepName = "doc.ProfileSets.Add"
5209: ps13 = doc.ProfileSets.Add()
5210: stepName = "ps13.Profiles.Add"
5211: profile14 = ps13.Profiles.Add(plane12)
5212: stepName = "profile14.Circles2d.AddByCenterRadius"
5213: circle15 = profile14.Circles2d.AddByCenterRadius(Coordinate(profile14, 0.0, 0.0, 0.03, 0), Coordinate(profile14, 0.0, 0.0, 0.03, 1), 0.005)
5214: stepName = "profile14.Relations2d.AddFix"
5215: profile14.Relations2d.AddFix(circle15)
5216: stepName = "profile14.Dimensions.Constraint"
5217: profile14.Dimensions.Constraint = False
5218: stepName = "profile14.Dimensions.AddCircularDiameter"
5219: dimension16 = profile14.Dimensions.AddCircularDiameter(circle15)
5220: stepName = "profile14.End"
5221: validation17 = profile14.[End](1)
5222: If CInt(validation17) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation17))
5223: stepName = "profile14.Visible"
5224: profile14.Visible = False
5225: stepName = "helpers.ValidateLoftSections"
5226: array64 = TypedArray("Profile", New Object() {profile3, profile14})
5227: array65 = TypedArray("Object", New Object() {plane1, plane12})
5228: ValidateLoftSections(array64, array65)
5229: stepName = "helpers.BodyVolume"
5230: volume18 = BodyVolume(doc)
5231: stepName = "doc.Models.AddLoftedProtrusion"
5232: array66 = TypedArray("Profile", New Object() {profile3, profile14})
5233: array67 = TypedArray("Int32", New Object() {ApiConstant("FeaturePropertyConstants", "igProfileBasedCrossSection"), ApiConstant("FeaturePropertyConstants", "igProfileBasedCrossSection")})
5234: array68 = TypedArray("Object", New Object() {TypedArray("Double", New Object() {Coordinate(profile3, -0.01, -0.01, 0.0, 0), Coordinate(profile3, -0.01, -0.01, 0.0, 1)}), TypedArray("Double", New Object() {0, 0})})
5235: model = TrySectionShapes(doc.Models, "AddLoftedProtrusion", New Object() {2, array66, array67, array68, Nothing, ApiConstant("FeaturePropertyConstants", "igLeft"), ApiConstant("FeaturePropertyConstants", "igNone"), 0, Nothing, ApiConstant("FeaturePropertyConstants", "igNone"), 0, Nothing, ApiConstant("FeaturePropertyConstants", "igNone"), 0, ApiConstant("FeaturePropertyConstants", "igNone"), 0})
5236: stepName = "helpers.CheckFeature"
5237: CheckFeature(doc, model, volume18, "add", "doc.Models.AddLoftedProtrusion", True)
5238: stepName = "model.LoftedProtrusions.Item"
5239: feature19 = model.LoftedProtrusions.Item(1)
            Case "P11b"
5241: stepName = "helpers.BasePlane"
5242: plane1 = BasePlane(doc, "XY")
5243: stepName = "doc.ProfileSets.Add"
5244: ps2 = doc.ProfileSets.Add()
5245: stepName = "ps2.Profiles.Add"
5246: profile3 = ps2.Profiles.Add(plane1)
5247: stepName = "profile3.Lines2d.AddBy2Points"
5248: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.01, 0.0, 0), Coordinate(profile3, -0.01, -0.01, 0.0, 1), Coordinate(profile3, 0.01, -0.01, 0.0, 0), Coordinate(profile3, 0.01, -0.01, 0.0, 1))
5249: stepName = "profile3.Lines2d.AddBy2Points"
5250: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.01, 0.0, 0), Coordinate(profile3, 0.01, -0.01, 0.0, 1), Coordinate(profile3, 0.01, 0.01, 0.0, 0), Coordinate(profile3, 0.01, 0.01, 0.0, 1))
5251: stepName = "profile3.Lines2d.AddBy2Points"
5252: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.01, 0.0, 0), Coordinate(profile3, 0.01, 0.01, 0.0, 1), Coordinate(profile3, -0.01, 0.01, 0.0, 0), Coordinate(profile3, -0.01, 0.01, 0.0, 1))
5253: stepName = "profile3.Lines2d.AddBy2Points"
5254: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.01, 0.0, 0), Coordinate(profile3, -0.01, 0.01, 0.0, 1), Coordinate(profile3, -0.01, -0.01, 0.0, 0), Coordinate(profile3, -0.01, -0.01, 0.0, 1))
5255: stepName = "profile3.Relations2d.AddKeypoint"
5256: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
5257: stepName = "profile3.Relations2d.AddKeypoint"
5258: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
5259: stepName = "profile3.Relations2d.AddKeypoint"
5260: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
5261: stepName = "profile3.Relations2d.AddKeypoint"
5262: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
5263: stepName = "profile3.Relations2d.AddFix"
5264: profile3.Relations2d.AddFix(line4)
5265: stepName = "profile3.Relations2d.AddFix"
5266: profile3.Relations2d.AddFix(line6)
5267: stepName = "profile3.Dimensions.Constraint"
5268: profile3.Dimensions.Constraint = False
5269: stepName = "profile3.Dimensions.AddLength"
5270: dimension8 = profile3.Dimensions.AddLength(line4)
5271: stepName = "profile3.Dimensions.AddLength"
5272: dimension9 = profile3.Dimensions.AddLength(line5)
5273: stepName = "profile3.End"
5274: validation10 = profile3.[End](1)
5275: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
5276: stepName = "profile3.Visible"
5277: profile3.Visible = False
5278: stepName = "helpers.BasePlane"
5279: plane11 = BasePlane(doc, "XY")
5280: stepName = "doc.RefPlanes.AddParallelByDistance"
5281: plane12 = doc.RefPlanes.AddParallelByDistance(plane11, 0.04, PlaneSide(plane11, 2, 2))
5282: stepName = "doc.ProfileSets.Add"
5283: ps13 = doc.ProfileSets.Add()
5284: stepName = "ps13.Profiles.Add"
5285: profile14 = ps13.Profiles.Add(plane12)
5286: stepName = "profile14.Circles2d.AddByCenterRadius"
5287: circle15 = profile14.Circles2d.AddByCenterRadius(Coordinate(profile14, 0.0, 0.0, 0.04, 0), Coordinate(profile14, 0.0, 0.0, 0.04, 1), 0.005)
5288: stepName = "profile14.Relations2d.AddFix"
5289: profile14.Relations2d.AddFix(circle15)
5290: stepName = "profile14.Dimensions.Constraint"
5291: profile14.Dimensions.Constraint = False
5292: stepName = "profile14.Dimensions.AddCircularDiameter"
5293: dimension16 = profile14.Dimensions.AddCircularDiameter(circle15)
5294: stepName = "profile14.End"
5295: validation17 = profile14.[End](1)
5296: If CInt(validation17) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation17))
5297: stepName = "profile14.Visible"
5298: profile14.Visible = False
5299: stepName = "helpers.ValidateLoftSections"
5300: array69 = TypedArray("Profile", New Object() {profile3, profile14})
5301: array70 = TypedArray("Object", New Object() {plane1, plane12})
5302: ValidateLoftSections(array69, array70)
5303: stepName = "helpers.BodyVolume"
5304: volume18 = BodyVolume(doc)
5305: stepName = "doc.Models.AddLoftedProtrusion"
5306: array71 = TypedArray("Profile", New Object() {profile3, profile14})
5307: array72 = TypedArray("Int32", New Object() {ApiConstant("FeaturePropertyConstants", "igProfileBasedCrossSection"), ApiConstant("FeaturePropertyConstants", "igProfileBasedCrossSection")})
5308: array73 = TypedArray("Object", New Object() {TypedArray("Double", New Object() {Coordinate(profile3, -0.01, -0.01, 0.0, 0), Coordinate(profile3, -0.01, -0.01, 0.0, 1)}), TypedArray("Double", New Object() {0, 0})})
5309: model = TrySectionShapes(doc.Models, "AddLoftedProtrusion", New Object() {2, array71, array72, array73, Nothing, ApiConstant("FeaturePropertyConstants", "igLeft"), ApiConstant("FeaturePropertyConstants", "igNone"), 0, Nothing, ApiConstant("FeaturePropertyConstants", "igNone"), 0, Nothing, ApiConstant("FeaturePropertyConstants", "igNone"), 0, ApiConstant("FeaturePropertyConstants", "igNone"), 0})
5310: stepName = "helpers.CheckFeature"
5311: CheckFeature(doc, model, volume18, "add", "doc.Models.AddLoftedProtrusion", True)
5312: stepName = "model.LoftedProtrusions.Item"
5313: feature19 = model.LoftedProtrusions.Item(1)
            Case "P12a"
5315: stepName = "helpers.ParametricPlate"
5316: model = ParametricPlate(doc, "plate_w", 20, 30, 10, "plate_w/2")
5317: stepName = "helpers.CheckFeature"
5318: CheckFeature(doc, model, 0.0, "add", "parametric plate", True)
            Case "P12b"
5320: stepName = "helpers.ParametricPlate"
5321: model = ParametricPlate(doc, "plate_w", 25, 30, 12.5, "plate_w/2")
5322: stepName = "helpers.CheckFeature"
5323: CheckFeature(doc, model, 0.0, "add", "parametric plate", True)
            Case "P13a"
5325: stepName = "helpers.BasePlane"
5326: plane1 = BasePlane(doc, "XY")
5327: stepName = "doc.RefPlanes.AddParallelByDistance"
5328: plane2 = doc.RefPlanes.AddParallelByDistance(plane1, 0.015, PlaneSide(plane1, 2, 2))
5329: stepName = "doc.ProfileSets.Add"
5330: ps3 = doc.ProfileSets.Add()
5331: stepName = "ps3.Profiles.Add"
5332: profile4 = ps3.Profiles.Add(plane2)
5333: stepName = "profile4.Circles2d.AddByCenterRadius"
5334: circle5 = profile4.Circles2d.AddByCenterRadius(Coordinate(profile4, 0.0, 0.0, 0.015, 0), Coordinate(profile4, 0.0, 0.0, 0.015, 1), 0.005)
5335: stepName = "profile4.Relations2d.AddFix"
5336: profile4.Relations2d.AddFix(circle5)
5337: stepName = "profile4.Dimensions.Constraint"
5338: profile4.Dimensions.Constraint = False
5339: stepName = "profile4.Dimensions.AddCircularDiameter"
5340: dimension6 = profile4.Dimensions.AddCircularDiameter(circle5)
5341: stepName = "profile4.End"
5342: validation7 = profile4.[End](12)
5343: If CInt(validation7) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation7))
5344: stepName = "profile4.Visible"
5345: profile4.Visible = False
5346: stepName = "helpers.BodyVolume"
5347: volume8 = BodyVolume(doc)
5348: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
5349: array74 = TypedArray("Profile", New Object() {profile4})
5350: model = doc.Models.AddFiniteExtrudedProtrusion(1, array74, PlaneSide(plane2, 2, 2), 0.005)
5351: stepName = "helpers.CheckFeature"
5352: CheckFeature(doc, model, volume8, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
5353: stepName = "model.ExtrudedProtrusions.Item"
5354: feature9 = model.ExtrudedProtrusions.Item(1)
            Case "P13b"
5356: stepName = "helpers.BasePlane"
5357: plane1 = BasePlane(doc, "XY")
5358: stepName = "doc.RefPlanes.AddParallelByDistance"
5359: plane2 = doc.RefPlanes.AddParallelByDistance(plane1, 0.02, PlaneSide(plane1, 2, 2))
5360: stepName = "doc.ProfileSets.Add"
5361: ps3 = doc.ProfileSets.Add()
5362: stepName = "ps3.Profiles.Add"
5363: profile4 = ps3.Profiles.Add(plane2)
5364: stepName = "profile4.Circles2d.AddByCenterRadius"
5365: circle5 = profile4.Circles2d.AddByCenterRadius(Coordinate(profile4, 0.0, 0.0, 0.02, 0), Coordinate(profile4, 0.0, 0.0, 0.02, 1), 0.005)
5366: stepName = "profile4.Relations2d.AddFix"
5367: profile4.Relations2d.AddFix(circle5)
5368: stepName = "profile4.Dimensions.Constraint"
5369: profile4.Dimensions.Constraint = False
5370: stepName = "profile4.Dimensions.AddCircularDiameter"
5371: dimension6 = profile4.Dimensions.AddCircularDiameter(circle5)
5372: stepName = "profile4.End"
5373: validation7 = profile4.[End](12)
5374: If CInt(validation7) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation7))
5375: stepName = "profile4.Visible"
5376: profile4.Visible = False
5377: stepName = "helpers.BodyVolume"
5378: volume8 = BodyVolume(doc)
5379: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
5380: array75 = TypedArray("Profile", New Object() {profile4})
5381: model = doc.Models.AddFiniteExtrudedProtrusion(1, array75, PlaneSide(plane2, 2, 2), 0.005)
5382: stepName = "helpers.CheckFeature"
5383: CheckFeature(doc, model, volume8, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
5384: stepName = "model.ExtrudedProtrusions.Item"
5385: feature9 = model.ExtrudedProtrusions.Item(1)
            Case "P14a"
5387: stepName = "helpers.Path3D"
5388: array76 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 0.02, 0.0, 0.0, 0.02, 0.02, 0.01})
5389: path1 = Path3D(doc, array76)
5390: stepName = "helpers.BasePlane"
5391: plane2 = BasePlane(doc, "YZ")
5392: stepName = "doc.ProfileSets.Add"
5393: ps3 = doc.ProfileSets.Add()
5394: stepName = "ps3.Profiles.Add"
5395: profile4 = ps3.Profiles.Add(plane2)
5396: stepName = "profile4.Circles2d.AddByCenterRadius"
5397: circle5 = profile4.Circles2d.AddByCenterRadius(Coordinate(profile4, 0.0, 0.0, 0.0, 0), Coordinate(profile4, 0.0, 0.0, 0.0, 1), 0.0015)
5398: stepName = "profile4.Relations2d.AddFix"
5399: profile4.Relations2d.AddFix(circle5)
5400: stepName = "profile4.Dimensions.Constraint"
5401: profile4.Dimensions.Constraint = False
5402: stepName = "profile4.Dimensions.AddCircularDiameter"
5403: dimension6 = profile4.Dimensions.AddCircularDiameter(circle5)
5404: stepName = "profile4.End"
5405: validation7 = profile4.[End](1)
5406: If CInt(validation7) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation7))
5407: stepName = "profile4.Visible"
5408: profile4.Visible = False
5409: stepName = "helpers.BodyVolume"
5410: volume8 = BodyVolume(doc)
5411: stepName = "helpers.Sweep3D"
5412: model = Sweep3D(doc, path1, profile4)
5413: stepName = "helpers.CheckFeature"
5414: CheckFeature(doc, model, volume8, "add", "doc.Models.AddSweptProtrusion", True)
5415: stepName = "model.SweptProtrusions.Item"
5416: feature9 = model.SweptProtrusions.Item(1)
            Case "P14b"
5418: stepName = "helpers.Path3D"
5419: array77 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 0.02, 0.0, 0.0, 0.02, 0.02, 0.015})
5420: path1 = Path3D(doc, array77)
5421: stepName = "helpers.BasePlane"
5422: plane2 = BasePlane(doc, "YZ")
5423: stepName = "doc.ProfileSets.Add"
5424: ps3 = doc.ProfileSets.Add()
5425: stepName = "ps3.Profiles.Add"
5426: profile4 = ps3.Profiles.Add(plane2)
5427: stepName = "profile4.Circles2d.AddByCenterRadius"
5428: circle5 = profile4.Circles2d.AddByCenterRadius(Coordinate(profile4, 0.0, 0.0, 0.0, 0), Coordinate(profile4, 0.0, 0.0, 0.0, 1), 0.0015)
5429: stepName = "profile4.Relations2d.AddFix"
5430: profile4.Relations2d.AddFix(circle5)
5431: stepName = "profile4.Dimensions.Constraint"
5432: profile4.Dimensions.Constraint = False
5433: stepName = "profile4.Dimensions.AddCircularDiameter"
5434: dimension6 = profile4.Dimensions.AddCircularDiameter(circle5)
5435: stepName = "profile4.End"
5436: validation7 = profile4.[End](1)
5437: If CInt(validation7) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation7))
5438: stepName = "profile4.Visible"
5439: profile4.Visible = False
5440: stepName = "helpers.BodyVolume"
5441: volume8 = BodyVolume(doc)
5442: stepName = "helpers.Sweep3D"
5443: model = Sweep3D(doc, path1, profile4)
5444: stepName = "helpers.CheckFeature"
5445: CheckFeature(doc, model, volume8, "add", "doc.Models.AddSweptProtrusion", True)
5446: stepName = "model.SweptProtrusions.Item"
5447: feature9 = model.SweptProtrusions.Item(1)
            Case "P15a"
5449: stepName = "helpers.BasePlane"
5450: plane1 = BasePlane(doc, "XY")
5451: stepName = "doc.ProfileSets.Add"
5452: ps2 = doc.ProfileSets.Add()
5453: stepName = "ps2.Profiles.Add"
5454: profile3 = ps2.Profiles.Add(plane1)
5455: stepName = "profile3.Lines2d.AddBy2Points"
5456: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
5457: stepName = "profile3.Lines2d.AddBy2Points"
5458: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
5459: stepName = "profile3.Lines2d.AddBy2Points"
5460: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
5461: stepName = "profile3.Lines2d.AddBy2Points"
5462: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
5463: stepName = "profile3.Relations2d.AddKeypoint"
5464: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
5465: stepName = "profile3.Relations2d.AddKeypoint"
5466: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
5467: stepName = "profile3.Relations2d.AddKeypoint"
5468: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
5469: stepName = "profile3.Relations2d.AddKeypoint"
5470: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
5471: stepName = "profile3.Relations2d.AddFix"
5472: profile3.Relations2d.AddFix(line4)
5473: stepName = "profile3.Relations2d.AddFix"
5474: profile3.Relations2d.AddFix(line6)
5475: stepName = "profile3.Dimensions.Constraint"
5476: profile3.Dimensions.Constraint = False
5477: stepName = "profile3.Dimensions.AddLength"
5478: dimension8 = profile3.Dimensions.AddLength(line4)
5479: stepName = "profile3.Dimensions.AddLength"
5480: dimension9 = profile3.Dimensions.AddLength(line5)
5481: stepName = "profile3.End"
5482: validation10 = profile3.[End](12)
5483: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
5484: stepName = "profile3.Visible"
5485: profile3.Visible = False
5486: stepName = "helpers.BodyVolume"
5487: volume11 = BodyVolume(doc)
5488: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
5489: array78 = TypedArray("Profile", New Object() {profile3})
5490: model = doc.Models.AddFiniteExtrudedProtrusion(1, array78, PlaneSide(plane1, 2, 2), 0.01)
5491: stepName = "helpers.CheckFeature"
5492: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
5493: stepName = "model.ExtrudedProtrusions.Item"
5494: feature12 = model.ExtrudedProtrusions.Item(1)
5495: stepName = "helpers.ApplyAppearance"
5496: ApplyAppearance(doc, model, "red", "model")
            Case "P15b"
5498: stepName = "helpers.BasePlane"
5499: plane1 = BasePlane(doc, "XY")
5500: stepName = "doc.ProfileSets.Add"
5501: ps2 = doc.ProfileSets.Add()
5502: stepName = "ps2.Profiles.Add"
5503: profile3 = ps2.Profiles.Add(plane1)
5504: stepName = "profile3.Lines2d.AddBy2Points"
5505: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
5506: stepName = "profile3.Lines2d.AddBy2Points"
5507: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
5508: stepName = "profile3.Lines2d.AddBy2Points"
5509: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
5510: stepName = "profile3.Lines2d.AddBy2Points"
5511: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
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
5535: stepName = "helpers.BodyVolume"
5536: volume11 = BodyVolume(doc)
5537: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
5538: array79 = TypedArray("Profile", New Object() {profile3})
5539: model = doc.Models.AddFiniteExtrudedProtrusion(1, array79, PlaneSide(plane1, 2, 2), 0.01)
5540: stepName = "helpers.CheckFeature"
5541: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
5542: stepName = "model.ExtrudedProtrusions.Item"
5543: feature12 = model.ExtrudedProtrusions.Item(1)
5544: stepName = "helpers.ApplyAppearance"
5545: ApplyAppearance(doc, model, "red", "model")
5546: stepName = "helpers.ApplyAppearance"
5547: ApplyAppearance(doc, model, "red", "model")
5548: stepName = "helpers.FaceAt"
5549: face13 = FaceAt(model, 0.0, 0.0, 0.01, 0, 0, 1)
5550: stepName = "helpers.ApplyAppearance"
5551: ApplyAppearance(doc, face13, "blue", "face")
            Case "P16a"
5553: stepName = "helpers.BasePlane"
5554: plane1 = BasePlane(doc, "XY")
5555: stepName = "doc.ProfileSets.Add"
5556: ps2 = doc.ProfileSets.Add()
5557: stepName = "ps2.Profiles.Add"
5558: profile3 = ps2.Profiles.Add(plane1)
5559: stepName = "profile3.Circles2d.AddByCenterRadius"
5560: circle4 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), 0.0025)
5561: stepName = "profile3.Relations2d.AddFix"
5562: profile3.Relations2d.AddFix(circle4)
5563: stepName = "profile3.Dimensions.Constraint"
5564: profile3.Dimensions.Constraint = False
5565: stepName = "profile3.Dimensions.AddCircularDiameter"
5566: dimension5 = profile3.Dimensions.AddCircularDiameter(circle4)
5567: stepName = "profile3.End"
5568: validation6 = profile3.[End](12)
5569: If CInt(validation6) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation6))
5570: stepName = "profile3.Visible"
5571: profile3.Visible = False
5572: stepName = "helpers.BodyVolume"
5573: volume7 = BodyVolume(doc)
5574: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
5575: array80 = TypedArray("Profile", New Object() {profile3})
5576: model = doc.Models.AddFiniteExtrudedProtrusion(1, array80, PlaneSide(plane1, 2, 2), 0.02)
5577: stepName = "helpers.CheckFeature"
5578: CheckFeature(doc, model, volume7, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
5579: stepName = "model.ExtrudedProtrusions.Item"
5580: feature8 = model.ExtrudedProtrusions.Item(1)
            Case "S01a"
5582: stepName = "helpers.BasePlane"
5583: plane1 = BasePlane(doc, "XY")
5584: stepName = "doc.ProfileSets.Add"
5585: ps2 = doc.ProfileSets.Add()
5586: stepName = "ps2.Profiles.Add"
5587: profile3 = ps2.Profiles.Add(plane1)
5588: stepName = "profile3.Lines2d.AddBy2Points"
5589: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
5590: stepName = "profile3.Lines2d.AddBy2Points"
5591: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
5592: stepName = "profile3.Lines2d.AddBy2Points"
5593: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
5594: stepName = "profile3.Lines2d.AddBy2Points"
5595: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
5596: stepName = "profile3.Relations2d.AddKeypoint"
5597: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
5598: stepName = "profile3.Relations2d.AddKeypoint"
5599: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
5600: stepName = "profile3.Relations2d.AddKeypoint"
5601: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
5602: stepName = "profile3.Relations2d.AddKeypoint"
5603: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
5604: stepName = "profile3.Relations2d.AddFix"
5605: profile3.Relations2d.AddFix(line4)
5606: stepName = "profile3.Relations2d.AddFix"
5607: profile3.Relations2d.AddFix(line6)
5608: stepName = "profile3.Dimensions.Constraint"
5609: profile3.Dimensions.Constraint = False
5610: stepName = "profile3.Dimensions.AddLength"
5611: dimension8 = profile3.Dimensions.AddLength(line4)
5612: stepName = "profile3.Dimensions.AddLength"
5613: dimension9 = profile3.Dimensions.AddLength(line5)
5614: stepName = "profile3.End"
5615: validation10 = profile3.[End](12)
5616: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
5617: stepName = "profile3.Visible"
5618: profile3.Visible = False
5619: stepName = "doc.SetGlobalParameter"
5620: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
5621: stepName = "doc.SetGlobalParameter"
5622: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
5623: stepName = "doc.SetGlobalParameter"
5624: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
5625: stepName = "helpers.BodyVolume"
5626: volume11 = BodyVolume(doc)
5627: stepName = "doc.Models.AddBaseTab"
5628: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
5629: stepName = "helpers.CheckFeature"
5630: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
            Case "S01b"
5632: stepName = "helpers.BasePlane"
5633: plane1 = BasePlane(doc, "XY")
5634: stepName = "doc.ProfileSets.Add"
5635: ps2 = doc.ProfileSets.Add()
5636: stepName = "ps2.Profiles.Add"
5637: profile3 = ps2.Profiles.Add(plane1)
5638: stepName = "profile3.Lines2d.AddBy2Points"
5639: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
5640: stepName = "profile3.Lines2d.AddBy2Points"
5641: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
5642: stepName = "profile3.Lines2d.AddBy2Points"
5643: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
5644: stepName = "profile3.Lines2d.AddBy2Points"
5645: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
5646: stepName = "profile3.Relations2d.AddKeypoint"
5647: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
5648: stepName = "profile3.Relations2d.AddKeypoint"
5649: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
5650: stepName = "profile3.Relations2d.AddKeypoint"
5651: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
5652: stepName = "profile3.Relations2d.AddKeypoint"
5653: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
5654: stepName = "profile3.Relations2d.AddFix"
5655: profile3.Relations2d.AddFix(line4)
5656: stepName = "profile3.Relations2d.AddFix"
5657: profile3.Relations2d.AddFix(line6)
5658: stepName = "profile3.Dimensions.Constraint"
5659: profile3.Dimensions.Constraint = False
5660: stepName = "profile3.Dimensions.AddLength"
5661: dimension8 = profile3.Dimensions.AddLength(line4)
5662: stepName = "profile3.Dimensions.AddLength"
5663: dimension9 = profile3.Dimensions.AddLength(line5)
5664: stepName = "profile3.End"
5665: validation10 = profile3.[End](12)
5666: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
5667: stepName = "profile3.Visible"
5668: profile3.Visible = False
5669: stepName = "doc.SetGlobalParameter"
5670: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.0025)
5671: stepName = "doc.SetGlobalParameter"
5672: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
5673: stepName = "doc.SetGlobalParameter"
5674: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
5675: stepName = "helpers.BodyVolume"
5676: volume11 = BodyVolume(doc)
5677: stepName = "doc.Models.AddBaseTab"
5678: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
5679: stepName = "helpers.CheckFeature"
5680: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
            Case "S02a"
5682: stepName = "helpers.BasePlane"
5683: plane1 = BasePlane(doc, "XY")
5684: stepName = "doc.ProfileSets.Add"
5685: ps2 = doc.ProfileSets.Add()
5686: stepName = "ps2.Profiles.Add"
5687: profile3 = ps2.Profiles.Add(plane1)
5688: stepName = "profile3.Lines2d.AddBy2Points"
5689: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
5690: stepName = "profile3.Lines2d.AddBy2Points"
5691: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
5692: stepName = "profile3.Lines2d.AddBy2Points"
5693: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
5694: stepName = "profile3.Lines2d.AddBy2Points"
5695: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
5696: stepName = "profile3.Relations2d.AddKeypoint"
5697: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
5698: stepName = "profile3.Relations2d.AddKeypoint"
5699: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
5700: stepName = "profile3.Relations2d.AddKeypoint"
5701: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
5702: stepName = "profile3.Relations2d.AddKeypoint"
5703: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
5704: stepName = "profile3.Relations2d.AddFix"
5705: profile3.Relations2d.AddFix(line4)
5706: stepName = "profile3.Relations2d.AddFix"
5707: profile3.Relations2d.AddFix(line6)
5708: stepName = "profile3.Dimensions.Constraint"
5709: profile3.Dimensions.Constraint = False
5710: stepName = "profile3.Dimensions.AddLength"
5711: dimension8 = profile3.Dimensions.AddLength(line4)
5712: stepName = "profile3.Dimensions.AddLength"
5713: dimension9 = profile3.Dimensions.AddLength(line5)
5714: stepName = "profile3.End"
5715: validation10 = profile3.[End](12)
5716: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
5717: stepName = "profile3.Visible"
5718: profile3.Visible = False
5719: stepName = "doc.SetGlobalParameter"
5720: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
5721: stepName = "doc.SetGlobalParameter"
5722: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
5723: stepName = "doc.SetGlobalParameter"
5724: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
5725: stepName = "helpers.BodyVolume"
5726: volume11 = BodyVolume(doc)
5727: stepName = "doc.Models.AddBaseTab"
5728: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
5729: stepName = "helpers.CheckFeature"
5730: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
5731: stepName = "helpers.EdgeAt"
5732: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
5733: stepName = "helpers.FlangeDiagnostic"
5734: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
5735: stepName = "helpers.BodyVolume"
5736: volume15 = BodyVolume(doc)
5737: stepName = "model.MultiEdgeFlanges.Add"
5738: array81 = TypedArray("Object", New Object() {edge12})
5739: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array81, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
5740: stepName = "helpers.CheckFeature"
5741: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
            Case "S02b"
5743: stepName = "helpers.BasePlane"
5744: plane1 = BasePlane(doc, "XY")
5745: stepName = "doc.ProfileSets.Add"
5746: ps2 = doc.ProfileSets.Add()
5747: stepName = "ps2.Profiles.Add"
5748: profile3 = ps2.Profiles.Add(plane1)
5749: stepName = "profile3.Lines2d.AddBy2Points"
5750: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
5751: stepName = "profile3.Lines2d.AddBy2Points"
5752: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
5753: stepName = "profile3.Lines2d.AddBy2Points"
5754: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
5755: stepName = "profile3.Lines2d.AddBy2Points"
5756: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
5757: stepName = "profile3.Relations2d.AddKeypoint"
5758: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
5759: stepName = "profile3.Relations2d.AddKeypoint"
5760: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
5761: stepName = "profile3.Relations2d.AddKeypoint"
5762: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
5763: stepName = "profile3.Relations2d.AddKeypoint"
5764: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
5765: stepName = "profile3.Relations2d.AddFix"
5766: profile3.Relations2d.AddFix(line4)
5767: stepName = "profile3.Relations2d.AddFix"
5768: profile3.Relations2d.AddFix(line6)
5769: stepName = "profile3.Dimensions.Constraint"
5770: profile3.Dimensions.Constraint = False
5771: stepName = "profile3.Dimensions.AddLength"
5772: dimension8 = profile3.Dimensions.AddLength(line4)
5773: stepName = "profile3.Dimensions.AddLength"
5774: dimension9 = profile3.Dimensions.AddLength(line5)
5775: stepName = "profile3.End"
5776: validation10 = profile3.[End](12)
5777: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
5778: stepName = "profile3.Visible"
5779: profile3.Visible = False
5780: stepName = "doc.SetGlobalParameter"
5781: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
5782: stepName = "doc.SetGlobalParameter"
5783: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
5784: stepName = "doc.SetGlobalParameter"
5785: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
5786: stepName = "helpers.BodyVolume"
5787: volume11 = BodyVolume(doc)
5788: stepName = "doc.Models.AddBaseTab"
5789: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
5790: stepName = "helpers.CheckFeature"
5791: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
5792: stepName = "helpers.EdgeAt"
5793: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
5794: stepName = "helpers.FlangeDiagnostic"
5795: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.025, 0.001, 0.44, 1.5707963267948966)
5796: stepName = "helpers.BodyVolume"
5797: volume15 = BodyVolume(doc)
5798: stepName = "model.MultiEdgeFlanges.Add"
5799: array82 = TypedArray("Object", New Object() {edge12})
5800: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array82, 2, 0.025, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
5801: stepName = "helpers.CheckFeature"
5802: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
            Case "S02c"
5804: stepName = "helpers.BasePlane"
5805: plane1 = BasePlane(doc, "XY")
5806: stepName = "doc.ProfileSets.Add"
5807: ps2 = doc.ProfileSets.Add()
5808: stepName = "ps2.Profiles.Add"
5809: profile3 = ps2.Profiles.Add(plane1)
5810: stepName = "profile3.Lines2d.AddBy2Points"
5811: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
5812: stepName = "profile3.Lines2d.AddBy2Points"
5813: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
5814: stepName = "profile3.Lines2d.AddBy2Points"
5815: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
5816: stepName = "profile3.Lines2d.AddBy2Points"
5817: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
5818: stepName = "profile3.Relations2d.AddKeypoint"
5819: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
5820: stepName = "profile3.Relations2d.AddKeypoint"
5821: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
5822: stepName = "profile3.Relations2d.AddKeypoint"
5823: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
5824: stepName = "profile3.Relations2d.AddKeypoint"
5825: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
5826: stepName = "profile3.Relations2d.AddFix"
5827: profile3.Relations2d.AddFix(line4)
5828: stepName = "profile3.Relations2d.AddFix"
5829: profile3.Relations2d.AddFix(line6)
5830: stepName = "profile3.Dimensions.Constraint"
5831: profile3.Dimensions.Constraint = False
5832: stepName = "profile3.Dimensions.AddLength"
5833: dimension8 = profile3.Dimensions.AddLength(line4)
5834: stepName = "profile3.Dimensions.AddLength"
5835: dimension9 = profile3.Dimensions.AddLength(line5)
5836: stepName = "profile3.End"
5837: validation10 = profile3.[End](12)
5838: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
5839: stepName = "profile3.Visible"
5840: profile3.Visible = False
5841: stepName = "doc.SetGlobalParameter"
5842: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
5843: stepName = "doc.SetGlobalParameter"
5844: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
5845: stepName = "doc.SetGlobalParameter"
5846: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
5847: stepName = "helpers.BodyVolume"
5848: volume11 = BodyVolume(doc)
5849: stepName = "doc.Models.AddBaseTab"
5850: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
5851: stepName = "helpers.CheckFeature"
5852: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
5853: stepName = "helpers.EdgeAt"
5854: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
5855: stepName = "helpers.FlangeDiagnostic"
5856: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.0471975511965976)
5857: stepName = "helpers.BodyVolume"
5858: volume15 = BodyVolume(doc)
5859: stepName = "model.MultiEdgeFlanges.Add"
5860: array83 = TypedArray("Object", New Object() {edge12})
5861: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array83, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.0471975511965976, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
5862: stepName = "helpers.CheckFeature"
5863: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
            Case "S02d"
5865: stepName = "helpers.BasePlane"
5866: plane1 = BasePlane(doc, "XY")
5867: stepName = "doc.ProfileSets.Add"
5868: ps2 = doc.ProfileSets.Add()
5869: stepName = "ps2.Profiles.Add"
5870: profile3 = ps2.Profiles.Add(plane1)
5871: stepName = "profile3.Lines2d.AddBy2Points"
5872: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
5873: stepName = "profile3.Lines2d.AddBy2Points"
5874: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
5875: stepName = "profile3.Lines2d.AddBy2Points"
5876: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
5877: stepName = "profile3.Lines2d.AddBy2Points"
5878: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
5879: stepName = "profile3.Relations2d.AddKeypoint"
5880: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
5881: stepName = "profile3.Relations2d.AddKeypoint"
5882: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
5883: stepName = "profile3.Relations2d.AddKeypoint"
5884: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
5885: stepName = "profile3.Relations2d.AddKeypoint"
5886: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
5887: stepName = "profile3.Relations2d.AddFix"
5888: profile3.Relations2d.AddFix(line4)
5889: stepName = "profile3.Relations2d.AddFix"
5890: profile3.Relations2d.AddFix(line6)
5891: stepName = "profile3.Dimensions.Constraint"
5892: profile3.Dimensions.Constraint = False
5893: stepName = "profile3.Dimensions.AddLength"
5894: dimension8 = profile3.Dimensions.AddLength(line4)
5895: stepName = "profile3.Dimensions.AddLength"
5896: dimension9 = profile3.Dimensions.AddLength(line5)
5897: stepName = "profile3.End"
5898: validation10 = profile3.[End](12)
5899: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
5900: stepName = "profile3.Visible"
5901: profile3.Visible = False
5902: stepName = "doc.SetGlobalParameter"
5903: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
5904: stepName = "doc.SetGlobalParameter"
5905: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
5906: stepName = "doc.SetGlobalParameter"
5907: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
5908: stepName = "helpers.BodyVolume"
5909: volume11 = BodyVolume(doc)
5910: stepName = "doc.Models.AddBaseTab"
5911: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
5912: stepName = "helpers.CheckFeature"
5913: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
5914: stepName = "helpers.EdgeAt"
5915: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
5916: stepName = "helpers.FlangeDiagnostic"
5917: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
5918: stepName = "helpers.BodyVolume"
5919: volume15 = BodyVolume(doc)
5920: stepName = "model.MultiEdgeFlanges.Add"
5921: array84 = TypedArray("Object", New Object() {edge12})
5922: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array84, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igInsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
5923: stepName = "helpers.CheckFeature"
5924: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
            Case "S02e"
5926: stepName = "helpers.BasePlane"
5927: plane1 = BasePlane(doc, "XY")
5928: stepName = "doc.ProfileSets.Add"
5929: ps2 = doc.ProfileSets.Add()
5930: stepName = "ps2.Profiles.Add"
5931: profile3 = ps2.Profiles.Add(plane1)
5932: stepName = "profile3.Lines2d.AddBy2Points"
5933: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
5934: stepName = "profile3.Lines2d.AddBy2Points"
5935: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
5936: stepName = "profile3.Lines2d.AddBy2Points"
5937: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
5938: stepName = "profile3.Lines2d.AddBy2Points"
5939: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
5940: stepName = "profile3.Relations2d.AddKeypoint"
5941: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
5942: stepName = "profile3.Relations2d.AddKeypoint"
5943: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
5944: stepName = "profile3.Relations2d.AddKeypoint"
5945: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
5946: stepName = "profile3.Relations2d.AddKeypoint"
5947: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
5948: stepName = "profile3.Relations2d.AddFix"
5949: profile3.Relations2d.AddFix(line4)
5950: stepName = "profile3.Relations2d.AddFix"
5951: profile3.Relations2d.AddFix(line6)
5952: stepName = "profile3.Dimensions.Constraint"
5953: profile3.Dimensions.Constraint = False
5954: stepName = "profile3.Dimensions.AddLength"
5955: dimension8 = profile3.Dimensions.AddLength(line4)
5956: stepName = "profile3.Dimensions.AddLength"
5957: dimension9 = profile3.Dimensions.AddLength(line5)
5958: stepName = "profile3.End"
5959: validation10 = profile3.[End](12)
5960: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
5961: stepName = "profile3.Visible"
5962: profile3.Visible = False
5963: stepName = "doc.SetGlobalParameter"
5964: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
5965: stepName = "doc.SetGlobalParameter"
5966: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
5967: stepName = "doc.SetGlobalParameter"
5968: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
5969: stepName = "helpers.BodyVolume"
5970: volume11 = BodyVolume(doc)
5971: stepName = "doc.Models.AddBaseTab"
5972: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
5973: stepName = "helpers.CheckFeature"
5974: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
5975: stepName = "helpers.EdgeAt"
5976: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
5977: stepName = "helpers.FlangeDiagnostic"
5978: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
5979: stepName = "helpers.BodyVolume"
5980: volume15 = BodyVolume(doc)
5981: stepName = "model.MultiEdgeFlanges.Add"
5982: array85 = TypedArray("Object", New Object() {edge12})
5983: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array85, 2, 0.02, ApiConstant("FeaturePropertyConstants", "igOutside"), System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
5984: stepName = "helpers.CheckFeature"
5985: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
            Case "S02f"
5987: stepName = "helpers.BasePlane"
5988: plane1 = BasePlane(doc, "XY")
5989: stepName = "doc.ProfileSets.Add"
5990: ps2 = doc.ProfileSets.Add()
5991: stepName = "ps2.Profiles.Add"
5992: profile3 = ps2.Profiles.Add(plane1)
5993: stepName = "profile3.Lines2d.AddBy2Points"
5994: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
5995: stepName = "profile3.Lines2d.AddBy2Points"
5996: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
5997: stepName = "profile3.Lines2d.AddBy2Points"
5998: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
5999: stepName = "profile3.Lines2d.AddBy2Points"
6000: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
6001: stepName = "profile3.Relations2d.AddKeypoint"
6002: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
6003: stepName = "profile3.Relations2d.AddKeypoint"
6004: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
6005: stepName = "profile3.Relations2d.AddKeypoint"
6006: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
6007: stepName = "profile3.Relations2d.AddKeypoint"
6008: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
6009: stepName = "profile3.Relations2d.AddFix"
6010: profile3.Relations2d.AddFix(line4)
6011: stepName = "profile3.Relations2d.AddFix"
6012: profile3.Relations2d.AddFix(line6)
6013: stepName = "profile3.Dimensions.Constraint"
6014: profile3.Dimensions.Constraint = False
6015: stepName = "profile3.Dimensions.AddLength"
6016: dimension8 = profile3.Dimensions.AddLength(line4)
6017: stepName = "profile3.Dimensions.AddLength"
6018: dimension9 = profile3.Dimensions.AddLength(line5)
6019: stepName = "profile3.End"
6020: validation10 = profile3.[End](12)
6021: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
6022: stepName = "profile3.Visible"
6023: profile3.Visible = False
6024: stepName = "doc.SetGlobalParameter"
6025: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
6026: stepName = "doc.SetGlobalParameter"
6027: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
6028: stepName = "doc.SetGlobalParameter"
6029: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
6030: stepName = "helpers.BodyVolume"
6031: volume11 = BodyVolume(doc)
6032: stepName = "doc.Models.AddBaseTab"
6033: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
6034: stepName = "helpers.CheckFeature"
6035: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
6036: stepName = "helpers.EdgeAt"
6037: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
6038: stepName = "helpers.FlangeExtent"
6039: extent13 = FlangeExtent(edge12, "width")
6040: stepName = "helpers.FlangeWidth1"
6041: width114 = FlangeWidth1(edge12, "width", 0.02, 0.05)
6042: stepName = "helpers.FlangeWidth2"
6043: width215 = FlangeWidth2(edge12, "width", 0.02, 0.05)
6044: stepName = "helpers.FlangeDiagnostic"
6045: diagnostic16 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
6046: stepName = "helpers.BodyVolume"
6047: volume18 = BodyVolume(doc)
6048: stepName = "model.MultiEdgeFlanges.Add"
6049: array86 = TypedArray("Object", New Object() {edge12})
6050: flange17 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array86, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, extent13, width114, width215, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
6051: stepName = "helpers.CheckFeature"
6052: CheckFeature(doc, flange17, volume18, "add", "model.MultiEdgeFlanges.Add", False)
6053: stepName = "helpers.PartialFlange"
6054: PartialFlange(doc, model, 0.02, 0.05, -1.0)
            Case "S02g"
6056: stepName = "helpers.BasePlane"
6057: plane1 = BasePlane(doc, "XY")
6058: stepName = "doc.ProfileSets.Add"
6059: ps2 = doc.ProfileSets.Add()
6060: stepName = "ps2.Profiles.Add"
6061: profile3 = ps2.Profiles.Add(plane1)
6062: stepName = "profile3.Lines2d.AddBy2Points"
6063: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
6064: stepName = "profile3.Lines2d.AddBy2Points"
6065: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
6066: stepName = "profile3.Lines2d.AddBy2Points"
6067: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
6068: stepName = "profile3.Lines2d.AddBy2Points"
6069: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
6070: stepName = "profile3.Relations2d.AddKeypoint"
6071: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
6072: stepName = "profile3.Relations2d.AddKeypoint"
6073: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
6074: stepName = "profile3.Relations2d.AddKeypoint"
6075: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
6076: stepName = "profile3.Relations2d.AddKeypoint"
6077: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
6078: stepName = "profile3.Relations2d.AddFix"
6079: profile3.Relations2d.AddFix(line4)
6080: stepName = "profile3.Relations2d.AddFix"
6081: profile3.Relations2d.AddFix(line6)
6082: stepName = "profile3.Dimensions.Constraint"
6083: profile3.Dimensions.Constraint = False
6084: stepName = "profile3.Dimensions.AddLength"
6085: dimension8 = profile3.Dimensions.AddLength(line4)
6086: stepName = "profile3.Dimensions.AddLength"
6087: dimension9 = profile3.Dimensions.AddLength(line5)
6088: stepName = "profile3.End"
6089: validation10 = profile3.[End](12)
6090: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
6091: stepName = "profile3.Visible"
6092: profile3.Visible = False
6093: stepName = "doc.SetGlobalParameter"
6094: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
6095: stepName = "doc.SetGlobalParameter"
6096: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
6097: stepName = "doc.SetGlobalParameter"
6098: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
6099: stepName = "helpers.BodyVolume"
6100: volume11 = BodyVolume(doc)
6101: stepName = "doc.Models.AddBaseTab"
6102: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
6103: stepName = "helpers.CheckFeature"
6104: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
6105: stepName = "helpers.EdgeAt"
6106: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
6107: stepName = "helpers.FlangeExtent"
6108: extent13 = FlangeExtent(edge12, "offset")
6109: stepName = "helpers.FlangeWidth1"
6110: width114 = FlangeWidth1(edge12, "offset", 0.01, 0.03)
6111: stepName = "helpers.FlangeWidth2"
6112: width215 = FlangeWidth2(edge12, "offset", 0.01, 0.03)
6113: stepName = "helpers.FlangeDiagnostic"
6114: diagnostic16 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
6115: stepName = "helpers.BodyVolume"
6116: volume18 = BodyVolume(doc)
6117: stepName = "model.MultiEdgeFlanges.Add"
6118: array87 = TypedArray("Object", New Object() {edge12})
6119: flange17 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array87, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, extent13, width114, width215, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
6120: stepName = "helpers.CheckFeature"
6121: CheckFeature(doc, flange17, volume18, "add", "model.MultiEdgeFlanges.Add", False)
6122: stepName = "helpers.PartialFlange"
6123: PartialFlange(doc, model, 0.01, -1.0, 0.03)
            Case "S02h"
6125: stepName = "helpers.BasePlane"
6126: plane1 = BasePlane(doc, "XY")
6127: stepName = "doc.ProfileSets.Add"
6128: ps2 = doc.ProfileSets.Add()
6129: stepName = "ps2.Profiles.Add"
6130: profile3 = ps2.Profiles.Add(plane1)
6131: stepName = "profile3.Lines2d.AddBy2Points"
6132: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
6133: stepName = "profile3.Lines2d.AddBy2Points"
6134: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
6135: stepName = "profile3.Lines2d.AddBy2Points"
6136: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
6137: stepName = "profile3.Lines2d.AddBy2Points"
6138: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
6139: stepName = "profile3.Relations2d.AddKeypoint"
6140: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
6141: stepName = "profile3.Relations2d.AddKeypoint"
6142: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
6143: stepName = "profile3.Relations2d.AddKeypoint"
6144: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
6145: stepName = "profile3.Relations2d.AddKeypoint"
6146: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
6147: stepName = "profile3.Relations2d.AddFix"
6148: profile3.Relations2d.AddFix(line4)
6149: stepName = "profile3.Relations2d.AddFix"
6150: profile3.Relations2d.AddFix(line6)
6151: stepName = "profile3.Dimensions.Constraint"
6152: profile3.Dimensions.Constraint = False
6153: stepName = "profile3.Dimensions.AddLength"
6154: dimension8 = profile3.Dimensions.AddLength(line4)
6155: stepName = "profile3.Dimensions.AddLength"
6156: dimension9 = profile3.Dimensions.AddLength(line5)
6157: stepName = "profile3.End"
6158: validation10 = profile3.[End](12)
6159: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
6160: stepName = "profile3.Visible"
6161: profile3.Visible = False
6162: stepName = "doc.SetGlobalParameter"
6163: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
6164: stepName = "doc.SetGlobalParameter"
6165: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
6166: stepName = "doc.SetGlobalParameter"
6167: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
6168: stepName = "helpers.BodyVolume"
6169: volume11 = BodyVolume(doc)
6170: stepName = "doc.Models.AddBaseTab"
6171: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
6172: stepName = "helpers.CheckFeature"
6173: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
6174: stepName = "helpers.EdgeAt"
6175: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
6176: stepName = "helpers.FlangeDiagnostic"
6177: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
6178: stepName = "helpers.BodyVolume"
6179: volume15 = BodyVolume(doc)
6180: stepName = "model.MultiEdgeFlanges.Add"
6181: array88 = TypedArray("Object", New Object() {edge12})
6182: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array88, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
6183: stepName = "helpers.CheckFeature"
6184: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
6185: stepName = "helpers.FlangeRelief"
6186: FlangeRelief(flange14, "default", -1.0, 0.001)
            Case "S03a"
6188: stepName = "helpers.BasePlane"
6189: plane1 = BasePlane(doc, "XY")
6190: stepName = "doc.ProfileSets.Add"
6191: ps2 = doc.ProfileSets.Add()
6192: stepName = "ps2.Profiles.Add"
6193: profile3 = ps2.Profiles.Add(plane1)
6194: stepName = "profile3.Lines2d.AddBy2Points"
6195: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
6196: stepName = "profile3.Lines2d.AddBy2Points"
6197: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
6198: stepName = "profile3.Lines2d.AddBy2Points"
6199: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
6200: stepName = "profile3.Lines2d.AddBy2Points"
6201: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
6202: stepName = "profile3.Relations2d.AddKeypoint"
6203: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
6204: stepName = "profile3.Relations2d.AddKeypoint"
6205: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
6206: stepName = "profile3.Relations2d.AddKeypoint"
6207: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
6208: stepName = "profile3.Relations2d.AddKeypoint"
6209: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
6210: stepName = "profile3.Relations2d.AddFix"
6211: profile3.Relations2d.AddFix(line4)
6212: stepName = "profile3.Relations2d.AddFix"
6213: profile3.Relations2d.AddFix(line6)
6214: stepName = "profile3.Dimensions.Constraint"
6215: profile3.Dimensions.Constraint = False
6216: stepName = "profile3.Dimensions.AddLength"
6217: dimension8 = profile3.Dimensions.AddLength(line4)
6218: stepName = "profile3.Dimensions.AddLength"
6219: dimension9 = profile3.Dimensions.AddLength(line5)
6220: stepName = "profile3.End"
6221: validation10 = profile3.[End](12)
6222: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
6223: stepName = "profile3.Visible"
6224: profile3.Visible = False
6225: stepName = "doc.SetGlobalParameter"
6226: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
6227: stepName = "doc.SetGlobalParameter"
6228: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
6229: stepName = "doc.SetGlobalParameter"
6230: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
6231: stepName = "helpers.BodyVolume"
6232: volume11 = BodyVolume(doc)
6233: stepName = "doc.Models.AddBaseTab"
6234: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
6235: stepName = "helpers.CheckFeature"
6236: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
6237: stepName = "helpers.BodyVolume"
6238: volume12 = BodyVolume(doc)
6239: stepName = "helpers.MultiFlange"
6240: corner13 = MultiFlange(doc, model, "{""edges"":[{""edge"":{""through"":[50,60,2],""dir"":""X""}},{""edge"":{""through"":[100,30,2],""dir"":""Y""}}],""height"":20,""angle"":90,""direction"":""+Z"",""height_datum"":""default"",""bend_position"":""default"",""bend_radius"":1,""corner_relief"":""round"",""corner_relief_size"":4,""corner_gap"":0.5}", 0.002, 0.001, 0.44)
6241: stepName = "helpers.CheckFeature"
6242: CheckFeature(doc, corner13, volume12, "add", "multi-edge flange", False)
            Case "S03b"
6244: stepName = "helpers.BasePlane"
6245: plane1 = BasePlane(doc, "XY")
6246: stepName = "doc.ProfileSets.Add"
6247: ps2 = doc.ProfileSets.Add()
6248: stepName = "ps2.Profiles.Add"
6249: profile3 = ps2.Profiles.Add(plane1)
6250: stepName = "profile3.Lines2d.AddBy2Points"
6251: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
6252: stepName = "profile3.Lines2d.AddBy2Points"
6253: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
6254: stepName = "profile3.Lines2d.AddBy2Points"
6255: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
6256: stepName = "profile3.Lines2d.AddBy2Points"
6257: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
6258: stepName = "profile3.Relations2d.AddKeypoint"
6259: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
6260: stepName = "profile3.Relations2d.AddKeypoint"
6261: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
6262: stepName = "profile3.Relations2d.AddKeypoint"
6263: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
6264: stepName = "profile3.Relations2d.AddKeypoint"
6265: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
6266: stepName = "profile3.Relations2d.AddFix"
6267: profile3.Relations2d.AddFix(line4)
6268: stepName = "profile3.Relations2d.AddFix"
6269: profile3.Relations2d.AddFix(line6)
6270: stepName = "profile3.Dimensions.Constraint"
6271: profile3.Dimensions.Constraint = False
6272: stepName = "profile3.Dimensions.AddLength"
6273: dimension8 = profile3.Dimensions.AddLength(line4)
6274: stepName = "profile3.Dimensions.AddLength"
6275: dimension9 = profile3.Dimensions.AddLength(line5)
6276: stepName = "profile3.End"
6277: validation10 = profile3.[End](12)
6278: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
6279: stepName = "profile3.Visible"
6280: profile3.Visible = False
6281: stepName = "doc.SetGlobalParameter"
6282: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
6283: stepName = "doc.SetGlobalParameter"
6284: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
6285: stepName = "doc.SetGlobalParameter"
6286: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
6287: stepName = "helpers.BodyVolume"
6288: volume11 = BodyVolume(doc)
6289: stepName = "doc.Models.AddBaseTab"
6290: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
6291: stepName = "helpers.CheckFeature"
6292: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
6293: stepName = "helpers.BodyVolume"
6294: volume12 = BodyVolume(doc)
6295: stepName = "helpers.MultiFlange"
6296: corner13 = MultiFlange(doc, model, "{""edges"":[{""edge"":{""through"":[50,60,2],""dir"":""X""}},{""edge"":{""through"":[100,30,2],""dir"":""Y""}}],""height"":20,""angle"":90,""direction"":""+Z"",""height_datum"":""default"",""bend_position"":""default"",""bend_radius"":1,""corner_relief"":""square"",""corner_relief_size"":4,""corner_gap"":0.5}", 0.002, 0.001, 0.44)
6297: stepName = "helpers.CheckFeature"
6298: CheckFeature(doc, corner13, volume12, "add", "multi-edge flange", False)
            Case "S03c"
6300: stepName = "helpers.BasePlane"
6301: plane1 = BasePlane(doc, "XY")
6302: stepName = "doc.ProfileSets.Add"
6303: ps2 = doc.ProfileSets.Add()
6304: stepName = "ps2.Profiles.Add"
6305: profile3 = ps2.Profiles.Add(plane1)
6306: stepName = "profile3.Lines2d.AddBy2Points"
6307: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
6308: stepName = "profile3.Lines2d.AddBy2Points"
6309: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
6310: stepName = "profile3.Lines2d.AddBy2Points"
6311: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
6312: stepName = "profile3.Lines2d.AddBy2Points"
6313: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
6314: stepName = "profile3.Relations2d.AddKeypoint"
6315: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
6316: stepName = "profile3.Relations2d.AddKeypoint"
6317: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
6318: stepName = "profile3.Relations2d.AddKeypoint"
6319: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
6320: stepName = "profile3.Relations2d.AddKeypoint"
6321: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
6322: stepName = "profile3.Relations2d.AddFix"
6323: profile3.Relations2d.AddFix(line4)
6324: stepName = "profile3.Relations2d.AddFix"
6325: profile3.Relations2d.AddFix(line6)
6326: stepName = "profile3.Dimensions.Constraint"
6327: profile3.Dimensions.Constraint = False
6328: stepName = "profile3.Dimensions.AddLength"
6329: dimension8 = profile3.Dimensions.AddLength(line4)
6330: stepName = "profile3.Dimensions.AddLength"
6331: dimension9 = profile3.Dimensions.AddLength(line5)
6332: stepName = "profile3.End"
6333: validation10 = profile3.[End](12)
6334: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
6335: stepName = "profile3.Visible"
6336: profile3.Visible = False
6337: stepName = "doc.SetGlobalParameter"
6338: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
6339: stepName = "doc.SetGlobalParameter"
6340: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
6341: stepName = "doc.SetGlobalParameter"
6342: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
6343: stepName = "helpers.BodyVolume"
6344: volume11 = BodyVolume(doc)
6345: stepName = "doc.Models.AddBaseTab"
6346: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
6347: stepName = "helpers.CheckFeature"
6348: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
6349: stepName = "helpers.BodyVolume"
6350: volume12 = BodyVolume(doc)
6351: stepName = "helpers.MultiFlange"
6352: corner13 = MultiFlange(doc, model, "{""edges"":[{""edge"":{""through"":[50,60,2],""dir"":""X""}},{""edge"":{""through"":[100,30,2],""dir"":""Y""}}],""height"":20,""angle"":90,""direction"":""+Z"",""height_datum"":""default"",""bend_position"":""default"",""bend_radius"":1,""corner_relief"":""tear"",""corner_relief_size"":4,""corner_gap"":0.5}", 0.002, 0.001, 0.44)
6353: stepName = "helpers.CheckFeature"
6354: CheckFeature(doc, corner13, volume12, "add", "multi-edge flange", False)
            Case "S03d"
6356: stepName = "helpers.BasePlane"
6357: plane1 = BasePlane(doc, "XY")
6358: stepName = "doc.ProfileSets.Add"
6359: ps2 = doc.ProfileSets.Add()
6360: stepName = "ps2.Profiles.Add"
6361: profile3 = ps2.Profiles.Add(plane1)
6362: stepName = "profile3.Lines2d.AddBy2Points"
6363: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
6364: stepName = "profile3.Lines2d.AddBy2Points"
6365: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
6366: stepName = "profile3.Lines2d.AddBy2Points"
6367: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
6368: stepName = "profile3.Lines2d.AddBy2Points"
6369: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
6370: stepName = "profile3.Relations2d.AddKeypoint"
6371: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
6372: stepName = "profile3.Relations2d.AddKeypoint"
6373: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
6374: stepName = "profile3.Relations2d.AddKeypoint"
6375: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
6376: stepName = "profile3.Relations2d.AddKeypoint"
6377: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
6378: stepName = "profile3.Relations2d.AddFix"
6379: profile3.Relations2d.AddFix(line4)
6380: stepName = "profile3.Relations2d.AddFix"
6381: profile3.Relations2d.AddFix(line6)
6382: stepName = "profile3.Dimensions.Constraint"
6383: profile3.Dimensions.Constraint = False
6384: stepName = "profile3.Dimensions.AddLength"
6385: dimension8 = profile3.Dimensions.AddLength(line4)
6386: stepName = "profile3.Dimensions.AddLength"
6387: dimension9 = profile3.Dimensions.AddLength(line5)
6388: stepName = "profile3.End"
6389: validation10 = profile3.[End](12)
6390: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
6391: stepName = "profile3.Visible"
6392: profile3.Visible = False
6393: stepName = "doc.SetGlobalParameter"
6394: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
6395: stepName = "doc.SetGlobalParameter"
6396: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
6397: stepName = "doc.SetGlobalParameter"
6398: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
6399: stepName = "helpers.BodyVolume"
6400: volume11 = BodyVolume(doc)
6401: stepName = "doc.Models.AddBaseTab"
6402: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
6403: stepName = "helpers.CheckFeature"
6404: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
6405: stepName = "helpers.BodyVolume"
6406: volume12 = BodyVolume(doc)
6407: stepName = "helpers.MultiFlange"
6408: corner13 = MultiFlange(doc, model, "{""edges"":[{""edge"":{""through"":[50,60,2],""dir"":""X""}},{""edge"":{""through"":[100,30,2],""dir"":""Y""}}],""height"":20,""angle"":90,""direction"":""+Z"",""height_datum"":""default"",""bend_position"":""default"",""bend_radius"":1,""corner_relief"":""round"",""corner_relief_size"":5,""corner_gap"":0.5}", 0.002, 0.001, 0.44)
6409: stepName = "helpers.CheckFeature"
6410: CheckFeature(doc, corner13, volume12, "add", "multi-edge flange", False)
            Case "S03e"
6412: stepName = "helpers.BasePlane"
6413: plane1 = BasePlane(doc, "XY")
6414: stepName = "doc.ProfileSets.Add"
6415: ps2 = doc.ProfileSets.Add()
6416: stepName = "ps2.Profiles.Add"
6417: profile3 = ps2.Profiles.Add(plane1)
6418: stepName = "profile3.Lines2d.AddBy2Points"
6419: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
6420: stepName = "profile3.Lines2d.AddBy2Points"
6421: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
6422: stepName = "profile3.Lines2d.AddBy2Points"
6423: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
6424: stepName = "profile3.Lines2d.AddBy2Points"
6425: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
6426: stepName = "profile3.Relations2d.AddKeypoint"
6427: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
6428: stepName = "profile3.Relations2d.AddKeypoint"
6429: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
6430: stepName = "profile3.Relations2d.AddKeypoint"
6431: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
6432: stepName = "profile3.Relations2d.AddKeypoint"
6433: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
6434: stepName = "profile3.Relations2d.AddFix"
6435: profile3.Relations2d.AddFix(line4)
6436: stepName = "profile3.Relations2d.AddFix"
6437: profile3.Relations2d.AddFix(line6)
6438: stepName = "profile3.Dimensions.Constraint"
6439: profile3.Dimensions.Constraint = False
6440: stepName = "profile3.Dimensions.AddLength"
6441: dimension8 = profile3.Dimensions.AddLength(line4)
6442: stepName = "profile3.Dimensions.AddLength"
6443: dimension9 = profile3.Dimensions.AddLength(line5)
6444: stepName = "profile3.End"
6445: validation10 = profile3.[End](12)
6446: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
6447: stepName = "profile3.Visible"
6448: profile3.Visible = False
6449: stepName = "doc.SetGlobalParameter"
6450: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
6451: stepName = "doc.SetGlobalParameter"
6452: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
6453: stepName = "doc.SetGlobalParameter"
6454: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
6455: stepName = "helpers.BodyVolume"
6456: volume11 = BodyVolume(doc)
6457: stepName = "doc.Models.AddBaseTab"
6458: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
6459: stepName = "helpers.CheckFeature"
6460: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
6461: stepName = "helpers.BodyVolume"
6462: volume12 = BodyVolume(doc)
6463: stepName = "helpers.MultiFlange"
6464: corner13 = MultiFlange(doc, model, "{""edges"":[{""edge"":{""through"":[50,60,2],""dir"":""X""}},{""edge"":{""through"":[100,30,2],""dir"":""Y""}}],""height"":20,""angle"":90,""direction"":""+Z"",""height_datum"":""default"",""bend_position"":""default"",""bend_radius"":1,""corner_relief"":""round"",""corner_relief_size"":4,""corner_gap"":0.8}", 0.002, 0.001, 0.44)
6465: stepName = "helpers.CheckFeature"
6466: CheckFeature(doc, corner13, volume12, "add", "multi-edge flange", False)
            Case "S04a"
6468: stepName = "helpers.BasePlane"
6469: plane1 = BasePlane(doc, "XY")
6470: stepName = "doc.ProfileSets.Add"
6471: ps2 = doc.ProfileSets.Add()
6472: stepName = "ps2.Profiles.Add"
6473: profile3 = ps2.Profiles.Add(plane1)
6474: stepName = "profile3.Lines2d.AddBy2Points"
6475: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
6476: stepName = "profile3.Lines2d.AddBy2Points"
6477: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
6478: stepName = "profile3.Lines2d.AddBy2Points"
6479: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
6480: stepName = "profile3.Lines2d.AddBy2Points"
6481: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
6482: stepName = "profile3.Relations2d.AddKeypoint"
6483: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
6484: stepName = "profile3.Relations2d.AddKeypoint"
6485: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
6486: stepName = "profile3.Relations2d.AddKeypoint"
6487: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
6488: stepName = "profile3.Relations2d.AddKeypoint"
6489: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
6490: stepName = "profile3.Relations2d.AddFix"
6491: profile3.Relations2d.AddFix(line4)
6492: stepName = "profile3.Relations2d.AddFix"
6493: profile3.Relations2d.AddFix(line6)
6494: stepName = "profile3.Dimensions.Constraint"
6495: profile3.Dimensions.Constraint = False
6496: stepName = "profile3.Dimensions.AddLength"
6497: dimension8 = profile3.Dimensions.AddLength(line4)
6498: stepName = "profile3.Dimensions.AddLength"
6499: dimension9 = profile3.Dimensions.AddLength(line5)
6500: stepName = "profile3.End"
6501: validation10 = profile3.[End](12)
6502: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
6503: stepName = "profile3.Visible"
6504: profile3.Visible = False
6505: stepName = "doc.SetGlobalParameter"
6506: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
6507: stepName = "doc.SetGlobalParameter"
6508: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
6509: stepName = "doc.SetGlobalParameter"
6510: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
6511: stepName = "helpers.BodyVolume"
6512: volume11 = BodyVolume(doc)
6513: stepName = "doc.Models.AddBaseTab"
6514: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
6515: stepName = "helpers.CheckFeature"
6516: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
6517: stepName = "helpers.EdgeAt"
6518: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
6519: stepName = "helpers.FlangeDiagnostic"
6520: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
6521: stepName = "helpers.BodyVolume"
6522: volume15 = BodyVolume(doc)
6523: stepName = "model.MultiEdgeFlanges.Add"
6524: array89 = TypedArray("Object", New Object() {edge12})
6525: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array89, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
6526: stepName = "helpers.CheckFeature"
6527: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
6528: stepName = "helpers.BodyVolume"
6529: volume16 = BodyVolume(doc)
6530: stepName = "helpers.MakeHem"
6531: hem17 = MakeHem(doc, model, "single", "-Y", 0.001, 0.008, 0.002, 0.44)
6532: stepName = "helpers.CheckFeature"
6533: CheckFeature(doc, hem17, volume16, "add", "hem", False)
            Case "S04b"
6535: stepName = "helpers.BasePlane"
6536: plane1 = BasePlane(doc, "XY")
6537: stepName = "doc.ProfileSets.Add"
6538: ps2 = doc.ProfileSets.Add()
6539: stepName = "ps2.Profiles.Add"
6540: profile3 = ps2.Profiles.Add(plane1)
6541: stepName = "profile3.Lines2d.AddBy2Points"
6542: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
6543: stepName = "profile3.Lines2d.AddBy2Points"
6544: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
6545: stepName = "profile3.Lines2d.AddBy2Points"
6546: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
6547: stepName = "profile3.Lines2d.AddBy2Points"
6548: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
6549: stepName = "profile3.Relations2d.AddKeypoint"
6550: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
6551: stepName = "profile3.Relations2d.AddKeypoint"
6552: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
6553: stepName = "profile3.Relations2d.AddKeypoint"
6554: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
6555: stepName = "profile3.Relations2d.AddKeypoint"
6556: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
6557: stepName = "profile3.Relations2d.AddFix"
6558: profile3.Relations2d.AddFix(line4)
6559: stepName = "profile3.Relations2d.AddFix"
6560: profile3.Relations2d.AddFix(line6)
6561: stepName = "profile3.Dimensions.Constraint"
6562: profile3.Dimensions.Constraint = False
6563: stepName = "profile3.Dimensions.AddLength"
6564: dimension8 = profile3.Dimensions.AddLength(line4)
6565: stepName = "profile3.Dimensions.AddLength"
6566: dimension9 = profile3.Dimensions.AddLength(line5)
6567: stepName = "profile3.End"
6568: validation10 = profile3.[End](12)
6569: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
6570: stepName = "profile3.Visible"
6571: profile3.Visible = False
6572: stepName = "doc.SetGlobalParameter"
6573: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
6574: stepName = "doc.SetGlobalParameter"
6575: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
6576: stepName = "doc.SetGlobalParameter"
6577: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
6578: stepName = "helpers.BodyVolume"
6579: volume11 = BodyVolume(doc)
6580: stepName = "doc.Models.AddBaseTab"
6581: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
6582: stepName = "helpers.CheckFeature"
6583: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
6584: stepName = "helpers.EdgeAt"
6585: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
6586: stepName = "helpers.FlangeDiagnostic"
6587: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
6588: stepName = "helpers.BodyVolume"
6589: volume15 = BodyVolume(doc)
6590: stepName = "model.MultiEdgeFlanges.Add"
6591: array90 = TypedArray("Object", New Object() {edge12})
6592: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array90, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
6593: stepName = "helpers.CheckFeature"
6594: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
6595: stepName = "helpers.BodyVolume"
6596: volume16 = BodyVolume(doc)
6597: stepName = "helpers.MakeHem"
6598: hem17 = MakeHem(doc, model, "single", "-Y", 0.0015, 0.008, 0.002, 0.44)
6599: stepName = "helpers.CheckFeature"
6600: CheckFeature(doc, hem17, volume16, "add", "hem", False)
            Case "S04c"
6602: stepName = "helpers.BasePlane"
6603: plane1 = BasePlane(doc, "XY")
6604: stepName = "doc.ProfileSets.Add"
6605: ps2 = doc.ProfileSets.Add()
6606: stepName = "ps2.Profiles.Add"
6607: profile3 = ps2.Profiles.Add(plane1)
6608: stepName = "profile3.Lines2d.AddBy2Points"
6609: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
6610: stepName = "profile3.Lines2d.AddBy2Points"
6611: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
6612: stepName = "profile3.Lines2d.AddBy2Points"
6613: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
6614: stepName = "profile3.Lines2d.AddBy2Points"
6615: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
6616: stepName = "profile3.Relations2d.AddKeypoint"
6617: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
6618: stepName = "profile3.Relations2d.AddKeypoint"
6619: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
6620: stepName = "profile3.Relations2d.AddKeypoint"
6621: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
6622: stepName = "profile3.Relations2d.AddKeypoint"
6623: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
6624: stepName = "profile3.Relations2d.AddFix"
6625: profile3.Relations2d.AddFix(line4)
6626: stepName = "profile3.Relations2d.AddFix"
6627: profile3.Relations2d.AddFix(line6)
6628: stepName = "profile3.Dimensions.Constraint"
6629: profile3.Dimensions.Constraint = False
6630: stepName = "profile3.Dimensions.AddLength"
6631: dimension8 = profile3.Dimensions.AddLength(line4)
6632: stepName = "profile3.Dimensions.AddLength"
6633: dimension9 = profile3.Dimensions.AddLength(line5)
6634: stepName = "profile3.End"
6635: validation10 = profile3.[End](12)
6636: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
6637: stepName = "profile3.Visible"
6638: profile3.Visible = False
6639: stepName = "doc.SetGlobalParameter"
6640: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
6641: stepName = "doc.SetGlobalParameter"
6642: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
6643: stepName = "doc.SetGlobalParameter"
6644: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
6645: stepName = "helpers.BodyVolume"
6646: volume11 = BodyVolume(doc)
6647: stepName = "doc.Models.AddBaseTab"
6648: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
6649: stepName = "helpers.CheckFeature"
6650: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
6651: stepName = "helpers.EdgeAt"
6652: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
6653: stepName = "helpers.FlangeDiagnostic"
6654: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
6655: stepName = "helpers.BodyVolume"
6656: volume15 = BodyVolume(doc)
6657: stepName = "model.MultiEdgeFlanges.Add"
6658: array91 = TypedArray("Object", New Object() {edge12})
6659: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array91, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
6660: stepName = "helpers.CheckFeature"
6661: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
6662: stepName = "helpers.BodyVolume"
6663: volume16 = BodyVolume(doc)
6664: stepName = "helpers.MakeHem"
6665: hem17 = MakeHem(doc, model, "double", "-Y", -1.0, -1.0, 0.002, 0.44)
6666: stepName = "helpers.CheckFeature"
6667: CheckFeature(doc, hem17, volume16, "add", "hem", False)
            Case "S04d"
6669: stepName = "helpers.BasePlane"
6670: plane1 = BasePlane(doc, "XY")
6671: stepName = "doc.ProfileSets.Add"
6672: ps2 = doc.ProfileSets.Add()
6673: stepName = "ps2.Profiles.Add"
6674: profile3 = ps2.Profiles.Add(plane1)
6675: stepName = "profile3.Lines2d.AddBy2Points"
6676: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
6677: stepName = "profile3.Lines2d.AddBy2Points"
6678: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
6679: stepName = "profile3.Lines2d.AddBy2Points"
6680: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
6681: stepName = "profile3.Lines2d.AddBy2Points"
6682: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
6683: stepName = "profile3.Relations2d.AddKeypoint"
6684: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
6685: stepName = "profile3.Relations2d.AddKeypoint"
6686: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
6687: stepName = "profile3.Relations2d.AddKeypoint"
6688: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
6689: stepName = "profile3.Relations2d.AddKeypoint"
6690: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
6691: stepName = "profile3.Relations2d.AddFix"
6692: profile3.Relations2d.AddFix(line4)
6693: stepName = "profile3.Relations2d.AddFix"
6694: profile3.Relations2d.AddFix(line6)
6695: stepName = "profile3.Dimensions.Constraint"
6696: profile3.Dimensions.Constraint = False
6697: stepName = "profile3.Dimensions.AddLength"
6698: dimension8 = profile3.Dimensions.AddLength(line4)
6699: stepName = "profile3.Dimensions.AddLength"
6700: dimension9 = profile3.Dimensions.AddLength(line5)
6701: stepName = "profile3.End"
6702: validation10 = profile3.[End](12)
6703: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
6704: stepName = "profile3.Visible"
6705: profile3.Visible = False
6706: stepName = "doc.SetGlobalParameter"
6707: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
6708: stepName = "doc.SetGlobalParameter"
6709: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
6710: stepName = "doc.SetGlobalParameter"
6711: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
6712: stepName = "helpers.BodyVolume"
6713: volume11 = BodyVolume(doc)
6714: stepName = "doc.Models.AddBaseTab"
6715: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
6716: stepName = "helpers.CheckFeature"
6717: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
6718: stepName = "helpers.EdgeAt"
6719: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
6720: stepName = "helpers.FlangeDiagnostic"
6721: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
6722: stepName = "helpers.BodyVolume"
6723: volume15 = BodyVolume(doc)
6724: stepName = "model.MultiEdgeFlanges.Add"
6725: array92 = TypedArray("Object", New Object() {edge12})
6726: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array92, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
6727: stepName = "helpers.CheckFeature"
6728: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
6729: stepName = "helpers.BodyVolume"
6730: volume16 = BodyVolume(doc)
6731: stepName = "helpers.MakeHem"
6732: hem17 = MakeHem(doc, model, "teardrop", "-Y", -1.0, -1.0, 0.002, 0.44)
6733: stepName = "helpers.CheckFeature"
6734: CheckFeature(doc, hem17, volume16, "add", "hem", False)
            Case "S04e"
6736: stepName = "helpers.BasePlane"
6737: plane1 = BasePlane(doc, "XY")
6738: stepName = "doc.ProfileSets.Add"
6739: ps2 = doc.ProfileSets.Add()
6740: stepName = "ps2.Profiles.Add"
6741: profile3 = ps2.Profiles.Add(plane1)
6742: stepName = "profile3.Lines2d.AddBy2Points"
6743: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
6744: stepName = "profile3.Lines2d.AddBy2Points"
6745: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
6746: stepName = "profile3.Lines2d.AddBy2Points"
6747: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
6748: stepName = "profile3.Lines2d.AddBy2Points"
6749: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
6750: stepName = "profile3.Relations2d.AddKeypoint"
6751: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
6752: stepName = "profile3.Relations2d.AddKeypoint"
6753: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
6754: stepName = "profile3.Relations2d.AddKeypoint"
6755: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
6756: stepName = "profile3.Relations2d.AddKeypoint"
6757: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
6758: stepName = "profile3.Relations2d.AddFix"
6759: profile3.Relations2d.AddFix(line4)
6760: stepName = "profile3.Relations2d.AddFix"
6761: profile3.Relations2d.AddFix(line6)
6762: stepName = "profile3.Dimensions.Constraint"
6763: profile3.Dimensions.Constraint = False
6764: stepName = "profile3.Dimensions.AddLength"
6765: dimension8 = profile3.Dimensions.AddLength(line4)
6766: stepName = "profile3.Dimensions.AddLength"
6767: dimension9 = profile3.Dimensions.AddLength(line5)
6768: stepName = "profile3.End"
6769: validation10 = profile3.[End](12)
6770: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
6771: stepName = "profile3.Visible"
6772: profile3.Visible = False
6773: stepName = "doc.SetGlobalParameter"
6774: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
6775: stepName = "doc.SetGlobalParameter"
6776: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
6777: stepName = "doc.SetGlobalParameter"
6778: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
6779: stepName = "helpers.BodyVolume"
6780: volume11 = BodyVolume(doc)
6781: stepName = "doc.Models.AddBaseTab"
6782: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
6783: stepName = "helpers.CheckFeature"
6784: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
6785: stepName = "helpers.EdgeAt"
6786: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
6787: stepName = "helpers.FlangeDiagnostic"
6788: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
6789: stepName = "helpers.BodyVolume"
6790: volume15 = BodyVolume(doc)
6791: stepName = "model.MultiEdgeFlanges.Add"
6792: array93 = TypedArray("Object", New Object() {edge12})
6793: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array93, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
6794: stepName = "helpers.CheckFeature"
6795: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
6796: stepName = "helpers.BodyVolume"
6797: volume16 = BodyVolume(doc)
6798: stepName = "helpers.MakeHem"
6799: hem17 = MakeHem(doc, model, "rolled", "-Y", -1.0, -1.0, 0.002, 0.44)
6800: stepName = "helpers.CheckFeature"
6801: CheckFeature(doc, hem17, volume16, "add", "hem", False)
            Case "S04f"
6803: stepName = "helpers.BasePlane"
6804: plane1 = BasePlane(doc, "XY")
6805: stepName = "doc.ProfileSets.Add"
6806: ps2 = doc.ProfileSets.Add()
6807: stepName = "ps2.Profiles.Add"
6808: profile3 = ps2.Profiles.Add(plane1)
6809: stepName = "profile3.Lines2d.AddBy2Points"
6810: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
6811: stepName = "profile3.Lines2d.AddBy2Points"
6812: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
6813: stepName = "profile3.Lines2d.AddBy2Points"
6814: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
6815: stepName = "profile3.Lines2d.AddBy2Points"
6816: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
6817: stepName = "profile3.Relations2d.AddKeypoint"
6818: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
6819: stepName = "profile3.Relations2d.AddKeypoint"
6820: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
6821: stepName = "profile3.Relations2d.AddKeypoint"
6822: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
6823: stepName = "profile3.Relations2d.AddKeypoint"
6824: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
6825: stepName = "profile3.Relations2d.AddFix"
6826: profile3.Relations2d.AddFix(line4)
6827: stepName = "profile3.Relations2d.AddFix"
6828: profile3.Relations2d.AddFix(line6)
6829: stepName = "profile3.Dimensions.Constraint"
6830: profile3.Dimensions.Constraint = False
6831: stepName = "profile3.Dimensions.AddLength"
6832: dimension8 = profile3.Dimensions.AddLength(line4)
6833: stepName = "profile3.Dimensions.AddLength"
6834: dimension9 = profile3.Dimensions.AddLength(line5)
6835: stepName = "profile3.End"
6836: validation10 = profile3.[End](12)
6837: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
6838: stepName = "profile3.Visible"
6839: profile3.Visible = False
6840: stepName = "doc.SetGlobalParameter"
6841: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
6842: stepName = "doc.SetGlobalParameter"
6843: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
6844: stepName = "doc.SetGlobalParameter"
6845: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
6846: stepName = "helpers.BodyVolume"
6847: volume11 = BodyVolume(doc)
6848: stepName = "doc.Models.AddBaseTab"
6849: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
6850: stepName = "helpers.CheckFeature"
6851: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
6852: stepName = "helpers.EdgeAt"
6853: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
6854: stepName = "helpers.FlangeDiagnostic"
6855: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
6856: stepName = "helpers.BodyVolume"
6857: volume15 = BodyVolume(doc)
6858: stepName = "model.MultiEdgeFlanges.Add"
6859: array94 = TypedArray("Object", New Object() {edge12})
6860: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array94, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
6861: stepName = "helpers.CheckFeature"
6862: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
6863: stepName = "helpers.BodyVolume"
6864: volume16 = BodyVolume(doc)
6865: stepName = "helpers.MakeHem"
6866: hem17 = MakeHem(doc, model, "single", "+Y", 0.001, 0.008, 0.002, 0.44)
6867: stepName = "helpers.CheckFeature"
6868: CheckFeature(doc, hem17, volume16, "add", "hem", False)
            Case "S04g"
6870: stepName = "helpers.BasePlane"
6871: plane1 = BasePlane(doc, "XY")
6872: stepName = "doc.ProfileSets.Add"
6873: ps2 = doc.ProfileSets.Add()
6874: stepName = "ps2.Profiles.Add"
6875: profile3 = ps2.Profiles.Add(plane1)
6876: stepName = "profile3.Lines2d.AddBy2Points"
6877: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
6878: stepName = "profile3.Lines2d.AddBy2Points"
6879: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
6880: stepName = "profile3.Lines2d.AddBy2Points"
6881: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
6882: stepName = "profile3.Lines2d.AddBy2Points"
6883: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
6884: stepName = "profile3.Relations2d.AddKeypoint"
6885: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
6886: stepName = "profile3.Relations2d.AddKeypoint"
6887: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
6888: stepName = "profile3.Relations2d.AddKeypoint"
6889: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
6890: stepName = "profile3.Relations2d.AddKeypoint"
6891: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
6892: stepName = "profile3.Relations2d.AddFix"
6893: profile3.Relations2d.AddFix(line4)
6894: stepName = "profile3.Relations2d.AddFix"
6895: profile3.Relations2d.AddFix(line6)
6896: stepName = "profile3.Dimensions.Constraint"
6897: profile3.Dimensions.Constraint = False
6898: stepName = "profile3.Dimensions.AddLength"
6899: dimension8 = profile3.Dimensions.AddLength(line4)
6900: stepName = "profile3.Dimensions.AddLength"
6901: dimension9 = profile3.Dimensions.AddLength(line5)
6902: stepName = "profile3.End"
6903: validation10 = profile3.[End](12)
6904: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
6905: stepName = "profile3.Visible"
6906: profile3.Visible = False
6907: stepName = "doc.SetGlobalParameter"
6908: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
6909: stepName = "doc.SetGlobalParameter"
6910: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
6911: stepName = "doc.SetGlobalParameter"
6912: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
6913: stepName = "helpers.BodyVolume"
6914: volume11 = BodyVolume(doc)
6915: stepName = "doc.Models.AddBaseTab"
6916: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
6917: stepName = "helpers.CheckFeature"
6918: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
6919: stepName = "helpers.EdgeAt"
6920: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
6921: stepName = "helpers.FlangeDiagnostic"
6922: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
6923: stepName = "helpers.BodyVolume"
6924: volume15 = BodyVolume(doc)
6925: stepName = "model.MultiEdgeFlanges.Add"
6926: array95 = TypedArray("Object", New Object() {edge12})
6927: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array95, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
6928: stepName = "helpers.CheckFeature"
6929: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
6930: stepName = "helpers.BodyVolume"
6931: volume16 = BodyVolume(doc)
6932: stepName = "helpers.MakeHem"
6933: hem17 = MakeHem(doc, model, "single", "-Y", 0.001, 0.012, 0.002, 0.44)
6934: stepName = "helpers.CheckFeature"
6935: CheckFeature(doc, hem17, volume16, "add", "hem", False)
            Case "S05a"
6937: stepName = "helpers.BasePlane"
6938: plane1 = BasePlane(doc, "XY")
6939: stepName = "doc.ProfileSets.Add"
6940: ps2 = doc.ProfileSets.Add()
6941: stepName = "ps2.Profiles.Add"
6942: profile3 = ps2.Profiles.Add(plane1)
6943: stepName = "profile3.Lines2d.AddBy2Points"
6944: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
6945: stepName = "profile3.Lines2d.AddBy2Points"
6946: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
6947: stepName = "profile3.Lines2d.AddBy2Points"
6948: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
6949: stepName = "profile3.Lines2d.AddBy2Points"
6950: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
6951: stepName = "profile3.Relations2d.AddKeypoint"
6952: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
6953: stepName = "profile3.Relations2d.AddKeypoint"
6954: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
6955: stepName = "profile3.Relations2d.AddKeypoint"
6956: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
6957: stepName = "profile3.Relations2d.AddKeypoint"
6958: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
6959: stepName = "profile3.Relations2d.AddFix"
6960: profile3.Relations2d.AddFix(line4)
6961: stepName = "profile3.Relations2d.AddFix"
6962: profile3.Relations2d.AddFix(line6)
6963: stepName = "profile3.Dimensions.Constraint"
6964: profile3.Dimensions.Constraint = False
6965: stepName = "profile3.Dimensions.AddLength"
6966: dimension8 = profile3.Dimensions.AddLength(line4)
6967: stepName = "profile3.Dimensions.AddLength"
6968: dimension9 = profile3.Dimensions.AddLength(line5)
6969: stepName = "profile3.End"
6970: validation10 = profile3.[End](12)
6971: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
6972: stepName = "profile3.Visible"
6973: profile3.Visible = False
6974: stepName = "doc.SetGlobalParameter"
6975: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
6976: stepName = "doc.SetGlobalParameter"
6977: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
6978: stepName = "doc.SetGlobalParameter"
6979: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
6980: stepName = "helpers.BodyVolume"
6981: volume11 = BodyVolume(doc)
6982: stepName = "doc.Models.AddBaseTab"
6983: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
6984: stepName = "helpers.CheckFeature"
6985: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
6986: stepName = "helpers.BodyVolume"
6987: volume12 = BodyVolume(doc)
6988: stepName = "helpers.MultiFlange"
6989: corner13 = MultiFlange(doc, model, "{""edges"":[{""edge"":{""through"":[50,60,2],""dir"":""X""}},{""edge"":{""through"":[100,30,2],""dir"":""Y""}}],""height"":20,""angle"":90,""direction"":""+Z"",""height_datum"":""default"",""bend_position"":""default"",""bend_radius"":1,""corner_relief"":""round"",""corner_relief_size"":4,""corner_gap"":0.5}", 0.002, 0.001, 0.44)
6990: stepName = "helpers.CheckFeature"
6991: CheckFeature(doc, corner13, volume12, "add", "multi-edge flange", False)
6992: stepName = "helpers.MakeFlatPattern"
6993: MakeFlatPattern(doc, model)
            Case "S06a"
6995: stepName = "helpers.BasePlane"
6996: plane1 = BasePlane(doc, "XY")
6997: stepName = "doc.ProfileSets.Add"
6998: ps2 = doc.ProfileSets.Add()
6999: stepName = "ps2.Profiles.Add"
7000: profile3 = ps2.Profiles.Add(plane1)
7001: stepName = "profile3.Lines2d.AddBy2Points"
7002: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
7003: stepName = "profile3.Lines2d.AddBy2Points"
7004: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
7005: stepName = "profile3.Lines2d.AddBy2Points"
7006: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
7007: stepName = "profile3.Lines2d.AddBy2Points"
7008: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
7009: stepName = "profile3.Relations2d.AddKeypoint"
7010: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
7011: stepName = "profile3.Relations2d.AddKeypoint"
7012: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
7013: stepName = "profile3.Relations2d.AddKeypoint"
7014: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
7015: stepName = "profile3.Relations2d.AddKeypoint"
7016: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
7017: stepName = "profile3.Relations2d.AddFix"
7018: profile3.Relations2d.AddFix(line4)
7019: stepName = "profile3.Relations2d.AddFix"
7020: profile3.Relations2d.AddFix(line6)
7021: stepName = "profile3.Dimensions.Constraint"
7022: profile3.Dimensions.Constraint = False
7023: stepName = "profile3.Dimensions.AddLength"
7024: dimension8 = profile3.Dimensions.AddLength(line4)
7025: stepName = "profile3.Dimensions.AddLength"
7026: dimension9 = profile3.Dimensions.AddLength(line5)
7027: stepName = "profile3.End"
7028: validation10 = profile3.[End](12)
7029: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
7030: stepName = "profile3.Visible"
7031: profile3.Visible = False
7032: stepName = "doc.SetGlobalParameter"
7033: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
7034: stepName = "doc.SetGlobalParameter"
7035: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
7036: stepName = "doc.SetGlobalParameter"
7037: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
7038: stepName = "helpers.BodyVolume"
7039: volume11 = BodyVolume(doc)
7040: stepName = "doc.Models.AddBaseTab"
7041: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
7042: stepName = "helpers.CheckFeature"
7043: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
7044: stepName = "helpers.EdgeAt"
7045: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
7046: stepName = "helpers.FlangeDiagnostic"
7047: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
7048: stepName = "helpers.BodyVolume"
7049: volume15 = BodyVolume(doc)
7050: stepName = "model.MultiEdgeFlanges.Add"
7051: array96 = TypedArray("Object", New Object() {edge12})
7052: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array96, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), ApiConstant("FlangeFeatureConstants", "seFlangeBendReliefRound"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
7053: stepName = "helpers.CheckFeature"
7054: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
7055: stepName = "helpers.FlangeRelief"
7056: FlangeRelief(flange14, "round", 0.003, -1.0)
            Case "S06b"
7058: stepName = "helpers.BasePlane"
7059: plane1 = BasePlane(doc, "XY")
7060: stepName = "doc.ProfileSets.Add"
7061: ps2 = doc.ProfileSets.Add()
7062: stepName = "ps2.Profiles.Add"
7063: profile3 = ps2.Profiles.Add(plane1)
7064: stepName = "profile3.Lines2d.AddBy2Points"
7065: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
7066: stepName = "profile3.Lines2d.AddBy2Points"
7067: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
7068: stepName = "profile3.Lines2d.AddBy2Points"
7069: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
7070: stepName = "profile3.Lines2d.AddBy2Points"
7071: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
7072: stepName = "profile3.Relations2d.AddKeypoint"
7073: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
7074: stepName = "profile3.Relations2d.AddKeypoint"
7075: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
7076: stepName = "profile3.Relations2d.AddKeypoint"
7077: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
7078: stepName = "profile3.Relations2d.AddKeypoint"
7079: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
7080: stepName = "profile3.Relations2d.AddFix"
7081: profile3.Relations2d.AddFix(line4)
7082: stepName = "profile3.Relations2d.AddFix"
7083: profile3.Relations2d.AddFix(line6)
7084: stepName = "profile3.Dimensions.Constraint"
7085: profile3.Dimensions.Constraint = False
7086: stepName = "profile3.Dimensions.AddLength"
7087: dimension8 = profile3.Dimensions.AddLength(line4)
7088: stepName = "profile3.Dimensions.AddLength"
7089: dimension9 = profile3.Dimensions.AddLength(line5)
7090: stepName = "profile3.End"
7091: validation10 = profile3.[End](12)
7092: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
7093: stepName = "profile3.Visible"
7094: profile3.Visible = False
7095: stepName = "doc.SetGlobalParameter"
7096: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
7097: stepName = "doc.SetGlobalParameter"
7098: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
7099: stepName = "doc.SetGlobalParameter"
7100: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
7101: stepName = "helpers.BodyVolume"
7102: volume11 = BodyVolume(doc)
7103: stepName = "doc.Models.AddBaseTab"
7104: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
7105: stepName = "helpers.CheckFeature"
7106: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
7107: stepName = "helpers.EdgeAt"
7108: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
7109: stepName = "helpers.FlangeDiagnostic"
7110: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
7111: stepName = "helpers.BodyVolume"
7112: volume15 = BodyVolume(doc)
7113: stepName = "model.MultiEdgeFlanges.Add"
7114: array97 = TypedArray("Object", New Object() {edge12})
7115: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array97, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
7116: stepName = "helpers.CheckFeature"
7117: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
7118: stepName = "helpers.FlangeRelief"
7119: FlangeRelief(flange14, "straight", 0.003, -1.0)
            Case "S06c"
7121: stepName = "helpers.BasePlane"
7122: plane1 = BasePlane(doc, "XY")
7123: stepName = "doc.ProfileSets.Add"
7124: ps2 = doc.ProfileSets.Add()
7125: stepName = "ps2.Profiles.Add"
7126: profile3 = ps2.Profiles.Add(plane1)
7127: stepName = "profile3.Lines2d.AddBy2Points"
7128: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
7129: stepName = "profile3.Lines2d.AddBy2Points"
7130: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
7131: stepName = "profile3.Lines2d.AddBy2Points"
7132: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
7133: stepName = "profile3.Lines2d.AddBy2Points"
7134: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
7135: stepName = "profile3.Relations2d.AddKeypoint"
7136: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
7137: stepName = "profile3.Relations2d.AddKeypoint"
7138: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
7139: stepName = "profile3.Relations2d.AddKeypoint"
7140: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
7141: stepName = "profile3.Relations2d.AddKeypoint"
7142: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
7143: stepName = "profile3.Relations2d.AddFix"
7144: profile3.Relations2d.AddFix(line4)
7145: stepName = "profile3.Relations2d.AddFix"
7146: profile3.Relations2d.AddFix(line6)
7147: stepName = "profile3.Dimensions.Constraint"
7148: profile3.Dimensions.Constraint = False
7149: stepName = "profile3.Dimensions.AddLength"
7150: dimension8 = profile3.Dimensions.AddLength(line4)
7151: stepName = "profile3.Dimensions.AddLength"
7152: dimension9 = profile3.Dimensions.AddLength(line5)
7153: stepName = "profile3.End"
7154: validation10 = profile3.[End](12)
7155: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
7156: stepName = "profile3.Visible"
7157: profile3.Visible = False
7158: stepName = "doc.SetGlobalParameter"
7159: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
7160: stepName = "doc.SetGlobalParameter"
7161: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
7162: stepName = "doc.SetGlobalParameter"
7163: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
7164: stepName = "helpers.BodyVolume"
7165: volume11 = BodyVolume(doc)
7166: stepName = "doc.Models.AddBaseTab"
7167: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
7168: stepName = "helpers.CheckFeature"
7169: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
7170: stepName = "helpers.EdgeAt"
7171: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
7172: stepName = "helpers.FlangeDiagnostic"
7173: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
7174: stepName = "helpers.BodyVolume"
7175: volume15 = BodyVolume(doc)
7176: stepName = "model.MultiEdgeFlanges.Add"
7177: array98 = TypedArray("Object", New Object() {edge12})
7178: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array98, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
7179: stepName = "helpers.CheckFeature"
7180: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
7181: stepName = "helpers.FlangeRelief"
7182: FlangeRelief(flange14, "default", 0.003, -1.0)
            Case "S06d"
7184: stepName = "helpers.BasePlane"
7185: plane1 = BasePlane(doc, "XY")
7186: stepName = "doc.ProfileSets.Add"
7187: ps2 = doc.ProfileSets.Add()
7188: stepName = "ps2.Profiles.Add"
7189: profile3 = ps2.Profiles.Add(plane1)
7190: stepName = "profile3.Lines2d.AddBy2Points"
7191: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
7192: stepName = "profile3.Lines2d.AddBy2Points"
7193: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
7194: stepName = "profile3.Lines2d.AddBy2Points"
7195: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
7196: stepName = "profile3.Lines2d.AddBy2Points"
7197: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
7198: stepName = "profile3.Relations2d.AddKeypoint"
7199: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
7200: stepName = "profile3.Relations2d.AddKeypoint"
7201: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
7202: stepName = "profile3.Relations2d.AddKeypoint"
7203: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
7204: stepName = "profile3.Relations2d.AddKeypoint"
7205: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
7206: stepName = "profile3.Relations2d.AddFix"
7207: profile3.Relations2d.AddFix(line4)
7208: stepName = "profile3.Relations2d.AddFix"
7209: profile3.Relations2d.AddFix(line6)
7210: stepName = "profile3.Dimensions.Constraint"
7211: profile3.Dimensions.Constraint = False
7212: stepName = "profile3.Dimensions.AddLength"
7213: dimension8 = profile3.Dimensions.AddLength(line4)
7214: stepName = "profile3.Dimensions.AddLength"
7215: dimension9 = profile3.Dimensions.AddLength(line5)
7216: stepName = "profile3.End"
7217: validation10 = profile3.[End](12)
7218: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
7219: stepName = "profile3.Visible"
7220: profile3.Visible = False
7221: stepName = "doc.SetGlobalParameter"
7222: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
7223: stepName = "doc.SetGlobalParameter"
7224: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
7225: stepName = "doc.SetGlobalParameter"
7226: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
7227: stepName = "helpers.BodyVolume"
7228: volume11 = BodyVolume(doc)
7229: stepName = "doc.Models.AddBaseTab"
7230: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
7231: stepName = "helpers.CheckFeature"
7232: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
7233: stepName = "helpers.EdgeAt"
7234: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
7235: stepName = "helpers.FlangeDiagnostic"
7236: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
7237: stepName = "helpers.BodyVolume"
7238: volume15 = BodyVolume(doc)
7239: stepName = "model.MultiEdgeFlanges.Add"
7240: array99 = TypedArray("Object", New Object() {edge12})
7241: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array99, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), ApiConstant("FlangeFeatureConstants", "seFlangeBendReliefRound"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
7242: stepName = "helpers.CheckFeature"
7243: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
7244: stepName = "helpers.FlangeRelief"
7245: FlangeRelief(flange14, "round", -1.0, -1.0)
            Case "S07a"
7247: stepName = "helpers.BasePlane"
7248: plane1 = BasePlane(doc, "XY")
7249: stepName = "doc.ProfileSets.Add"
7250: ps2 = doc.ProfileSets.Add()
7251: stepName = "ps2.Profiles.Add"
7252: profile3 = ps2.Profiles.Add(plane1)
7253: stepName = "profile3.Lines2d.AddBy2Points"
7254: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
7255: stepName = "profile3.Lines2d.AddBy2Points"
7256: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
7257: stepName = "profile3.Lines2d.AddBy2Points"
7258: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
7259: stepName = "profile3.Lines2d.AddBy2Points"
7260: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
7261: stepName = "profile3.Relations2d.AddKeypoint"
7262: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
7263: stepName = "profile3.Relations2d.AddKeypoint"
7264: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
7265: stepName = "profile3.Relations2d.AddKeypoint"
7266: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
7267: stepName = "profile3.Relations2d.AddKeypoint"
7268: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
7269: stepName = "profile3.Relations2d.AddFix"
7270: profile3.Relations2d.AddFix(line4)
7271: stepName = "profile3.Relations2d.AddFix"
7272: profile3.Relations2d.AddFix(line6)
7273: stepName = "profile3.Dimensions.Constraint"
7274: profile3.Dimensions.Constraint = False
7275: stepName = "profile3.Dimensions.AddLength"
7276: dimension8 = profile3.Dimensions.AddLength(line4)
7277: stepName = "profile3.Dimensions.AddLength"
7278: dimension9 = profile3.Dimensions.AddLength(line5)
7279: stepName = "profile3.End"
7280: validation10 = profile3.[End](12)
7281: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
7282: stepName = "profile3.Visible"
7283: profile3.Visible = False
7284: stepName = "doc.SetGlobalParameter"
7285: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
7286: stepName = "doc.SetGlobalParameter"
7287: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
7288: stepName = "doc.SetGlobalParameter"
7289: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
7290: stepName = "helpers.BodyVolume"
7291: volume11 = BodyVolume(doc)
7292: stepName = "doc.Models.AddBaseTab"
7293: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
7294: stepName = "helpers.CheckFeature"
7295: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
7296: stepName = "helpers.EdgeAt"
7297: edge12 = EdgeAt(model, 0.1, 0.06, 0.001, 2)
7298: stepName = "helpers.BodyVolume"
7299: volume14 = BodyVolume(doc)
7300: stepName = "model.Rounds.Add"
7301: array100 = TypedArray("Edge", New Object() {edge12})
7302: array101 = TypedArray("Double", New Object() {0.003})
7303: round13 = model.Rounds.Add(1, array100, array101)
7304: stepName = "helpers.CheckFeature"
7305: CheckFeature(doc, round13, volume14, "change", "model.Rounds.Add", False)
            Case "S07b"
7307: stepName = "helpers.BasePlane"
7308: plane1 = BasePlane(doc, "XY")
7309: stepName = "doc.ProfileSets.Add"
7310: ps2 = doc.ProfileSets.Add()
7311: stepName = "ps2.Profiles.Add"
7312: profile3 = ps2.Profiles.Add(plane1)
7313: stepName = "profile3.Lines2d.AddBy2Points"
7314: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
7315: stepName = "profile3.Lines2d.AddBy2Points"
7316: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
7317: stepName = "profile3.Lines2d.AddBy2Points"
7318: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
7319: stepName = "profile3.Lines2d.AddBy2Points"
7320: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
7321: stepName = "profile3.Relations2d.AddKeypoint"
7322: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
7323: stepName = "profile3.Relations2d.AddKeypoint"
7324: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
7325: stepName = "profile3.Relations2d.AddKeypoint"
7326: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
7327: stepName = "profile3.Relations2d.AddKeypoint"
7328: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
7329: stepName = "profile3.Relations2d.AddFix"
7330: profile3.Relations2d.AddFix(line4)
7331: stepName = "profile3.Relations2d.AddFix"
7332: profile3.Relations2d.AddFix(line6)
7333: stepName = "profile3.Dimensions.Constraint"
7334: profile3.Dimensions.Constraint = False
7335: stepName = "profile3.Dimensions.AddLength"
7336: dimension8 = profile3.Dimensions.AddLength(line4)
7337: stepName = "profile3.Dimensions.AddLength"
7338: dimension9 = profile3.Dimensions.AddLength(line5)
7339: stepName = "profile3.End"
7340: validation10 = profile3.[End](12)
7341: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
7342: stepName = "profile3.Visible"
7343: profile3.Visible = False
7344: stepName = "doc.SetGlobalParameter"
7345: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
7346: stepName = "doc.SetGlobalParameter"
7347: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
7348: stepName = "doc.SetGlobalParameter"
7349: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
7350: stepName = "helpers.BodyVolume"
7351: volume11 = BodyVolume(doc)
7352: stepName = "doc.Models.AddBaseTab"
7353: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
7354: stepName = "helpers.CheckFeature"
7355: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
7356: stepName = "helpers.EdgeAt"
7357: edge12 = EdgeAt(model, 0.1, 0.06, 0.001, 2)
7358: stepName = "helpers.BodyVolume"
7359: volume14 = BodyVolume(doc)
7360: stepName = "model.Rounds.Add"
7361: array102 = TypedArray("Edge", New Object() {edge12})
7362: array103 = TypedArray("Double", New Object() {0.005})
7363: round13 = model.Rounds.Add(1, array102, array103)
7364: stepName = "helpers.CheckFeature"
7365: CheckFeature(doc, round13, volume14, "change", "model.Rounds.Add", False)
            Case "S07c"
7367: stepName = "helpers.BasePlane"
7368: plane1 = BasePlane(doc, "XY")
7369: stepName = "doc.ProfileSets.Add"
7370: ps2 = doc.ProfileSets.Add()
7371: stepName = "ps2.Profiles.Add"
7372: profile3 = ps2.Profiles.Add(plane1)
7373: stepName = "profile3.Lines2d.AddBy2Points"
7374: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
7375: stepName = "profile3.Lines2d.AddBy2Points"
7376: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
7377: stepName = "profile3.Lines2d.AddBy2Points"
7378: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
7379: stepName = "profile3.Lines2d.AddBy2Points"
7380: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
7381: stepName = "profile3.Relations2d.AddKeypoint"
7382: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
7383: stepName = "profile3.Relations2d.AddKeypoint"
7384: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
7385: stepName = "profile3.Relations2d.AddKeypoint"
7386: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
7387: stepName = "profile3.Relations2d.AddKeypoint"
7388: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
7389: stepName = "profile3.Relations2d.AddFix"
7390: profile3.Relations2d.AddFix(line4)
7391: stepName = "profile3.Relations2d.AddFix"
7392: profile3.Relations2d.AddFix(line6)
7393: stepName = "profile3.Dimensions.Constraint"
7394: profile3.Dimensions.Constraint = False
7395: stepName = "profile3.Dimensions.AddLength"
7396: dimension8 = profile3.Dimensions.AddLength(line4)
7397: stepName = "profile3.Dimensions.AddLength"
7398: dimension9 = profile3.Dimensions.AddLength(line5)
7399: stepName = "profile3.End"
7400: validation10 = profile3.[End](12)
7401: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
7402: stepName = "profile3.Visible"
7403: profile3.Visible = False
7404: stepName = "doc.SetGlobalParameter"
7405: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
7406: stepName = "doc.SetGlobalParameter"
7407: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
7408: stepName = "doc.SetGlobalParameter"
7409: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
7410: stepName = "helpers.BodyVolume"
7411: volume11 = BodyVolume(doc)
7412: stepName = "doc.Models.AddBaseTab"
7413: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
7414: stepName = "helpers.CheckFeature"
7415: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
7416: stepName = "helpers.EdgeAt"
7417: edge12 = EdgeAt(model, 0.0, 0.0, 0.001, 2)
7418: stepName = "helpers.EdgeAt"
7419: edge13 = EdgeAt(model, 0.1, 0.0, 0.001, 2)
7420: stepName = "helpers.EdgeAt"
7421: edge14 = EdgeAt(model, 0.1, 0.06, 0.001, 2)
7422: stepName = "helpers.EdgeAt"
7423: edge15 = EdgeAt(model, 0.0, 0.06, 0.001, 2)
7424: stepName = "helpers.BodyVolume"
7425: volume17 = BodyVolume(doc)
7426: stepName = "model.Rounds.Add"
7427: array104 = TypedArray("Edge", New Object() {edge12, edge13, edge14, edge15})
7428: array105 = TypedArray("Double", New Object() {0.003, 0.003, 0.003, 0.003})
7429: round16 = model.Rounds.Add(4, array104, array105)
7430: stepName = "helpers.CheckFeature"
7431: CheckFeature(doc, round16, volume17, "change", "model.Rounds.Add", False)
            Case "S13a"
7433: stepName = "helpers.BasePlane"
7434: plane1 = BasePlane(doc, "XY")
7435: stepName = "doc.ProfileSets.Add"
7436: ps2 = doc.ProfileSets.Add()
7437: stepName = "ps2.Profiles.Add"
7438: profile3 = ps2.Profiles.Add(plane1)
7439: stepName = "profile3.Lines2d.AddBy2Points"
7440: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
7441: stepName = "profile3.Lines2d.AddBy2Points"
7442: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
7443: stepName = "profile3.Lines2d.AddBy2Points"
7444: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
7445: stepName = "profile3.Lines2d.AddBy2Points"
7446: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
7447: stepName = "profile3.Relations2d.AddKeypoint"
7448: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
7449: stepName = "profile3.Relations2d.AddKeypoint"
7450: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
7451: stepName = "profile3.Relations2d.AddKeypoint"
7452: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
7453: stepName = "profile3.Relations2d.AddKeypoint"
7454: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
7455: stepName = "profile3.Relations2d.AddFix"
7456: profile3.Relations2d.AddFix(line4)
7457: stepName = "profile3.Relations2d.AddFix"
7458: profile3.Relations2d.AddFix(line6)
7459: stepName = "profile3.Dimensions.Constraint"
7460: profile3.Dimensions.Constraint = False
7461: stepName = "profile3.Dimensions.AddLength"
7462: dimension8 = profile3.Dimensions.AddLength(line4)
7463: stepName = "profile3.Dimensions.AddLength"
7464: dimension9 = profile3.Dimensions.AddLength(line5)
7465: stepName = "profile3.End"
7466: validation10 = profile3.[End](12)
7467: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
7468: stepName = "profile3.Visible"
7469: profile3.Visible = False
7470: stepName = "doc.SetGlobalParameter"
7471: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
7472: stepName = "doc.SetGlobalParameter"
7473: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
7474: stepName = "doc.SetGlobalParameter"
7475: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
7476: stepName = "helpers.BodyVolume"
7477: volume11 = BodyVolume(doc)
7478: stepName = "doc.Models.AddBaseTab"
7479: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
7480: stepName = "helpers.CheckFeature"
7481: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
7482: stepName = "helpers.FaceAt"
7483: face12 = FaceAt(model, 0.01, 0.01, 0.002, 0, 0, 1)
7484: stepName = "doc.RefPlanes.AddParallelByDistance"
7485: plane13 = doc.RefPlanes.AddParallelByDistance(face12, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
7486: stepName = "doc.ProfileSets.Add"
7487: ps14 = doc.ProfileSets.Add()
7488: stepName = "ps14.Profiles.Add"
7489: profile15 = ps14.Profiles.Add(plane13)
7490: stepName = "profile15.Holes2d.Add"
7491: point16 = profile15.Holes2d.Add(Coordinate(profile15, 0.01, 0.01, 0.002, 0), Coordinate(profile15, 0.01, 0.01, 0.002, 1))
7492: stepName = "profile15.End"
7493: validation17 = profile15.[End](1)
7494: If CInt(validation17) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation17))
7495: stepName = "profile15.Visible"
7496: profile15.Visible = False
7497: stepName = "doc.HoleDataCollection.Add"
7498: holedata18 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.006, 0.0, 0.0, 0.0, 0.0, 0)
7499: stepName = "helpers.BodyVolume"
7500: volume20 = BodyVolume(doc)
7501: stepName = "model.Holes.AddThroughAll"
7502: hole19 = model.Holes.AddThroughAll(profile15, 1, holedata18)
7503: stepName = "helpers.CheckFeature"
7504: CheckFeature(doc, hole19, volume20, "change", "model.Holes.AddThroughAll", False)
            Case "S13b"
7506: stepName = "helpers.BasePlane"
7507: plane1 = BasePlane(doc, "XY")
7508: stepName = "doc.ProfileSets.Add"
7509: ps2 = doc.ProfileSets.Add()
7510: stepName = "ps2.Profiles.Add"
7511: profile3 = ps2.Profiles.Add(plane1)
7512: stepName = "profile3.Lines2d.AddBy2Points"
7513: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
7514: stepName = "profile3.Lines2d.AddBy2Points"
7515: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
7516: stepName = "profile3.Lines2d.AddBy2Points"
7517: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
7518: stepName = "profile3.Lines2d.AddBy2Points"
7519: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
7520: stepName = "profile3.Relations2d.AddKeypoint"
7521: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
7522: stepName = "profile3.Relations2d.AddKeypoint"
7523: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
7524: stepName = "profile3.Relations2d.AddKeypoint"
7525: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
7526: stepName = "profile3.Relations2d.AddKeypoint"
7527: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
7528: stepName = "profile3.Relations2d.AddFix"
7529: profile3.Relations2d.AddFix(line4)
7530: stepName = "profile3.Relations2d.AddFix"
7531: profile3.Relations2d.AddFix(line6)
7532: stepName = "profile3.Dimensions.Constraint"
7533: profile3.Dimensions.Constraint = False
7534: stepName = "profile3.Dimensions.AddLength"
7535: dimension8 = profile3.Dimensions.AddLength(line4)
7536: stepName = "profile3.Dimensions.AddLength"
7537: dimension9 = profile3.Dimensions.AddLength(line5)
7538: stepName = "profile3.End"
7539: validation10 = profile3.[End](12)
7540: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
7541: stepName = "profile3.Visible"
7542: profile3.Visible = False
7543: stepName = "doc.SetGlobalParameter"
7544: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
7545: stepName = "doc.SetGlobalParameter"
7546: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
7547: stepName = "doc.SetGlobalParameter"
7548: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
7549: stepName = "helpers.BodyVolume"
7550: volume11 = BodyVolume(doc)
7551: stepName = "doc.Models.AddBaseTab"
7552: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
7553: stepName = "helpers.CheckFeature"
7554: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
7555: stepName = "helpers.FaceAt"
7556: face12 = FaceAt(model, 0.01, 0.01, 0.002, 0, 0, 1)
7557: stepName = "doc.RefPlanes.AddParallelByDistance"
7558: plane13 = doc.RefPlanes.AddParallelByDistance(face12, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
7559: stepName = "doc.ProfileSets.Add"
7560: ps14 = doc.ProfileSets.Add()
7561: stepName = "ps14.Profiles.Add"
7562: profile15 = ps14.Profiles.Add(plane13)
7563: stepName = "profile15.Holes2d.Add"
7564: point16 = profile15.Holes2d.Add(Coordinate(profile15, 0.01, 0.01, 0.002, 0), Coordinate(profile15, 0.01, 0.01, 0.002, 1))
7565: stepName = "profile15.End"
7566: validation17 = profile15.[End](1)
7567: If CInt(validation17) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation17))
7568: stepName = "profile15.Visible"
7569: profile15.Visible = False
7570: stepName = "doc.HoleDataCollection.Add"
7571: holedata18 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.006, 0.0, 0.0, 0.0, 0.0, 0)
7572: stepName = "helpers.BodyVolume"
7573: volume20 = BodyVolume(doc)
7574: stepName = "model.Holes.AddThroughAll"
7575: hole19 = model.Holes.AddThroughAll(profile15, 1, holedata18)
7576: stepName = "helpers.CheckFeature"
7577: CheckFeature(doc, hole19, volume20, "change", "model.Holes.AddThroughAll", False)
7578: stepName = "helpers.BasePlane"
7579: plane21 = BasePlane(doc, "XY")
7580: stepName = "helpers.BodyVolume"
7581: volume23 = BodyVolume(doc)
7582: stepName = "model.Patterns.AddByRectangular"
7583: array106 = TypedArray("Hole", New Object() {hole19})
7584: pattern22 = model.Patterns.AddByRectangular(1, array106, plane21, 3, 1, 0.015, 0.015, 0, ApiConstant("PatternOffsetTypeConstants", "sePatternFixedOffset"), 0)
7585: stepName = "helpers.CheckFeature"
7586: CheckFeature(doc, pattern22, volume23, "change", "model.Patterns.AddByRectangular", False)
            Case "S13c"
7588: stepName = "helpers.BasePlane"
7589: plane1 = BasePlane(doc, "XY")
7590: stepName = "doc.ProfileSets.Add"
7591: ps2 = doc.ProfileSets.Add()
7592: stepName = "ps2.Profiles.Add"
7593: profile3 = ps2.Profiles.Add(plane1)
7594: stepName = "profile3.Lines2d.AddBy2Points"
7595: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
7596: stepName = "profile3.Lines2d.AddBy2Points"
7597: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
7598: stepName = "profile3.Lines2d.AddBy2Points"
7599: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
7600: stepName = "profile3.Lines2d.AddBy2Points"
7601: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
7602: stepName = "profile3.Relations2d.AddKeypoint"
7603: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
7604: stepName = "profile3.Relations2d.AddKeypoint"
7605: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
7606: stepName = "profile3.Relations2d.AddKeypoint"
7607: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
7608: stepName = "profile3.Relations2d.AddKeypoint"
7609: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
7610: stepName = "profile3.Relations2d.AddFix"
7611: profile3.Relations2d.AddFix(line4)
7612: stepName = "profile3.Relations2d.AddFix"
7613: profile3.Relations2d.AddFix(line6)
7614: stepName = "profile3.Dimensions.Constraint"
7615: profile3.Dimensions.Constraint = False
7616: stepName = "profile3.Dimensions.AddLength"
7617: dimension8 = profile3.Dimensions.AddLength(line4)
7618: stepName = "profile3.Dimensions.AddLength"
7619: dimension9 = profile3.Dimensions.AddLength(line5)
7620: stepName = "profile3.End"
7621: validation10 = profile3.[End](12)
7622: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
7623: stepName = "profile3.Visible"
7624: profile3.Visible = False
7625: stepName = "doc.SetGlobalParameter"
7626: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
7627: stepName = "doc.SetGlobalParameter"
7628: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
7629: stepName = "doc.SetGlobalParameter"
7630: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
7631: stepName = "helpers.BodyVolume"
7632: volume11 = BodyVolume(doc)
7633: stepName = "doc.Models.AddBaseTab"
7634: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
7635: stepName = "helpers.CheckFeature"
7636: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
7637: stepName = "helpers.FaceAt"
7638: face12 = FaceAt(model, 0.01, 0.01, 0.002, 0, 0, 1)
7639: stepName = "doc.RefPlanes.AddParallelByDistance"
7640: plane13 = doc.RefPlanes.AddParallelByDistance(face12, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
7641: stepName = "doc.ProfileSets.Add"
7642: ps14 = doc.ProfileSets.Add()
7643: stepName = "ps14.Profiles.Add"
7644: profile15 = ps14.Profiles.Add(plane13)
7645: stepName = "profile15.Holes2d.Add"
7646: point16 = profile15.Holes2d.Add(Coordinate(profile15, 0.01, 0.01, 0.002, 0), Coordinate(profile15, 0.01, 0.01, 0.002, 1))
7647: stepName = "profile15.End"
7648: validation17 = profile15.[End](1)
7649: If CInt(validation17) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation17))
7650: stepName = "profile15.Visible"
7651: profile15.Visible = False
7652: stepName = "doc.HoleDataCollection.Add"
7653: holedata18 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.006, 0.0, 0.0, 0.0, 0.0, 0)
7654: stepName = "helpers.BodyVolume"
7655: volume20 = BodyVolume(doc)
7656: stepName = "model.Holes.AddThroughAll"
7657: hole19 = model.Holes.AddThroughAll(profile15, 1, holedata18)
7658: stepName = "helpers.CheckFeature"
7659: CheckFeature(doc, hole19, volume20, "change", "model.Holes.AddThroughAll", False)
7660: stepName = "helpers.BasePlane"
7661: plane21 = BasePlane(doc, "XY")
7662: stepName = "helpers.BodyVolume"
7663: volume23 = BodyVolume(doc)
7664: stepName = "model.Patterns.AddByRectangular"
7665: array107 = TypedArray("Hole", New Object() {hole19})
7666: pattern22 = model.Patterns.AddByRectangular(1, array107, plane21, 3, 1, 0.015, 0.015, 0, ApiConstant("PatternOffsetTypeConstants", "sePatternFixedOffset"), 0)
7667: stepName = "helpers.CheckFeature"
7668: CheckFeature(doc, pattern22, volume23, "change", "model.Patterns.AddByRectangular", False)
7669: stepName = "helpers.BasePlane"
7670: plane24 = BasePlane(doc, "YZ")
7671: stepName = "doc.RefPlanes.AddParallelByDistance"
7672: plane25 = doc.RefPlanes.AddParallelByDistance(plane24, 0.05, PlaneSide(plane24, 0, 2))
7673: stepName = "helpers.BasePlane"
7674: plane26 = BasePlane(doc, "YZ")
7675: stepName = "doc.RefPlanes.AddParallelByDistance"
7676: plane27 = doc.RefPlanes.AddParallelByDistance(plane26, 0.05, PlaneSide(plane26, 0, 2))
7677: stepName = "helpers.BodyVolume"
7678: volume29 = BodyVolume(doc)
7679: stepName = "model.MirrorCopies.Add"
7680: array108 = TypedArray("Object", New Object() {hole19, pattern22})
7681: mirror28 = model.MirrorCopies.Add(plane27, 2, array108)
7682: stepName = "helpers.CheckFeature"
7683: CheckFeature(doc, mirror28, volume29, "change", "model.MirrorCopies.Add", False)
            Case "S13d"
7685: stepName = "helpers.BasePlane"
7686: plane1 = BasePlane(doc, "XY")
7687: stepName = "doc.ProfileSets.Add"
7688: ps2 = doc.ProfileSets.Add()
7689: stepName = "ps2.Profiles.Add"
7690: profile3 = ps2.Profiles.Add(plane1)
7691: stepName = "profile3.Lines2d.AddBy2Points"
7692: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
7693: stepName = "profile3.Lines2d.AddBy2Points"
7694: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
7695: stepName = "profile3.Lines2d.AddBy2Points"
7696: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
7697: stepName = "profile3.Lines2d.AddBy2Points"
7698: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
7699: stepName = "profile3.Relations2d.AddKeypoint"
7700: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
7701: stepName = "profile3.Relations2d.AddKeypoint"
7702: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
7703: stepName = "profile3.Relations2d.AddKeypoint"
7704: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
7705: stepName = "profile3.Relations2d.AddKeypoint"
7706: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
7707: stepName = "profile3.Relations2d.AddFix"
7708: profile3.Relations2d.AddFix(line4)
7709: stepName = "profile3.Relations2d.AddFix"
7710: profile3.Relations2d.AddFix(line6)
7711: stepName = "profile3.Dimensions.Constraint"
7712: profile3.Dimensions.Constraint = False
7713: stepName = "profile3.Dimensions.AddLength"
7714: dimension8 = profile3.Dimensions.AddLength(line4)
7715: stepName = "profile3.Dimensions.AddLength"
7716: dimension9 = profile3.Dimensions.AddLength(line5)
7717: stepName = "profile3.End"
7718: validation10 = profile3.[End](12)
7719: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
7720: stepName = "profile3.Visible"
7721: profile3.Visible = False
7722: stepName = "doc.SetGlobalParameter"
7723: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
7724: stepName = "doc.SetGlobalParameter"
7725: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
7726: stepName = "doc.SetGlobalParameter"
7727: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
7728: stepName = "helpers.BodyVolume"
7729: volume11 = BodyVolume(doc)
7730: stepName = "doc.Models.AddBaseTab"
7731: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
7732: stepName = "helpers.CheckFeature"
7733: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
7734: stepName = "helpers.FaceAt"
7735: face12 = FaceAt(model, 0.01, 0.01, 0.002, 0, 0, 1)
7736: stepName = "doc.RefPlanes.AddParallelByDistance"
7737: plane13 = doc.RefPlanes.AddParallelByDistance(face12, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
7738: stepName = "doc.ProfileSets.Add"
7739: ps14 = doc.ProfileSets.Add()
7740: stepName = "ps14.Profiles.Add"
7741: profile15 = ps14.Profiles.Add(plane13)
7742: stepName = "profile15.Holes2d.Add"
7743: point16 = profile15.Holes2d.Add(Coordinate(profile15, 0.01, 0.01, 0.002, 0), Coordinate(profile15, 0.01, 0.01, 0.002, 1))
7744: stepName = "profile15.End"
7745: validation17 = profile15.[End](1)
7746: If CInt(validation17) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation17))
7747: stepName = "profile15.Visible"
7748: profile15.Visible = False
7749: stepName = "doc.HoleDataCollection.Add"
7750: holedata18 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.006, 0.0, 0.0, 0.0, 0.0, 0)
7751: stepName = "helpers.BodyVolume"
7752: volume20 = BodyVolume(doc)
7753: stepName = "model.Holes.AddThroughAll"
7754: hole19 = model.Holes.AddThroughAll(profile15, 1, holedata18)
7755: stepName = "helpers.CheckFeature"
7756: CheckFeature(doc, hole19, volume20, "change", "model.Holes.AddThroughAll", False)
7757: stepName = "helpers.BasePlane"
7758: plane21 = BasePlane(doc, "XY")
7759: stepName = "helpers.BodyVolume"
7760: volume23 = BodyVolume(doc)
7761: stepName = "model.Patterns.AddByRectangular"
7762: array109 = TypedArray("Hole", New Object() {hole19})
7763: pattern22 = model.Patterns.AddByRectangular(1, array109, plane21, 3, 1, 0.015, 0.015, 0, ApiConstant("PatternOffsetTypeConstants", "sePatternFixedOffset"), 0)
7764: stepName = "helpers.CheckFeature"
7765: CheckFeature(doc, pattern22, volume23, "change", "model.Patterns.AddByRectangular", False)
7766: stepName = "helpers.BasePlane"
7767: plane24 = BasePlane(doc, "YZ")
7768: stepName = "doc.RefPlanes.AddParallelByDistance"
7769: plane25 = doc.RefPlanes.AddParallelByDistance(plane24, 0.05, PlaneSide(plane24, 0, 2))
7770: stepName = "helpers.BasePlane"
7771: plane26 = BasePlane(doc, "YZ")
7772: stepName = "doc.RefPlanes.AddParallelByDistance"
7773: plane27 = doc.RefPlanes.AddParallelByDistance(plane26, 0.05, PlaneSide(plane26, 0, 2))
7774: stepName = "helpers.BodyVolume"
7775: volume29 = BodyVolume(doc)
7776: stepName = "model.MirrorCopies.Add"
7777: array110 = TypedArray("Object", New Object() {hole19, pattern22})
7778: mirror28 = model.MirrorCopies.Add(plane27, 2, array110)
7779: stepName = "helpers.CheckFeature"
7780: CheckFeature(doc, mirror28, volume29, "change", "model.MirrorCopies.Add", False)
7781: stepName = "helpers.MakeFlatPattern"
7782: MakeFlatPattern(doc, model)
            Case "A01a"
7784: stepName = "helpers.Dependency"
7785: filename1 = Dependency("P01a")
7786: stepName = "doc.Occurrences.AddByFilename"
7787: occurrence2 = doc.Occurrences.AddByFilename(filename1)
7788: stepName = "helpers.ClearInitialRelations"
7789: ClearInitialRelations(occurrence2)
7790: stepName = "occurrence2.PutTransform"
7791: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
7792: stepName = "doc.Relations3d.AddGround"
7793: ground3 = doc.Relations3d.AddGround(occurrence2)
7794: stepName = "helpers.Dependency"
7795: filename4 = Dependency("P02a")
7796: stepName = "doc.Occurrences.AddByFilename"
7797: occurrence5 = doc.Occurrences.AddByFilename(filename4)
7798: stepName = "helpers.ClearInitialRelations"
7799: ClearInitialRelations(occurrence5)
7800: stepName = "occurrence5.PutTransform"
7801: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
7802: stepName = "helpers.CheckAssembly"
7803: CheckAssembly(doc, 2, 1, 0)
            Case "A01b"
7805: stepName = "helpers.Dependency"
7806: filename1 = Dependency("P01a")
7807: stepName = "doc.Occurrences.AddByFilename"
7808: occurrence2 = doc.Occurrences.AddByFilename(filename1)
7809: stepName = "helpers.ClearInitialRelations"
7810: ClearInitialRelations(occurrence2)
7811: stepName = "occurrence2.PutTransform"
7812: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
7813: stepName = "doc.Relations3d.AddGround"
7814: ground3 = doc.Relations3d.AddGround(occurrence2)
7815: stepName = "helpers.Dependency"
7816: filename4 = Dependency("P02a")
7817: stepName = "doc.Occurrences.AddByFilename"
7818: occurrence5 = doc.Occurrences.AddByFilename(filename4)
7819: stepName = "helpers.ClearInitialRelations"
7820: ClearInitialRelations(occurrence5)
7821: stepName = "occurrence5.PutTransform"
7822: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
7823: stepName = "ground3.Delete"
7824: ground3.Delete()
7825: stepName = "helpers.CheckAssembly"
7826: CheckAssembly(doc, 2, 0, 0)
            Case "A01c"
7828: stepName = "helpers.Dependency"
7829: filename1 = Dependency("P01a")
7830: stepName = "doc.Occurrences.AddByFilename"
7831: occurrence2 = doc.Occurrences.AddByFilename(filename1)
7832: stepName = "helpers.ClearInitialRelations"
7833: ClearInitialRelations(occurrence2)
7834: stepName = "occurrence2.PutTransform"
7835: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
7836: stepName = "doc.Relations3d.AddGround"
7837: ground3 = doc.Relations3d.AddGround(occurrence2)
7838: stepName = "helpers.Dependency"
7839: filename4 = Dependency("P02a")
7840: stepName = "doc.Occurrences.AddByFilename"
7841: occurrence5 = doc.Occurrences.AddByFilename(filename4)
7842: stepName = "helpers.ClearInitialRelations"
7843: ClearInitialRelations(occurrence5)
7844: stepName = "occurrence5.PutTransform"
7845: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
7846: stepName = "doc.Relations3d.AddGround"
7847: ground6 = doc.Relations3d.AddGround(occurrence5)
7848: stepName = "helpers.CheckAssembly"
7849: CheckAssembly(doc, 2, 2, 0)
            Case "A01d"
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
7869: stepName = "occurrence5.Visible"
7870: occurrence5.Visible = False
7871: stepName = "helpers.CheckAssembly"
7872: CheckAssembly(doc, 2, 1, 0)
            Case "A01e"
7874: stepName = "helpers.Dependency"
7875: filename1 = Dependency("P01a")
7876: stepName = "doc.Occurrences.AddByFilename"
7877: occurrence2 = doc.Occurrences.AddByFilename(filename1)
7878: stepName = "helpers.ClearInitialRelations"
7879: ClearInitialRelations(occurrence2)
7880: stepName = "occurrence2.PutTransform"
7881: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
7882: stepName = "doc.Relations3d.AddGround"
7883: ground3 = doc.Relations3d.AddGround(occurrence2)
7884: stepName = "helpers.Dependency"
7885: filename4 = Dependency("P02a")
7886: stepName = "doc.Occurrences.AddByFilename"
7887: occurrence5 = doc.Occurrences.AddByFilename(filename4)
7888: stepName = "helpers.ClearInitialRelations"
7889: ClearInitialRelations(occurrence5)
7890: stepName = "occurrence5.PutTransform"
7891: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
7892: stepName = "helpers.SuppressOccurrence"
7893: SuppressOccurrence(occurrence5, True)
7894: stepName = "helpers.CheckAssembly"
7895: CheckAssembly(doc, 1, 1, 0)
            Case "A02a"
7897: stepName = "helpers.Dependency"
7898: filename1 = Dependency("P01a")
7899: stepName = "doc.Occurrences.AddByFilename"
7900: occurrence2 = doc.Occurrences.AddByFilename(filename1)
7901: stepName = "helpers.ClearInitialRelations"
7902: ClearInitialRelations(occurrence2)
7903: stepName = "occurrence2.PutTransform"
7904: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
7905: stepName = "doc.Relations3d.AddGround"
7906: ground3 = doc.Relations3d.AddGround(occurrence2)
7907: stepName = "helpers.Dependency"
7908: filename4 = Dependency("P02a")
7909: stepName = "doc.Occurrences.AddByFilename"
7910: occurrence5 = doc.Occurrences.AddByFilename(filename4)
7911: stepName = "helpers.ClearInitialRelations"
7912: ClearInitialRelations(occurrence5)
7913: stepName = "occurrence5.PutTransform"
7914: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
7915: stepName = "occurrence5.OccurrenceDocument.Models.Item"
7916: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
7917: stepName = "helpers.FaceAt"
7918: face7 = FaceAt(componentmodel6, 0.025, 0.0, 0.0, 0, 0, -1)
7919: stepName = "doc.CreateReference"
7920: reference8 = doc.CreateReference(occurrence5, face7)
7921: stepName = "occurrence2.OccurrenceDocument.Models.Item"
7922: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
7923: stepName = "helpers.FaceAt"
7924: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.01, 0, 0, 1)
7925: stepName = "doc.CreateReference"
7926: reference11 = doc.CreateReference(occurrence2, face10)
7927: stepName = "doc.Relations3d.AddPlanar"
7928: array111 = TypedArray("Double", New Object() {0.025, 0.0, 0.0})
7929: array112 = TypedArray("Double", New Object() {0.0, 0.0, 0.01})
7930: relation12 = doc.Relations3d.AddPlanar(reference8, reference11, False, array111, array112)
7931: stepName = "relation12.FixedOffset"
7932: relation12.FixedOffset = True
7933: stepName = "relation12.Offset"
7934: relation12.Offset = 0.0
7935: stepName = "relation12.NormalsAligned"
7936: relation12.NormalsAligned = False
7937: stepName = "helpers.CheckJoint"
7938: CheckJoint(relation12, "planar", 0.0, 0.0, False)
7939: stepName = "helpers.CheckAssembly"
7940: CheckAssembly(doc, 2, 2, 1)
            Case "A02b"
7942: stepName = "helpers.Dependency"
7943: filename1 = Dependency("P01a")
7944: stepName = "doc.Occurrences.AddByFilename"
7945: occurrence2 = doc.Occurrences.AddByFilename(filename1)
7946: stepName = "helpers.ClearInitialRelations"
7947: ClearInitialRelations(occurrence2)
7948: stepName = "occurrence2.PutTransform"
7949: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
7950: stepName = "doc.Relations3d.AddGround"
7951: ground3 = doc.Relations3d.AddGround(occurrence2)
7952: stepName = "helpers.Dependency"
7953: filename4 = Dependency("P02a")
7954: stepName = "doc.Occurrences.AddByFilename"
7955: occurrence5 = doc.Occurrences.AddByFilename(filename4)
7956: stepName = "helpers.ClearInitialRelations"
7957: ClearInitialRelations(occurrence5)
7958: stepName = "occurrence5.PutTransform"
7959: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
7960: stepName = "occurrence5.OccurrenceDocument.Models.Item"
7961: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
7962: stepName = "helpers.FaceAt"
7963: face7 = FaceAt(componentmodel6, 0.025, 0.0, 0.0, 0, 0, -1)
7964: stepName = "doc.CreateReference"
7965: reference8 = doc.CreateReference(occurrence5, face7)
7966: stepName = "occurrence2.OccurrenceDocument.Models.Item"
7967: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
7968: stepName = "helpers.FaceAt"
7969: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.01, 0, 0, 1)
7970: stepName = "doc.CreateReference"
7971: reference11 = doc.CreateReference(occurrence2, face10)
7972: stepName = "doc.Relations3d.AddPlanar"
7973: array113 = TypedArray("Double", New Object() {0.025, 0.0, 0.0})
7974: array114 = TypedArray("Double", New Object() {0.0, 0.0, 0.01})
7975: relation12 = doc.Relations3d.AddPlanar(reference8, reference11, False, array113, array114)
7976: stepName = "relation12.FixedOffset"
7977: relation12.FixedOffset = True
7978: stepName = "relation12.Offset"
7979: relation12.Offset = 0.005
7980: stepName = "relation12.NormalsAligned"
7981: relation12.NormalsAligned = False
7982: stepName = "helpers.CheckJoint"
7983: CheckJoint(relation12, "planar", 0.005, 0.0, False)
7984: stepName = "helpers.CheckAssembly"
7985: CheckAssembly(doc, 2, 2, 1)
            Case "A03a"
7987: stepName = "helpers.Dependency"
7988: filename1 = Dependency("P01a")
7989: stepName = "doc.Occurrences.AddByFilename"
7990: occurrence2 = doc.Occurrences.AddByFilename(filename1)
7991: stepName = "helpers.ClearInitialRelations"
7992: ClearInitialRelations(occurrence2)
7993: stepName = "occurrence2.PutTransform"
7994: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
7995: stepName = "doc.Relations3d.AddGround"
7996: ground3 = doc.Relations3d.AddGround(occurrence2)
7997: stepName = "helpers.Dependency"
7998: filename4 = Dependency("P02a")
7999: stepName = "doc.Occurrences.AddByFilename"
8000: occurrence5 = doc.Occurrences.AddByFilename(filename4)
8001: stepName = "helpers.ClearInitialRelations"
8002: ClearInitialRelations(occurrence5)
8003: stepName = "occurrence5.PutTransform"
8004: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
8005: stepName = "occurrence5.OccurrenceDocument.Models.Item"
8006: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
8007: stepName = "helpers.FaceAt"
8008: face7 = FaceAt(componentmodel6, 0.025, 0.0, 0.0, 0, 0, -1)
8009: stepName = "doc.CreateReference"
8010: reference8 = doc.CreateReference(occurrence5, face7)
8011: stepName = "occurrence2.OccurrenceDocument.Models.Item"
8012: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
8013: stepName = "helpers.FaceAt"
8014: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.0, 0, 0, -1)
8015: stepName = "doc.CreateReference"
8016: reference11 = doc.CreateReference(occurrence2, face10)
8017: stepName = "doc.Relations3d.AddPlanar"
8018: array115 = TypedArray("Double", New Object() {0.025, 0.0, 0.0})
8019: array116 = TypedArray("Double", New Object() {0.0, 0.0, 0.0})
8020: relation12 = doc.Relations3d.AddPlanar(reference8, reference11, True, array115, array116)
8021: stepName = "relation12.FixedOffset"
8022: relation12.FixedOffset = True
8023: stepName = "relation12.Offset"
8024: relation12.Offset = 0.0
8025: stepName = "relation12.NormalsAligned"
8026: relation12.NormalsAligned = True
8027: stepName = "helpers.CheckJoint"
8028: CheckJoint(relation12, "planar", 0.0, 0.0, True)
8029: stepName = "helpers.CheckAssembly"
8030: CheckAssembly(doc, 2, 2, 1)
            Case "A03b"
8032: stepName = "helpers.Dependency"
8033: filename1 = Dependency("P01a")
8034: stepName = "doc.Occurrences.AddByFilename"
8035: occurrence2 = doc.Occurrences.AddByFilename(filename1)
8036: stepName = "helpers.ClearInitialRelations"
8037: ClearInitialRelations(occurrence2)
8038: stepName = "occurrence2.PutTransform"
8039: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
8040: stepName = "doc.Relations3d.AddGround"
8041: ground3 = doc.Relations3d.AddGround(occurrence2)
8042: stepName = "helpers.Dependency"
8043: filename4 = Dependency("P02a")
8044: stepName = "doc.Occurrences.AddByFilename"
8045: occurrence5 = doc.Occurrences.AddByFilename(filename4)
8046: stepName = "helpers.ClearInitialRelations"
8047: ClearInitialRelations(occurrence5)
8048: stepName = "occurrence5.PutTransform"
8049: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
8050: stepName = "occurrence5.OccurrenceDocument.Models.Item"
8051: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
8052: stepName = "helpers.FaceAt"
8053: face7 = FaceAt(componentmodel6, 0.025, 0.0, 0.0, 0, 0, -1)
8054: stepName = "doc.CreateReference"
8055: reference8 = doc.CreateReference(occurrence5, face7)
8056: stepName = "occurrence2.OccurrenceDocument.Models.Item"
8057: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
8058: stepName = "helpers.FaceAt"
8059: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.0, 0, 0, -1)
8060: stepName = "doc.CreateReference"
8061: reference11 = doc.CreateReference(occurrence2, face10)
8062: stepName = "doc.Relations3d.AddPlanar"
8063: array117 = TypedArray("Double", New Object() {0.025, 0.0, 0.0})
8064: array118 = TypedArray("Double", New Object() {0.0, 0.0, 0.0})
8065: relation12 = doc.Relations3d.AddPlanar(reference8, reference11, True, array117, array118)
8066: stepName = "relation12.FixedOffset"
8067: relation12.FixedOffset = True
8068: stepName = "relation12.Offset"
8069: relation12.Offset = 0.005
8070: stepName = "relation12.NormalsAligned"
8071: relation12.NormalsAligned = True
8072: stepName = "helpers.CheckJoint"
8073: CheckJoint(relation12, "planar", 0.005, 0.0, True)
8074: stepName = "helpers.CheckAssembly"
8075: CheckAssembly(doc, 2, 2, 1)
            Case "A04a"
8077: stepName = "helpers.Dependency"
8078: filename1 = Dependency("P01a")
8079: stepName = "doc.Occurrences.AddByFilename"
8080: occurrence2 = doc.Occurrences.AddByFilename(filename1)
8081: stepName = "helpers.ClearInitialRelations"
8082: ClearInitialRelations(occurrence2)
8083: stepName = "occurrence2.PutTransform"
8084: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
8085: stepName = "doc.Relations3d.AddGround"
8086: ground3 = doc.Relations3d.AddGround(occurrence2)
8087: stepName = "helpers.Dependency"
8088: filename4 = Dependency("P02a")
8089: stepName = "doc.Occurrences.AddByFilename"
8090: occurrence5 = doc.Occurrences.AddByFilename(filename4)
8091: stepName = "helpers.ClearInitialRelations"
8092: ClearInitialRelations(occurrence5)
8093: stepName = "occurrence5.PutTransform"
8094: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
8095: stepName = "occurrence2.OccurrenceDocument.Models.Item"
8096: componentmodel6 = occurrence2.OccurrenceDocument.Models.Item(1)
8097: stepName = "helpers.FaceAt"
8098: face7 = FaceAt(componentmodel6, 0.0, 0.0, 0.01, 0, 0, 1)
8099: stepName = "doc.CreateReference"
8100: reference8 = doc.CreateReference(occurrence2, face7)
8101: stepName = "occurrence5.OccurrenceDocument.Models.Item"
8102: componentmodel9 = occurrence5.OccurrenceDocument.Models.Item(1)
8103: stepName = "helpers.FaceAt"
8104: face10 = FaceAt(componentmodel9, 0.025, 0.0, 0.04, 0, 0, 1)
8105: stepName = "doc.CreateReference"
8106: reference11 = doc.CreateReference(occurrence5, face10)
8107: stepName = "doc.Relations3d.AddAngular"
8108: relation12 = doc.Relations3d.AddAngular(reference8, reference11, False, False, occurrence2, occurrence5, 0.5235987755982988, True, True, True)
8109: stepName = "helpers.CheckJoint"
8110: CheckJoint(relation12, "angular", 0.0, 0.5235987755982988, False)
8111: stepName = "helpers.CheckAssembly"
8112: CheckAssembly(doc, 2, 2, 1)
            Case "A04b"
8114: stepName = "helpers.Dependency"
8115: filename1 = Dependency("P01a")
8116: stepName = "doc.Occurrences.AddByFilename"
8117: occurrence2 = doc.Occurrences.AddByFilename(filename1)
8118: stepName = "helpers.ClearInitialRelations"
8119: ClearInitialRelations(occurrence2)
8120: stepName = "occurrence2.PutTransform"
8121: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
8122: stepName = "doc.Relations3d.AddGround"
8123: ground3 = doc.Relations3d.AddGround(occurrence2)
8124: stepName = "helpers.Dependency"
8125: filename4 = Dependency("P02a")
8126: stepName = "doc.Occurrences.AddByFilename"
8127: occurrence5 = doc.Occurrences.AddByFilename(filename4)
8128: stepName = "helpers.ClearInitialRelations"
8129: ClearInitialRelations(occurrence5)
8130: stepName = "occurrence5.PutTransform"
8131: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
8132: stepName = "occurrence2.OccurrenceDocument.Models.Item"
8133: componentmodel6 = occurrence2.OccurrenceDocument.Models.Item(1)
8134: stepName = "helpers.FaceAt"
8135: face7 = FaceAt(componentmodel6, 0.0, 0.0, 0.01, 0, 0, 1)
8136: stepName = "doc.CreateReference"
8137: reference8 = doc.CreateReference(occurrence2, face7)
8138: stepName = "occurrence5.OccurrenceDocument.Models.Item"
8139: componentmodel9 = occurrence5.OccurrenceDocument.Models.Item(1)
8140: stepName = "helpers.FaceAt"
8141: face10 = FaceAt(componentmodel9, 0.025, 0.0, 0.04, 0, 0, 1)
8142: stepName = "doc.CreateReference"
8143: reference11 = doc.CreateReference(occurrence5, face10)
8144: stepName = "doc.Relations3d.AddAngular"
8145: relation12 = doc.Relations3d.AddAngular(reference8, reference11, False, False, occurrence2, occurrence5, 0.7853981633974483, True, True, True)
8146: stepName = "helpers.CheckJoint"
8147: CheckJoint(relation12, "angular", 0.0, 0.7853981633974483, False)
8148: stepName = "helpers.CheckAssembly"
8149: CheckAssembly(doc, 2, 2, 1)
            Case "A05a"
8151: stepName = "helpers.Dependency"
8152: filename1 = Dependency("P03a")
8153: stepName = "doc.Occurrences.AddByFilename"
8154: occurrence2 = doc.Occurrences.AddByFilename(filename1)
8155: stepName = "helpers.ClearInitialRelations"
8156: ClearInitialRelations(occurrence2)
8157: stepName = "occurrence2.PutTransform"
8158: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
8159: stepName = "doc.Relations3d.AddGround"
8160: ground3 = doc.Relations3d.AddGround(occurrence2)
8161: stepName = "helpers.Dependency"
8162: filename4 = Dependency("P16a")
8163: stepName = "doc.Occurrences.AddByFilename"
8164: occurrence5 = doc.Occurrences.AddByFilename(filename4)
8165: stepName = "helpers.ClearInitialRelations"
8166: ClearInitialRelations(occurrence5)
8167: stepName = "occurrence5.PutTransform"
8168: occurrence5.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
8169: stepName = "occurrence5.OccurrenceDocument.Models.Item"
8170: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
8171: stepName = "helpers.CurvedEdgeAt"
8172: edge7 = CurvedEdgeAt(componentmodel6, 0.0025, 0.0, 0.0, 0, 1, 0)
8173: stepName = "doc.CreateReference"
8174: reference8 = doc.CreateReference(occurrence5, edge7)
8175: stepName = "occurrence2.OccurrenceDocument.Models.Item"
8176: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
8177: stepName = "helpers.CurvedEdgeAt"
8178: edge10 = CurvedEdgeAt(componentmodel9, 0.0025, 0.0, 0.01, 0, 1, 0)
8179: stepName = "doc.CreateReference"
8180: reference11 = doc.CreateReference(occurrence2, edge10)
8181: stepName = "occurrence5.OccurrenceDocument.Models.Item"
8182: componentmodel12 = occurrence5.OccurrenceDocument.Models.Item(1)
8183: stepName = "helpers.FaceAt"
8184: face13 = FaceAt(componentmodel12, 0.0025, 0.0, 0.0, 1, 0, 0)
8185: stepName = "doc.CreateReference"
8186: reference14 = doc.CreateReference(occurrence5, face13)
8187: stepName = "occurrence2.OccurrenceDocument.Models.Item"
8188: componentmodel15 = occurrence2.OccurrenceDocument.Models.Item(1)
8189: stepName = "helpers.FaceAt"
8190: face16 = FaceAt(componentmodel15, 0.0025, 0.0, 0.01, -1, 0, 0)
8191: stepName = "doc.CreateReference"
8192: reference17 = doc.CreateReference(occurrence2, face16)
8193: stepName = "doc.Relations3d.AddAxial"
8194: axial18 = doc.Relations3d.AddAxial(reference14, reference17, False)
8195: stepName = "occurrence5.OccurrenceDocument.Models.Item"
8196: componentmodel19 = occurrence5.OccurrenceDocument.Models.Item(1)
8197: stepName = "helpers.FaceAt"
8198: face20 = FaceAt(componentmodel19, 0.0025, 0.0, 0.0, 0, 0, -1)
8199: stepName = "doc.CreateReference"
8200: reference21 = doc.CreateReference(occurrence5, face20)
8201: stepName = "occurrence2.OccurrenceDocument.Models.Item"
8202: componentmodel22 = occurrence2.OccurrenceDocument.Models.Item(1)
8203: stepName = "helpers.FaceAt"
8204: face23 = FaceAt(componentmodel22, 0.0025, 0.0, 0.01, 0, 0, 1)
8205: stepName = "doc.CreateReference"
8206: reference24 = doc.CreateReference(occurrence2, face23)
8207: stepName = "doc.Relations3d.AddPlanar"
8208: array119 = TypedArray("Double", New Object() {0.0025, 0.0, 0.0})
8209: array120 = TypedArray("Double", New Object() {0.0025, 0.0, 0.01})
8210: relation25 = doc.Relations3d.AddPlanar(reference21, reference24, False, array119, array120)
8211: stepName = "relation25.FixedOffset"
8212: relation25.FixedOffset = True
8213: stepName = "relation25.Offset"
8214: relation25.Offset = 0.0
8215: stepName = "relation25.NormalsAligned"
8216: relation25.NormalsAligned = False
8217: stepName = "helpers.CheckJoint"
8218: CheckJoint(axial18, "axial", 0.0, 0.0, False)
8219: stepName = "helpers.CheckJoint"
8220: CheckJoint(relation25, "planar", 0.0, 0.0, False)
8221: stepName = "helpers.CheckAssembly"
8222: CheckAssembly(doc, 2, 3, 2)
            Case "A05b"
8224: stepName = "helpers.Dependency"
8225: filename1 = Dependency("P03a")
8226: stepName = "doc.Occurrences.AddByFilename"
8227: occurrence2 = doc.Occurrences.AddByFilename(filename1)
8228: stepName = "helpers.ClearInitialRelations"
8229: ClearInitialRelations(occurrence2)
8230: stepName = "occurrence2.PutTransform"
8231: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
8232: stepName = "doc.Relations3d.AddGround"
8233: ground3 = doc.Relations3d.AddGround(occurrence2)
8234: stepName = "helpers.Dependency"
8235: filename4 = Dependency("P16a")
8236: stepName = "doc.Occurrences.AddByFilename"
8237: occurrence5 = doc.Occurrences.AddByFilename(filename4)
8238: stepName = "helpers.ClearInitialRelations"
8239: ClearInitialRelations(occurrence5)
8240: stepName = "occurrence5.PutTransform"
8241: occurrence5.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
8242: stepName = "occurrence5.OccurrenceDocument.Models.Item"
8243: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
8244: stepName = "helpers.CurvedEdgeAt"
8245: edge7 = CurvedEdgeAt(componentmodel6, 0.0025, 0.0, 0.0, 0, 1, 0)
8246: stepName = "doc.CreateReference"
8247: reference8 = doc.CreateReference(occurrence5, edge7)
8248: stepName = "occurrence2.OccurrenceDocument.Models.Item"
8249: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
8250: stepName = "helpers.CurvedEdgeAt"
8251: edge10 = CurvedEdgeAt(componentmodel9, 0.0025, 0.0, 0.01, 0, 1, 0)
8252: stepName = "doc.CreateReference"
8253: reference11 = doc.CreateReference(occurrence2, edge10)
8254: stepName = "occurrence5.OccurrenceDocument.Models.Item"
8255: componentmodel12 = occurrence5.OccurrenceDocument.Models.Item(1)
8256: stepName = "helpers.FaceAt"
8257: face13 = FaceAt(componentmodel12, 0.0025, 0.0, 0.0, 1, 0, 0)
8258: stepName = "doc.CreateReference"
8259: reference14 = doc.CreateReference(occurrence5, face13)
8260: stepName = "occurrence2.OccurrenceDocument.Models.Item"
8261: componentmodel15 = occurrence2.OccurrenceDocument.Models.Item(1)
8262: stepName = "helpers.FaceAt"
8263: face16 = FaceAt(componentmodel15, 0.0025, 0.0, 0.01, -1, 0, 0)
8264: stepName = "doc.CreateReference"
8265: reference17 = doc.CreateReference(occurrence2, face16)
8266: stepName = "doc.Relations3d.AddAxial"
8267: axial18 = doc.Relations3d.AddAxial(reference14, reference17, False)
8268: stepName = "occurrence5.OccurrenceDocument.Models.Item"
8269: componentmodel19 = occurrence5.OccurrenceDocument.Models.Item(1)
8270: stepName = "helpers.FaceAt"
8271: face20 = FaceAt(componentmodel19, 0.0025, 0.0, 0.0, 0, 0, -1)
8272: stepName = "doc.CreateReference"
8273: reference21 = doc.CreateReference(occurrence5, face20)
8274: stepName = "occurrence2.OccurrenceDocument.Models.Item"
8275: componentmodel22 = occurrence2.OccurrenceDocument.Models.Item(1)
8276: stepName = "helpers.FaceAt"
8277: face23 = FaceAt(componentmodel22, 0.0025, 0.0, 0.01, 0, 0, 1)
8278: stepName = "doc.CreateReference"
8279: reference24 = doc.CreateReference(occurrence2, face23)
8280: stepName = "doc.Relations3d.AddPlanar"
8281: array121 = TypedArray("Double", New Object() {0.0025, 0.0, 0.0})
8282: array122 = TypedArray("Double", New Object() {0.0025, 0.0, 0.01})
8283: relation25 = doc.Relations3d.AddPlanar(reference21, reference24, False, array121, array122)
8284: stepName = "relation25.FixedOffset"
8285: relation25.FixedOffset = True
8286: stepName = "relation25.Offset"
8287: relation25.Offset = 0.002
8288: stepName = "relation25.NormalsAligned"
8289: relation25.NormalsAligned = False
8290: stepName = "helpers.CheckJoint"
8291: CheckJoint(axial18, "axial", 0.0, 0.0, False)
8292: stepName = "helpers.CheckJoint"
8293: CheckJoint(relation25, "planar", 0.002, 0.0, False)
8294: stepName = "helpers.CheckAssembly"
8295: CheckAssembly(doc, 2, 3, 2)
            Case "A06a"
8297: stepName = "helpers.Dependency"
8298: filename1 = Dependency("P01a")
8299: stepName = "doc.Occurrences.AddByFilename"
8300: occurrence2 = doc.Occurrences.AddByFilename(filename1)
8301: stepName = "helpers.ClearInitialRelations"
8302: ClearInitialRelations(occurrence2)
8303: stepName = "occurrence2.PutTransform"
8304: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
8305: stepName = "doc.Relations3d.AddGround"
8306: ground3 = doc.Relations3d.AddGround(occurrence2)
8307: stepName = "helpers.Dependency"
8308: filename4 = Dependency("P16a")
8309: stepName = "doc.Occurrences.AddByFilename"
8310: occurrence5 = doc.Occurrences.AddByFilename(filename4)
8311: stepName = "helpers.ClearInitialRelations"
8312: ClearInitialRelations(occurrence5)
8313: stepName = "occurrence5.PutTransform"
8314: occurrence5.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
8315: stepName = "occurrence5.OccurrenceDocument.Models.Item"
8316: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
8317: stepName = "helpers.FaceAt"
8318: face7 = FaceAt(componentmodel6, 0.0025, 0.0, 0.01, 1, 0, 0)
8319: stepName = "doc.CreateReference"
8320: reference8 = doc.CreateReference(occurrence5, face7)
8321: stepName = "occurrence2.OccurrenceDocument.Models.Item"
8322: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
8323: stepName = "helpers.FaceAt"
8324: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.01, 0, 0, 1)
8325: stepName = "doc.CreateReference"
8326: reference11 = doc.CreateReference(occurrence2, face10)
8327: stepName = "doc.Relations3d.AddTangent"
8328: array123 = TypedArray("Double", New Object() {0.0025, 0.0, 0.01})
8329: array124 = TypedArray("Double", New Object() {0.0, 0.0, 0.01})
8330: relation12 = doc.Relations3d.AddTangent(reference8, reference11, array123, array124, 0.0, True)
8331: stepName = "helpers.CheckJoint"
8332: CheckJoint(relation12, "tangent", 0.0, 0.0, False)
8333: stepName = "helpers.CheckAssembly"
8334: CheckAssembly(doc, 2, 2, 1)
            Case "A06b"
8336: stepName = "helpers.Dependency"
8337: filename1 = Dependency("P01a")
8338: stepName = "doc.Occurrences.AddByFilename"
8339: occurrence2 = doc.Occurrences.AddByFilename(filename1)
8340: stepName = "helpers.ClearInitialRelations"
8341: ClearInitialRelations(occurrence2)
8342: stepName = "occurrence2.PutTransform"
8343: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
8344: stepName = "doc.Relations3d.AddGround"
8345: ground3 = doc.Relations3d.AddGround(occurrence2)
8346: stepName = "helpers.Dependency"
8347: filename4 = Dependency("P16a")
8348: stepName = "doc.Occurrences.AddByFilename"
8349: occurrence5 = doc.Occurrences.AddByFilename(filename4)
8350: stepName = "helpers.ClearInitialRelations"
8351: ClearInitialRelations(occurrence5)
8352: stepName = "occurrence5.PutTransform"
8353: occurrence5.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
8354: stepName = "occurrence5.OccurrenceDocument.Models.Item"
8355: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
8356: stepName = "helpers.FaceAt"
8357: face7 = FaceAt(componentmodel6, 0.0025, 0.0, 0.01, 1, 0, 0)
8358: stepName = "doc.CreateReference"
8359: reference8 = doc.CreateReference(occurrence5, face7)
8360: stepName = "occurrence2.OccurrenceDocument.Models.Item"
8361: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
8362: stepName = "helpers.FaceAt"
8363: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.01, 0, 0, 1)
8364: stepName = "doc.CreateReference"
8365: reference11 = doc.CreateReference(occurrence2, face10)
8366: stepName = "doc.Relations3d.AddTangent"
8367: array125 = TypedArray("Double", New Object() {0.0025, 0.0, 0.01})
8368: array126 = TypedArray("Double", New Object() {0.0, 0.0, 0.01})
8369: relation12 = doc.Relations3d.AddTangent(reference8, reference11, array125, array126, 0.0, False)
8370: stepName = "helpers.CheckJoint"
8371: CheckJoint(relation12, "tangent", 0.0, 0.0, False)
8372: stepName = "helpers.CheckAssembly"
8373: CheckAssembly(doc, 2, 2, 1)
            Case "A07a"
8375: stepName = "helpers.Dependency"
8376: filename1 = Dependency("P01a")
8377: stepName = "doc.Occurrences.AddByFilename"
8378: occurrence2 = doc.Occurrences.AddByFilename(filename1)
8379: stepName = "helpers.ClearInitialRelations"
8380: ClearInitialRelations(occurrence2)
8381: stepName = "occurrence2.PutTransform"
8382: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
8383: stepName = "doc.Relations3d.AddGround"
8384: ground3 = doc.Relations3d.AddGround(occurrence2)
8385: stepName = "helpers.Dependency"
8386: filename4 = Dependency("P02a")
8387: stepName = "doc.Occurrences.AddByFilename"
8388: occurrence5 = doc.Occurrences.AddByFilename(filename4)
8389: stepName = "helpers.ClearInitialRelations"
8390: ClearInitialRelations(occurrence5)
8391: stepName = "occurrence5.PutTransform"
8392: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
8393: stepName = "helpers.PatternOccurrence"
8394: PatternOccurrence(doc, occurrence5, "linear", 3, 0.07, "X")
8395: stepName = "helpers.CheckPlacements"
8396: array127 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 70.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 140.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 210.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0})
8397: CheckPlacements(doc, array127)
8398: stepName = "helpers.CheckDistinctOccurrences"
8399: CheckDistinctOccurrences(doc, 4)
8400: stepName = "helpers.CheckAssembly"
8401: CheckAssembly(doc, -1, 1, 0)
            Case "A07b"
8403: stepName = "helpers.Dependency"
8404: filename1 = Dependency("P01a")
8405: stepName = "doc.Occurrences.AddByFilename"
8406: occurrence2 = doc.Occurrences.AddByFilename(filename1)
8407: stepName = "helpers.ClearInitialRelations"
8408: ClearInitialRelations(occurrence2)
8409: stepName = "occurrence2.PutTransform"
8410: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
8411: stepName = "doc.Relations3d.AddGround"
8412: ground3 = doc.Relations3d.AddGround(occurrence2)
8413: stepName = "helpers.Dependency"
8414: filename4 = Dependency("P02a")
8415: stepName = "doc.Occurrences.AddByFilename"
8416: occurrence5 = doc.Occurrences.AddByFilename(filename4)
8417: stepName = "helpers.ClearInitialRelations"
8418: ClearInitialRelations(occurrence5)
8419: stepName = "occurrence5.PutTransform"
8420: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
8421: stepName = "helpers.PatternOccurrence"
8422: PatternOccurrence(doc, occurrence5, "linear", 4, 0.07, "X")
8423: stepName = "helpers.CheckPlacements"
8424: array128 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 70.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 140.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 210.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 280.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0})
8425: CheckPlacements(doc, array128)
8426: stepName = "helpers.CheckDistinctOccurrences"
8427: CheckDistinctOccurrences(doc, 5)
8428: stepName = "helpers.CheckAssembly"
8429: CheckAssembly(doc, -1, 1, 0)
            Case "A08a"
8431: stepName = "helpers.Dependency"
8432: filename1 = Dependency("P01a")
8433: stepName = "doc.Occurrences.AddByFilename"
8434: occurrence2 = doc.Occurrences.AddByFilename(filename1)
8435: stepName = "helpers.ClearInitialRelations"
8436: ClearInitialRelations(occurrence2)
8437: stepName = "occurrence2.PutTransform"
8438: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
8439: stepName = "doc.Relations3d.AddGround"
8440: ground3 = doc.Relations3d.AddGround(occurrence2)
8441: stepName = "helpers.Dependency"
8442: filename4 = Dependency("P02a")
8443: stepName = "doc.Occurrences.AddByFilename"
8444: occurrence5 = doc.Occurrences.AddByFilename(filename4)
8445: stepName = "helpers.ClearInitialRelations"
8446: ClearInitialRelations(occurrence5)
8447: stepName = "occurrence5.PutTransform"
8448: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
8449: stepName = "helpers.AssemblyState"
8450: array129 = TypedArray("Occurrence", New Object() {occurrence5})
8451: AssemblyState(doc, array129, "second", "master", True)
8452: stepName = "helpers.CheckAssembly"
8453: CheckAssembly(doc, 2, 1, 0)
            Case "A08b"
8455: stepName = "helpers.Dependency"
8456: filename1 = Dependency("P01a")
8457: stepName = "doc.Occurrences.AddByFilename"
8458: occurrence2 = doc.Occurrences.AddByFilename(filename1)
8459: stepName = "helpers.ClearInitialRelations"
8460: ClearInitialRelations(occurrence2)
8461: stepName = "occurrence2.PutTransform"
8462: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
8463: stepName = "doc.Relations3d.AddGround"
8464: ground3 = doc.Relations3d.AddGround(occurrence2)
8465: stepName = "helpers.Dependency"
8466: filename4 = Dependency("P02a")
8467: stepName = "doc.Occurrences.AddByFilename"
8468: occurrence5 = doc.Occurrences.AddByFilename(filename4)
8469: stepName = "helpers.ClearInitialRelations"
8470: ClearInitialRelations(occurrence5)
8471: stepName = "occurrence5.PutTransform"
8472: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
8473: stepName = "helpers.AssemblyState"
8474: array130 = TypedArray("Occurrence", New Object() {occurrence5})
8475: AssemblyState(doc, array130, "second", "second", True)
8476: stepName = "helpers.CheckAssembly"
8477: CheckAssembly(doc, 1, 1, 0)
            Case "A09a"
8479: stepName = "helpers.Dependency"
8480: filename1 = Dependency("P01a")
8481: stepName = "doc.Occurrences.AddByFilename"
8482: occurrence2 = doc.Occurrences.AddByFilename(filename1)
8483: stepName = "helpers.ClearInitialRelations"
8484: ClearInitialRelations(occurrence2)
8485: stepName = "occurrence2.PutTransform"
8486: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
8487: stepName = "doc.Relations3d.AddGround"
8488: ground3 = doc.Relations3d.AddGround(occurrence2)
8489: stepName = "helpers.Dependency"
8490: filename4 = Dependency("P02a")
8491: stepName = "doc.Occurrences.AddByFilename"
8492: occurrence5 = doc.Occurrences.AddByFilename(filename4)
8493: stepName = "helpers.ClearInitialRelations"
8494: ClearInitialRelations(occurrence5)
8495: stepName = "occurrence5.PutTransform"
8496: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
8497: stepName = "helpers.AssemblyState"
8498: array131 = TypedArray("Occurrence", New Object() {occurrence5})
8499: AssemblyState(doc, array131, "View1", "Default", False)
8500: stepName = "helpers.CheckAssembly"
8501: CheckAssembly(doc, 2, 1, 0)
            Case "A09b"
8503: stepName = "helpers.Dependency"
8504: filename1 = Dependency("P01a")
8505: stepName = "doc.Occurrences.AddByFilename"
8506: occurrence2 = doc.Occurrences.AddByFilename(filename1)
8507: stepName = "helpers.ClearInitialRelations"
8508: ClearInitialRelations(occurrence2)
8509: stepName = "occurrence2.PutTransform"
8510: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
8511: stepName = "doc.Relations3d.AddGround"
8512: ground3 = doc.Relations3d.AddGround(occurrence2)
8513: stepName = "helpers.Dependency"
8514: filename4 = Dependency("P02a")
8515: stepName = "doc.Occurrences.AddByFilename"
8516: occurrence5 = doc.Occurrences.AddByFilename(filename4)
8517: stepName = "helpers.ClearInitialRelations"
8518: ClearInitialRelations(occurrence5)
8519: stepName = "occurrence5.PutTransform"
8520: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
8521: stepName = "helpers.AssemblyState"
8522: array132 = TypedArray("Occurrence", New Object() {occurrence5})
8523: AssemblyState(doc, array132, "View1", "View1", False)
8524: stepName = "helpers.CheckAssembly"
8525: CheckAssembly(doc, 2, 1, 0)
            Case "A10a"
8527: stepName = "helpers.Dependency"
8528: filename1 = Dependency("P01a")
8529: stepName = "doc.Occurrences.AddByFilename"
8530: occurrence2 = doc.Occurrences.AddByFilename(filename1)
8531: stepName = "helpers.ClearInitialRelations"
8532: ClearInitialRelations(occurrence2)
8533: stepName = "occurrence2.PutTransform"
8534: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
8535: stepName = "doc.Relations3d.AddGround"
8536: ground3 = doc.Relations3d.AddGround(occurrence2)
8537: stepName = "helpers.Dependency"
8538: filename4 = Dependency("P02a")
8539: stepName = "doc.Occurrences.AddByFilename"
8540: occurrence5 = doc.Occurrences.AddByFilename(filename4)
8541: stepName = "helpers.ClearInitialRelations"
8542: ClearInitialRelations(occurrence5)
8543: stepName = "occurrence5.PutTransform"
8544: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
8545: stepName = "helpers.ApplyAppearance"
8546: ApplyAppearance(doc, occurrence2, "blue", "occurrence")
8547: stepName = "helpers.CheckAssembly"
8548: CheckAssembly(doc, 2, 1, 0)
            Case "A10b"
8550: stepName = "helpers.Dependency"
8551: filename1 = Dependency("P01a")
8552: stepName = "doc.Occurrences.AddByFilename"
8553: occurrence2 = doc.Occurrences.AddByFilename(filename1)
8554: stepName = "helpers.ClearInitialRelations"
8555: ClearInitialRelations(occurrence2)
8556: stepName = "occurrence2.PutTransform"
8557: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
8558: stepName = "doc.Relations3d.AddGround"
8559: ground3 = doc.Relations3d.AddGround(occurrence2)
8560: stepName = "helpers.Dependency"
8561: filename4 = Dependency("P02a")
8562: stepName = "doc.Occurrences.AddByFilename"
8563: occurrence5 = doc.Occurrences.AddByFilename(filename4)
8564: stepName = "helpers.ClearInitialRelations"
8565: ClearInitialRelations(occurrence5)
8566: stepName = "occurrence5.PutTransform"
8567: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
8568: stepName = "helpers.ApplyAppearance"
8569: ApplyAppearance(doc, occurrence2, "green", "occurrence")
8570: stepName = "helpers.CheckAssembly"
8571: CheckAssembly(doc, 2, 1, 0)
            Case "A11a"
8573: stepName = "helpers.Dependency"
8574: filename1 = Dependency("P01a")
8575: stepName = "doc.Occurrences.AddByFilename"
8576: occurrence2 = doc.Occurrences.AddByFilename(filename1)
8577: stepName = "helpers.ClearInitialRelations"
8578: ClearInitialRelations(occurrence2)
8579: stepName = "occurrence2.PutTransform"
8580: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
8581: stepName = "doc.Relations3d.AddGround"
8582: ground3 = doc.Relations3d.AddGround(occurrence2)
8583: stepName = "helpers.Dependency"
8584: filename4 = Dependency("P01a")
8585: stepName = "doc.Occurrences.AddByFilename"
8586: occurrence5 = doc.Occurrences.AddByFilename(filename4)
8587: stepName = "helpers.ClearInitialRelations"
8588: ClearInitialRelations(occurrence5)
8589: stepName = "occurrence5.PutTransform"
8590: occurrence5.PutTransform(0.04, 0.0, 0.0, 0, 0, 1.5707963267948966)
8591: stepName = "helpers.CheckFree"
8592: CheckFree(occurrence5, "block2", "XYZ", "XYZ")
8593: stepName = "helpers.CheckPlacements"
8594: array133 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 40.0, 0.0, 0.0, 0.0, -1.0, 0.0, 1.0, 0.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0})
8595: CheckPlacements(doc, array133)
8596: stepName = "helpers.CheckAssembly"
8597: CheckAssembly(doc, 2, 1, 0)
            Case "A11b"
8599: stepName = "helpers.Dependency"
8600: filename1 = Dependency("P01a")
8601: stepName = "doc.Occurrences.AddByFilename"
8602: occurrence2 = doc.Occurrences.AddByFilename(filename1)
8603: stepName = "helpers.ClearInitialRelations"
8604: ClearInitialRelations(occurrence2)
8605: stepName = "occurrence2.PutTransform"
8606: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
8607: stepName = "doc.Relations3d.AddGround"
8608: ground3 = doc.Relations3d.AddGround(occurrence2)
8609: stepName = "helpers.Dependency"
8610: filename4 = Dependency("P01a")
8611: stepName = "doc.Occurrences.AddByFilename"
8612: occurrence5 = doc.Occurrences.AddByFilename(filename4)
8613: stepName = "helpers.ClearInitialRelations"
8614: ClearInitialRelations(occurrence5)
8615: stepName = "occurrence5.PutTransform"
8616: occurrence5.PutTransform(0.04, 0.0, 0.02, 3.141592653589793, 0, 0)
8617: stepName = "helpers.CheckFree"
8618: CheckFree(occurrence5, "block2", "XYZ", "XYZ")
8619: stepName = "helpers.CheckPlacements"
8620: array134 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 40.0, 0.0, 20.0, 1.0, 0.0, 0.0, 0.0, -1.0, 0.0, 0.0, 0.0, -1.0, 1.0, 1.0})
8621: CheckPlacements(doc, array134)
8622: stepName = "helpers.CheckAssembly"
8623: CheckAssembly(doc, 2, 1, 0)
            Case "A11c"
8625: stepName = "helpers.Dependency"
8626: filename1 = Dependency("P01a")
8627: stepName = "doc.Occurrences.AddByFilename"
8628: occurrence2 = doc.Occurrences.AddByFilename(filename1)
8629: stepName = "helpers.ClearInitialRelations"
8630: ClearInitialRelations(occurrence2)
8631: stepName = "occurrence2.PutTransform"
8632: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
8633: stepName = "doc.Relations3d.AddGround"
8634: ground3 = doc.Relations3d.AddGround(occurrence2)
8635: stepName = "helpers.Dependency"
8636: filename4 = Dependency("P01a")
8637: stepName = "doc.Occurrences.AddByFilename"
8638: occurrence5 = doc.Occurrences.AddByFilename(filename4)
8639: stepName = "helpers.ClearInitialRelations"
8640: ClearInitialRelations(occurrence5)
8641: stepName = "occurrence5.PutTransform"
8642: occurrence5.PutTransform(0.04, 0.0, 0.0, 0, 1.5707963267948966, 0)
8643: stepName = "helpers.CheckFree"
8644: CheckFree(occurrence5, "block2", "XYZ", "XYZ")
8645: stepName = "helpers.CheckPlacements"
8646: array135 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 40.0, 0.0, 0.0, 0.0, 0.0, 1.0, 0.0, 1.0, 0.0, -1.0, 0.0, 0.0, 1.0, 1.0})
8647: CheckPlacements(doc, array135)
8648: stepName = "helpers.CheckAssembly"
8649: CheckAssembly(doc, 2, 1, 0)
            Case "A12a"
8651: stepName = "helpers.SubAssemblyFile"
8652: filename1 = SubAssemblyFile(doc, "A12a/A12-sub", "A12-sub")
8653: stepName = "helpers.Dependency"
8654: filename2 = Dependency("P02a")
8655: stepName = "doc.Occurrences.AddByFilename"
8656: occurrence3 = doc.Occurrences.AddByFilename(filename2)
8657: stepName = "helpers.ClearInitialRelations"
8658: ClearInitialRelations(occurrence3)
8659: stepName = "occurrence3.PutTransform"
8660: occurrence3.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
8661: stepName = "doc.Relations3d.AddGround"
8662: ground4 = doc.Relations3d.AddGround(occurrence3)
8663: stepName = "doc.Occurrences.AddByFilename"
8664: occurrence5 = doc.Occurrences.AddByFilename(filename1)
8665: stepName = "helpers.ClearInitialRelations"
8666: ClearInitialRelations(occurrence5)
8667: stepName = "occurrence5.PutTransform"
8668: occurrence5.PutTransform(0.06, 0.0, 0.0, 0, 0, 0)
8669: stepName = "helpers.CheckFree"
8670: CheckFree(occurrence5, "sub", "XYZ", "XYZ")
8671: stepName = "helpers.CheckPlacements"
8672: array136 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0, 60.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 60.0, 0.0, 10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0})
8673: CheckPlacements(doc, array136)
8674: stepName = "helpers.CheckAssembly"
8675: CheckAssembly(doc, 2, 1, 0)
            Case "A12b"
8677: stepName = "helpers.SubAssemblyFile"
8678: filename1 = SubAssemblyFile(doc, "A12b/A12-sub", "A12-sub")
8679: stepName = "helpers.Dependency"
8680: filename2 = Dependency("P02a")
8681: stepName = "doc.Occurrences.AddByFilename"
8682: occurrence3 = doc.Occurrences.AddByFilename(filename2)
8683: stepName = "helpers.ClearInitialRelations"
8684: ClearInitialRelations(occurrence3)
8685: stepName = "occurrence3.PutTransform"
8686: occurrence3.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
8687: stepName = "doc.Relations3d.AddGround"
8688: ground4 = doc.Relations3d.AddGround(occurrence3)
8689: stepName = "doc.Occurrences.AddByFilename"
8690: occurrence5 = doc.Occurrences.AddByFilename(filename1)
8691: stepName = "helpers.ClearInitialRelations"
8692: ClearInitialRelations(occurrence5)
8693: stepName = "occurrence5.PutTransform"
8694: occurrence5.PutTransform(0.06, 0.0, 0.0, 0, 0, 0)
8695: stepName = "doc.Relations3d.AddGround"
8696: ground6 = doc.Relations3d.AddGround(occurrence5)
8697: stepName = "helpers.CheckPlacements"
8698: array137 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0, 60.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 60.0, 0.0, 10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0})
8699: CheckPlacements(doc, array137)
8700: stepName = "helpers.CheckAssembly"
8701: CheckAssembly(doc, 2, 2, 0)
            Case "A12c"
8703: stepName = "helpers.SubAssemblyFile"
8704: filename1 = SubAssemblyFile(doc, "A12c/A12-sub", "A12-sub")
8705: stepName = "helpers.Dependency"
8706: filename2 = Dependency("P02a")
8707: stepName = "doc.Occurrences.AddByFilename"
8708: occurrence3 = doc.Occurrences.AddByFilename(filename2)
8709: stepName = "helpers.ClearInitialRelations"
8710: ClearInitialRelations(occurrence3)
8711: stepName = "occurrence3.PutTransform"
8712: occurrence3.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
8713: stepName = "doc.Relations3d.AddGround"
8714: ground4 = doc.Relations3d.AddGround(occurrence3)
8715: stepName = "doc.Occurrences.AddByFilename"
8716: occurrence5 = doc.Occurrences.AddByFilename(filename1)
8717: stepName = "helpers.ClearInitialRelations"
8718: ClearInitialRelations(occurrence5)
8719: stepName = "occurrence5.PutTransform"
8720: occurrence5.PutTransform(0.06, 0.0, 0.0, 0, 0, 1.5707963267948966)
8721: stepName = "helpers.CheckFree"
8722: CheckFree(occurrence5, "sub", "XYZ", "XYZ")
8723: stepName = "helpers.CheckPlacements"
8724: array138 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0, 60.0, 0.0, 0.0, 0.0, -1.0, 0.0, 1.0, 0.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 60.0, 0.0, 10.0, 0.0, -1.0, 0.0, 1.0, 0.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0})
8725: CheckPlacements(doc, array138)
8726: stepName = "helpers.CheckAssembly"
8727: CheckAssembly(doc, 2, 1, 0)
            Case "A13a"
8729: stepName = "helpers.SubAssemblyFile"
8730: filename1 = SubAssemblyFile(doc, "A13a/A13-pair", "A13-pair")
8731: stepName = "helpers.SubAssemblyFile"
8732: filename2 = SubAssemblyFile(doc, "A13a/A13-mid", "A13-mid")
8733: stepName = "doc.Occurrences.AddByFilename"
8734: occurrence3 = doc.Occurrences.AddByFilename(filename2)
8735: stepName = "helpers.ClearInitialRelations"
8736: ClearInitialRelations(occurrence3)
8737: stepName = "occurrence3.PutTransform"
8738: occurrence3.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
8739: stepName = "doc.Relations3d.AddGround"
8740: ground4 = doc.Relations3d.AddGround(occurrence3)
8741: stepName = "helpers.CheckPlacements"
8742: array139 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 0.0, 0.0, 10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0})
8743: CheckPlacements(doc, array139)
8744: stepName = "helpers.CheckAssembly"
8745: CheckAssembly(doc, 1, 1, 0)
            Case "A13b"
8747: stepName = "helpers.SubAssemblyFile"
8748: filename1 = SubAssemblyFile(doc, "A13b/A13-pair", "A13-pair")
8749: stepName = "helpers.SubAssemblyFile"
8750: filename2 = SubAssemblyFile(doc, "A13b/A13-mid", "A13-mid")
8751: stepName = "doc.Occurrences.AddByFilename"
8752: occurrence3 = doc.Occurrences.AddByFilename(filename2)
8753: stepName = "helpers.ClearInitialRelations"
8754: ClearInitialRelations(occurrence3)
8755: stepName = "occurrence3.PutTransform"
8756: occurrence3.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
8757: stepName = "doc.Relations3d.AddGround"
8758: ground4 = doc.Relations3d.AddGround(occurrence3)
8759: stepName = "doc.Occurrences.AddByFilename"
8760: occurrence5 = doc.Occurrences.AddByFilename(filename2)
8761: stepName = "helpers.ClearInitialRelations"
8762: ClearInitialRelations(occurrence5)
8763: stepName = "occurrence5.PutTransform"
8764: occurrence5.PutTransform(0.08, 0.0, 0.0, 0, 0, 1.5707963267948966)
8765: stepName = "helpers.CheckFree"
8766: CheckFree(occurrence5, "mid2", "XYZ", "XYZ")
8767: stepName = "helpers.CheckPlacements"
8768: array140 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 0.0, 0.0, 10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0, 80.0, 0.0, 0.0, 0.0, -1.0, 0.0, 1.0, 0.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0, 80.0, 0.0, 0.0, 0.0, -1.0, 0.0, 1.0, 0.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 80.0, 0.0, 10.0, 0.0, -1.0, 0.0, 1.0, 0.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0})
8769: CheckPlacements(doc, array140)
8770: stepName = "helpers.CheckAssembly"
8771: CheckAssembly(doc, 2, 1, 0)
            Case "A14a"
8773: stepName = "helpers.Dependency"
8774: filename1 = Dependency("P01a")
8775: stepName = "doc.Occurrences.AddByFilename"
8776: occurrence2 = doc.Occurrences.AddByFilename(filename1)
8777: stepName = "helpers.ClearInitialRelations"
8778: ClearInitialRelations(occurrence2)
8779: stepName = "occurrence2.PutTransform"
8780: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
8781: stepName = "doc.Relations3d.AddGround"
8782: ground3 = doc.Relations3d.AddGround(occurrence2)
8783: stepName = "helpers.Dependency"
8784: filename4 = Dependency("P01a")
8785: stepName = "doc.Occurrences.AddByFilename"
8786: occurrence5 = doc.Occurrences.AddByFilename(filename4)
8787: stepName = "helpers.ClearInitialRelations"
8788: ClearInitialRelations(occurrence5)
8789: stepName = "occurrence5.PutTransform"
8790: occurrence5.PutTransform(0.0, 0.0, 0.01, 0, 0, 0)
8791: stepName = "occurrence5.OccurrenceDocument.Models.Item"
8792: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
8793: stepName = "helpers.FaceAt"
8794: face7 = FaceAt(componentmodel6, 0.0, 0.0, 0.0, 0, 0, -1)
8795: stepName = "doc.CreateReference"
8796: reference8 = doc.CreateReference(occurrence5, face7)
8797: stepName = "occurrence2.OccurrenceDocument.Models.Item"
8798: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
8799: stepName = "helpers.FaceAt"
8800: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.01, 0, 0, 1)
8801: stepName = "doc.CreateReference"
8802: reference11 = doc.CreateReference(occurrence2, face10)
8803: stepName = "doc.Relations3d.AddPlanar"
8804: array141 = TypedArray("Double", New Object() {0.0, 0.0, 0.0})
8805: array142 = TypedArray("Double", New Object() {0.0, 0.0, 0.01})
8806: relation12 = doc.Relations3d.AddPlanar(reference8, reference11, False, array141, array142)
8807: stepName = "relation12.FixedOffset"
8808: relation12.FixedOffset = True
8809: stepName = "relation12.Offset"
8810: relation12.Offset = 0.0
8811: stepName = "relation12.NormalsAligned"
8812: relation12.NormalsAligned = False
8813: stepName = "occurrence5.OccurrenceDocument.Models.Item"
8814: componentmodel13 = occurrence5.OccurrenceDocument.Models.Item(1)
8815: stepName = "helpers.FaceAt"
8816: face14 = FaceAt(componentmodel13, 0.01, 0.0, 0.005, 1, 0, 0)
8817: stepName = "doc.CreateReference"
8818: reference15 = doc.CreateReference(occurrence5, face14)
8819: stepName = "occurrence2.OccurrenceDocument.Models.Item"
8820: componentmodel16 = occurrence2.OccurrenceDocument.Models.Item(1)
8821: stepName = "helpers.FaceAt"
8822: face17 = FaceAt(componentmodel16, 0.01, 0.0, 0.005, 1, 0, 0)
8823: stepName = "doc.CreateReference"
8824: reference18 = doc.CreateReference(occurrence2, face17)
8825: stepName = "doc.Relations3d.AddPlanar"
8826: array143 = TypedArray("Double", New Object() {0.01, 0.0, 0.005})
8827: array144 = TypedArray("Double", New Object() {0.01, 0.0, 0.005})
8828: relation19 = doc.Relations3d.AddPlanar(reference15, reference18, True, array143, array144)
8829: stepName = "relation19.FixedOffset"
8830: relation19.FixedOffset = True
8831: stepName = "relation19.Offset"
8832: relation19.Offset = 0.0
8833: stepName = "relation19.NormalsAligned"
8834: relation19.NormalsAligned = True
8835: stepName = "occurrence5.OccurrenceDocument.Models.Item"
8836: componentmodel20 = occurrence5.OccurrenceDocument.Models.Item(1)
8837: stepName = "helpers.FaceAt"
8838: face21 = FaceAt(componentmodel20, 0.0, 0.015, 0.005, 0, 1, 0)
8839: stepName = "doc.CreateReference"
8840: reference22 = doc.CreateReference(occurrence5, face21)
8841: stepName = "occurrence2.OccurrenceDocument.Models.Item"
8842: componentmodel23 = occurrence2.OccurrenceDocument.Models.Item(1)
8843: stepName = "helpers.FaceAt"
8844: face24 = FaceAt(componentmodel23, 0.0, 0.015, 0.005, 0, 1, 0)
8845: stepName = "doc.CreateReference"
8846: reference25 = doc.CreateReference(occurrence2, face24)
8847: stepName = "doc.Relations3d.AddPlanar"
8848: array145 = TypedArray("Double", New Object() {0.0, 0.015, 0.005})
8849: array146 = TypedArray("Double", New Object() {0.0, 0.015, 0.005})
8850: relation26 = doc.Relations3d.AddPlanar(reference22, reference25, True, array145, array146)
8851: stepName = "relation26.FixedOffset"
8852: relation26.FixedOffset = True
8853: stepName = "relation26.Offset"
8854: relation26.Offset = 0.0
8855: stepName = "relation26.NormalsAligned"
8856: relation26.NormalsAligned = True
8857: stepName = "helpers.CheckJoint"
8858: CheckJoint(relation12, "planar", 0.0, 0.0, False)
8859: stepName = "helpers.CheckJoint"
8860: CheckJoint(relation19, "planar", 0.0, 0.0, True)
8861: stepName = "helpers.CheckJoint"
8862: CheckJoint(relation26, "planar", 0.0, 0.0, True)
8863: stepName = "helpers.CheckFree"
8864: CheckFree(occurrence5, "block2", "", "")
8865: stepName = "helpers.CheckPlacements"
8866: array147 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 0.0, 0.0, 10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0})
8867: CheckPlacements(doc, array147)
8868: stepName = "helpers.CheckAssembly"
8869: CheckAssembly(doc, 2, 4, 3)
            Case "A14b"
8871: stepName = "helpers.Dependency"
8872: filename1 = Dependency("P01a")
8873: stepName = "doc.Occurrences.AddByFilename"
8874: occurrence2 = doc.Occurrences.AddByFilename(filename1)
8875: stepName = "helpers.ClearInitialRelations"
8876: ClearInitialRelations(occurrence2)
8877: stepName = "occurrence2.PutTransform"
8878: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
8879: stepName = "doc.Relations3d.AddGround"
8880: ground3 = doc.Relations3d.AddGround(occurrence2)
8881: stepName = "helpers.Dependency"
8882: filename4 = Dependency("P01a")
8883: stepName = "doc.Occurrences.AddByFilename"
8884: occurrence5 = doc.Occurrences.AddByFilename(filename4)
8885: stepName = "helpers.ClearInitialRelations"
8886: ClearInitialRelations(occurrence5)
8887: stepName = "occurrence5.PutTransform"
8888: occurrence5.PutTransform(0.005, 0.0, 0.01, 0, 0, 0)
8889: stepName = "occurrence5.OccurrenceDocument.Models.Item"
8890: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
8891: stepName = "helpers.FaceAt"
8892: face7 = FaceAt(componentmodel6, 0.0, 0.0, 0.0, 0, 0, -1)
8893: stepName = "doc.CreateReference"
8894: reference8 = doc.CreateReference(occurrence5, face7)
8895: stepName = "occurrence2.OccurrenceDocument.Models.Item"
8896: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
8897: stepName = "helpers.FaceAt"
8898: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.01, 0, 0, 1)
8899: stepName = "doc.CreateReference"
8900: reference11 = doc.CreateReference(occurrence2, face10)
8901: stepName = "doc.Relations3d.AddPlanar"
8902: array148 = TypedArray("Double", New Object() {0.0, 0.0, 0.0})
8903: array149 = TypedArray("Double", New Object() {0.0, 0.0, 0.01})
8904: relation12 = doc.Relations3d.AddPlanar(reference8, reference11, False, array148, array149)
8905: stepName = "relation12.FixedOffset"
8906: relation12.FixedOffset = True
8907: stepName = "relation12.Offset"
8908: relation12.Offset = 0.0
8909: stepName = "relation12.NormalsAligned"
8910: relation12.NormalsAligned = False
8911: stepName = "occurrence5.OccurrenceDocument.Models.Item"
8912: componentmodel13 = occurrence5.OccurrenceDocument.Models.Item(1)
8913: stepName = "helpers.FaceAt"
8914: face14 = FaceAt(componentmodel13, 0.01, 0.0, 0.005, 1, 0, 0)
8915: stepName = "doc.CreateReference"
8916: reference15 = doc.CreateReference(occurrence5, face14)
8917: stepName = "occurrence2.OccurrenceDocument.Models.Item"
8918: componentmodel16 = occurrence2.OccurrenceDocument.Models.Item(1)
8919: stepName = "helpers.FaceAt"
8920: face17 = FaceAt(componentmodel16, 0.01, 0.0, 0.005, 1, 0, 0)
8921: stepName = "doc.CreateReference"
8922: reference18 = doc.CreateReference(occurrence2, face17)
8923: stepName = "doc.Relations3d.AddPlanar"
8924: array150 = TypedArray("Double", New Object() {0.01, 0.0, 0.005})
8925: array151 = TypedArray("Double", New Object() {0.01, 0.0, 0.005})
8926: relation19 = doc.Relations3d.AddPlanar(reference15, reference18, True, array150, array151)
8927: stepName = "relation19.FixedOffset"
8928: relation19.FixedOffset = True
8929: stepName = "relation19.Offset"
8930: relation19.Offset = -0.005
8931: stepName = "relation19.NormalsAligned"
8932: relation19.NormalsAligned = True
8933: stepName = "occurrence5.OccurrenceDocument.Models.Item"
8934: componentmodel20 = occurrence5.OccurrenceDocument.Models.Item(1)
8935: stepName = "helpers.FaceAt"
8936: face21 = FaceAt(componentmodel20, 0.0, 0.015, 0.005, 0, 1, 0)
8937: stepName = "doc.CreateReference"
8938: reference22 = doc.CreateReference(occurrence5, face21)
8939: stepName = "occurrence2.OccurrenceDocument.Models.Item"
8940: componentmodel23 = occurrence2.OccurrenceDocument.Models.Item(1)
8941: stepName = "helpers.FaceAt"
8942: face24 = FaceAt(componentmodel23, 0.0, 0.015, 0.005, 0, 1, 0)
8943: stepName = "doc.CreateReference"
8944: reference25 = doc.CreateReference(occurrence2, face24)
8945: stepName = "doc.Relations3d.AddPlanar"
8946: array152 = TypedArray("Double", New Object() {0.0, 0.015, 0.005})
8947: array153 = TypedArray("Double", New Object() {0.0, 0.015, 0.005})
8948: relation26 = doc.Relations3d.AddPlanar(reference22, reference25, True, array152, array153)
8949: stepName = "relation26.FixedOffset"
8950: relation26.FixedOffset = True
8951: stepName = "relation26.Offset"
8952: relation26.Offset = 0.0
8953: stepName = "relation26.NormalsAligned"
8954: relation26.NormalsAligned = True
8955: stepName = "helpers.CheckJoint"
8956: CheckJoint(relation12, "planar", 0.0, 0.0, False)
8957: stepName = "helpers.CheckJoint"
8958: CheckJoint(relation19, "planar", -0.005, 0.0, True)
8959: stepName = "helpers.CheckJoint"
8960: CheckJoint(relation26, "planar", 0.0, 0.0, True)
8961: stepName = "helpers.CheckFree"
8962: CheckFree(occurrence5, "block2", "", "")
8963: stepName = "helpers.CheckPlacements"
8964: array154 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 5.0, 0.0, 10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0})
8965: CheckPlacements(doc, array154)
8966: stepName = "helpers.CheckAssembly"
8967: CheckAssembly(doc, 2, 4, 3)
            Case "A14c"
8969: stepName = "helpers.Dependency"
8970: filename1 = Dependency("P01a")
8971: stepName = "doc.Occurrences.AddByFilename"
8972: occurrence2 = doc.Occurrences.AddByFilename(filename1)
8973: stepName = "helpers.ClearInitialRelations"
8974: ClearInitialRelations(occurrence2)
8975: stepName = "occurrence2.PutTransform"
8976: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
8977: stepName = "doc.Relations3d.AddGround"
8978: ground3 = doc.Relations3d.AddGround(occurrence2)
8979: stepName = "helpers.Dependency"
8980: filename4 = Dependency("P01a")
8981: stepName = "doc.Occurrences.AddByFilename"
8982: occurrence5 = doc.Occurrences.AddByFilename(filename4)
8983: stepName = "helpers.ClearInitialRelations"
8984: ClearInitialRelations(occurrence5)
8985: stepName = "occurrence5.PutTransform"
8986: occurrence5.PutTransform(0.0, 0.0, 0.01, 0, 0, 3.141592653589793)
8987: stepName = "occurrence5.OccurrenceDocument.Models.Item"
8988: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
8989: stepName = "helpers.FaceAt"
8990: face7 = FaceAt(componentmodel6, 0.0, 0.0, 0.0, 0, 0, -1)
8991: stepName = "doc.CreateReference"
8992: reference8 = doc.CreateReference(occurrence5, face7)
8993: stepName = "occurrence2.OccurrenceDocument.Models.Item"
8994: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
8995: stepName = "helpers.FaceAt"
8996: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.01, 0, 0, 1)
8997: stepName = "doc.CreateReference"
8998: reference11 = doc.CreateReference(occurrence2, face10)
8999: stepName = "doc.Relations3d.AddPlanar"
9000: array155 = TypedArray("Double", New Object() {0.0, 0.0, 0.0})
9001: array156 = TypedArray("Double", New Object() {0.0, 0.0, 0.01})
9002: relation12 = doc.Relations3d.AddPlanar(reference8, reference11, False, array155, array156)
9003: stepName = "relation12.FixedOffset"
9004: relation12.FixedOffset = True
9005: stepName = "relation12.Offset"
9006: relation12.Offset = 0.0
9007: stepName = "relation12.NormalsAligned"
9008: relation12.NormalsAligned = False
9009: stepName = "occurrence5.OccurrenceDocument.Models.Item"
9010: componentmodel13 = occurrence5.OccurrenceDocument.Models.Item(1)
9011: stepName = "helpers.FaceAt"
9012: face14 = FaceAt(componentmodel13, -0.01, 0.0, 0.005, -1, 0, 0)
9013: stepName = "doc.CreateReference"
9014: reference15 = doc.CreateReference(occurrence5, face14)
9015: stepName = "occurrence2.OccurrenceDocument.Models.Item"
9016: componentmodel16 = occurrence2.OccurrenceDocument.Models.Item(1)
9017: stepName = "helpers.FaceAt"
9018: face17 = FaceAt(componentmodel16, 0.01, 0.0, 0.005, 1, 0, 0)
9019: stepName = "doc.CreateReference"
9020: reference18 = doc.CreateReference(occurrence2, face17)
9021: stepName = "doc.Relations3d.AddPlanar"
9022: array157 = TypedArray("Double", New Object() {-0.01, 0.0, 0.005})
9023: array158 = TypedArray("Double", New Object() {0.01, 0.0, 0.005})
9024: relation19 = doc.Relations3d.AddPlanar(reference15, reference18, True, array157, array158)
9025: stepName = "relation19.FixedOffset"
9026: relation19.FixedOffset = True
9027: stepName = "relation19.Offset"
9028: relation19.Offset = 0.0
9029: stepName = "relation19.NormalsAligned"
9030: relation19.NormalsAligned = True
9031: stepName = "occurrence5.OccurrenceDocument.Models.Item"
9032: componentmodel20 = occurrence5.OccurrenceDocument.Models.Item(1)
9033: stepName = "helpers.FaceAt"
9034: face21 = FaceAt(componentmodel20, 0.0, -0.015, 0.005, 0, -1, 0)
9035: stepName = "doc.CreateReference"
9036: reference22 = doc.CreateReference(occurrence5, face21)
9037: stepName = "occurrence2.OccurrenceDocument.Models.Item"
9038: componentmodel23 = occurrence2.OccurrenceDocument.Models.Item(1)
9039: stepName = "helpers.FaceAt"
9040: face24 = FaceAt(componentmodel23, 0.0, 0.015, 0.005, 0, 1, 0)
9041: stepName = "doc.CreateReference"
9042: reference25 = doc.CreateReference(occurrence2, face24)
9043: stepName = "doc.Relations3d.AddPlanar"
9044: array159 = TypedArray("Double", New Object() {0.0, -0.015, 0.005})
9045: array160 = TypedArray("Double", New Object() {0.0, 0.015, 0.005})
9046: relation26 = doc.Relations3d.AddPlanar(reference22, reference25, True, array159, array160)
9047: stepName = "relation26.FixedOffset"
9048: relation26.FixedOffset = True
9049: stepName = "relation26.Offset"
9050: relation26.Offset = 0.0
9051: stepName = "relation26.NormalsAligned"
9052: relation26.NormalsAligned = True
9053: stepName = "helpers.CheckJoint"
9054: CheckJoint(relation12, "planar", 0.0, 0.0, False)
9055: stepName = "helpers.CheckJoint"
9056: CheckJoint(relation19, "planar", 0.0, 0.0, True)
9057: stepName = "helpers.CheckJoint"
9058: CheckJoint(relation26, "planar", 0.0, 0.0, True)
9059: stepName = "helpers.CheckFree"
9060: CheckFree(occurrence5, "block2", "", "")
9061: stepName = "helpers.CheckPlacements"
9062: array161 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 0.0, 0.0, 10.0, -1.0, 0.0, 0.0, 0.0, -1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0})
9063: CheckPlacements(doc, array161)
9064: stepName = "helpers.CheckAssembly"
9065: CheckAssembly(doc, 2, 4, 3)
            Case "A15a"
9067: stepName = "helpers.Dependency"
9068: filename1 = Dependency("P02a")
9069: stepName = "doc.Occurrences.AddByFilename"
9070: occurrence2 = doc.Occurrences.AddByFilename(filename1)
9071: stepName = "helpers.ClearInitialRelations"
9072: ClearInitialRelations(occurrence2)
9073: stepName = "occurrence2.PutTransform"
9074: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
9075: stepName = "doc.Relations3d.AddGround"
9076: ground3 = doc.Relations3d.AddGround(occurrence2)
9077: stepName = "helpers.Dependency"
9078: filename4 = Dependency("P01a")
9079: stepName = "doc.Occurrences.AddByFilename"
9080: occurrence5 = doc.Occurrences.AddByFilename(filename4)
9081: stepName = "helpers.ClearInitialRelations"
9082: ClearInitialRelations(occurrence5)
9083: stepName = "occurrence5.PutTransform"
9084: occurrence5.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
9085: stepName = "helpers.AxialZ"
9086: axial6 = AxialZ(doc, occurrence5, occurrence2, True)
9087: stepName = "occurrence5.OccurrenceDocument.Models.Item"
9088: componentmodel7 = occurrence5.OccurrenceDocument.Models.Item(1)
9089: stepName = "helpers.FaceAt"
9090: face8 = FaceAt(componentmodel7, 0.0, 0.0, 0.0, 0, 0, -1)
9091: stepName = "doc.CreateReference"
9092: reference9 = doc.CreateReference(occurrence5, face8)
9093: stepName = "occurrence2.OccurrenceDocument.Models.Item"
9094: componentmodel10 = occurrence2.OccurrenceDocument.Models.Item(1)
9095: stepName = "helpers.FaceAt"
9096: face11 = FaceAt(componentmodel10, 0.025, 0.0, 0.0, 0, 0, -1)
9097: stepName = "doc.CreateReference"
9098: reference12 = doc.CreateReference(occurrence2, face11)
9099: stepName = "doc.Relations3d.AddPlanar"
9100: array162 = TypedArray("Double", New Object() {0.0, 0.0, 0.0})
9101: array163 = TypedArray("Double", New Object() {0.025, 0.0, 0.0})
9102: relation13 = doc.Relations3d.AddPlanar(reference9, reference12, True, array162, array163)
9103: stepName = "relation13.FixedOffset"
9104: relation13.FixedOffset = True
9105: stepName = "relation13.Offset"
9106: relation13.Offset = 0.0
9107: stepName = "relation13.NormalsAligned"
9108: relation13.NormalsAligned = True
9109: stepName = "helpers.CardNote"
9110: CardNote("no limit stored: Solid Edge stores no rotation, cone or in-plane limit through its API")
9111: stepName = "occurrence5.PutTransform"
9112: occurrence5.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
9113: stepName = "helpers.CheckJoint"
9114: CheckJoint(axial6, "axialz", 0.0, 0.0, True)
9115: stepName = "helpers.CheckJoint"
9116: CheckJoint(relation13, "planar", 0.0, 0.0, True)
9117: stepName = "helpers.CheckFree"
9118: CheckFree(occurrence5, "block", "Z", "")
9119: stepName = "helpers.CheckPlacements"
9120: array164 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0})
9121: CheckPlacements(doc, array164)
9122: stepName = "helpers.CheckAssembly"
9123: CheckAssembly(doc, 2, 3, 2)
            Case "A15b"
9125: stepName = "helpers.Dependency"
9126: filename1 = Dependency("P02a")
9127: stepName = "doc.Occurrences.AddByFilename"
9128: occurrence2 = doc.Occurrences.AddByFilename(filename1)
9129: stepName = "helpers.ClearInitialRelations"
9130: ClearInitialRelations(occurrence2)
9131: stepName = "occurrence2.PutTransform"
9132: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
9133: stepName = "doc.Relations3d.AddGround"
9134: ground3 = doc.Relations3d.AddGround(occurrence2)
9135: stepName = "helpers.Dependency"
9136: filename4 = Dependency("P01a")
9137: stepName = "doc.Occurrences.AddByFilename"
9138: occurrence5 = doc.Occurrences.AddByFilename(filename4)
9139: stepName = "helpers.ClearInitialRelations"
9140: ClearInitialRelations(occurrence5)
9141: stepName = "occurrence5.PutTransform"
9142: occurrence5.PutTransform(0.0, 0.0, 0.0, 0, 0, 0.5235987755982988)
9143: stepName = "helpers.AxialZ"
9144: axial6 = AxialZ(doc, occurrence5, occurrence2, True)
9145: stepName = "occurrence5.OccurrenceDocument.Models.Item"
9146: componentmodel7 = occurrence5.OccurrenceDocument.Models.Item(1)
9147: stepName = "helpers.FaceAt"
9148: face8 = FaceAt(componentmodel7, 0.0, 0.0, 0.0, 0, 0, -1)
9149: stepName = "doc.CreateReference"
9150: reference9 = doc.CreateReference(occurrence5, face8)
9151: stepName = "occurrence2.OccurrenceDocument.Models.Item"
9152: componentmodel10 = occurrence2.OccurrenceDocument.Models.Item(1)
9153: stepName = "helpers.FaceAt"
9154: face11 = FaceAt(componentmodel10, 0.025, 0.0, 0.0, 0, 0, -1)
9155: stepName = "doc.CreateReference"
9156: reference12 = doc.CreateReference(occurrence2, face11)
9157: stepName = "doc.Relations3d.AddPlanar"
9158: array165 = TypedArray("Double", New Object() {0.0, 0.0, 0.0})
9159: array166 = TypedArray("Double", New Object() {0.025, 0.0, 0.0})
9160: relation13 = doc.Relations3d.AddPlanar(reference9, reference12, True, array165, array166)
9161: stepName = "relation13.FixedOffset"
9162: relation13.FixedOffset = True
9163: stepName = "relation13.Offset"
9164: relation13.Offset = 0.0
9165: stepName = "relation13.NormalsAligned"
9166: relation13.NormalsAligned = True
9167: stepName = "helpers.CardNote"
9168: CardNote("no limit stored: Solid Edge stores no rotation, cone or in-plane limit through its API")
9169: stepName = "occurrence5.PutTransform"
9170: occurrence5.PutTransform(0.0, 0.0, 0.0, 0, 0, 0.5235987755982988)
9171: stepName = "helpers.CheckJoint"
9172: CheckJoint(axial6, "axialz", 0.0, 0.0, True)
9173: stepName = "helpers.CheckJoint"
9174: CheckJoint(relation13, "planar", 0.0, 0.0, True)
9175: stepName = "helpers.CheckFree"
9176: CheckFree(occurrence5, "block", "Z", "")
9177: stepName = "helpers.CheckPlacements"
9178: array167 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0, 0.0, 0.0, 0.0, 0.866025, -0.5, 0.0, 0.5, 0.866025, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0})
9179: CheckPlacements(doc, array167)
9180: stepName = "helpers.CheckAssembly"
9181: CheckAssembly(doc, 2, 3, 2)
            Case "A15c"
9183: stepName = "helpers.Dependency"
9184: filename1 = Dependency("P02a")
9185: stepName = "doc.Occurrences.AddByFilename"
9186: occurrence2 = doc.Occurrences.AddByFilename(filename1)
9187: stepName = "helpers.ClearInitialRelations"
9188: ClearInitialRelations(occurrence2)
9189: stepName = "occurrence2.PutTransform"
9190: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
9191: stepName = "doc.Relations3d.AddGround"
9192: ground3 = doc.Relations3d.AddGround(occurrence2)
9193: stepName = "helpers.Dependency"
9194: filename4 = Dependency("P01a")
9195: stepName = "doc.Occurrences.AddByFilename"
9196: occurrence5 = doc.Occurrences.AddByFilename(filename4)
9197: stepName = "helpers.ClearInitialRelations"
9198: ClearInitialRelations(occurrence5)
9199: stepName = "occurrence5.PutTransform"
9200: occurrence5.PutTransform(0.0, 0.0, 0.0, 0, 0, 1.5707963267948966)
9201: stepName = "helpers.AxialZ"
9202: axial6 = AxialZ(doc, occurrence5, occurrence2, True)
9203: stepName = "occurrence5.OccurrenceDocument.Models.Item"
9204: componentmodel7 = occurrence5.OccurrenceDocument.Models.Item(1)
9205: stepName = "helpers.FaceAt"
9206: face8 = FaceAt(componentmodel7, 0.0, 0.0, 0.0, 0, 0, -1)
9207: stepName = "doc.CreateReference"
9208: reference9 = doc.CreateReference(occurrence5, face8)
9209: stepName = "occurrence2.OccurrenceDocument.Models.Item"
9210: componentmodel10 = occurrence2.OccurrenceDocument.Models.Item(1)
9211: stepName = "helpers.FaceAt"
9212: face11 = FaceAt(componentmodel10, 0.025, 0.0, 0.0, 0, 0, -1)
9213: stepName = "doc.CreateReference"
9214: reference12 = doc.CreateReference(occurrence2, face11)
9215: stepName = "doc.Relations3d.AddPlanar"
9216: array168 = TypedArray("Double", New Object() {0.0, 0.0, 0.0})
9217: array169 = TypedArray("Double", New Object() {0.025, 0.0, 0.0})
9218: relation13 = doc.Relations3d.AddPlanar(reference9, reference12, True, array168, array169)
9219: stepName = "relation13.FixedOffset"
9220: relation13.FixedOffset = True
9221: stepName = "relation13.Offset"
9222: relation13.Offset = 0.0
9223: stepName = "relation13.NormalsAligned"
9224: relation13.NormalsAligned = True
9225: stepName = "helpers.CardNote"
9226: CardNote("no limit stored: Solid Edge stores no rotation, cone or in-plane limit through its API")
9227: stepName = "occurrence5.PutTransform"
9228: occurrence5.PutTransform(0.0, 0.0, 0.0, 0, 0, 1.5707963267948966)
9229: stepName = "helpers.CheckJoint"
9230: CheckJoint(axial6, "axialz", 0.0, 0.0, True)
9231: stepName = "helpers.CheckJoint"
9232: CheckJoint(relation13, "planar", 0.0, 0.0, True)
9233: stepName = "helpers.CheckFree"
9234: CheckFree(occurrence5, "block", "Z", "")
9235: stepName = "helpers.CheckPlacements"
9236: array170 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0, 0.0, 0.0, 0.0, 0.0, -1.0, 0.0, 1.0, 0.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0})
9237: CheckPlacements(doc, array170)
9238: stepName = "helpers.CheckAssembly"
9239: CheckAssembly(doc, 2, 3, 2)
            Case "A16a"
9241: stepName = "helpers.Dependency"
9242: filename1 = Dependency("P01a")
9243: stepName = "doc.Occurrences.AddByFilename"
9244: occurrence2 = doc.Occurrences.AddByFilename(filename1)
9245: stepName = "helpers.ClearInitialRelations"
9246: ClearInitialRelations(occurrence2)
9247: stepName = "occurrence2.PutTransform"
9248: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
9249: stepName = "doc.Relations3d.AddGround"
9250: ground3 = doc.Relations3d.AddGround(occurrence2)
9251: stepName = "helpers.Dependency"
9252: filename4 = Dependency("P01a")
9253: stepName = "doc.Occurrences.AddByFilename"
9254: occurrence5 = doc.Occurrences.AddByFilename(filename4)
9255: stepName = "helpers.ClearInitialRelations"
9256: ClearInitialRelations(occurrence5)
9257: stepName = "occurrence5.PutTransform"
9258: occurrence5.PutTransform(0.0, 0.0, 0.01, 0, 0, 0)
9259: stepName = "occurrence5.OccurrenceDocument.Models.Item"
9260: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
9261: stepName = "helpers.FaceAt"
9262: face7 = FaceAt(componentmodel6, 0.0, 0.0, 0.0, 0, 0, -1)
9263: stepName = "doc.CreateReference"
9264: reference8 = doc.CreateReference(occurrence5, face7)
9265: stepName = "occurrence2.OccurrenceDocument.Models.Item"
9266: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
9267: stepName = "helpers.FaceAt"
9268: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.01, 0, 0, 1)
9269: stepName = "doc.CreateReference"
9270: reference11 = doc.CreateReference(occurrence2, face10)
9271: stepName = "doc.Relations3d.AddPlanar"
9272: array171 = TypedArray("Double", New Object() {0.0, 0.0, 0.0})
9273: array172 = TypedArray("Double", New Object() {0.0, 0.0, 0.01})
9274: relation12 = doc.Relations3d.AddPlanar(reference8, reference11, False, array171, array172)
9275: stepName = "relation12.FixedOffset"
9276: relation12.FixedOffset = True
9277: stepName = "relation12.Offset"
9278: relation12.Offset = 0.0
9279: stepName = "relation12.NormalsAligned"
9280: relation12.NormalsAligned = False
9281: stepName = "helpers.PlaneAlign"
9282: relation13 = PlaneAlign(doc, occurrence5, "XZ", occurrence2, "XZ", True, 0.0, 0.0, 0.0, False)
9283: stepName = "helpers.PlaneAlign"
9284: relation14 = PlaneAlign(doc, occurrence5, "YZ", occurrence2, "YZ", True, 0.0, -0.02, 0.02, True)
9285: stepName = "occurrence5.PutTransform"
9286: occurrence5.PutTransform(0.0, 0.0, 0.01, 0, 0, 0)
9287: stepName = "helpers.CheckJoint"
9288: CheckJoint(relation12, "planar", 0.0, 0.0, False)
9289: stepName = "helpers.CheckJoint"
9290: CheckJoint(relation13, "planar", 0.0, 0.0, True)
9291: stepName = "helpers.CheckJoint"
9292: CheckJoint(relation14, "ranged", -0.02, 0.02, True)
9293: stepName = "helpers.CheckFree"
9294: CheckFree(occurrence5, "block2", "", "X")
9295: stepName = "helpers.CheckPlacements"
9296: array173 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 0.0, 0.0, 10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0})
9297: CheckPlacements(doc, array173)
9298: stepName = "helpers.CheckAssembly"
9299: CheckAssembly(doc, 2, 4, 3)
            Case "A16b"
9301: stepName = "helpers.Dependency"
9302: filename1 = Dependency("P01a")
9303: stepName = "doc.Occurrences.AddByFilename"
9304: occurrence2 = doc.Occurrences.AddByFilename(filename1)
9305: stepName = "helpers.ClearInitialRelations"
9306: ClearInitialRelations(occurrence2)
9307: stepName = "occurrence2.PutTransform"
9308: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
9309: stepName = "doc.Relations3d.AddGround"
9310: ground3 = doc.Relations3d.AddGround(occurrence2)
9311: stepName = "helpers.Dependency"
9312: filename4 = Dependency("P01a")
9313: stepName = "doc.Occurrences.AddByFilename"
9314: occurrence5 = doc.Occurrences.AddByFilename(filename4)
9315: stepName = "helpers.ClearInitialRelations"
9316: ClearInitialRelations(occurrence5)
9317: stepName = "occurrence5.PutTransform"
9318: occurrence5.PutTransform(0.02, 0.0, 0.01, 0, 0, 0)
9319: stepName = "occurrence5.OccurrenceDocument.Models.Item"
9320: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
9321: stepName = "helpers.FaceAt"
9322: face7 = FaceAt(componentmodel6, 0.0, 0.0, 0.0, 0, 0, -1)
9323: stepName = "doc.CreateReference"
9324: reference8 = doc.CreateReference(occurrence5, face7)
9325: stepName = "occurrence2.OccurrenceDocument.Models.Item"
9326: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
9327: stepName = "helpers.FaceAt"
9328: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.01, 0, 0, 1)
9329: stepName = "doc.CreateReference"
9330: reference11 = doc.CreateReference(occurrence2, face10)
9331: stepName = "doc.Relations3d.AddPlanar"
9332: array174 = TypedArray("Double", New Object() {0.0, 0.0, 0.0})
9333: array175 = TypedArray("Double", New Object() {0.0, 0.0, 0.01})
9334: relation12 = doc.Relations3d.AddPlanar(reference8, reference11, False, array174, array175)
9335: stepName = "relation12.FixedOffset"
9336: relation12.FixedOffset = True
9337: stepName = "relation12.Offset"
9338: relation12.Offset = 0.0
9339: stepName = "relation12.NormalsAligned"
9340: relation12.NormalsAligned = False
9341: stepName = "helpers.PlaneAlign"
9342: relation13 = PlaneAlign(doc, occurrence5, "XZ", occurrence2, "XZ", True, 0.0, 0.0, 0.0, False)
9343: stepName = "helpers.PlaneAlign"
9344: relation14 = PlaneAlign(doc, occurrence5, "YZ", occurrence2, "YZ", True, 0.02, -0.02, 0.02, True)
9345: stepName = "occurrence5.PutTransform"
9346: occurrence5.PutTransform(0.02, 0.0, 0.01, 0, 0, 0)
9347: stepName = "helpers.CheckJoint"
9348: CheckJoint(relation12, "planar", 0.0, 0.0, False)
9349: stepName = "helpers.CheckJoint"
9350: CheckJoint(relation13, "planar", 0.0, 0.0, True)
9351: stepName = "helpers.CheckJoint"
9352: CheckJoint(relation14, "ranged", -0.02, 0.02, True)
9353: stepName = "helpers.CheckFree"
9354: CheckFree(occurrence5, "block2", "", "X")
9355: stepName = "helpers.CheckPlacements"
9356: array176 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 20.0, 0.0, 10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0})
9357: CheckPlacements(doc, array176)
9358: stepName = "helpers.CheckAssembly"
9359: CheckAssembly(doc, 2, 4, 3)
            Case "A16c"
9361: stepName = "helpers.Dependency"
9362: filename1 = Dependency("P01a")
9363: stepName = "doc.Occurrences.AddByFilename"
9364: occurrence2 = doc.Occurrences.AddByFilename(filename1)
9365: stepName = "helpers.ClearInitialRelations"
9366: ClearInitialRelations(occurrence2)
9367: stepName = "occurrence2.PutTransform"
9368: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
9369: stepName = "doc.Relations3d.AddGround"
9370: ground3 = doc.Relations3d.AddGround(occurrence2)
9371: stepName = "helpers.Dependency"
9372: filename4 = Dependency("P01a")
9373: stepName = "doc.Occurrences.AddByFilename"
9374: occurrence5 = doc.Occurrences.AddByFilename(filename4)
9375: stepName = "helpers.ClearInitialRelations"
9376: ClearInitialRelations(occurrence5)
9377: stepName = "occurrence5.PutTransform"
9378: occurrence5.PutTransform(0.04, 0.0, 0.01, 0, 0, 0)
9379: stepName = "occurrence5.OccurrenceDocument.Models.Item"
9380: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
9381: stepName = "helpers.FaceAt"
9382: face7 = FaceAt(componentmodel6, 0.0, 0.0, 0.0, 0, 0, -1)
9383: stepName = "doc.CreateReference"
9384: reference8 = doc.CreateReference(occurrence5, face7)
9385: stepName = "occurrence2.OccurrenceDocument.Models.Item"
9386: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
9387: stepName = "helpers.FaceAt"
9388: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.01, 0, 0, 1)
9389: stepName = "doc.CreateReference"
9390: reference11 = doc.CreateReference(occurrence2, face10)
9391: stepName = "doc.Relations3d.AddPlanar"
9392: array177 = TypedArray("Double", New Object() {0.0, 0.0, 0.0})
9393: array178 = TypedArray("Double", New Object() {0.0, 0.0, 0.01})
9394: relation12 = doc.Relations3d.AddPlanar(reference8, reference11, False, array177, array178)
9395: stepName = "relation12.FixedOffset"
9396: relation12.FixedOffset = True
9397: stepName = "relation12.Offset"
9398: relation12.Offset = 0.0
9399: stepName = "relation12.NormalsAligned"
9400: relation12.NormalsAligned = False
9401: stepName = "helpers.PlaneAlign"
9402: relation13 = PlaneAlign(doc, occurrence5, "XZ", occurrence2, "XZ", True, 0.0, 0.0, 0.0, False)
9403: stepName = "helpers.PlaneAlign"
9404: relation14 = PlaneAlign(doc, occurrence5, "YZ", occurrence2, "YZ", True, 0.04, -0.04, 0.0, True)
9405: stepName = "occurrence5.PutTransform"
9406: occurrence5.PutTransform(0.04, 0.0, 0.01, 0, 0, 0)
9407: stepName = "helpers.CheckJoint"
9408: CheckJoint(relation12, "planar", 0.0, 0.0, False)
9409: stepName = "helpers.CheckJoint"
9410: CheckJoint(relation13, "planar", 0.0, 0.0, True)
9411: stepName = "helpers.CheckJoint"
9412: CheckJoint(relation14, "ranged", -0.04, 0.0, True)
9413: stepName = "helpers.CheckFree"
9414: CheckFree(occurrence5, "block2", "", "X")
9415: stepName = "helpers.CheckPlacements"
9416: array179 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 40.0, 0.0, 10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0})
9417: CheckPlacements(doc, array179)
9418: stepName = "helpers.CheckAssembly"
9419: CheckAssembly(doc, 2, 4, 3)
            Case "A17a"
9421: stepName = "helpers.Dependency"
9422: filename1 = Dependency("P02a")
9423: stepName = "doc.Occurrences.AddByFilename"
9424: occurrence2 = doc.Occurrences.AddByFilename(filename1)
9425: stepName = "helpers.ClearInitialRelations"
9426: ClearInitialRelations(occurrence2)
9427: stepName = "occurrence2.PutTransform"
9428: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
9429: stepName = "doc.Relations3d.AddGround"
9430: ground3 = doc.Relations3d.AddGround(occurrence2)
9431: stepName = "helpers.Dependency"
9432: filename4 = Dependency("P01a")
9433: stepName = "doc.Occurrences.AddByFilename"
9434: occurrence5 = doc.Occurrences.AddByFilename(filename4)
9435: stepName = "helpers.ClearInitialRelations"
9436: ClearInitialRelations(occurrence5)
9437: stepName = "occurrence5.PutTransform"
9438: occurrence5.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
9439: stepName = "helpers.AxialZ"
9440: axial6 = AxialZ(doc, occurrence5, occurrence2, True)
9441: stepName = "helpers.PlaneAlign"
9442: relation7 = PlaneAlign(doc, occurrence5, "XY", occurrence2, "XY", True, 0.0, -0.04, 0.0, True)
9443: stepName = "occurrence5.PutTransform"
9444: occurrence5.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
9445: stepName = "helpers.CheckJoint"
9446: CheckJoint(axial6, "axialz", 0.0, 0.0, True)
9447: stepName = "helpers.CheckJoint"
9448: CheckJoint(relation7, "ranged", -0.04, 0.0, True)
9449: stepName = "helpers.CheckFree"
9450: CheckFree(occurrence5, "block", "Z", "Z")
9451: stepName = "helpers.CheckPlacements"
9452: array180 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0})
9453: CheckPlacements(doc, array180)
9454: stepName = "helpers.CheckAssembly"
9455: CheckAssembly(doc, 2, 3, 2)
            Case "A17b"
9457: stepName = "helpers.Dependency"
9458: filename1 = Dependency("P02a")
9459: stepName = "doc.Occurrences.AddByFilename"
9460: occurrence2 = doc.Occurrences.AddByFilename(filename1)
9461: stepName = "helpers.ClearInitialRelations"
9462: ClearInitialRelations(occurrence2)
9463: stepName = "occurrence2.PutTransform"
9464: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
9465: stepName = "doc.Relations3d.AddGround"
9466: ground3 = doc.Relations3d.AddGround(occurrence2)
9467: stepName = "helpers.Dependency"
9468: filename4 = Dependency("P01a")
9469: stepName = "doc.Occurrences.AddByFilename"
9470: occurrence5 = doc.Occurrences.AddByFilename(filename4)
9471: stepName = "helpers.ClearInitialRelations"
9472: ClearInitialRelations(occurrence5)
9473: stepName = "occurrence5.PutTransform"
9474: occurrence5.PutTransform(0.0, 0.0, 0.035, 0, 0, 0.7853981633974483)
9475: stepName = "helpers.AxialZ"
9476: axial6 = AxialZ(doc, occurrence5, occurrence2, True)
9477: stepName = "helpers.PlaneAlign"
9478: relation7 = PlaneAlign(doc, occurrence5, "XY", occurrence2, "XY", True, 0.035, -0.04, 0.0, True)
9479: stepName = "occurrence5.PutTransform"
9480: occurrence5.PutTransform(0.0, 0.0, 0.035, 0, 0, 0.7853981633974483)
9481: stepName = "helpers.CheckJoint"
9482: CheckJoint(axial6, "axialz", 0.0, 0.0, True)
9483: stepName = "helpers.CheckJoint"
9484: CheckJoint(relation7, "ranged", -0.04, 0.0, True)
9485: stepName = "helpers.CheckFree"
9486: CheckFree(occurrence5, "block", "Z", "Z")
9487: stepName = "helpers.CheckPlacements"
9488: array181 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0, 0.0, 0.0, 35.0, 0.707107, -0.707107, 0.0, 0.707107, 0.707107, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0})
9489: CheckPlacements(doc, array181)
9490: stepName = "helpers.CheckAssembly"
9491: CheckAssembly(doc, 2, 3, 2)
            Case "A18a"
9493: stepName = "helpers.Dependency"
9494: filename1 = Dependency("P01a")
9495: stepName = "doc.Occurrences.AddByFilename"
9496: occurrence2 = doc.Occurrences.AddByFilename(filename1)
9497: stepName = "helpers.ClearInitialRelations"
9498: ClearInitialRelations(occurrence2)
9499: stepName = "occurrence2.PutTransform"
9500: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
9501: stepName = "doc.Relations3d.AddGround"
9502: ground3 = doc.Relations3d.AddGround(occurrence2)
9503: stepName = "helpers.Dependency"
9504: filename4 = Dependency("P01a")
9505: stepName = "doc.Occurrences.AddByFilename"
9506: occurrence5 = doc.Occurrences.AddByFilename(filename4)
9507: stepName = "helpers.ClearInitialRelations"
9508: ClearInitialRelations(occurrence5)
9509: stepName = "occurrence5.PutTransform"
9510: occurrence5.PutTransform(0.0, 0.0, 0.01, 0, 0, 0)
9511: stepName = "occurrence5.OccurrenceDocument.Models.Item"
9512: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
9513: stepName = "helpers.FaceAt"
9514: face7 = FaceAt(componentmodel6, 0.0, 0.0, 0.0, 0, 0, -1)
9515: stepName = "doc.CreateReference"
9516: reference8 = doc.CreateReference(occurrence5, face7)
9517: stepName = "occurrence2.OccurrenceDocument.Models.Item"
9518: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
9519: stepName = "helpers.FaceAt"
9520: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.01, 0, 0, 1)
9521: stepName = "doc.CreateReference"
9522: reference11 = doc.CreateReference(occurrence2, face10)
9523: stepName = "doc.Relations3d.AddPlanar"
9524: array182 = TypedArray("Double", New Object() {0.0, 0.0, 0.0})
9525: array183 = TypedArray("Double", New Object() {0.0, 0.0, 0.01})
9526: relation12 = doc.Relations3d.AddPlanar(reference8, reference11, False, array182, array183)
9527: stepName = "relation12.FixedOffset"
9528: relation12.FixedOffset = True
9529: stepName = "relation12.Offset"
9530: relation12.Offset = 0.0
9531: stepName = "relation12.NormalsAligned"
9532: relation12.NormalsAligned = False
9533: stepName = "helpers.CardNote"
9534: CardNote("no limit stored: Solid Edge stores no rotation, cone or in-plane limit through its API")
9535: stepName = "occurrence5.PutTransform"
9536: occurrence5.PutTransform(0.0, 0.0, 0.01, 0, 0, 0)
9537: stepName = "helpers.CheckJoint"
9538: CheckJoint(relation12, "planar", 0.0, 0.0, False)
9539: stepName = "helpers.CheckFree"
9540: CheckFree(occurrence5, "block2", "Z", "XY")
9541: stepName = "helpers.CheckPlacements"
9542: array184 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 0.0, 0.0, 10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0})
9543: CheckPlacements(doc, array184)
9544: stepName = "helpers.CheckAssembly"
9545: CheckAssembly(doc, 2, 2, 1)
            Case "A18b"
9547: stepName = "helpers.Dependency"
9548: filename1 = Dependency("P01a")
9549: stepName = "doc.Occurrences.AddByFilename"
9550: occurrence2 = doc.Occurrences.AddByFilename(filename1)
9551: stepName = "helpers.ClearInitialRelations"
9552: ClearInitialRelations(occurrence2)
9553: stepName = "occurrence2.PutTransform"
9554: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
9555: stepName = "doc.Relations3d.AddGround"
9556: ground3 = doc.Relations3d.AddGround(occurrence2)
9557: stepName = "helpers.Dependency"
9558: filename4 = Dependency("P01a")
9559: stepName = "doc.Occurrences.AddByFilename"
9560: occurrence5 = doc.Occurrences.AddByFilename(filename4)
9561: stepName = "helpers.ClearInitialRelations"
9562: ClearInitialRelations(occurrence5)
9563: stepName = "occurrence5.PutTransform"
9564: occurrence5.PutTransform(0.015, 0.005, 0.01, 0, 0, 0.5235987755982988)
9565: stepName = "occurrence5.OccurrenceDocument.Models.Item"
9566: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
9567: stepName = "helpers.FaceAt"
9568: face7 = FaceAt(componentmodel6, 0.0, 0.0, 0.0, 0, 0, -1)
9569: stepName = "doc.CreateReference"
9570: reference8 = doc.CreateReference(occurrence5, face7)
9571: stepName = "occurrence2.OccurrenceDocument.Models.Item"
9572: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
9573: stepName = "helpers.FaceAt"
9574: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.01, 0, 0, 1)
9575: stepName = "doc.CreateReference"
9576: reference11 = doc.CreateReference(occurrence2, face10)
9577: stepName = "doc.Relations3d.AddPlanar"
9578: array185 = TypedArray("Double", New Object() {0.0, 0.0, 0.0})
9579: array186 = TypedArray("Double", New Object() {0.0, 0.0, 0.01})
9580: relation12 = doc.Relations3d.AddPlanar(reference8, reference11, False, array185, array186)
9581: stepName = "relation12.FixedOffset"
9582: relation12.FixedOffset = True
9583: stepName = "relation12.Offset"
9584: relation12.Offset = 0.0
9585: stepName = "relation12.NormalsAligned"
9586: relation12.NormalsAligned = False
9587: stepName = "helpers.CardNote"
9588: CardNote("no limit stored: Solid Edge stores no rotation, cone or in-plane limit through its API")
9589: stepName = "occurrence5.PutTransform"
9590: occurrence5.PutTransform(0.015, 0.005, 0.01, 0, 0, 0.5235987755982988)
9591: stepName = "helpers.CheckJoint"
9592: CheckJoint(relation12, "planar", 0.0, 0.0, False)
9593: stepName = "helpers.CheckFree"
9594: CheckFree(occurrence5, "block2", "Z", "XY")
9595: stepName = "helpers.CheckPlacements"
9596: array187 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 15.0, 5.0, 10.0, 0.866025, -0.5, 0.0, 0.5, 0.866025, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0})
9597: CheckPlacements(doc, array187)
9598: stepName = "helpers.CheckAssembly"
9599: CheckAssembly(doc, 2, 2, 1)
            Case "A18c"
9601: stepName = "helpers.Dependency"
9602: filename1 = Dependency("P01a")
9603: stepName = "doc.Occurrences.AddByFilename"
9604: occurrence2 = doc.Occurrences.AddByFilename(filename1)
9605: stepName = "helpers.ClearInitialRelations"
9606: ClearInitialRelations(occurrence2)
9607: stepName = "occurrence2.PutTransform"
9608: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
9609: stepName = "doc.Relations3d.AddGround"
9610: ground3 = doc.Relations3d.AddGround(occurrence2)
9611: stepName = "helpers.Dependency"
9612: filename4 = Dependency("P01a")
9613: stepName = "doc.Occurrences.AddByFilename"
9614: occurrence5 = doc.Occurrences.AddByFilename(filename4)
9615: stepName = "helpers.ClearInitialRelations"
9616: ClearInitialRelations(occurrence5)
9617: stepName = "occurrence5.PutTransform"
9618: occurrence5.PutTransform(0.02, -0.02, 0.01, 0, 0, 1.5707963267948966)
9619: stepName = "occurrence5.OccurrenceDocument.Models.Item"
9620: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
9621: stepName = "helpers.FaceAt"
9622: face7 = FaceAt(componentmodel6, 0.0, 0.0, 0.0, 0, 0, -1)
9623: stepName = "doc.CreateReference"
9624: reference8 = doc.CreateReference(occurrence5, face7)
9625: stepName = "occurrence2.OccurrenceDocument.Models.Item"
9626: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
9627: stepName = "helpers.FaceAt"
9628: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.01, 0, 0, 1)
9629: stepName = "doc.CreateReference"
9630: reference11 = doc.CreateReference(occurrence2, face10)
9631: stepName = "doc.Relations3d.AddPlanar"
9632: array188 = TypedArray("Double", New Object() {0.0, 0.0, 0.0})
9633: array189 = TypedArray("Double", New Object() {0.0, 0.0, 0.01})
9634: relation12 = doc.Relations3d.AddPlanar(reference8, reference11, False, array188, array189)
9635: stepName = "relation12.FixedOffset"
9636: relation12.FixedOffset = True
9637: stepName = "relation12.Offset"
9638: relation12.Offset = 0.0
9639: stepName = "relation12.NormalsAligned"
9640: relation12.NormalsAligned = False
9641: stepName = "helpers.CardNote"
9642: CardNote("no limit stored: Solid Edge stores no rotation, cone or in-plane limit through its API")
9643: stepName = "occurrence5.PutTransform"
9644: occurrence5.PutTransform(0.02, -0.02, 0.01, 0, 0, 1.5707963267948966)
9645: stepName = "helpers.CheckJoint"
9646: CheckJoint(relation12, "planar", 0.0, 0.0, False)
9647: stepName = "helpers.CheckFree"
9648: CheckFree(occurrence5, "block2", "Z", "XY")
9649: stepName = "helpers.CheckPlacements"
9650: array190 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 20.0, -20.0, 10.0, 0.0, -1.0, 0.0, 1.0, 0.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0})
9651: CheckPlacements(doc, array190)
9652: stepName = "helpers.CheckAssembly"
9653: CheckAssembly(doc, 2, 2, 1)
            Case "A19a"
9655: stepName = "helpers.Dependency"
9656: filename1 = Dependency("P01a")
9657: stepName = "doc.Occurrences.AddByFilename"
9658: occurrence2 = doc.Occurrences.AddByFilename(filename1)
9659: stepName = "helpers.ClearInitialRelations"
9660: ClearInitialRelations(occurrence2)
9661: stepName = "occurrence2.PutTransform"
9662: occurrence2.PutTransform(0.0, 0.0, -0.01, 0, 0, 0)
9663: stepName = "doc.Relations3d.AddGround"
9664: ground3 = doc.Relations3d.AddGround(occurrence2)
9665: stepName = "helpers.Dependency"
9666: filename4 = Dependency("P16a")
9667: stepName = "doc.Occurrences.AddByFilename"
9668: occurrence5 = doc.Occurrences.AddByFilename(filename4)
9669: stepName = "helpers.ClearInitialRelations"
9670: ClearInitialRelations(occurrence5)
9671: stepName = "occurrence5.PutTransform"
9672: occurrence5.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
9673: stepName = "helpers.BallJoint"
9674: BallJoint(doc, occurrence5, occurrence2, 0.0025, 0.0, 0.0, 0.0, 0.0, 0.01)
9675: stepName = "occurrence5.PutTransform"
9676: occurrence5.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
9677: stepName = "helpers.CheckFree"
9678: CheckFree(occurrence5, "pin", "XYZ", "")
9679: stepName = "helpers.CheckPlacements"
9680: array191 = TypedArray("Double", New Object() {0.0, 0.0, -10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0})
9681: CheckPlacements(doc, array191)
9682: stepName = "helpers.CheckAssembly"
9683: CheckAssembly(doc, 2, 4, 3)
            Case "A19b"
9685: stepName = "helpers.Dependency"
9686: filename1 = Dependency("P01a")
9687: stepName = "doc.Occurrences.AddByFilename"
9688: occurrence2 = doc.Occurrences.AddByFilename(filename1)
9689: stepName = "helpers.ClearInitialRelations"
9690: ClearInitialRelations(occurrence2)
9691: stepName = "occurrence2.PutTransform"
9692: occurrence2.PutTransform(0.0, 0.0, -0.01, 0, 0, 0)
9693: stepName = "doc.Relations3d.AddGround"
9694: ground3 = doc.Relations3d.AddGround(occurrence2)
9695: stepName = "helpers.Dependency"
9696: filename4 = Dependency("P16a")
9697: stepName = "doc.Occurrences.AddByFilename"
9698: occurrence5 = doc.Occurrences.AddByFilename(filename4)
9699: stepName = "helpers.ClearInitialRelations"
9700: ClearInitialRelations(occurrence5)
9701: stepName = "occurrence5.PutTransform"
9702: occurrence5.PutTransform(0.0, 0.0, 0.0, 0.5235987755982988, 0, 0)
9703: stepName = "helpers.BallJoint"
9704: BallJoint(doc, occurrence5, occurrence2, 0.0025, 0.0, 0.0, 0.0, 0.0, 0.01)
9705: stepName = "occurrence5.PutTransform"
9706: occurrence5.PutTransform(0.0, 0.0, 0.0, 0.5235987755982988, 0, 0)
9707: stepName = "helpers.CheckFree"
9708: CheckFree(occurrence5, "pin", "XYZ", "")
9709: stepName = "helpers.CheckPlacements"
9710: array192 = TypedArray("Double", New Object() {0.0, 0.0, -10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 0.866025, -0.5, 0.0, 0.5, 0.866025, 1.0, 0.0})
9711: CheckPlacements(doc, array192)
9712: stepName = "helpers.CheckAssembly"
9713: CheckAssembly(doc, 2, 4, 3)
            Case "A19c"
9715: stepName = "helpers.Dependency"
9716: filename1 = Dependency("P01a")
9717: stepName = "doc.Occurrences.AddByFilename"
9718: occurrence2 = doc.Occurrences.AddByFilename(filename1)
9719: stepName = "helpers.ClearInitialRelations"
9720: ClearInitialRelations(occurrence2)
9721: stepName = "occurrence2.PutTransform"
9722: occurrence2.PutTransform(0.0, 0.0, -0.01, 0, 0, 0)
9723: stepName = "doc.Relations3d.AddGround"
9724: ground3 = doc.Relations3d.AddGround(occurrence2)
9725: stepName = "helpers.Dependency"
9726: filename4 = Dependency("P16a")
9727: stepName = "doc.Occurrences.AddByFilename"
9728: occurrence5 = doc.Occurrences.AddByFilename(filename4)
9729: stepName = "helpers.ClearInitialRelations"
9730: ClearInitialRelations(occurrence5)
9731: stepName = "occurrence5.PutTransform"
9732: occurrence5.PutTransform(0.0, 0.0, 0.0, 0, 0.7853981633974483, 0)
9733: stepName = "helpers.BallJoint"
9734: BallJoint(doc, occurrence5, occurrence2, 0.0025, 0.0, 0.0, 0.0, 0.0, 0.01)
9735: stepName = "helpers.CardNote"
9736: CardNote("no limit stored: Solid Edge stores no rotation, cone or in-plane limit through its API")
9737: stepName = "occurrence5.PutTransform"
9738: occurrence5.PutTransform(0.0, 0.0, 0.0, 0, 0.7853981633974483, 0)
9739: stepName = "helpers.CheckFree"
9740: CheckFree(occurrence5, "pin", "XYZ", "")
9741: stepName = "helpers.CheckPlacements"
9742: array193 = TypedArray("Double", New Object() {0.0, 0.0, -10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 0.0, 0.0, 0.0, 0.707107, 0.0, 0.707107, 0.0, 1.0, 0.0, -0.707107, 0.0, 0.707107, 1.0, 0.0})
9743: CheckPlacements(doc, array193)
9744: stepName = "helpers.CheckAssembly"
9745: CheckAssembly(doc, 2, 4, 3)
            Case "A20a"
9747: stepName = "helpers.Dependency"
9748: filename1 = Dependency("P04a")
9749: stepName = "doc.Occurrences.AddByFilename"
9750: occurrence2 = doc.Occurrences.AddByFilename(filename1)
9751: stepName = "helpers.ClearInitialRelations"
9752: ClearInitialRelations(occurrence2)
9753: stepName = "occurrence2.PutTransform"
9754: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
9755: stepName = "doc.Relations3d.AddGround"
9756: ground3 = doc.Relations3d.AddGround(occurrence2)
9757: stepName = "helpers.MirrorOccurrence"
9758: occurrence4 = MirrorOccurrence(doc, occurrence2, "X", 0.02)
9759: stepName = "helpers.CheckPlacements"
9760: array194 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 40.0, 0.0, 0.0, -1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0})
9761: CheckPlacements(doc, array194)
9762: stepName = "helpers.CheckProbes"
9763: array195 = TypedArray("Double", New Object() {9.9, 14.9, 5.0, 0.0, 30.1, 14.9, 5.0, 0.0, 49.9, 14.9, 5.0, 1.0})
9764: CheckProbes(doc, array195)
9765: stepName = "helpers.CheckAssembly"
9766: CheckAssembly(doc, 2, 1, 0)
            Case "A20b"
9768: stepName = "helpers.Dependency"
9769: filename1 = Dependency("P04a")
9770: stepName = "doc.Occurrences.AddByFilename"
9771: occurrence2 = doc.Occurrences.AddByFilename(filename1)
9772: stepName = "helpers.ClearInitialRelations"
9773: ClearInitialRelations(occurrence2)
9774: stepName = "occurrence2.PutTransform"
9775: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
9776: stepName = "doc.Relations3d.AddGround"
9777: ground3 = doc.Relations3d.AddGround(occurrence2)
9778: stepName = "helpers.MirrorOccurrence"
9779: occurrence4 = MirrorOccurrence(doc, occurrence2, "Y", 0.04)
9780: stepName = "helpers.CheckPlacements"
9781: array196 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 80.0, 0.0, 1.0, 0.0, 0.0, 0.0, -1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0})
9782: CheckPlacements(doc, array196)
9783: stepName = "helpers.CheckProbes"
9784: array197 = TypedArray("Double", New Object() {9.9, 14.9, 5.0, 0.0, 9.9, 65.1, 5.0, 0.0, 9.9, 94.9, 5.0, 1.0})
9785: CheckProbes(doc, array197)
9786: stepName = "helpers.CheckAssembly"
9787: CheckAssembly(doc, 2, 1, 0)
            Case "A20c"
9789: stepName = "helpers.Dependency"
9790: filename1 = Dependency("P04a")
9791: stepName = "doc.Occurrences.AddByFilename"
9792: occurrence2 = doc.Occurrences.AddByFilename(filename1)
9793: stepName = "helpers.ClearInitialRelations"
9794: ClearInitialRelations(occurrence2)
9795: stepName = "occurrence2.PutTransform"
9796: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
9797: stepName = "doc.Relations3d.AddGround"
9798: ground3 = doc.Relations3d.AddGround(occurrence2)
9799: stepName = "helpers.MirroredPartFile"
9800: filename4 = MirroredPartFile(doc, "P04a", "P04a-mirrored", "YZ")
9801: stepName = "doc.Occurrences.AddByFilename"
9802: occurrence5 = doc.Occurrences.AddByFilename(filename4)
9803: stepName = "helpers.ClearInitialRelations"
9804: ClearInitialRelations(occurrence5)
9805: stepName = "occurrence5.PutTransform"
9806: occurrence5.PutTransform(0.04, 0.0, 0.0, 0, 0, 0)
9807: stepName = "helpers.CheckPlacements"
9808: array198 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 40.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0})
9809: CheckPlacements(doc, array198)
9810: stepName = "helpers.CheckProbes"
9811: array199 = TypedArray("Double", New Object() {9.9, 14.9, 5.0, 0.0, 30.1, 14.9, 5.0, 0.0, 49.9, 14.9, 5.0, 1.0})
9812: CheckProbes(doc, array199)
9813: stepName = "helpers.CheckAssembly"
9814: CheckAssembly(doc, 2, 1, 0)
            Case "A21a"
9816: stepName = "helpers.SubAssemblyFile"
9817: filename1 = SubAssemblyFile(doc, "A21a/A21-pair", "A21-pair")
9818: stepName = "doc.Occurrences.AddByFilename"
9819: occurrence2 = doc.Occurrences.AddByFilename(filename1)
9820: stepName = "helpers.ClearInitialRelations"
9821: ClearInitialRelations(occurrence2)
9822: stepName = "occurrence2.PutTransform"
9823: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
9824: stepName = "doc.Relations3d.AddGround"
9825: ground3 = doc.Relations3d.AddGround(occurrence2)
9826: stepName = "helpers.PatternOccurrence"
9827: PatternOccurrence(doc, occurrence2, "linear", 3, 0.04, "X")
9828: stepName = "helpers.CheckPlacements"
9829: array200 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 0.0, 0.0, 10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0, 40.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 40.0, 0.0, 10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0, 80.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 80.0, 0.0, 10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0})
9830: CheckPlacements(doc, array200)
9831: stepName = "helpers.CheckDistinctOccurrences"
9832: CheckDistinctOccurrences(doc, 3)
9833: stepName = "helpers.CheckAssembly"
9834: CheckAssembly(doc, -1, 1, 0)
            Case "A21b"
9836: stepName = "helpers.SubAssemblyFile"
9837: filename1 = SubAssemblyFile(doc, "A21b/A21-pair", "A21-pair")
9838: stepName = "doc.Occurrences.AddByFilename"
9839: occurrence2 = doc.Occurrences.AddByFilename(filename1)
9840: stepName = "helpers.ClearInitialRelations"
9841: ClearInitialRelations(occurrence2)
9842: stepName = "occurrence2.PutTransform"
9843: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
9844: stepName = "doc.Relations3d.AddGround"
9845: ground3 = doc.Relations3d.AddGround(occurrence2)
9846: stepName = "helpers.PatternOccurrence"
9847: PatternOccurrence(doc, occurrence2, "linear", 2, 0.025, "X")
9848: stepName = "helpers.CheckPlacements"
9849: array201 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 0.0, 0.0, 10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0, 25.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 25.0, 0.0, 10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0})
9850: CheckPlacements(doc, array201)
9851: stepName = "helpers.CheckDistinctOccurrences"
9852: CheckDistinctOccurrences(doc, 2)
9853: stepName = "helpers.CheckAssembly"
9854: CheckAssembly(doc, -1, 1, 0)
            Case "A21c"
9856: stepName = "helpers.SubAssemblyFile"
9857: filename1 = SubAssemblyFile(doc, "A21c/A21-pair", "A21-pair")
9858: stepName = "doc.Occurrences.AddByFilename"
9859: occurrence2 = doc.Occurrences.AddByFilename(filename1)
9860: stepName = "helpers.ClearInitialRelations"
9861: ClearInitialRelations(occurrence2)
9862: stepName = "occurrence2.PutTransform"
9863: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
9864: stepName = "doc.Relations3d.AddGround"
9865: ground3 = doc.Relations3d.AddGround(occurrence2)
9866: stepName = "helpers.PatternOccurrence"
9867: PatternOccurrence(doc, occurrence2, "linear", 3, 0.04, "Y")
9868: stepName = "helpers.CheckPlacements"
9869: array202 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 0.0, 0.0, 10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0, 0.0, 40.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 0.0, 40.0, 10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0, 0.0, 80.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 0.0, 80.0, 10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0})
9870: CheckPlacements(doc, array202)
9871: stepName = "helpers.CheckDistinctOccurrences"
9872: CheckDistinctOccurrences(doc, 3)
9873: stepName = "helpers.CheckAssembly"
9874: CheckAssembly(doc, -1, 1, 0)
            Case "A22a"
9876: stepName = "helpers.SubAssemblyFile"
9877: filename1 = SubAssemblyFile(doc, "A22a/A21-pair", "A21-pair")
9878: stepName = "doc.Occurrences.AddByFilename"
9879: occurrence2 = doc.Occurrences.AddByFilename(filename1)
9880: stepName = "helpers.ClearInitialRelations"
9881: ClearInitialRelations(occurrence2)
9882: stepName = "occurrence2.PutTransform"
9883: occurrence2.PutTransform(0.04, 0.0, 0.0, 0, 0, 0)
9884: stepName = "doc.Relations3d.AddGround"
9885: ground3 = doc.Relations3d.AddGround(occurrence2)
9886: stepName = "helpers.PatternOccurrence"
9887: PatternOccurrence(doc, occurrence2, "circular", 3, 2.0943951023931953, "Z")
9888: stepName = "helpers.CheckPlacements"
9889: array203 = TypedArray("Double", New Object() {40.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 40.0, 0.0, 10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0, -20.0, 34.641016, 0.0, -0.5, -0.866025, 0.0, 0.866025, -0.5, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, -20.0, 34.641016, 10.0, -0.5, -0.866025, 0.0, 0.866025, -0.5, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0, -20.0, -34.641016, 0.0, -0.5, 0.866025, 0.0, -0.866025, -0.5, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, -20.0, -34.641016, 10.0, -0.5, 0.866025, 0.0, -0.866025, -0.5, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0})
9890: CheckPlacements(doc, array203)
9891: stepName = "helpers.CheckDistinctOccurrences"
9892: CheckDistinctOccurrences(doc, 3)
9893: stepName = "helpers.CheckAssembly"
9894: CheckAssembly(doc, -1, 1, 0)
            Case "A22b"
9896: stepName = "helpers.SubAssemblyFile"
9897: filename1 = SubAssemblyFile(doc, "A22b/A21-pair", "A21-pair")
9898: stepName = "doc.Occurrences.AddByFilename"
9899: occurrence2 = doc.Occurrences.AddByFilename(filename1)
9900: stepName = "helpers.ClearInitialRelations"
9901: ClearInitialRelations(occurrence2)
9902: stepName = "occurrence2.PutTransform"
9903: occurrence2.PutTransform(0.04, 0.0, 0.0, 0, 0, 0)
9904: stepName = "doc.Relations3d.AddGround"
9905: ground3 = doc.Relations3d.AddGround(occurrence2)
9906: stepName = "helpers.PatternOccurrence"
9907: PatternOccurrence(doc, occurrence2, "circular", 2, 3.141592653589793, "Z")
9908: stepName = "helpers.CheckPlacements"
9909: array204 = TypedArray("Double", New Object() {40.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 40.0, 0.0, 10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0, -40.0, 0.0, 0.0, -1.0, 0.0, 0.0, 0.0, -1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, -40.0, 0.0, 10.0, -1.0, 0.0, 0.0, 0.0, -1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0})
9910: CheckPlacements(doc, array204)
9911: stepName = "helpers.CheckDistinctOccurrences"
9912: CheckDistinctOccurrences(doc, 2)
9913: stepName = "helpers.CheckAssembly"
9914: CheckAssembly(doc, -1, 1, 0)
            Case "A23a"
9916: stepName = "helpers.Dependency"
9917: filename1 = Dependency("P01a")
9918: stepName = "doc.Occurrences.AddByFilename"
9919: occurrence2 = doc.Occurrences.AddByFilename(filename1)
9920: stepName = "helpers.ClearInitialRelations"
9921: ClearInitialRelations(occurrence2)
9922: stepName = "occurrence2.PutTransform"
9923: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
9924: stepName = "doc.Relations3d.AddGround"
9925: ground3 = doc.Relations3d.AddGround(occurrence2)
9926: stepName = "helpers.Dependency"
9927: filename4 = Dependency("P16a")
9928: stepName = "doc.Occurrences.AddByFilename"
9929: occurrence5 = doc.Occurrences.AddByFilename(filename4)
9930: stepName = "helpers.ClearInitialRelations"
9931: ClearInitialRelations(occurrence5)
9932: stepName = "occurrence5.PutTransform"
9933: occurrence5.PutTransform(0.04, 0.0, 0.0, 0, 0, 0)
9934: stepName = "helpers.CardNote"
9935: CardNote("every part is already its own file link: placed from P01a.par and P16a.par")
9936: stepName = "helpers.CheckFree"
9937: CheckFree(occurrence5, "pin", "XYZ", "XYZ")
9938: stepName = "helpers.CheckPlacements"
9939: array205 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 40.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0})
9940: CheckPlacements(doc, array205)
9941: stepName = "helpers.CheckAssembly"
9942: CheckAssembly(doc, 2, 1, 0)
            Case "A23c"
9944: stepName = "helpers.Dependency"
9945: filename2 = Dependency("P01a")
9946: stepName = "helpers.CopyPartFile"
9947: filename1 = CopyPartFile(filename2, "A23c-P01a")
9948: stepName = "doc.Occurrences.AddByFilename"
9949: occurrence3 = doc.Occurrences.AddByFilename(filename1)
9950: stepName = "helpers.ClearInitialRelations"
9951: ClearInitialRelations(occurrence3)
9952: stepName = "occurrence3.PutTransform"
9953: occurrence3.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
9954: stepName = "doc.Relations3d.AddGround"
9955: ground4 = doc.Relations3d.AddGround(occurrence3)
9956: stepName = "helpers.Dependency"
9957: filename5 = Dependency("P16a")
9958: stepName = "doc.Occurrences.AddByFilename"
9959: occurrence6 = doc.Occurrences.AddByFilename(filename5)
9960: stepName = "helpers.ClearInitialRelations"
9961: ClearInitialRelations(occurrence6)
9962: stepName = "occurrence6.PutTransform"
9963: occurrence6.PutTransform(0.04, 0.0, 0.0, 0, 0, 0)
9964: stepName = "helpers.EditPartHeight"
9965: EditPartHeight(doc, occurrence3, 0.012)
9966: stepName = "helpers.CardNote"
9967: CardNote("every part is already its own file link: placed from A23c-P01a.par and P16a.par")
9968: stepName = "helpers.CheckFree"
9969: CheckFree(occurrence6, "pin", "XYZ", "XYZ")
9970: stepName = "helpers.CheckPlacements"
9971: array206 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 40.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0})
9972: CheckPlacements(doc, array206)
9973: stepName = "helpers.CheckProbes"
9974: array207 = TypedArray("Double", New Object() {0.0, 0.0, 11.0, 1.0, 0.0, 0.0, 13.0, 0.0})
9975: CheckProbes(doc, array207)
9976: stepName = "helpers.CheckAssembly"
9977: CheckAssembly(doc, 2, 1, 0)
            Case "A24a"
9979: stepName = "helpers.SubAssemblyFile"
9980: filename1 = SubAssemblyFile(doc, "A24a/A24-pair", "A24-pair")
9981: stepName = "doc.Occurrences.AddByFilename"
9982: occurrence2 = doc.Occurrences.AddByFilename(filename1)
9983: stepName = "helpers.ClearInitialRelations"
9984: ClearInitialRelations(occurrence2)
9985: stepName = "occurrence2.PutTransform"
9986: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
9987: stepName = "doc.Relations3d.AddGround"
9988: ground3 = doc.Relations3d.AddGround(occurrence2)
9989: stepName = "doc.Occurrences.AddByFilename"
9990: occurrence4 = doc.Occurrences.AddByFilename(filename1)
9991: stepName = "helpers.ClearInitialRelations"
9992: ClearInitialRelations(occurrence4)
9993: stepName = "occurrence4.PutTransform"
9994: occurrence4.PutTransform(0.05, 0.0, 0.0, 0, 0, 0)
9995: stepName = "doc.Relations3d.AddGround"
9996: ground5 = doc.Relations3d.AddGround(occurrence4)
9997: stepName = "helpers.SetFlexible"
9998: SetFlexible(doc, occurrence4)
9999: stepName = "helpers.MoveSubOccurrence"
10000: MoveSubOccurrence(occurrence4, 2, 0.006, 0.0, 0.0)
10001: stepName = "helpers.CardNote"
10002: CardNote("flexible subassembly: Solid Edge does not solve its relations for a part moved through the API, so the free moves are checked and the locked ones are not (the rigid copy refuses every move)")
10003: stepName = "helpers.CheckFreeInSub"
10004: CheckFreeInSub(occurrence2, 2, "pair1/pin", "", "", False)
10005: stepName = "helpers.CheckFreeInSub"
10006: CheckFreeInSub(occurrence4, 2, "pair2/pin", "Z", "XY", True)
10007: stepName = "helpers.CheckPlacements"
10008: array208 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 0.0, 0.0, 10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0, 50.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 56.0, 0.0, 10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0})
10009: CheckPlacements(doc, array208)
10010: stepName = "helpers.CheckAssembly"
10011: CheckAssembly(doc, 2, 2, 0)
            Case "A24b"
10013: stepName = "helpers.SubAssemblyFile"
10014: filename1 = SubAssemblyFile(doc, "A24b/A24-pair", "A24-pair")
10015: stepName = "doc.Occurrences.AddByFilename"
10016: occurrence2 = doc.Occurrences.AddByFilename(filename1)
10017: stepName = "helpers.ClearInitialRelations"
10018: ClearInitialRelations(occurrence2)
10019: stepName = "occurrence2.PutTransform"
10020: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
10021: stepName = "doc.Relations3d.AddGround"
10022: ground3 = doc.Relations3d.AddGround(occurrence2)
10023: stepName = "doc.Occurrences.AddByFilename"
10024: occurrence4 = doc.Occurrences.AddByFilename(filename1)
10025: stepName = "helpers.ClearInitialRelations"
10026: ClearInitialRelations(occurrence4)
10027: stepName = "occurrence4.PutTransform"
10028: occurrence4.PutTransform(0.05, 0.0, 0.0, 0, 0, 0)
10029: stepName = "doc.Relations3d.AddGround"
10030: ground5 = doc.Relations3d.AddGround(occurrence4)
10031: stepName = "helpers.SetFlexible"
10032: SetFlexible(doc, occurrence2)
10033: stepName = "helpers.MoveSubOccurrence"
10034: MoveSubOccurrence(occurrence2, 2, -0.006, 0.0, 0.0)
10035: stepName = "helpers.SetFlexible"
10036: SetFlexible(doc, occurrence4)
10037: stepName = "helpers.MoveSubOccurrence"
10038: MoveSubOccurrence(occurrence4, 2, 0.006, 0.0, 0.0)
10039: stepName = "helpers.CardNote"
10040: CardNote("flexible subassembly: Solid Edge does not solve its relations for a part moved through the API, so the free moves are checked and the locked ones are not (the rigid copy refuses every move)")
10041: stepName = "helpers.CheckFreeInSub"
10042: CheckFreeInSub(occurrence2, 2, "pair1/pin", "Z", "XY", True)
10043: stepName = "helpers.CheckFreeInSub"
10044: CheckFreeInSub(occurrence4, 2, "pair2/pin", "Z", "XY", True)
10045: stepName = "helpers.CheckPlacements"
10046: array209 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, -6.0, 0.0, 10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0, 50.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 56.0, 0.0, 10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0})
10047: CheckPlacements(doc, array209)
10048: stepName = "helpers.CheckAssembly"
10049: CheckAssembly(doc, 2, 2, 0)
            Case "A25a"
10051: stepName = "helpers.Dependency"
10052: filename1 = Dependency("P01a")
10053: stepName = "doc.Occurrences.AddByFilename"
10054: occurrence2 = doc.Occurrences.AddByFilename(filename1)
10055: stepName = "helpers.ClearInitialRelations"
10056: ClearInitialRelations(occurrence2)
10057: stepName = "occurrence2.PutTransform"
10058: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
10059: stepName = "doc.Relations3d.AddGround"
10060: ground3 = doc.Relations3d.AddGround(occurrence2)
10061: stepName = "helpers.Dependency"
10062: filename4 = Dependency("P16a")
10063: stepName = "doc.Occurrences.AddByFilename"
10064: occurrence5 = doc.Occurrences.AddByFilename(filename4)
10065: stepName = "helpers.ClearInitialRelations"
10066: ClearInitialRelations(occurrence5)
10067: stepName = "occurrence5.PutTransform"
10068: occurrence5.PutTransform(0.0, 0.0, 0.01, 0, 0, 0)
10069: stepName = "occurrence5.OccurrenceDocument.Models.Item"
10070: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
10071: stepName = "helpers.FaceAt"
10072: face7 = FaceAt(componentmodel6, 0.0, 0.0, 0.0, 0, 0, -1)
10073: stepName = "doc.CreateReference"
10074: reference8 = doc.CreateReference(occurrence5, face7)
10075: stepName = "occurrence2.OccurrenceDocument.Models.Item"
10076: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
10077: stepName = "helpers.FaceAt"
10078: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.01, 0, 0, 1)
10079: stepName = "doc.CreateReference"
10080: reference11 = doc.CreateReference(occurrence2, face10)
10081: stepName = "doc.Relations3d.AddPlanar"
10082: array210 = TypedArray("Double", New Object() {0.0, 0.0, 0.0})
10083: array211 = TypedArray("Double", New Object() {0.0, 0.0, 0.01})
10084: relation12 = doc.Relations3d.AddPlanar(reference8, reference11, False, array210, array211)
10085: stepName = "relation12.FixedOffset"
10086: relation12.FixedOffset = True
10087: stepName = "relation12.Offset"
10088: relation12.Offset = 0.0
10089: stepName = "relation12.NormalsAligned"
10090: relation12.NormalsAligned = False
10091: stepName = "helpers.Dependency"
10092: filename13 = Dependency("P02a")
10093: stepName = "doc.Occurrences.AddByFilename"
10094: occurrence14 = doc.Occurrences.AddByFilename(filename13)
10095: stepName = "helpers.ClearInitialRelations"
10096: ClearInitialRelations(occurrence14)
10097: stepName = "occurrence14.PutTransform"
10098: occurrence14.PutTransform(0.06, 0.0, 0.0, 0, 0, 0)
10099: stepName = "doc.Relations3d.AddGround"
10100: ground15 = doc.Relations3d.AddGround(occurrence14)
10101: stepName = "helpers.CheckJoint"
10102: CheckJoint(relation12, "planar", 0.0, 0.0, False)
10103: stepName = "helpers.CheckFree"
10104: CheckFree(occurrence5, "pin", "Z", "XY")
10105: stepName = "helpers.CheckPlacements"
10106: array212 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 0.0, 0.0, 10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0, 60.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0})
10107: CheckPlacements(doc, array212)
10108: stepName = "helpers.CheckAssembly"
10109: CheckAssembly(doc, 3, 3, 1)
            Case "A25b"
10111: stepName = "helpers.Dependency"
10112: filename1 = Dependency("P01a")
10113: stepName = "doc.Occurrences.AddByFilename"
10114: occurrence2 = doc.Occurrences.AddByFilename(filename1)
10115: stepName = "helpers.ClearInitialRelations"
10116: ClearInitialRelations(occurrence2)
10117: stepName = "occurrence2.PutTransform"
10118: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
10119: stepName = "doc.Relations3d.AddGround"
10120: ground3 = doc.Relations3d.AddGround(occurrence2)
10121: stepName = "helpers.Dependency"
10122: filename4 = Dependency("P16a")
10123: stepName = "doc.Occurrences.AddByFilename"
10124: occurrence5 = doc.Occurrences.AddByFilename(filename4)
10125: stepName = "helpers.ClearInitialRelations"
10126: ClearInitialRelations(occurrence5)
10127: stepName = "occurrence5.PutTransform"
10128: occurrence5.PutTransform(0.0, 0.0, 0.01, 0, 0, 0)
10129: stepName = "occurrence5.OccurrenceDocument.Models.Item"
10130: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
10131: stepName = "helpers.FaceAt"
10132: face7 = FaceAt(componentmodel6, 0.0, 0.0, 0.0, 0, 0, -1)
10133: stepName = "doc.CreateReference"
10134: reference8 = doc.CreateReference(occurrence5, face7)
10135: stepName = "occurrence2.OccurrenceDocument.Models.Item"
10136: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
10137: stepName = "helpers.FaceAt"
10138: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.01, 0, 0, 1)
10139: stepName = "doc.CreateReference"
10140: reference11 = doc.CreateReference(occurrence2, face10)
10141: stepName = "doc.Relations3d.AddPlanar"
10142: array213 = TypedArray("Double", New Object() {0.0, 0.0, 0.0})
10143: array214 = TypedArray("Double", New Object() {0.0, 0.0, 0.01})
10144: relation12 = doc.Relations3d.AddPlanar(reference8, reference11, False, array213, array214)
10145: stepName = "relation12.FixedOffset"
10146: relation12.FixedOffset = True
10147: stepName = "relation12.Offset"
10148: relation12.Offset = 0.0
10149: stepName = "relation12.NormalsAligned"
10150: relation12.NormalsAligned = False
10151: stepName = "helpers.Dependency"
10152: filename13 = Dependency("P02a")
10153: stepName = "doc.Occurrences.AddByFilename"
10154: occurrence14 = doc.Occurrences.AddByFilename(filename13)
10155: stepName = "helpers.ClearInitialRelations"
10156: ClearInitialRelations(occurrence14)
10157: stepName = "occurrence14.PutTransform"
10158: occurrence14.PutTransform(0.06, 0.0, 0.0, 0, 0, 0)
10159: stepName = "doc.Relations3d.AddGround"
10160: ground15 = doc.Relations3d.AddGround(occurrence14)
10161: stepName = "helpers.SuppressOccurrence"
10162: SuppressOccurrence(occurrence5, True)
10163: stepName = "helpers.CheckPlacements"
10164: array215 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 60.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0})
10165: CheckPlacements(doc, array215)
10166: stepName = "helpers.CheckAssembly"
10167: CheckAssembly(doc, 2, 3, 0)
            Case "A25c"
10169: stepName = "helpers.Dependency"
10170: filename1 = Dependency("P01a")
10171: stepName = "doc.Occurrences.AddByFilename"
10172: occurrence2 = doc.Occurrences.AddByFilename(filename1)
10173: stepName = "helpers.ClearInitialRelations"
10174: ClearInitialRelations(occurrence2)
10175: stepName = "occurrence2.PutTransform"
10176: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
10177: stepName = "doc.Relations3d.AddGround"
10178: ground3 = doc.Relations3d.AddGround(occurrence2)
10179: stepName = "helpers.Dependency"
10180: filename4 = Dependency("P16a")
10181: stepName = "doc.Occurrences.AddByFilename"
10182: occurrence5 = doc.Occurrences.AddByFilename(filename4)
10183: stepName = "helpers.ClearInitialRelations"
10184: ClearInitialRelations(occurrence5)
10185: stepName = "occurrence5.PutTransform"
10186: occurrence5.PutTransform(0.0, 0.0, 0.01, 0, 0, 0)
10187: stepName = "occurrence5.OccurrenceDocument.Models.Item"
10188: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
10189: stepName = "helpers.FaceAt"
10190: face7 = FaceAt(componentmodel6, 0.0, 0.0, 0.0, 0, 0, -1)
10191: stepName = "doc.CreateReference"
10192: reference8 = doc.CreateReference(occurrence5, face7)
10193: stepName = "occurrence2.OccurrenceDocument.Models.Item"
10194: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
10195: stepName = "helpers.FaceAt"
10196: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.01, 0, 0, 1)
10197: stepName = "doc.CreateReference"
10198: reference11 = doc.CreateReference(occurrence2, face10)
10199: stepName = "doc.Relations3d.AddPlanar"
10200: array216 = TypedArray("Double", New Object() {0.0, 0.0, 0.0})
10201: array217 = TypedArray("Double", New Object() {0.0, 0.0, 0.01})
10202: relation12 = doc.Relations3d.AddPlanar(reference8, reference11, False, array216, array217)
10203: stepName = "relation12.FixedOffset"
10204: relation12.FixedOffset = True
10205: stepName = "relation12.Offset"
10206: relation12.Offset = 0.0
10207: stepName = "relation12.NormalsAligned"
10208: relation12.NormalsAligned = False
10209: stepName = "helpers.Dependency"
10210: filename13 = Dependency("P02a")
10211: stepName = "doc.Occurrences.AddByFilename"
10212: occurrence14 = doc.Occurrences.AddByFilename(filename13)
10213: stepName = "helpers.ClearInitialRelations"
10214: ClearInitialRelations(occurrence14)
10215: stepName = "occurrence14.PutTransform"
10216: occurrence14.PutTransform(0.06, 0.0, 0.0, 0, 0, 0)
10217: stepName = "doc.Relations3d.AddGround"
10218: ground15 = doc.Relations3d.AddGround(occurrence14)
10219: stepName = "helpers.SuppressOccurrence"
10220: SuppressOccurrence(occurrence14, True)
10221: stepName = "helpers.CheckJoint"
10222: CheckJoint(relation12, "planar", 0.0, 0.0, False)
10223: stepName = "helpers.CheckFree"
10224: CheckFree(occurrence5, "pin", "Z", "XY")
10225: stepName = "helpers.CheckPlacements"
10226: array218 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 0.0, 0.0, 10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0})
10227: CheckPlacements(doc, array218)
10228: stepName = "helpers.CheckAssembly"
10229: CheckAssembly(doc, 2, 3, 1)
            Case "A25d"
10231: stepName = "helpers.Dependency"
10232: filename1 = Dependency("P01a")
10233: stepName = "doc.Occurrences.AddByFilename"
10234: occurrence2 = doc.Occurrences.AddByFilename(filename1)
10235: stepName = "helpers.ClearInitialRelations"
10236: ClearInitialRelations(occurrence2)
10237: stepName = "occurrence2.PutTransform"
10238: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
10239: stepName = "doc.Relations3d.AddGround"
10240: ground3 = doc.Relations3d.AddGround(occurrence2)
10241: stepName = "helpers.Dependency"
10242: filename4 = Dependency("P16a")
10243: stepName = "doc.Occurrences.AddByFilename"
10244: occurrence5 = doc.Occurrences.AddByFilename(filename4)
10245: stepName = "helpers.ClearInitialRelations"
10246: ClearInitialRelations(occurrence5)
10247: stepName = "occurrence5.PutTransform"
10248: occurrence5.PutTransform(0.0, 0.0, 0.01, 0, 0, 0)
10249: stepName = "occurrence5.OccurrenceDocument.Models.Item"
10250: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
10251: stepName = "helpers.FaceAt"
10252: face7 = FaceAt(componentmodel6, 0.0, 0.0, 0.0, 0, 0, -1)
10253: stepName = "doc.CreateReference"
10254: reference8 = doc.CreateReference(occurrence5, face7)
10255: stepName = "occurrence2.OccurrenceDocument.Models.Item"
10256: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
10257: stepName = "helpers.FaceAt"
10258: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.01, 0, 0, 1)
10259: stepName = "doc.CreateReference"
10260: reference11 = doc.CreateReference(occurrence2, face10)
10261: stepName = "doc.Relations3d.AddPlanar"
10262: array219 = TypedArray("Double", New Object() {0.0, 0.0, 0.0})
10263: array220 = TypedArray("Double", New Object() {0.0, 0.0, 0.01})
10264: relation12 = doc.Relations3d.AddPlanar(reference8, reference11, False, array219, array220)
10265: stepName = "relation12.FixedOffset"
10266: relation12.FixedOffset = True
10267: stepName = "relation12.Offset"
10268: relation12.Offset = 0.0
10269: stepName = "relation12.NormalsAligned"
10270: relation12.NormalsAligned = False
10271: stepName = "helpers.Dependency"
10272: filename13 = Dependency("P02a")
10273: stepName = "doc.Occurrences.AddByFilename"
10274: occurrence14 = doc.Occurrences.AddByFilename(filename13)
10275: stepName = "helpers.ClearInitialRelations"
10276: ClearInitialRelations(occurrence14)
10277: stepName = "occurrence14.PutTransform"
10278: occurrence14.PutTransform(0.06, 0.0, 0.0, 0, 0, 0)
10279: stepName = "doc.Relations3d.AddGround"
10280: ground15 = doc.Relations3d.AddGround(occurrence14)
10281: stepName = "helpers.SuppressRelation"
10282: SuppressRelation(relation12)
10283: stepName = "helpers.CheckFree"
10284: CheckFree(occurrence5, "pin", "XYZ", "XYZ")
10285: stepName = "helpers.CheckPlacements"
10286: array221 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 0.0, 0.0, 10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0, 60.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0})
10287: CheckPlacements(doc, array221)
10288: stepName = "helpers.CheckAssembly"
10289: CheckAssembly(doc, 3, 3, 0)
            Case "A26a"
10291: stepName = "helpers.FamilyPartFile"
10292: filename1 = FamilyPartFile(doc, "A26-block", 0.02, 0.03, 0.01, 0.002)
10293: stepName = "helpers.PlaceFamilyMember"
10294: occurrence2 = PlaceFamilyMember(doc, filename1, "Tall")
10295: stepName = "helpers.ClearInitialRelations"
10296: ClearInitialRelations(occurrence2)
10297: stepName = "occurrence2.PutTransform"
10298: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
10299: stepName = "doc.Relations3d.AddGround"
10300: ground3 = doc.Relations3d.AddGround(occurrence2)
10301: stepName = "helpers.Dependency"
10302: filename4 = Dependency("P16a")
10303: stepName = "doc.Occurrences.AddByFilename"
10304: occurrence5 = doc.Occurrences.AddByFilename(filename4)
10305: stepName = "helpers.ClearInitialRelations"
10306: ClearInitialRelations(occurrence5)
10307: stepName = "occurrence5.PutTransform"
10308: occurrence5.PutTransform(0.0, 0.0, 0.012, 0, 0, 0)
10309: stepName = "occurrence5.OccurrenceDocument.Models.Item"
10310: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
10311: stepName = "helpers.FaceAt"
10312: face7 = FaceAt(componentmodel6, 0.0, 0.0, 0.0, 0, 0, -1)
10313: stepName = "doc.CreateReference"
10314: reference8 = doc.CreateReference(occurrence5, face7)
10315: stepName = "occurrence2.OccurrenceDocument.Models.Item"
10316: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
10317: stepName = "helpers.FaceAt"
10318: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.012, 0, 0, 1)
10319: stepName = "doc.CreateReference"
10320: reference11 = doc.CreateReference(occurrence2, face10)
10321: stepName = "doc.Relations3d.AddPlanar"
10322: array222 = TypedArray("Double", New Object() {0.0, 0.0, 0.0})
10323: array223 = TypedArray("Double", New Object() {0.0, 0.0, 0.012})
10324: relation12 = doc.Relations3d.AddPlanar(reference8, reference11, False, array222, array223)
10325: stepName = "relation12.FixedOffset"
10326: relation12.FixedOffset = True
10327: stepName = "relation12.Offset"
10328: relation12.Offset = 0.0
10329: stepName = "relation12.NormalsAligned"
10330: relation12.NormalsAligned = False
10331: stepName = "helpers.CheckJoint"
10332: CheckJoint(relation12, "planar", 0.0, 0.0, False)
10333: stepName = "helpers.CheckFree"
10334: CheckFree(occurrence5, "pin", "Z", "XY")
10335: stepName = "helpers.CheckPlacements"
10336: array224 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 0.0, 0.0, 12.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0})
10337: CheckPlacements(doc, array224)
10338: stepName = "helpers.CheckAssembly"
10339: CheckAssembly(doc, 2, 2, 1)
            Case "A26b"
10341: stepName = "helpers.FamilyPartFile"
10342: filename1 = FamilyPartFile(doc, "A26-block", 0.02, 0.03, 0.01, 0.002)
10343: stepName = "helpers.PlaceFamilyMember"
10344: occurrence2 = PlaceFamilyMember(doc, filename1, "Default")
10345: stepName = "helpers.ClearInitialRelations"
10346: ClearInitialRelations(occurrence2)
10347: stepName = "occurrence2.PutTransform"
10348: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
10349: stepName = "doc.Relations3d.AddGround"
10350: ground3 = doc.Relations3d.AddGround(occurrence2)
10351: stepName = "helpers.Dependency"
10352: filename4 = Dependency("P16a")
10353: stepName = "doc.Occurrences.AddByFilename"
10354: occurrence5 = doc.Occurrences.AddByFilename(filename4)
10355: stepName = "helpers.ClearInitialRelations"
10356: ClearInitialRelations(occurrence5)
10357: stepName = "occurrence5.PutTransform"
10358: occurrence5.PutTransform(0.0, 0.0, 0.01, 0, 0, 0)
10359: stepName = "occurrence5.OccurrenceDocument.Models.Item"
10360: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
10361: stepName = "helpers.FaceAt"
10362: face7 = FaceAt(componentmodel6, 0.0, 0.0, 0.0, 0, 0, -1)
10363: stepName = "doc.CreateReference"
10364: reference8 = doc.CreateReference(occurrence5, face7)
10365: stepName = "occurrence2.OccurrenceDocument.Models.Item"
10366: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
10367: stepName = "helpers.FaceAt"
10368: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.01, 0, 0, 1)
10369: stepName = "doc.CreateReference"
10370: reference11 = doc.CreateReference(occurrence2, face10)
10371: stepName = "doc.Relations3d.AddPlanar"
10372: array225 = TypedArray("Double", New Object() {0.0, 0.0, 0.0})
10373: array226 = TypedArray("Double", New Object() {0.0, 0.0, 0.01})
10374: relation12 = doc.Relations3d.AddPlanar(reference8, reference11, False, array225, array226)
10375: stepName = "relation12.FixedOffset"
10376: relation12.FixedOffset = True
10377: stepName = "relation12.Offset"
10378: relation12.Offset = 0.0
10379: stepName = "relation12.NormalsAligned"
10380: relation12.NormalsAligned = False
10381: stepName = "helpers.CheckJoint"
10382: CheckJoint(relation12, "planar", 0.0, 0.0, False)
10383: stepName = "helpers.CheckFree"
10384: CheckFree(occurrence5, "pin", "Z", "XY")
10385: stepName = "helpers.CheckPlacements"
10386: array227 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 0.0, 0.0, 10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0})
10387: CheckPlacements(doc, array227)
10388: stepName = "helpers.CheckAssembly"
10389: CheckAssembly(doc, 2, 2, 1)
            Case "S08a"
10391: stepName = "helpers.BasePlane"
10392: plane1 = BasePlane(doc, "XZ")
10393: stepName = "doc.ProfileSets.Add"
10394: ps2 = doc.ProfileSets.Add()
10395: stepName = "ps2.Profiles.Add"
10396: profile3 = ps2.Profiles.Add(plane1)
10397: stepName = "profile3.Lines2d.AddBy2Points"
10398: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.05, 0.0, 0.0, 0), Coordinate(profile3, 0.05, 0.0, 0.0, 1))
10399: stepName = "profile3.Dimensions.Constraint"
10400: profile3.Dimensions.Constraint = False
10401: stepName = "profile3.Dimensions.AddLength"
10402: dimension5 = profile3.Dimensions.AddLength(line4)
10403: stepName = "profile3.Lines2d.AddBy2Points"
10404: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.05, 0.0, 0.0, 0), Coordinate(profile3, 0.05, 0.0, 0.0, 1), Coordinate(profile3, 0.05, 0.0, 0.03, 0), Coordinate(profile3, 0.05, 0.0, 0.03, 1))
10405: stepName = "profile3.Dimensions.Constraint"
10406: profile3.Dimensions.Constraint = False
10407: stepName = "profile3.Dimensions.AddLength"
10408: dimension7 = profile3.Dimensions.AddLength(line6)
10409: stepName = "profile3.Relations2d.AddKeypoint"
10410: profile3.Relations2d.AddKeypoint(line4, 1, line6, 0)
10411: stepName = "profile3.Relations2d.AddFix"
10412: profile3.Relations2d.AddFix(line4)
10413: stepName = "profile3.End"
10414: validation8 = profile3.[End](12)
10415: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
10416: stepName = "profile3.Visible"
10417: profile3.Visible = False
10418: stepName = "doc.SetGlobalParameter"
10419: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
10420: stepName = "doc.SetGlobalParameter"
10421: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
10422: stepName = "doc.SetGlobalParameter"
10423: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
10424: stepName = "helpers.BodyVolume"
10425: volume9 = BodyVolume(doc)
10426: stepName = "doc.Models.AddBaseContourFlange"
10427: model = InvokeTyped(doc.Models, "Models", "AddBaseContourFlange", New Object() {profile3, ApiConstant("FeaturePropertyConstants", "igLeft"), ApiConstant("FeaturePropertyConstants", "igFinite"), ApiConstant("FeaturePropertyConstants", "igLeft"), 0.04, 0.001, 0.44, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
10428: stepName = "helpers.CheckFeature"
10429: CheckFeature(doc, model, volume9, "add", "doc.Models.AddBaseContourFlange", True)
10430: stepName = "doc.Models.Item"
10431: model = doc.Models.Item(1)
10432: stepName = "helpers.CheckContourBase"
10433: CheckContourBase(doc, model, 0.05, 0.03, 0.04, 0.002, 0.001)
            Case "S08b"
10435: stepName = "helpers.BasePlane"
10436: plane1 = BasePlane(doc, "XZ")
10437: stepName = "doc.ProfileSets.Add"
10438: ps2 = doc.ProfileSets.Add()
10439: stepName = "ps2.Profiles.Add"
10440: profile3 = ps2.Profiles.Add(plane1)
10441: stepName = "profile3.Lines2d.AddBy2Points"
10442: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.05, 0.0, 0.0, 0), Coordinate(profile3, 0.05, 0.0, 0.0, 1))
10443: stepName = "profile3.Dimensions.Constraint"
10444: profile3.Dimensions.Constraint = False
10445: stepName = "profile3.Dimensions.AddLength"
10446: dimension5 = profile3.Dimensions.AddLength(line4)
10447: stepName = "profile3.Lines2d.AddBy2Points"
10448: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.05, 0.0, 0.0, 0), Coordinate(profile3, 0.05, 0.0, 0.0, 1), Coordinate(profile3, 0.05, 0.0, 0.03, 0), Coordinate(profile3, 0.05, 0.0, 0.03, 1))
10449: stepName = "profile3.Dimensions.Constraint"
10450: profile3.Dimensions.Constraint = False
10451: stepName = "profile3.Dimensions.AddLength"
10452: dimension7 = profile3.Dimensions.AddLength(line6)
10453: stepName = "profile3.Relations2d.AddKeypoint"
10454: profile3.Relations2d.AddKeypoint(line4, 1, line6, 0)
10455: stepName = "profile3.Relations2d.AddFix"
10456: profile3.Relations2d.AddFix(line4)
10457: stepName = "profile3.End"
10458: validation8 = profile3.[End](12)
10459: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
10460: stepName = "profile3.Visible"
10461: profile3.Visible = False
10462: stepName = "doc.SetGlobalParameter"
10463: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
10464: stepName = "doc.SetGlobalParameter"
10465: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
10466: stepName = "doc.SetGlobalParameter"
10467: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
10468: stepName = "helpers.BodyVolume"
10469: volume9 = BodyVolume(doc)
10470: stepName = "doc.Models.AddBaseContourFlange"
10471: model = InvokeTyped(doc.Models, "Models", "AddBaseContourFlange", New Object() {profile3, ApiConstant("FeaturePropertyConstants", "igLeft"), ApiConstant("FeaturePropertyConstants", "igFinite"), ApiConstant("FeaturePropertyConstants", "igLeft"), 0.05, 0.001, 0.44, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
10472: stepName = "helpers.CheckFeature"
10473: CheckFeature(doc, model, volume9, "add", "doc.Models.AddBaseContourFlange", True)
10474: stepName = "doc.Models.Item"
10475: model = doc.Models.Item(1)
10476: stepName = "helpers.CheckContourBase"
10477: CheckContourBase(doc, model, 0.05, 0.03, 0.05, 0.002, 0.001)
            Case "S11a"
10479: stepName = "helpers.BasePlane"
10480: plane1 = BasePlane(doc, "XY")
10481: stepName = "doc.ProfileSets.Add"
10482: ps2 = doc.ProfileSets.Add()
10483: stepName = "ps2.Profiles.Add"
10484: profile3 = ps2.Profiles.Add(plane1)
10485: stepName = "profile3.Lines2d.AddBy2Points"
10486: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
10487: stepName = "profile3.Lines2d.AddBy2Points"
10488: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
10489: stepName = "profile3.Lines2d.AddBy2Points"
10490: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
10491: stepName = "profile3.Lines2d.AddBy2Points"
10492: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
10493: stepName = "profile3.Relations2d.AddKeypoint"
10494: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
10495: stepName = "profile3.Relations2d.AddKeypoint"
10496: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
10497: stepName = "profile3.Relations2d.AddKeypoint"
10498: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
10499: stepName = "profile3.Relations2d.AddKeypoint"
10500: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
10501: stepName = "profile3.Relations2d.AddFix"
10502: profile3.Relations2d.AddFix(line4)
10503: stepName = "profile3.Relations2d.AddFix"
10504: profile3.Relations2d.AddFix(line6)
10505: stepName = "profile3.Dimensions.Constraint"
10506: profile3.Dimensions.Constraint = False
10507: stepName = "profile3.Dimensions.AddLength"
10508: dimension8 = profile3.Dimensions.AddLength(line4)
10509: stepName = "profile3.Dimensions.AddLength"
10510: dimension9 = profile3.Dimensions.AddLength(line5)
10511: stepName = "profile3.End"
10512: validation10 = profile3.[End](12)
10513: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
10514: stepName = "profile3.Visible"
10515: profile3.Visible = False
10516: stepName = "doc.SetGlobalParameter"
10517: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
10518: stepName = "doc.SetGlobalParameter"
10519: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
10520: stepName = "doc.SetGlobalParameter"
10521: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
10522: stepName = "helpers.BodyVolume"
10523: volume11 = BodyVolume(doc)
10524: stepName = "doc.Models.AddBaseTab"
10525: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
10526: stepName = "helpers.CheckFeature"
10527: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
10528: stepName = "helpers.EdgeAt"
10529: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
10530: stepName = "helpers.FlangeDiagnostic"
10531: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
10532: stepName = "helpers.BodyVolume"
10533: volume15 = BodyVolume(doc)
10534: stepName = "model.MultiEdgeFlanges.Add"
10535: array228 = TypedArray("Object", New Object() {edge12})
10536: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array228, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
10537: stepName = "helpers.CheckFeature"
10538: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
10539: stepName = "helpers.FaceAt"
10540: face17 = FaceAt(model, 0.05, 0.03, 0.002, 0, 0, 1)
10541: stepName = "helpers.BendFace"
10542: bend18 = BendFace(model)
10543: stepName = "helpers.BodyVolume"
10544: volume19 = BodyVolume(doc)
10545: stepName = "model.Unbends.Add"
10546: unbend16 = InvokeTyped(model.Unbends, "Unbends", "Add", New Object() {face17, bend18})
10547: stepName = "helpers.CheckFeature"
10548: CheckFeature(doc, unbend16, volume19, "change", "model.Unbends.Add", False)
            Case "S11b"
10550: stepName = "helpers.BasePlane"
10551: plane1 = BasePlane(doc, "XY")
10552: stepName = "doc.ProfileSets.Add"
10553: ps2 = doc.ProfileSets.Add()
10554: stepName = "ps2.Profiles.Add"
10555: profile3 = ps2.Profiles.Add(plane1)
10556: stepName = "profile3.Lines2d.AddBy2Points"
10557: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
10558: stepName = "profile3.Lines2d.AddBy2Points"
10559: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
10560: stepName = "profile3.Lines2d.AddBy2Points"
10561: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
10562: stepName = "profile3.Lines2d.AddBy2Points"
10563: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
10564: stepName = "profile3.Relations2d.AddKeypoint"
10565: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
10566: stepName = "profile3.Relations2d.AddKeypoint"
10567: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
10568: stepName = "profile3.Relations2d.AddKeypoint"
10569: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
10570: stepName = "profile3.Relations2d.AddKeypoint"
10571: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
10572: stepName = "profile3.Relations2d.AddFix"
10573: profile3.Relations2d.AddFix(line4)
10574: stepName = "profile3.Relations2d.AddFix"
10575: profile3.Relations2d.AddFix(line6)
10576: stepName = "profile3.Dimensions.Constraint"
10577: profile3.Dimensions.Constraint = False
10578: stepName = "profile3.Dimensions.AddLength"
10579: dimension8 = profile3.Dimensions.AddLength(line4)
10580: stepName = "profile3.Dimensions.AddLength"
10581: dimension9 = profile3.Dimensions.AddLength(line5)
10582: stepName = "profile3.End"
10583: validation10 = profile3.[End](12)
10584: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
10585: stepName = "profile3.Visible"
10586: profile3.Visible = False
10587: stepName = "doc.SetGlobalParameter"
10588: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
10589: stepName = "doc.SetGlobalParameter"
10590: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
10591: stepName = "doc.SetGlobalParameter"
10592: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
10593: stepName = "helpers.BodyVolume"
10594: volume11 = BodyVolume(doc)
10595: stepName = "doc.Models.AddBaseTab"
10596: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
10597: stepName = "helpers.CheckFeature"
10598: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
10599: stepName = "helpers.EdgeAt"
10600: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
10601: stepName = "helpers.FlangeDiagnostic"
10602: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
10603: stepName = "helpers.BodyVolume"
10604: volume15 = BodyVolume(doc)
10605: stepName = "model.MultiEdgeFlanges.Add"
10606: array229 = TypedArray("Object", New Object() {edge12})
10607: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array229, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
10608: stepName = "helpers.CheckFeature"
10609: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
10610: stepName = "helpers.FaceAt"
10611: face17 = FaceAt(model, 0.05, 0.03, 0.002, 0, 0, 1)
10612: stepName = "helpers.BendFace"
10613: bend18 = BendFace(model)
10614: stepName = "helpers.BodyVolume"
10615: volume19 = BodyVolume(doc)
10616: stepName = "model.Unbends.Add"
10617: unbend16 = InvokeTyped(model.Unbends, "Unbends", "Add", New Object() {face17, bend18})
10618: stepName = "helpers.CheckFeature"
10619: CheckFeature(doc, unbend16, volume19, "change", "model.Unbends.Add", False)
10620: stepName = "helpers.FlatBendFace"
10621: bend21 = FlatBendFace(model, 0.002)
10622: stepName = "helpers.BodyVolume"
10623: volume22 = BodyVolume(doc)
10624: stepName = "model.Rebends.Add"
10625: rebend20 = InvokeTyped(model.Rebends, "Rebends", "Add", New Object() {bend21})
10626: stepName = "helpers.CheckFeature"
10627: CheckFeature(doc, rebend20, volume22, "change", "model.Rebends.Add", False)
            Case "S12a"
10629: stepName = "helpers.BasePlane"
10630: plane1 = BasePlane(doc, "XY")
10631: stepName = "doc.ProfileSets.Add"
10632: ps2 = doc.ProfileSets.Add()
10633: stepName = "ps2.Profiles.Add"
10634: profile3 = ps2.Profiles.Add(plane1)
10635: stepName = "profile3.Lines2d.AddBy2Points"
10636: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
10637: stepName = "profile3.Lines2d.AddBy2Points"
10638: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
10639: stepName = "profile3.Lines2d.AddBy2Points"
10640: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
10641: stepName = "profile3.Lines2d.AddBy2Points"
10642: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
10643: stepName = "profile3.Relations2d.AddKeypoint"
10644: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
10645: stepName = "profile3.Relations2d.AddKeypoint"
10646: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
10647: stepName = "profile3.Relations2d.AddKeypoint"
10648: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
10649: stepName = "profile3.Relations2d.AddKeypoint"
10650: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
10651: stepName = "profile3.Relations2d.AddFix"
10652: profile3.Relations2d.AddFix(line4)
10653: stepName = "profile3.Relations2d.AddFix"
10654: profile3.Relations2d.AddFix(line6)
10655: stepName = "profile3.Dimensions.Constraint"
10656: profile3.Dimensions.Constraint = False
10657: stepName = "profile3.Dimensions.AddLength"
10658: dimension8 = profile3.Dimensions.AddLength(line4)
10659: stepName = "profile3.Dimensions.AddLength"
10660: dimension9 = profile3.Dimensions.AddLength(line5)
10661: stepName = "profile3.End"
10662: validation10 = profile3.[End](12)
10663: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
10664: stepName = "profile3.Visible"
10665: profile3.Visible = False
10666: stepName = "doc.SetGlobalParameter"
10667: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
10668: stepName = "doc.SetGlobalParameter"
10669: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
10670: stepName = "doc.SetGlobalParameter"
10671: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
10672: stepName = "helpers.BodyVolume"
10673: volume11 = BodyVolume(doc)
10674: stepName = "doc.Models.AddBaseTab"
10675: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
10676: stepName = "helpers.CheckFeature"
10677: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
10678: stepName = "helpers.EdgeAt"
10679: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
10680: stepName = "helpers.FlangeDiagnostic"
10681: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
10682: stepName = "helpers.BodyVolume"
10683: volume15 = BodyVolume(doc)
10684: stepName = "model.MultiEdgeFlanges.Add"
10685: array230 = TypedArray("Object", New Object() {edge12})
10686: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array230, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
10687: stepName = "helpers.CheckFeature"
10688: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
10689: stepName = "helpers.FaceAt"
10690: face17 = FaceAt(model, 0.05, 0.03, 0.002, 0, 0, 1)
10691: stepName = "helpers.BendFace"
10692: bend18 = BendFace(model)
10693: stepName = "helpers.BodyVolume"
10694: volume19 = BodyVolume(doc)
10695: stepName = "model.Unbends.Add"
10696: unbend16 = InvokeTyped(model.Unbends, "Unbends", "Add", New Object() {face17, bend18})
10697: stepName = "helpers.CheckFeature"
10698: CheckFeature(doc, unbend16, volume19, "change", "model.Unbends.Add", False)
10699: stepName = "helpers.FaceAt"
10700: face20 = FaceAt(model, 0.05, 0.055, 0.002, 0, 0, 1)
10701: stepName = "doc.RefPlanes.AddParallelByDistance"
10702: plane21 = doc.RefPlanes.AddParallelByDistance(face20, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
10703: stepName = "doc.ProfileSets.Add"
10704: ps22 = doc.ProfileSets.Add()
10705: stepName = "ps22.Profiles.Add"
10706: profile23 = ps22.Profiles.Add(plane21)
10707: stepName = "profile23.Lines2d.AddBy2Points"
10708: line24 = profile23.Lines2d.AddBy2Points(Coordinate(profile23, 0.04, 0.05, 0.002, 0), Coordinate(profile23, 0.04, 0.05, 0.002, 1), Coordinate(profile23, 0.06, 0.05, 0.002, 0), Coordinate(profile23, 0.06, 0.05, 0.002, 1))
10709: stepName = "profile23.Lines2d.AddBy2Points"
10710: line25 = profile23.Lines2d.AddBy2Points(Coordinate(profile23, 0.06, 0.05, 0.002, 0), Coordinate(profile23, 0.06, 0.05, 0.002, 1), Coordinate(profile23, 0.06, 0.066, 0.002, 0), Coordinate(profile23, 0.06, 0.066, 0.002, 1))
10711: stepName = "profile23.Lines2d.AddBy2Points"
10712: line26 = profile23.Lines2d.AddBy2Points(Coordinate(profile23, 0.06, 0.066, 0.002, 0), Coordinate(profile23, 0.06, 0.066, 0.002, 1), Coordinate(profile23, 0.04, 0.066, 0.002, 0), Coordinate(profile23, 0.04, 0.066, 0.002, 1))
10713: stepName = "profile23.Lines2d.AddBy2Points"
10714: line27 = profile23.Lines2d.AddBy2Points(Coordinate(profile23, 0.04, 0.066, 0.002, 0), Coordinate(profile23, 0.04, 0.066, 0.002, 1), Coordinate(profile23, 0.04, 0.05, 0.002, 0), Coordinate(profile23, 0.04, 0.05, 0.002, 1))
10715: stepName = "profile23.Relations2d.AddKeypoint"
10716: profile23.Relations2d.AddKeypoint(line24, 1, line25, 0)
10717: stepName = "profile23.Relations2d.AddKeypoint"
10718: profile23.Relations2d.AddKeypoint(line25, 1, line26, 0)
10719: stepName = "profile23.Relations2d.AddKeypoint"
10720: profile23.Relations2d.AddKeypoint(line26, 1, line27, 0)
10721: stepName = "profile23.Relations2d.AddKeypoint"
10722: profile23.Relations2d.AddKeypoint(line27, 1, line24, 0)
10723: stepName = "profile23.Relations2d.AddFix"
10724: profile23.Relations2d.AddFix(line24)
10725: stepName = "profile23.Relations2d.AddFix"
10726: profile23.Relations2d.AddFix(line26)
10727: stepName = "profile23.Dimensions.Constraint"
10728: profile23.Dimensions.Constraint = False
10729: stepName = "profile23.Dimensions.AddLength"
10730: dimension28 = profile23.Dimensions.AddLength(line24)
10731: stepName = "profile23.Dimensions.AddLength"
10732: dimension29 = profile23.Dimensions.AddLength(line25)
10733: stepName = "profile23.End"
10734: validation30 = profile23.[End](12)
10735: If CInt(validation30) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation30))
10736: stepName = "profile23.Visible"
10737: profile23.Visible = False
10738: stepName = "helpers.BodyVolume"
10739: volume32 = BodyVolume(doc)
10740: stepName = "model.ExtrudedCutouts.AddThroughAll"
10741: feature31 = model.ExtrudedCutouts.AddThroughAll(profile23, 1, PlaneSide(plane21, 2, 1))
10742: stepName = "helpers.CheckFeature"
10743: CheckFeature(doc, feature31, volume32, "change", "model.ExtrudedCutouts.AddThroughAll", False)
10744: stepName = "helpers.FlatBendFace"
10745: bend34 = FlatBendFace(model, 0.002)
10746: stepName = "helpers.BodyVolume"
10747: volume35 = BodyVolume(doc)
10748: stepName = "model.Rebends.Add"
10749: rebend33 = InvokeTyped(model.Rebends, "Rebends", "Add", New Object() {bend34})
10750: stepName = "helpers.CheckFeature"
10751: CheckFeature(doc, rebend33, volume35, "change", "model.Rebends.Add", False)
            Case "S14a"
10753: stepName = "helpers.BasePlane"
10754: plane1 = BasePlane(doc, "XY")
10755: stepName = "doc.ProfileSets.Add"
10756: ps2 = doc.ProfileSets.Add()
10757: stepName = "ps2.Profiles.Add"
10758: profile3 = ps2.Profiles.Add(plane1)
10759: stepName = "profile3.Lines2d.AddBy2Points"
10760: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
10761: stepName = "profile3.Lines2d.AddBy2Points"
10762: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
10763: stepName = "profile3.Lines2d.AddBy2Points"
10764: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
10765: stepName = "profile3.Lines2d.AddBy2Points"
10766: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
10767: stepName = "profile3.Relations2d.AddKeypoint"
10768: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
10769: stepName = "profile3.Relations2d.AddKeypoint"
10770: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
10771: stepName = "profile3.Relations2d.AddKeypoint"
10772: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
10773: stepName = "profile3.Relations2d.AddKeypoint"
10774: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
10775: stepName = "profile3.Relations2d.AddFix"
10776: profile3.Relations2d.AddFix(line4)
10777: stepName = "profile3.Relations2d.AddFix"
10778: profile3.Relations2d.AddFix(line6)
10779: stepName = "profile3.Dimensions.Constraint"
10780: profile3.Dimensions.Constraint = False
10781: stepName = "profile3.Dimensions.AddLength"
10782: dimension8 = profile3.Dimensions.AddLength(line4)
10783: stepName = "profile3.Dimensions.AddLength"
10784: dimension9 = profile3.Dimensions.AddLength(line5)
10785: stepName = "profile3.End"
10786: validation10 = profile3.[End](12)
10787: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
10788: stepName = "profile3.Visible"
10789: profile3.Visible = False
10790: stepName = "doc.SetGlobalParameter"
10791: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
10792: stepName = "doc.SetGlobalParameter"
10793: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
10794: stepName = "doc.SetGlobalParameter"
10795: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
10796: stepName = "helpers.BodyVolume"
10797: volume11 = BodyVolume(doc)
10798: stepName = "doc.Models.AddBaseTab"
10799: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
10800: stepName = "helpers.CheckFeature"
10801: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
10802: stepName = "helpers.EdgeAt"
10803: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
10804: stepName = "helpers.FlangeDiagnostic"
10805: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
10806: stepName = "helpers.BodyVolume"
10807: volume15 = BodyVolume(doc)
10808: stepName = "model.MultiEdgeFlanges.Add"
10809: array231 = TypedArray("Object", New Object() {edge12})
10810: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array231, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
10811: stepName = "helpers.CheckFeature"
10812: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
10813: stepName = "helpers.BasePlane"
10814: plane16 = BasePlane(doc, "XZ")
10815: stepName = "doc.RefPlanes.AddParallelByDistance"
10816: plane17 = doc.RefPlanes.AddParallelByDistance(plane16, 0.03, PlaneSide(plane16, 1, 2))
10817: stepName = "helpers.BasePlane"
10818: plane18 = BasePlane(doc, "XZ")
10819: stepName = "doc.RefPlanes.AddParallelByDistance"
10820: plane19 = doc.RefPlanes.AddParallelByDistance(plane18, 0.03, PlaneSide(plane18, 1, 2))
10821: stepName = "helpers.BodyVolume"
10822: volume21 = BodyVolume(doc)
10823: stepName = "model.MirrorCopies.Add"
10824: array232 = TypedArray("MultiEdgeFlange", New Object() {flange14})
10825: mirror20 = model.MirrorCopies.Add(plane19, 1, array232)
10826: stepName = "helpers.CheckFeature"
10827: CheckFeature(doc, mirror20, volume21, "change", "model.MirrorCopies.Add", False)
            Case "S15a"
10829: stepName = "helpers.BasePlane"
10830: plane1 = BasePlane(doc, "XY")
10831: stepName = "doc.ProfileSets.Add"
10832: ps2 = doc.ProfileSets.Add()
10833: stepName = "ps2.Profiles.Add"
10834: profile3 = ps2.Profiles.Add(plane1)
10835: stepName = "profile3.Lines2d.AddBy2Points"
10836: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
10837: stepName = "profile3.Lines2d.AddBy2Points"
10838: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
10839: stepName = "profile3.Lines2d.AddBy2Points"
10840: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
10841: stepName = "profile3.Lines2d.AddBy2Points"
10842: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
10843: stepName = "profile3.Relations2d.AddKeypoint"
10844: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
10845: stepName = "profile3.Relations2d.AddKeypoint"
10846: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
10847: stepName = "profile3.Relations2d.AddKeypoint"
10848: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
10849: stepName = "profile3.Relations2d.AddKeypoint"
10850: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
10851: stepName = "profile3.Relations2d.AddFix"
10852: profile3.Relations2d.AddFix(line4)
10853: stepName = "profile3.Relations2d.AddFix"
10854: profile3.Relations2d.AddFix(line6)
10855: stepName = "profile3.Dimensions.Constraint"
10856: profile3.Dimensions.Constraint = False
10857: stepName = "profile3.Dimensions.AddLength"
10858: dimension8 = profile3.Dimensions.AddLength(line4)
10859: stepName = "profile3.Dimensions.AddLength"
10860: dimension9 = profile3.Dimensions.AddLength(line5)
10861: stepName = "profile3.End"
10862: validation10 = profile3.[End](12)
10863: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
10864: stepName = "profile3.Visible"
10865: profile3.Visible = False
10866: stepName = "doc.SetGlobalParameter"
10867: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
10868: stepName = "doc.SetGlobalParameter"
10869: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
10870: stepName = "doc.SetGlobalParameter"
10871: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
10872: stepName = "helpers.BodyVolume"
10873: volume11 = BodyVolume(doc)
10874: stepName = "doc.Models.AddBaseTab"
10875: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
10876: stepName = "helpers.CheckFeature"
10877: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
10878: stepName = "helpers.EdgeAt"
10879: edge12 = EdgeAt(model, 0.1, 0.06, 0.001, 2)
10880: stepName = "helpers.EdgeAt"
10881: edge13 = EdgeAt(model, 0.0, 0.06, 0.001, 2)
10882: stepName = "helpers.BodyVolume"
10883: volume15 = BodyVolume(doc)
10884: stepName = "model.Rounds.Add"
10885: array233 = TypedArray("Edge", New Object() {edge12, edge13})
10886: array234 = TypedArray("Double", New Object() {0.003, 0.003})
10887: round14 = model.Rounds.Add(2, array233, array234)
10888: stepName = "helpers.CheckFeature"
10889: CheckFeature(doc, round14, volume15, "change", "model.Rounds.Add", False)
            Case "S15b"
10891: stepName = "helpers.BasePlane"
10892: plane1 = BasePlane(doc, "XY")
10893: stepName = "doc.ProfileSets.Add"
10894: ps2 = doc.ProfileSets.Add()
10895: stepName = "ps2.Profiles.Add"
10896: profile3 = ps2.Profiles.Add(plane1)
10897: stepName = "profile3.Lines2d.AddBy2Points"
10898: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
10899: stepName = "profile3.Lines2d.AddBy2Points"
10900: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
10901: stepName = "profile3.Lines2d.AddBy2Points"
10902: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
10903: stepName = "profile3.Lines2d.AddBy2Points"
10904: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
10905: stepName = "profile3.Relations2d.AddKeypoint"
10906: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
10907: stepName = "profile3.Relations2d.AddKeypoint"
10908: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
10909: stepName = "profile3.Relations2d.AddKeypoint"
10910: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
10911: stepName = "profile3.Relations2d.AddKeypoint"
10912: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
10913: stepName = "profile3.Relations2d.AddFix"
10914: profile3.Relations2d.AddFix(line4)
10915: stepName = "profile3.Relations2d.AddFix"
10916: profile3.Relations2d.AddFix(line6)
10917: stepName = "profile3.Dimensions.Constraint"
10918: profile3.Dimensions.Constraint = False
10919: stepName = "profile3.Dimensions.AddLength"
10920: dimension8 = profile3.Dimensions.AddLength(line4)
10921: stepName = "profile3.Dimensions.AddLength"
10922: dimension9 = profile3.Dimensions.AddLength(line5)
10923: stepName = "profile3.End"
10924: validation10 = profile3.[End](12)
10925: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
10926: stepName = "profile3.Visible"
10927: profile3.Visible = False
10928: stepName = "doc.SetGlobalParameter"
10929: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
10930: stepName = "doc.SetGlobalParameter"
10931: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
10932: stepName = "doc.SetGlobalParameter"
10933: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
10934: stepName = "helpers.BodyVolume"
10935: volume11 = BodyVolume(doc)
10936: stepName = "doc.Models.AddBaseTab"
10937: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
10938: stepName = "helpers.CheckFeature"
10939: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
10940: stepName = "helpers.EdgeAt"
10941: edge12 = EdgeAt(model, 0.1, 0.06, 0.001, 2)
10942: stepName = "helpers.EdgeAt"
10943: edge13 = EdgeAt(model, 0.0, 0.06, 0.001, 2)
10944: stepName = "helpers.BodyVolume"
10945: volume15 = BodyVolume(doc)
10946: stepName = "model.Rounds.Add"
10947: array235 = TypedArray("Edge", New Object() {edge12, edge13})
10948: array236 = TypedArray("Double", New Object() {0.003, 0.003})
10949: round14 = model.Rounds.Add(2, array235, array236)
10950: stepName = "helpers.CheckFeature"
10951: CheckFeature(doc, round14, volume15, "change", "model.Rounds.Add", False)
10952: stepName = "helpers.FaceAt"
10953: face16 = FaceAt(model, 0.05, 0.03, 0.002, 0, 0, 1)
10954: stepName = "doc.RefPlanes.AddParallelByDistance"
10955: plane17 = doc.RefPlanes.AddParallelByDistance(face16, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
10956: stepName = "doc.ProfileSets.Add"
10957: ps18 = doc.ProfileSets.Add()
10958: stepName = "ps18.Profiles.Add"
10959: profile19 = ps18.Profiles.Add(plane17)
10960: stepName = "profile19.Lines2d.AddBy2Points"
10961: line20 = profile19.Lines2d.AddBy2Points(Coordinate(profile19, -0.005, 0.05, 0.002, 0), Coordinate(profile19, -0.005, 0.05, 0.002, 1), Coordinate(profile19, 0.01, 0.05, 0.002, 0), Coordinate(profile19, 0.01, 0.05, 0.002, 1))
10962: stepName = "profile19.Lines2d.AddBy2Points"
10963: line21 = profile19.Lines2d.AddBy2Points(Coordinate(profile19, 0.01, 0.05, 0.002, 0), Coordinate(profile19, 0.01, 0.05, 0.002, 1), Coordinate(profile19, 0.01, 0.065, 0.002, 0), Coordinate(profile19, 0.01, 0.065, 0.002, 1))
10964: stepName = "profile19.Lines2d.AddBy2Points"
10965: line22 = profile19.Lines2d.AddBy2Points(Coordinate(profile19, 0.01, 0.065, 0.002, 0), Coordinate(profile19, 0.01, 0.065, 0.002, 1), Coordinate(profile19, -0.005, 0.065, 0.002, 0), Coordinate(profile19, -0.005, 0.065, 0.002, 1))
10966: stepName = "profile19.Lines2d.AddBy2Points"
10967: line23 = profile19.Lines2d.AddBy2Points(Coordinate(profile19, -0.005, 0.065, 0.002, 0), Coordinate(profile19, -0.005, 0.065, 0.002, 1), Coordinate(profile19, -0.005, 0.05, 0.002, 0), Coordinate(profile19, -0.005, 0.05, 0.002, 1))
10968: stepName = "profile19.Relations2d.AddKeypoint"
10969: profile19.Relations2d.AddKeypoint(line20, 1, line21, 0)
10970: stepName = "profile19.Relations2d.AddKeypoint"
10971: profile19.Relations2d.AddKeypoint(line21, 1, line22, 0)
10972: stepName = "profile19.Relations2d.AddKeypoint"
10973: profile19.Relations2d.AddKeypoint(line22, 1, line23, 0)
10974: stepName = "profile19.Relations2d.AddKeypoint"
10975: profile19.Relations2d.AddKeypoint(line23, 1, line20, 0)
10976: stepName = "profile19.Relations2d.AddFix"
10977: profile19.Relations2d.AddFix(line20)
10978: stepName = "profile19.Relations2d.AddFix"
10979: profile19.Relations2d.AddFix(line22)
10980: stepName = "profile19.Dimensions.Constraint"
10981: profile19.Dimensions.Constraint = False
10982: stepName = "profile19.Dimensions.AddLength"
10983: dimension24 = profile19.Dimensions.AddLength(line20)
10984: stepName = "profile19.Dimensions.AddLength"
10985: dimension25 = profile19.Dimensions.AddLength(line21)
10986: stepName = "profile19.End"
10987: validation26 = profile19.[End](12)
10988: If CInt(validation26) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation26))
10989: stepName = "profile19.Visible"
10990: profile19.Visible = False
10991: stepName = "helpers.BodyVolume"
10992: volume28 = BodyVolume(doc)
10993: stepName = "model.ExtrudedCutouts.AddThroughAll"
10994: feature27 = model.ExtrudedCutouts.AddThroughAll(profile19, 1, PlaneSide(plane17, 2, 1))
10995: stepName = "helpers.CheckFeature"
10996: CheckFeature(doc, feature27, volume28, "change", "model.ExtrudedCutouts.AddThroughAll", False)
            Case "X01a"
10998: stepName = "helpers.BasePlane"
10999: plane1 = BasePlane(doc, "XY")
11000: stepName = "doc.ProfileSets.Add"
11001: ps2 = doc.ProfileSets.Add()
11002: stepName = "ps2.Profiles.Add"
11003: profile3 = ps2.Profiles.Add(plane1)
11004: stepName = "profile3.Lines2d.AddBy2Points"
11005: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1))
11006: stepName = "profile3.Lines2d.AddBy2Points"
11007: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1), Coordinate(profile3, 0.02, 0.01, 0.0, 0), Coordinate(profile3, 0.02, 0.01, 0.0, 1))
11008: stepName = "profile3.Lines2d.AddBy2Points"
11009: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.01, 0.0, 0), Coordinate(profile3, 0.02, 0.01, 0.0, 1), Coordinate(profile3, 0.0, 0.01, 0.0, 0), Coordinate(profile3, 0.0, 0.01, 0.0, 1))
11010: stepName = "profile3.Lines2d.AddBy2Points"
11011: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.01, 0.0, 0), Coordinate(profile3, 0.0, 0.01, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
11012: stepName = "profile3.Relations2d.AddKeypoint"
11013: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
11014: stepName = "profile3.Relations2d.AddKeypoint"
11015: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
11016: stepName = "profile3.Relations2d.AddKeypoint"
11017: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
11018: stepName = "profile3.Relations2d.AddKeypoint"
11019: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
11020: stepName = "profile3.Relations2d.AddFix"
11021: profile3.Relations2d.AddFix(line4)
11022: stepName = "profile3.Relations2d.AddFix"
11023: profile3.Relations2d.AddFix(line6)
11024: stepName = "profile3.Dimensions.Constraint"
11025: profile3.Dimensions.Constraint = False
11026: stepName = "profile3.Dimensions.AddLength"
11027: dimension8 = profile3.Dimensions.AddLength(line4)
11028: stepName = "profile3.Dimensions.AddLength"
11029: dimension9 = profile3.Dimensions.AddLength(line5)
11030: stepName = "profile3.Lines2d.AddBy2Points"
11031: line10 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1), Coordinate(profile3, 0.05, 0.0, 0.0, 0), Coordinate(profile3, 0.05, 0.0, 0.0, 1))
11032: stepName = "profile3.Lines2d.AddBy2Points"
11033: line11 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.05, 0.0, 0.0, 0), Coordinate(profile3, 0.05, 0.0, 0.0, 1), Coordinate(profile3, 0.05, 0.01, 0.0, 0), Coordinate(profile3, 0.05, 0.01, 0.0, 1))
11034: stepName = "profile3.Lines2d.AddBy2Points"
11035: line12 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.05, 0.01, 0.0, 0), Coordinate(profile3, 0.05, 0.01, 0.0, 1), Coordinate(profile3, 0.03, 0.01, 0.0, 0), Coordinate(profile3, 0.03, 0.01, 0.0, 1))
11036: stepName = "profile3.Lines2d.AddBy2Points"
11037: line13 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.01, 0.0, 0), Coordinate(profile3, 0.03, 0.01, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1))
11038: stepName = "profile3.Relations2d.AddKeypoint"
11039: profile3.Relations2d.AddKeypoint(line10, 1, line11, 0)
11040: stepName = "profile3.Relations2d.AddKeypoint"
11041: profile3.Relations2d.AddKeypoint(line11, 1, line12, 0)
11042: stepName = "profile3.Relations2d.AddKeypoint"
11043: profile3.Relations2d.AddKeypoint(line12, 1, line13, 0)
11044: stepName = "profile3.Relations2d.AddKeypoint"
11045: profile3.Relations2d.AddKeypoint(line13, 1, line10, 0)
11046: stepName = "profile3.Relations2d.AddFix"
11047: profile3.Relations2d.AddFix(line10)
11048: stepName = "profile3.Relations2d.AddFix"
11049: profile3.Relations2d.AddFix(line12)
11050: stepName = "profile3.Dimensions.Constraint"
11051: profile3.Dimensions.Constraint = False
11052: stepName = "profile3.Dimensions.AddLength"
11053: dimension14 = profile3.Dimensions.AddLength(line10)
11054: stepName = "profile3.Dimensions.AddLength"
11055: dimension15 = profile3.Dimensions.AddLength(line11)
11056: stepName = "profile3.End"
11057: validation16 = profile3.[End](1)
11058: If CInt(validation16) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation16))
11059: stepName = "profile3.Visible"
11060: profile3.Visible = False
11061: stepName = "helpers.BodyVolume"
11062: volume17 = BodyVolume(doc)
11063: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
11064: array237 = TypedArray("Profile", New Object() {profile3})
11065: model = doc.Models.AddFiniteExtrudedProtrusion(1, array237, PlaneSide(plane1, 2, 2), 0.005)
11066: stepName = "helpers.CheckFeature"
11067: CheckFeature(doc, model, volume17, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
11068: stepName = "model.ExtrudedProtrusions.Item"
11069: feature18 = model.ExtrudedProtrusions.Item(1)
            Case "X01b"
11071: stepName = "helpers.BasePlane"
11072: plane1 = BasePlane(doc, "XY")
11073: stepName = "doc.ProfileSets.Add"
11074: ps2 = doc.ProfileSets.Add()
11075: stepName = "ps2.Profiles.Add"
11076: profile3 = ps2.Profiles.Add(plane1)
11077: stepName = "profile3.Lines2d.AddBy2Points"
11078: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1))
11079: stepName = "profile3.Lines2d.AddBy2Points"
11080: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1), Coordinate(profile3, 0.02, 0.01, 0.0, 0), Coordinate(profile3, 0.02, 0.01, 0.0, 1))
11081: stepName = "profile3.Lines2d.AddBy2Points"
11082: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.01, 0.0, 0), Coordinate(profile3, 0.02, 0.01, 0.0, 1), Coordinate(profile3, 0.0, 0.01, 0.0, 0), Coordinate(profile3, 0.0, 0.01, 0.0, 1))
11083: stepName = "profile3.Lines2d.AddBy2Points"
11084: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.01, 0.0, 0), Coordinate(profile3, 0.0, 0.01, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
11085: stepName = "profile3.Relations2d.AddKeypoint"
11086: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
11087: stepName = "profile3.Relations2d.AddKeypoint"
11088: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
11089: stepName = "profile3.Relations2d.AddKeypoint"
11090: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
11091: stepName = "profile3.Relations2d.AddKeypoint"
11092: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
11093: stepName = "profile3.Relations2d.AddFix"
11094: profile3.Relations2d.AddFix(line4)
11095: stepName = "profile3.Relations2d.AddFix"
11096: profile3.Relations2d.AddFix(line6)
11097: stepName = "profile3.Dimensions.Constraint"
11098: profile3.Dimensions.Constraint = False
11099: stepName = "profile3.Dimensions.AddLength"
11100: dimension8 = profile3.Dimensions.AddLength(line4)
11101: stepName = "profile3.Dimensions.AddLength"
11102: dimension9 = profile3.Dimensions.AddLength(line5)
11103: stepName = "profile3.Lines2d.AddBy2Points"
11104: line10 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1), Coordinate(profile3, 0.05, 0.0, 0.0, 0), Coordinate(profile3, 0.05, 0.0, 0.0, 1))
11105: stepName = "profile3.Lines2d.AddBy2Points"
11106: line11 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.05, 0.0, 0.0, 0), Coordinate(profile3, 0.05, 0.0, 0.0, 1), Coordinate(profile3, 0.05, 0.01, 0.0, 0), Coordinate(profile3, 0.05, 0.01, 0.0, 1))
11107: stepName = "profile3.Lines2d.AddBy2Points"
11108: line12 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.05, 0.01, 0.0, 0), Coordinate(profile3, 0.05, 0.01, 0.0, 1), Coordinate(profile3, 0.03, 0.01, 0.0, 0), Coordinate(profile3, 0.03, 0.01, 0.0, 1))
11109: stepName = "profile3.Lines2d.AddBy2Points"
11110: line13 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.01, 0.0, 0), Coordinate(profile3, 0.03, 0.01, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1))
11111: stepName = "profile3.Relations2d.AddKeypoint"
11112: profile3.Relations2d.AddKeypoint(line10, 1, line11, 0)
11113: stepName = "profile3.Relations2d.AddKeypoint"
11114: profile3.Relations2d.AddKeypoint(line11, 1, line12, 0)
11115: stepName = "profile3.Relations2d.AddKeypoint"
11116: profile3.Relations2d.AddKeypoint(line12, 1, line13, 0)
11117: stepName = "profile3.Relations2d.AddKeypoint"
11118: profile3.Relations2d.AddKeypoint(line13, 1, line10, 0)
11119: stepName = "profile3.Relations2d.AddFix"
11120: profile3.Relations2d.AddFix(line10)
11121: stepName = "profile3.Relations2d.AddFix"
11122: profile3.Relations2d.AddFix(line12)
11123: stepName = "profile3.Dimensions.Constraint"
11124: profile3.Dimensions.Constraint = False
11125: stepName = "profile3.Dimensions.AddLength"
11126: dimension14 = profile3.Dimensions.AddLength(line10)
11127: stepName = "profile3.Dimensions.AddLength"
11128: dimension15 = profile3.Dimensions.AddLength(line11)
11129: stepName = "profile3.End"
11130: validation16 = profile3.[End](1)
11131: If CInt(validation16) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation16))
11132: stepName = "profile3.Visible"
11133: profile3.Visible = False
11134: stepName = "helpers.BodyVolume"
11135: volume17 = BodyVolume(doc)
11136: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
11137: array238 = TypedArray("Profile", New Object() {profile3})
11138: model = doc.Models.AddFiniteExtrudedProtrusion(1, array238, PlaneSide(plane1, 2, 2), 0.005)
11139: stepName = "helpers.CheckFeature"
11140: CheckFeature(doc, model, volume17, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
11141: stepName = "model.ExtrudedProtrusions.Item"
11142: feature18 = model.ExtrudedProtrusions.Item(1)
            Case "X01c"
11144: stepName = "helpers.BasePlane"
11145: plane1 = BasePlane(doc, "XY")
11146: stepName = "doc.ProfileSets.Add"
11147: ps2 = doc.ProfileSets.Add()
11148: stepName = "ps2.Profiles.Add"
11149: profile3 = ps2.Profiles.Add(plane1)
11150: stepName = "profile3.Lines2d.AddBy2Points"
11151: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1), Coordinate(profile3, 0.05, 0.0, 0.0, 0), Coordinate(profile3, 0.05, 0.0, 0.0, 1))
11152: stepName = "profile3.Lines2d.AddBy2Points"
11153: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.05, 0.0, 0.0, 0), Coordinate(profile3, 0.05, 0.0, 0.0, 1), Coordinate(profile3, 0.05, 0.01, 0.0, 0), Coordinate(profile3, 0.05, 0.01, 0.0, 1))
11154: stepName = "profile3.Lines2d.AddBy2Points"
11155: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.05, 0.01, 0.0, 0), Coordinate(profile3, 0.05, 0.01, 0.0, 1), Coordinate(profile3, 0.03, 0.01, 0.0, 0), Coordinate(profile3, 0.03, 0.01, 0.0, 1))
11156: stepName = "profile3.Lines2d.AddBy2Points"
11157: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.01, 0.0, 0), Coordinate(profile3, 0.03, 0.01, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1))
11158: stepName = "profile3.Relations2d.AddKeypoint"
11159: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
11160: stepName = "profile3.Relations2d.AddKeypoint"
11161: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
11162: stepName = "profile3.Relations2d.AddKeypoint"
11163: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
11164: stepName = "profile3.Relations2d.AddKeypoint"
11165: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
11166: stepName = "profile3.Relations2d.AddFix"
11167: profile3.Relations2d.AddFix(line4)
11168: stepName = "profile3.Relations2d.AddFix"
11169: profile3.Relations2d.AddFix(line6)
11170: stepName = "profile3.End"
11171: validation8 = profile3.[End](1)
11172: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
11173: stepName = "profile3.Visible"
11174: profile3.Visible = False
11175: stepName = "helpers.BodyVolume"
11176: volume9 = BodyVolume(doc)
11177: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
11178: array239 = TypedArray("Profile", New Object() {profile3})
11179: model = doc.Models.AddFiniteExtrudedProtrusion(1, array239, PlaneSide(plane1, 2, 2), 0.005)
11180: stepName = "helpers.CheckFeature"
11181: CheckFeature(doc, model, volume9, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
11182: stepName = "model.ExtrudedProtrusions.Item"
11183: feature10 = model.ExtrudedProtrusions.Item(1)
            Case "X02a"
11185: stepName = "helpers.BasePlane"
11186: plane1 = BasePlane(doc, "XY")
11187: stepName = "doc.ProfileSets.Add"
11188: ps2 = doc.ProfileSets.Add()
11189: stepName = "ps2.Profiles.Add"
11190: profile3 = ps2.Profiles.Add(plane1)
11191: stepName = "profile3.Lines2d.AddBy2Points"
11192: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.02, -0.015, 0.0, 0), Coordinate(profile3, -0.02, -0.015, 0.0, 1), Coordinate(profile3, 0.02, -0.015, 0.0, 0), Coordinate(profile3, 0.02, -0.015, 0.0, 1))
11193: stepName = "profile3.Lines2d.AddBy2Points"
11194: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, -0.015, 0.0, 0), Coordinate(profile3, 0.02, -0.015, 0.0, 1), Coordinate(profile3, 0.02, 0.015, 0.0, 0), Coordinate(profile3, 0.02, 0.015, 0.0, 1))
11195: stepName = "profile3.Lines2d.AddBy2Points"
11196: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.015, 0.0, 0), Coordinate(profile3, 0.02, 0.015, 0.0, 1), Coordinate(profile3, -0.02, 0.015, 0.0, 0), Coordinate(profile3, -0.02, 0.015, 0.0, 1))
11197: stepName = "profile3.Lines2d.AddBy2Points"
11198: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.02, 0.015, 0.0, 0), Coordinate(profile3, -0.02, 0.015, 0.0, 1), Coordinate(profile3, -0.02, -0.015, 0.0, 0), Coordinate(profile3, -0.02, -0.015, 0.0, 1))
11199: stepName = "profile3.Relations2d.AddKeypoint"
11200: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
11201: stepName = "profile3.Relations2d.AddKeypoint"
11202: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
11203: stepName = "profile3.Relations2d.AddKeypoint"
11204: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
11205: stepName = "profile3.Relations2d.AddKeypoint"
11206: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
11207: stepName = "profile3.Relations2d.AddFix"
11208: profile3.Relations2d.AddFix(line4)
11209: stepName = "profile3.Relations2d.AddFix"
11210: profile3.Relations2d.AddFix(line6)
11211: stepName = "profile3.Dimensions.Constraint"
11212: profile3.Dimensions.Constraint = False
11213: stepName = "profile3.Dimensions.AddLength"
11214: dimension8 = profile3.Dimensions.AddLength(line4)
11215: stepName = "profile3.Dimensions.AddLength"
11216: dimension9 = profile3.Dimensions.AddLength(line5)
11217: stepName = "profile3.Circles2d.AddByCenterRadius"
11218: circle10 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), 0.005)
11219: stepName = "profile3.Relations2d.AddFix"
11220: profile3.Relations2d.AddFix(circle10)
11221: stepName = "profile3.Dimensions.Constraint"
11222: profile3.Dimensions.Constraint = False
11223: stepName = "profile3.Dimensions.AddCircularDiameter"
11224: dimension11 = profile3.Dimensions.AddCircularDiameter(circle10)
11225: stepName = "profile3.End"
11226: validation12 = profile3.[End](8193)
11227: If CInt(validation12) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation12))
11228: stepName = "profile3.Visible"
11229: profile3.Visible = False
11230: stepName = "helpers.BodyVolume"
11231: volume13 = BodyVolume(doc)
11232: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
11233: array240 = TypedArray("Profile", New Object() {profile3})
11234: model = doc.Models.AddFiniteExtrudedProtrusion(1, array240, PlaneSide(plane1, 2, 2), 0.005)
11235: stepName = "helpers.CheckFeature"
11236: CheckFeature(doc, model, volume13, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
11237: stepName = "model.ExtrudedProtrusions.Item"
11238: feature14 = model.ExtrudedProtrusions.Item(1)
            Case "X02b"
11240: stepName = "helpers.BasePlane"
11241: plane1 = BasePlane(doc, "XY")
11242: stepName = "doc.ProfileSets.Add"
11243: ps2 = doc.ProfileSets.Add()
11244: stepName = "ps2.Profiles.Add"
11245: profile3 = ps2.Profiles.Add(plane1)
11246: stepName = "profile3.Circles2d.AddByCenterRadius"
11247: circle4 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), 0.005)
11248: stepName = "profile3.Relations2d.AddFix"
11249: profile3.Relations2d.AddFix(circle4)
11250: stepName = "profile3.End"
11251: validation5 = profile3.[End](1)
11252: If CInt(validation5) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation5))
11253: stepName = "profile3.Visible"
11254: profile3.Visible = False
11255: stepName = "helpers.BodyVolume"
11256: volume6 = BodyVolume(doc)
11257: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
11258: array241 = TypedArray("Profile", New Object() {profile3})
11259: model = doc.Models.AddFiniteExtrudedProtrusion(1, array241, PlaneSide(plane1, 2, 2), 0.005)
11260: stepName = "helpers.CheckFeature"
11261: CheckFeature(doc, model, volume6, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
11262: stepName = "model.ExtrudedProtrusions.Item"
11263: feature7 = model.ExtrudedProtrusions.Item(1)
            Case "X02c"
11265: stepName = "helpers.BasePlane"
11266: plane1 = BasePlane(doc, "XY")
11267: stepName = "doc.ProfileSets.Add"
11268: ps2 = doc.ProfileSets.Add()
11269: stepName = "ps2.Profiles.Add"
11270: profile3 = ps2.Profiles.Add(plane1)
11271: stepName = "profile3.Lines2d.AddBy2Points"
11272: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.02, -0.015, 0.0, 0), Coordinate(profile3, -0.02, -0.015, 0.0, 1), Coordinate(profile3, 0.02, -0.015, 0.0, 0), Coordinate(profile3, 0.02, -0.015, 0.0, 1))
11273: stepName = "profile3.Lines2d.AddBy2Points"
11274: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, -0.015, 0.0, 0), Coordinate(profile3, 0.02, -0.015, 0.0, 1), Coordinate(profile3, 0.02, 0.015, 0.0, 0), Coordinate(profile3, 0.02, 0.015, 0.0, 1))
11275: stepName = "profile3.Lines2d.AddBy2Points"
11276: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.015, 0.0, 0), Coordinate(profile3, 0.02, 0.015, 0.0, 1), Coordinate(profile3, -0.02, 0.015, 0.0, 0), Coordinate(profile3, -0.02, 0.015, 0.0, 1))
11277: stepName = "profile3.Lines2d.AddBy2Points"
11278: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.02, 0.015, 0.0, 0), Coordinate(profile3, -0.02, 0.015, 0.0, 1), Coordinate(profile3, -0.02, -0.015, 0.0, 0), Coordinate(profile3, -0.02, -0.015, 0.0, 1))
11279: stepName = "profile3.Relations2d.AddKeypoint"
11280: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
11281: stepName = "profile3.Relations2d.AddKeypoint"
11282: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
11283: stepName = "profile3.Relations2d.AddKeypoint"
11284: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
11285: stepName = "profile3.Relations2d.AddKeypoint"
11286: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
11287: stepName = "profile3.Relations2d.AddFix"
11288: profile3.Relations2d.AddFix(line4)
11289: stepName = "profile3.Relations2d.AddFix"
11290: profile3.Relations2d.AddFix(line6)
11291: stepName = "profile3.End"
11292: validation8 = profile3.[End](1)
11293: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
11294: stepName = "profile3.Visible"
11295: profile3.Visible = False
11296: stepName = "helpers.BodyVolume"
11297: volume9 = BodyVolume(doc)
11298: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
11299: array242 = TypedArray("Profile", New Object() {profile3})
11300: model = doc.Models.AddFiniteExtrudedProtrusion(1, array242, PlaneSide(plane1, 2, 2), 0.005)
11301: stepName = "helpers.CheckFeature"
11302: CheckFeature(doc, model, volume9, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
11303: stepName = "model.ExtrudedProtrusions.Item"
11304: feature10 = model.ExtrudedProtrusions.Item(1)
            Case "X03a"
11306: stepName = "helpers.BasePlane"
11307: plane1 = BasePlane(doc, "XY")
11308: stepName = "doc.ProfileSets.Add"
11309: ps2 = doc.ProfileSets.Add()
11310: stepName = "ps2.Profiles.Add"
11311: profile3 = ps2.Profiles.Add(plane1)
11312: stepName = "profile3.Lines2d.AddBy2Points"
11313: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.01, 0.0, 0), Coordinate(profile3, 0.02, 0.01, 0.0, 1), Coordinate(profile3, 0.03, 0.01, 0.0, 0), Coordinate(profile3, 0.03, 0.01, 0.0, 1))
11314: stepName = "profile3.Lines2d.AddBy2Points"
11315: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.01, 0.0, 0), Coordinate(profile3, 0.03, 0.01, 0.0, 1), Coordinate(profile3, 0.03, 0.02, 0.0, 0), Coordinate(profile3, 0.03, 0.02, 0.0, 1))
11316: stepName = "profile3.Lines2d.AddBy2Points"
11317: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.02, 0.0, 0), Coordinate(profile3, 0.03, 0.02, 0.0, 1), Coordinate(profile3, 0.02, 0.02, 0.0, 0), Coordinate(profile3, 0.02, 0.02, 0.0, 1))
11318: stepName = "profile3.Lines2d.AddBy2Points"
11319: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.02, 0.0, 0), Coordinate(profile3, 0.02, 0.02, 0.0, 1), Coordinate(profile3, 0.02, 0.01, 0.0, 0), Coordinate(profile3, 0.02, 0.01, 0.0, 1))
11320: stepName = "profile3.Relations2d.AddKeypoint"
11321: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
11322: stepName = "profile3.Relations2d.AddKeypoint"
11323: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
11324: stepName = "profile3.Relations2d.AddKeypoint"
11325: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
11326: stepName = "profile3.Relations2d.AddKeypoint"
11327: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
11328: stepName = "profile3.Relations2d.AddFix"
11329: profile3.Relations2d.AddFix(line4)
11330: stepName = "profile3.Relations2d.AddFix"
11331: profile3.Relations2d.AddFix(line6)
11332: stepName = "profile3.End"
11333: validation8 = profile3.[End](1)
11334: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
11335: stepName = "profile3.Visible"
11336: profile3.Visible = False
11337: stepName = "helpers.BodyVolume"
11338: volume9 = BodyVolume(doc)
11339: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
11340: array243 = TypedArray("Profile", New Object() {profile3})
11341: model = doc.Models.AddFiniteExtrudedProtrusion(1, array243, PlaneSide(plane1, 2, 2), 0.005)
11342: stepName = "helpers.CheckFeature"
11343: CheckFeature(doc, model, volume9, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
11344: stepName = "model.ExtrudedProtrusions.Item"
11345: feature10 = model.ExtrudedProtrusions.Item(1)
            Case "X03b"
11347: stepName = "helpers.BasePlane"
11348: plane1 = BasePlane(doc, "XY")
11349: stepName = "doc.ProfileSets.Add"
11350: ps2 = doc.ProfileSets.Add()
11351: stepName = "ps2.Profiles.Add"
11352: profile3 = ps2.Profiles.Add(plane1)
11353: stepName = "profile3.Lines2d.AddBy2Points"
11354: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.02, 0.0, 0), Coordinate(profile3, 0.0, 0.02, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
11355: stepName = "profile3.Lines2d.AddBy2Points"
11356: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1))
11357: stepName = "profile3.Lines2d.AddBy2Points"
11358: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.02, 0.0, 0), Coordinate(profile3, 0.03, 0.02, 0.0, 1))
11359: stepName = "profile3.Lines2d.AddBy2Points"
11360: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.02, 0.0, 0), Coordinate(profile3, 0.03, 0.02, 0.0, 1), Coordinate(profile3, 0.0, 0.02, 0.0, 0), Coordinate(profile3, 0.0, 0.02, 0.0, 1))
11361: stepName = "profile3.Relations2d.AddKeypoint"
11362: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
11363: stepName = "profile3.Relations2d.AddKeypoint"
11364: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
11365: stepName = "profile3.Relations2d.AddKeypoint"
11366: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
11367: stepName = "profile3.Relations2d.AddKeypoint"
11368: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
11369: stepName = "profile3.Relations2d.AddFix"
11370: profile3.Relations2d.AddFix(line4)
11371: stepName = "profile3.Relations2d.AddFix"
11372: profile3.Relations2d.AddFix(line6)
11373: stepName = "profile3.End"
11374: validation8 = profile3.[End](1)
11375: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
11376: stepName = "profile3.Visible"
11377: profile3.Visible = False
11378: stepName = "helpers.BodyVolume"
11379: volume9 = BodyVolume(doc)
11380: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
11381: array244 = TypedArray("Profile", New Object() {profile3})
11382: model = doc.Models.AddFiniteExtrudedProtrusion(1, array244, PlaneSide(plane1, 2, 2), 0.005)
11383: stepName = "helpers.CheckFeature"
11384: CheckFeature(doc, model, volume9, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
11385: stepName = "model.ExtrudedProtrusions.Item"
11386: feature10 = model.ExtrudedProtrusions.Item(1)
            Case "X03c"
11388: stepName = "helpers.BasePlane"
11389: plane1 = BasePlane(doc, "XY")
11390: stepName = "doc.ProfileSets.Add"
11391: ps2 = doc.ProfileSets.Add()
11392: stepName = "ps2.Profiles.Add"
11393: profile3 = ps2.Profiles.Add(plane1)
11394: stepName = "profile3.Lines2d.AddBy2Points"
11395: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.02, 0.0, 0), Coordinate(profile3, 0.02, 0.02, 0.0, 1), Coordinate(profile3, 0.0, 0.02, 0.0, 0), Coordinate(profile3, 0.0, 0.02, 0.0, 1))
11396: stepName = "profile3.Lines2d.AddBy2Points"
11397: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.02, 0.0, 0), Coordinate(profile3, 0.0, 0.02, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
11398: stepName = "profile3.Lines2d.AddBy2Points"
11399: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1))
11400: stepName = "profile3.Lines2d.AddBy2Points"
11401: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.01, 0.0, 0), Coordinate(profile3, 0.03, 0.01, 0.0, 1))
11402: stepName = "profile3.Lines2d.AddBy2Points"
11403: line8 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.01, 0.0, 0), Coordinate(profile3, 0.03, 0.01, 0.0, 1), Coordinate(profile3, 0.05, 0.01, 0.0, 0), Coordinate(profile3, 0.05, 0.01, 0.0, 1))
11404: stepName = "profile3.Lines2d.AddBy2Points"
11405: line9 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.05, 0.01, 0.0, 0), Coordinate(profile3, 0.05, 0.01, 0.0, 1), Coordinate(profile3, 0.05, 0.03, 0.0, 0), Coordinate(profile3, 0.05, 0.03, 0.0, 1))
11406: stepName = "profile3.Lines2d.AddBy2Points"
11407: line10 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.05, 0.03, 0.0, 0), Coordinate(profile3, 0.05, 0.03, 0.0, 1), Coordinate(profile3, 0.02, 0.03, 0.0, 0), Coordinate(profile3, 0.02, 0.03, 0.0, 1))
11408: stepName = "profile3.Lines2d.AddBy2Points"
11409: line11 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.03, 0.0, 0), Coordinate(profile3, 0.02, 0.03, 0.0, 1), Coordinate(profile3, 0.02, 0.02, 0.0, 0), Coordinate(profile3, 0.02, 0.02, 0.0, 1))
11410: stepName = "profile3.Relations2d.AddKeypoint"
11411: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
11412: stepName = "profile3.Relations2d.AddKeypoint"
11413: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
11414: stepName = "profile3.Relations2d.AddKeypoint"
11415: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
11416: stepName = "profile3.Relations2d.AddKeypoint"
11417: profile3.Relations2d.AddKeypoint(line7, 1, line8, 0)
11418: stepName = "profile3.Relations2d.AddKeypoint"
11419: profile3.Relations2d.AddKeypoint(line8, 1, line9, 0)
11420: stepName = "profile3.Relations2d.AddKeypoint"
11421: profile3.Relations2d.AddKeypoint(line9, 1, line10, 0)
11422: stepName = "profile3.Relations2d.AddKeypoint"
11423: profile3.Relations2d.AddKeypoint(line10, 1, line11, 0)
11424: stepName = "profile3.Relations2d.AddKeypoint"
11425: profile3.Relations2d.AddKeypoint(line11, 1, line4, 0)
11426: stepName = "profile3.Relations2d.AddFix"
11427: profile3.Relations2d.AddFix(line4)
11428: stepName = "profile3.Relations2d.AddFix"
11429: profile3.Relations2d.AddFix(line6)
11430: stepName = "profile3.Relations2d.AddFix"
11431: profile3.Relations2d.AddFix(line8)
11432: stepName = "profile3.Relations2d.AddFix"
11433: profile3.Relations2d.AddFix(line10)
11434: stepName = "profile3.End"
11435: validation12 = profile3.[End](1)
11436: If CInt(validation12) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation12))
11437: stepName = "profile3.Visible"
11438: profile3.Visible = False
11439: stepName = "helpers.BodyVolume"
11440: volume13 = BodyVolume(doc)
11441: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
11442: array245 = TypedArray("Profile", New Object() {profile3})
11443: model = doc.Models.AddFiniteExtrudedProtrusion(1, array245, PlaneSide(plane1, 2, 2), 0.005)
11444: stepName = "helpers.CheckFeature"
11445: CheckFeature(doc, model, volume13, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
11446: stepName = "model.ExtrudedProtrusions.Item"
11447: feature14 = model.ExtrudedProtrusions.Item(1)
            Case "X04a"
11449: stepName = "helpers.BasePlane"
11450: plane1 = BasePlane(doc, "XY")
11451: stepName = "doc.ProfileSets.Add"
11452: ps2 = doc.ProfileSets.Add()
11453: stepName = "ps2.Profiles.Add"
11454: profile3 = ps2.Profiles.Add(plane1)
11455: stepName = "profile3.Lines2d.AddBy2Points"
11456: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
11457: stepName = "profile3.Lines2d.AddBy2Points"
11458: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
11459: stepName = "profile3.Lines2d.AddBy2Points"
11460: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
11461: stepName = "profile3.Lines2d.AddBy2Points"
11462: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
11463: stepName = "profile3.Relations2d.AddKeypoint"
11464: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
11465: stepName = "profile3.Relations2d.AddKeypoint"
11466: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
11467: stepName = "profile3.Relations2d.AddKeypoint"
11468: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
11469: stepName = "profile3.Relations2d.AddKeypoint"
11470: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
11471: stepName = "profile3.Relations2d.AddFix"
11472: profile3.Relations2d.AddFix(line4)
11473: stepName = "profile3.Relations2d.AddFix"
11474: profile3.Relations2d.AddFix(line6)
11475: stepName = "profile3.Dimensions.Constraint"
11476: profile3.Dimensions.Constraint = False
11477: stepName = "profile3.Dimensions.AddLength"
11478: dimension8 = profile3.Dimensions.AddLength(line4)
11479: stepName = "profile3.Dimensions.AddLength"
11480: dimension9 = profile3.Dimensions.AddLength(line5)
11481: stepName = "profile3.End"
11482: validation10 = profile3.[End](12)
11483: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
11484: stepName = "profile3.Visible"
11485: profile3.Visible = False
11486: stepName = "helpers.BodyVolume"
11487: volume11 = BodyVolume(doc)
11488: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
11489: array246 = TypedArray("Profile", New Object() {profile3})
11490: model = doc.Models.AddFiniteExtrudedProtrusion(1, array246, PlaneSide(plane1, 2, 2), 0.01)
11491: stepName = "helpers.CheckFeature"
11492: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
11493: stepName = "model.ExtrudedProtrusions.Item"
11494: feature12 = model.ExtrudedProtrusions.Item(1)
11495: stepName = "helpers.FaceAt"
11496: face13 = FaceAt(model, 0.0, 0.0, 0.01, 0, 0, 1)
11497: stepName = "doc.RefPlanes.AddParallelByDistance"
11498: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
11499: stepName = "doc.ProfileSets.Add"
11500: ps15 = doc.ProfileSets.Add()
11501: stepName = "ps15.Profiles.Add"
11502: profile16 = ps15.Profiles.Add(plane14)
11503: stepName = "profile16.Lines2d.AddBy2Points"
11504: line17 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, -0.005, 0.015, 0.01, 0), Coordinate(profile16, -0.005, 0.015, 0.01, 1), Coordinate(profile16, -0.005, 0.005, 0.01, 0), Coordinate(profile16, -0.005, 0.005, 0.01, 1))
11505: stepName = "profile16.Dimensions.Constraint"
11506: profile16.Dimensions.Constraint = False
11507: stepName = "profile16.Dimensions.AddLength"
11508: dimension18 = profile16.Dimensions.AddLength(line17)
11509: stepName = "profile16.Lines2d.AddBy2Points"
11510: line19 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, -0.005, 0.005, 0.01, 0), Coordinate(profile16, -0.005, 0.005, 0.01, 1), Coordinate(profile16, 0.005, 0.005, 0.01, 0), Coordinate(profile16, 0.005, 0.005, 0.01, 1))
11511: stepName = "profile16.Dimensions.Constraint"
11512: profile16.Dimensions.Constraint = False
11513: stepName = "profile16.Dimensions.AddLength"
11514: dimension20 = profile16.Dimensions.AddLength(line19)
11515: stepName = "profile16.Lines2d.AddBy2Points"
11516: line21 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, 0.005, 0.005, 0.01, 0), Coordinate(profile16, 0.005, 0.005, 0.01, 1), Coordinate(profile16, 0.005, 0.015, 0.01, 0), Coordinate(profile16, 0.005, 0.015, 0.01, 1))
11517: stepName = "profile16.Dimensions.Constraint"
11518: profile16.Dimensions.Constraint = False
11519: stepName = "profile16.Dimensions.AddLength"
11520: dimension22 = profile16.Dimensions.AddLength(line21)
11521: stepName = "profile16.Relations2d.AddKeypoint"
11522: profile16.Relations2d.AddKeypoint(line17, 1, line19, 0)
11523: stepName = "profile16.Relations2d.AddKeypoint"
11524: profile16.Relations2d.AddKeypoint(line19, 1, line21, 0)
11525: stepName = "profile16.Relations2d.AddFix"
11526: profile16.Relations2d.AddFix(line17)
11527: stepName = "helpers.EdgeAt"
11528: edge23 = EdgeAt(model, 0.0, 0.015, 0.01, 0)
11529: stepName = "profile16.ProjectEdge"
11530: profile16.ProjectEdge(edge23)
11531: stepName = "profile16.End"
11532: validation24 = profile16.[End](1)
11533: stepName = "profile16.Visible"
11534: profile16.Visible = False
11535: stepName = "helpers.BodyVolume"
11536: volume26 = BodyVolume(doc)
11537: stepName = "model.ExtrudedProtrusions.AddFinite"
11538: feature25 = model.ExtrudedProtrusions.AddFinite(profile16, 1, PlaneSide(plane14, 2, 2), 0.005)
11539: stepName = "helpers.CheckFeature"
11540: CheckFeature(doc, feature25, volume26, "add", "model.ExtrudedProtrusions.AddFinite", False)
            Case "X04b"
11542: stepName = "helpers.BasePlane"
11543: plane1 = BasePlane(doc, "XY")
11544: stepName = "doc.ProfileSets.Add"
11545: ps2 = doc.ProfileSets.Add()
11546: stepName = "ps2.Profiles.Add"
11547: profile3 = ps2.Profiles.Add(plane1)
11548: stepName = "profile3.Lines2d.AddBy2Points"
11549: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
11550: stepName = "profile3.Lines2d.AddBy2Points"
11551: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
11552: stepName = "profile3.Lines2d.AddBy2Points"
11553: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
11554: stepName = "profile3.Lines2d.AddBy2Points"
11555: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
11556: stepName = "profile3.Relations2d.AddKeypoint"
11557: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
11558: stepName = "profile3.Relations2d.AddKeypoint"
11559: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
11560: stepName = "profile3.Relations2d.AddKeypoint"
11561: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
11562: stepName = "profile3.Relations2d.AddKeypoint"
11563: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
11564: stepName = "profile3.Relations2d.AddFix"
11565: profile3.Relations2d.AddFix(line4)
11566: stepName = "profile3.Relations2d.AddFix"
11567: profile3.Relations2d.AddFix(line6)
11568: stepName = "profile3.Dimensions.Constraint"
11569: profile3.Dimensions.Constraint = False
11570: stepName = "profile3.Dimensions.AddLength"
11571: dimension8 = profile3.Dimensions.AddLength(line4)
11572: stepName = "profile3.Dimensions.AddLength"
11573: dimension9 = profile3.Dimensions.AddLength(line5)
11574: stepName = "profile3.End"
11575: validation10 = profile3.[End](12)
11576: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
11577: stepName = "profile3.Visible"
11578: profile3.Visible = False
11579: stepName = "helpers.BodyVolume"
11580: volume11 = BodyVolume(doc)
11581: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
11582: array247 = TypedArray("Profile", New Object() {profile3})
11583: model = doc.Models.AddFiniteExtrudedProtrusion(1, array247, PlaneSide(plane1, 2, 2), 0.01)
11584: stepName = "helpers.CheckFeature"
11585: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
11586: stepName = "model.ExtrudedProtrusions.Item"
11587: feature12 = model.ExtrudedProtrusions.Item(1)
11588: stepName = "helpers.FaceAt"
11589: face13 = FaceAt(model, 0.0, 0.0, 0.01, 0, 0, 1)
11590: stepName = "doc.RefPlanes.AddParallelByDistance"
11591: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
11592: stepName = "doc.ProfileSets.Add"
11593: ps15 = doc.ProfileSets.Add()
11594: stepName = "ps15.Profiles.Add"
11595: profile16 = ps15.Profiles.Add(plane14)
11596: stepName = "profile16.Lines2d.AddBy2Points"
11597: line17 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, -0.005, 0.015, 0.01, 0), Coordinate(profile16, -0.005, 0.015, 0.01, 1), Coordinate(profile16, -0.005, 0.005, 0.01, 0), Coordinate(profile16, -0.005, 0.005, 0.01, 1))
11598: stepName = "profile16.Dimensions.Constraint"
11599: profile16.Dimensions.Constraint = False
11600: stepName = "profile16.Dimensions.AddLength"
11601: dimension18 = profile16.Dimensions.AddLength(line17)
11602: stepName = "profile16.Lines2d.AddBy2Points"
11603: line19 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, -0.005, 0.005, 0.01, 0), Coordinate(profile16, -0.005, 0.005, 0.01, 1), Coordinate(profile16, 0.005, 0.005, 0.01, 0), Coordinate(profile16, 0.005, 0.005, 0.01, 1))
11604: stepName = "profile16.Dimensions.Constraint"
11605: profile16.Dimensions.Constraint = False
11606: stepName = "profile16.Dimensions.AddLength"
11607: dimension20 = profile16.Dimensions.AddLength(line19)
11608: stepName = "profile16.Lines2d.AddBy2Points"
11609: line21 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, 0.005, 0.005, 0.01, 0), Coordinate(profile16, 0.005, 0.005, 0.01, 1), Coordinate(profile16, 0.005, 0.015, 0.01, 0), Coordinate(profile16, 0.005, 0.015, 0.01, 1))
11610: stepName = "profile16.Dimensions.Constraint"
11611: profile16.Dimensions.Constraint = False
11612: stepName = "profile16.Dimensions.AddLength"
11613: dimension22 = profile16.Dimensions.AddLength(line21)
11614: stepName = "profile16.Relations2d.AddKeypoint"
11615: profile16.Relations2d.AddKeypoint(line17, 1, line19, 0)
11616: stepName = "profile16.Relations2d.AddKeypoint"
11617: profile16.Relations2d.AddKeypoint(line19, 1, line21, 0)
11618: stepName = "profile16.Relations2d.AddFix"
11619: profile16.Relations2d.AddFix(line17)
11620: stepName = "helpers.EdgeAt"
11621: edge23 = EdgeAt(model, 0.0, 0.015, 0.01, 0)
11622: stepName = "profile16.ProjectEdge"
11623: profile16.ProjectEdge(edge23)
11624: stepName = "profile16.End"
11625: validation24 = profile16.[End](1)
11626: stepName = "profile16.Visible"
11627: profile16.Visible = False
11628: stepName = "helpers.BodyVolume"
11629: volume26 = BodyVolume(doc)
11630: stepName = "model.ExtrudedCutouts.AddFinite"
11631: feature25 = model.ExtrudedCutouts.AddFinite(profile16, 1, PlaneSide(plane14, 2, 1), 0.003)
11632: stepName = "helpers.CheckFeature"
11633: CheckFeature(doc, feature25, volume26, "change", "model.ExtrudedCutouts.AddFinite", False)
            Case "X05a"
11635: stepName = "helpers.BasePlane"
11636: plane1 = BasePlane(doc, "XY")
11637: stepName = "doc.ProfileSets.Add"
11638: ps2 = doc.ProfileSets.Add()
11639: stepName = "ps2.Profiles.Add"
11640: profile3 = ps2.Profiles.Add(plane1)
11641: stepName = "profile3.Lines2d.AddBy2Points"
11642: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1))
11643: stepName = "profile3.Lines2d.AddBy2Points"
11644: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1), Coordinate(profile3, 0.02, 0.02, 0.0, 0), Coordinate(profile3, 0.02, 0.02, 0.0, 1))
11645: stepName = "profile3.Lines2d.AddBy2Points"
11646: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.02, 0.0, 0), Coordinate(profile3, 0.02, 0.02, 0.0, 1), Coordinate(profile3, 0.0, 0.02, 0.0, 0), Coordinate(profile3, 0.0, 0.02, 0.0, 1))
11647: stepName = "profile3.Lines2d.AddBy2Points"
11648: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.02, 0.0, 0), Coordinate(profile3, 0.0, 0.02, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
11649: stepName = "profile3.Relations2d.AddKeypoint"
11650: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
11651: stepName = "profile3.Relations2d.AddKeypoint"
11652: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
11653: stepName = "profile3.Relations2d.AddKeypoint"
11654: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
11655: stepName = "profile3.Relations2d.AddKeypoint"
11656: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
11657: stepName = "profile3.Relations2d.AddFix"
11658: profile3.Relations2d.AddFix(line4)
11659: stepName = "profile3.Relations2d.AddFix"
11660: profile3.Relations2d.AddFix(line6)
11661: stepName = "profile3.End"
11662: validation8 = profile3.[End](1)
11663: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
11664: stepName = "profile3.Visible"
11665: profile3.Visible = False
11666: stepName = "helpers.BodyVolume"
11667: volume9 = BodyVolume(doc)
11668: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
11669: array248 = TypedArray("Profile", New Object() {profile3})
11670: model = doc.Models.AddFiniteExtrudedProtrusion(1, array248, PlaneSide(plane1, 2, 2), 0.005)
11671: stepName = "helpers.CheckFeature"
11672: CheckFeature(doc, model, volume9, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
11673: stepName = "model.ExtrudedProtrusions.Item"
11674: feature10 = model.ExtrudedProtrusions.Item(1)
11675: stepName = "helpers.BasePlane"
11676: plane11 = BasePlane(doc, "XY")
11677: stepName = "doc.ProfileSets.Add"
11678: ps12 = doc.ProfileSets.Add()
11679: stepName = "ps12.Profiles.Add"
11680: profile13 = ps12.Profiles.Add(plane11)
11681: stepName = "profile13.Lines2d.AddBy2Points"
11682: line14 = profile13.Lines2d.AddBy2Points(Coordinate(profile13, 0.03, 0.0, 0.0, 0), Coordinate(profile13, 0.03, 0.0, 0.0, 1), Coordinate(profile13, 0.05, 0.0, 0.0, 0), Coordinate(profile13, 0.05, 0.0, 0.0, 1))
11683: stepName = "profile13.Lines2d.AddBy2Points"
11684: line15 = profile13.Lines2d.AddBy2Points(Coordinate(profile13, 0.05, 0.0, 0.0, 0), Coordinate(profile13, 0.05, 0.0, 0.0, 1), Coordinate(profile13, 0.05, 0.02, 0.0, 0), Coordinate(profile13, 0.05, 0.02, 0.0, 1))
11685: stepName = "profile13.Lines2d.AddBy2Points"
11686: line16 = profile13.Lines2d.AddBy2Points(Coordinate(profile13, 0.05, 0.02, 0.0, 0), Coordinate(profile13, 0.05, 0.02, 0.0, 1), Coordinate(profile13, 0.03, 0.02, 0.0, 0), Coordinate(profile13, 0.03, 0.02, 0.0, 1))
11687: stepName = "profile13.Lines2d.AddBy2Points"
11688: line17 = profile13.Lines2d.AddBy2Points(Coordinate(profile13, 0.03, 0.02, 0.0, 0), Coordinate(profile13, 0.03, 0.02, 0.0, 1), Coordinate(profile13, 0.03, 0.0, 0.0, 0), Coordinate(profile13, 0.03, 0.0, 0.0, 1))
11689: stepName = "profile13.Relations2d.AddKeypoint"
11690: profile13.Relations2d.AddKeypoint(line14, 1, line15, 0)
11691: stepName = "profile13.Relations2d.AddKeypoint"
11692: profile13.Relations2d.AddKeypoint(line15, 1, line16, 0)
11693: stepName = "profile13.Relations2d.AddKeypoint"
11694: profile13.Relations2d.AddKeypoint(line16, 1, line17, 0)
11695: stepName = "profile13.Relations2d.AddKeypoint"
11696: profile13.Relations2d.AddKeypoint(line17, 1, line14, 0)
11697: stepName = "profile13.Relations2d.AddFix"
11698: profile13.Relations2d.AddFix(line14)
11699: stepName = "profile13.Relations2d.AddFix"
11700: profile13.Relations2d.AddFix(line16)
11701: stepName = "profile13.End"
11702: validation18 = profile13.[End](1)
11703: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
11704: stepName = "profile13.Visible"
11705: profile13.Visible = False
11706: stepName = "helpers.BodyVolume"
11707: volume20 = BodyVolume(doc)
11708: stepName = "model.ExtrudedProtrusions.AddFinite"
11709: feature19 = model.ExtrudedProtrusions.AddFinite(profile13, 1, PlaneSide(plane11, 2, 2), 0.01)
11710: stepName = "helpers.CheckFeature"
11711: CheckFeature(doc, feature19, volume20, "add", "model.ExtrudedProtrusions.AddFinite", False)
            Case "X05b"
11713: stepName = "helpers.BasePlane"
11714: plane1 = BasePlane(doc, "XY")
11715: stepName = "doc.ProfileSets.Add"
11716: ps2 = doc.ProfileSets.Add()
11717: stepName = "ps2.Profiles.Add"
11718: profile3 = ps2.Profiles.Add(plane1)
11719: stepName = "profile3.Lines2d.AddBy2Points"
11720: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1))
11721: stepName = "profile3.Lines2d.AddBy2Points"
11722: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1), Coordinate(profile3, 0.02, 0.02, 0.0, 0), Coordinate(profile3, 0.02, 0.02, 0.0, 1))
11723: stepName = "profile3.Lines2d.AddBy2Points"
11724: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.02, 0.0, 0), Coordinate(profile3, 0.02, 0.02, 0.0, 1), Coordinate(profile3, 0.0, 0.02, 0.0, 0), Coordinate(profile3, 0.0, 0.02, 0.0, 1))
11725: stepName = "profile3.Lines2d.AddBy2Points"
11726: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.02, 0.0, 0), Coordinate(profile3, 0.0, 0.02, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
11727: stepName = "profile3.Relations2d.AddKeypoint"
11728: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
11729: stepName = "profile3.Relations2d.AddKeypoint"
11730: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
11731: stepName = "profile3.Relations2d.AddKeypoint"
11732: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
11733: stepName = "profile3.Relations2d.AddKeypoint"
11734: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
11735: stepName = "profile3.Relations2d.AddFix"
11736: profile3.Relations2d.AddFix(line4)
11737: stepName = "profile3.Relations2d.AddFix"
11738: profile3.Relations2d.AddFix(line6)
11739: stepName = "profile3.End"
11740: validation8 = profile3.[End](1)
11741: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
11742: stepName = "profile3.Visible"
11743: profile3.Visible = False
11744: stepName = "helpers.BodyVolume"
11745: volume9 = BodyVolume(doc)
11746: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
11747: array249 = TypedArray("Profile", New Object() {profile3})
11748: model = doc.Models.AddFiniteExtrudedProtrusion(1, array249, PlaneSide(plane1, 2, 2), 0.005)
11749: stepName = "helpers.CheckFeature"
11750: CheckFeature(doc, model, volume9, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
11751: stepName = "model.ExtrudedProtrusions.Item"
11752: feature10 = model.ExtrudedProtrusions.Item(1)
11753: stepName = "helpers.BasePlane"
11754: plane11 = BasePlane(doc, "XY")
11755: stepName = "doc.ProfileSets.Add"
11756: ps12 = doc.ProfileSets.Add()
11757: stepName = "ps12.Profiles.Add"
11758: profile13 = ps12.Profiles.Add(plane11)
11759: stepName = "profile13.Lines2d.AddBy2Points"
11760: line14 = profile13.Lines2d.AddBy2Points(Coordinate(profile13, 0.03, 0.0, 0.0, 0), Coordinate(profile13, 0.03, 0.0, 0.0, 1), Coordinate(profile13, 0.05, 0.0, 0.0, 0), Coordinate(profile13, 0.05, 0.0, 0.0, 1))
11761: stepName = "profile13.Lines2d.AddBy2Points"
11762: line15 = profile13.Lines2d.AddBy2Points(Coordinate(profile13, 0.05, 0.0, 0.0, 0), Coordinate(profile13, 0.05, 0.0, 0.0, 1), Coordinate(profile13, 0.05, 0.02, 0.0, 0), Coordinate(profile13, 0.05, 0.02, 0.0, 1))
11763: stepName = "profile13.Lines2d.AddBy2Points"
11764: line16 = profile13.Lines2d.AddBy2Points(Coordinate(profile13, 0.05, 0.02, 0.0, 0), Coordinate(profile13, 0.05, 0.02, 0.0, 1), Coordinate(profile13, 0.03, 0.02, 0.0, 0), Coordinate(profile13, 0.03, 0.02, 0.0, 1))
11765: stepName = "profile13.Lines2d.AddBy2Points"
11766: line17 = profile13.Lines2d.AddBy2Points(Coordinate(profile13, 0.03, 0.02, 0.0, 0), Coordinate(profile13, 0.03, 0.02, 0.0, 1), Coordinate(profile13, 0.03, 0.0, 0.0, 0), Coordinate(profile13, 0.03, 0.0, 0.0, 1))
11767: stepName = "profile13.Relations2d.AddKeypoint"
11768: profile13.Relations2d.AddKeypoint(line14, 1, line15, 0)
11769: stepName = "profile13.Relations2d.AddKeypoint"
11770: profile13.Relations2d.AddKeypoint(line15, 1, line16, 0)
11771: stepName = "profile13.Relations2d.AddKeypoint"
11772: profile13.Relations2d.AddKeypoint(line16, 1, line17, 0)
11773: stepName = "profile13.Relations2d.AddKeypoint"
11774: profile13.Relations2d.AddKeypoint(line17, 1, line14, 0)
11775: stepName = "profile13.Relations2d.AddFix"
11776: profile13.Relations2d.AddFix(line14)
11777: stepName = "profile13.Relations2d.AddFix"
11778: profile13.Relations2d.AddFix(line16)
11779: stepName = "profile13.End"
11780: validation18 = profile13.[End](1)
11781: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
11782: stepName = "profile13.Visible"
11783: profile13.Visible = False
11784: stepName = "helpers.BodyVolume"
11785: volume20 = BodyVolume(doc)
11786: stepName = "model.ExtrudedProtrusions.AddFinite"
11787: feature19 = model.ExtrudedProtrusions.AddFinite(profile13, 1, PlaneSide(plane11, 2, 2), 0.015)
11788: stepName = "helpers.CheckFeature"
11789: CheckFeature(doc, feature19, volume20, "add", "model.ExtrudedProtrusions.AddFinite", False)
            Case "X06a"
11791: stepName = "helpers.BasePlane"
11792: plane1 = BasePlane(doc, "XY")
11793: stepName = "doc.ProfileSets.Add"
11794: ps2 = doc.ProfileSets.Add()
11795: stepName = "ps2.Profiles.Add"
11796: profile3 = ps2.Profiles.Add(plane1)
11797: stepName = "profile3.Lines2d.AddBy2Points"
11798: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.0, 0.0, 0), Coordinate(profile3, -0.01, 0.0, 0.0, 1), Coordinate(profile3, 0.01, 0.0, 0.0, 0), Coordinate(profile3, 0.01, 0.0, 0.0, 1))
11799: stepName = "profile3.Dimensions.Constraint"
11800: profile3.Dimensions.Constraint = False
11801: stepName = "profile3.Dimensions.AddLength"
11802: dimension5 = profile3.Dimensions.AddLength(line4)
11803: stepName = "profile3.Arcs2d.AddByCenterStartEnd"
11804: arc6 = profile3.Arcs2d.AddByCenterStartEnd(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.01, 0.0, 0.0, 0), Coordinate(profile3, 0.01, 0.0, 0.0, 1), Coordinate(profile3, -0.01, 0.0, 0.0, 0), Coordinate(profile3, -0.01, 0.0, 0.0, 1))
11805: stepName = "profile3.Dimensions.Constraint"
11806: profile3.Dimensions.Constraint = False
11807: stepName = "profile3.Dimensions.AddCircularDiameter"
11808: dimension7 = profile3.Dimensions.AddCircularDiameter(arc6)
11809: stepName = "profile3.Relations2d.AddKeypoint"
11810: profile3.Relations2d.AddKeypoint(line4, 1, arc6, 1)
11811: stepName = "profile3.Relations2d.AddFix"
11812: profile3.Relations2d.AddFix(line4)
11813: stepName = "profile3.End"
11814: validation8 = profile3.[End](12)
11815: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
11816: stepName = "profile3.Visible"
11817: profile3.Visible = False
11818: stepName = "helpers.BodyVolume"
11819: volume9 = BodyVolume(doc)
11820: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
11821: array250 = TypedArray("Profile", New Object() {profile3})
11822: model = doc.Models.AddFiniteExtrudedProtrusion(1, array250, PlaneSide(plane1, 2, 2), 0.005)
11823: stepName = "helpers.CheckFeature"
11824: CheckFeature(doc, model, volume9, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
11825: stepName = "model.ExtrudedProtrusions.Item"
11826: feature10 = model.ExtrudedProtrusions.Item(1)
            Case "X06b"
11828: stepName = "helpers.BasePlane"
11829: plane1 = BasePlane(doc, "XY")
11830: stepName = "doc.ProfileSets.Add"
11831: ps2 = doc.ProfileSets.Add()
11832: stepName = "ps2.Profiles.Add"
11833: profile3 = ps2.Profiles.Add(plane1)
11834: stepName = "profile3.Lines2d.AddBy2Points"
11835: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.0, 0.0, 0), Coordinate(profile3, -0.01, 0.0, 0.0, 1), Coordinate(profile3, 0.01, 0.0, 0.0, 0), Coordinate(profile3, 0.01, 0.0, 0.0, 1))
11836: stepName = "profile3.Dimensions.Constraint"
11837: profile3.Dimensions.Constraint = False
11838: stepName = "profile3.Dimensions.AddLength"
11839: dimension5 = profile3.Dimensions.AddLength(line4)
11840: stepName = "profile3.Arcs2d.AddByCenterStartEnd"
11841: arc6 = profile3.Arcs2d.AddByCenterStartEnd(Coordinate(profile3, -0.0, -0.0, 0.0, 0), Coordinate(profile3, -0.0, -0.0, 0.0, 1), Coordinate(profile3, 0.01, 0.0, 0.0, 0), Coordinate(profile3, 0.01, 0.0, 0.0, 1), Coordinate(profile3, -0.01, 0.0, 0.0, 0), Coordinate(profile3, -0.01, 0.0, 0.0, 1))
11842: stepName = "profile3.Dimensions.Constraint"
11843: profile3.Dimensions.Constraint = False
11844: stepName = "profile3.Dimensions.AddCircularDiameter"
11845: dimension7 = profile3.Dimensions.AddCircularDiameter(arc6)
11846: stepName = "profile3.Relations2d.AddKeypoint"
11847: profile3.Relations2d.AddKeypoint(line4, 1, arc6, 1)
11848: stepName = "profile3.Relations2d.AddFix"
11849: profile3.Relations2d.AddFix(line4)
11850: stepName = "profile3.End"
11851: validation8 = profile3.[End](12)
11852: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
11853: stepName = "profile3.Visible"
11854: profile3.Visible = False
11855: stepName = "helpers.BodyVolume"
11856: volume9 = BodyVolume(doc)
11857: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
11858: array251 = TypedArray("Profile", New Object() {profile3})
11859: model = doc.Models.AddFiniteExtrudedProtrusion(1, array251, PlaneSide(plane1, 2, 2), 0.005)
11860: stepName = "helpers.CheckFeature"
11861: CheckFeature(doc, model, volume9, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
11862: stepName = "model.ExtrudedProtrusions.Item"
11863: feature10 = model.ExtrudedProtrusions.Item(1)
            Case "X06c"
11865: stepName = "helpers.BasePlane"
11866: plane1 = BasePlane(doc, "XY")
11867: stepName = "doc.ProfileSets.Add"
11868: ps2 = doc.ProfileSets.Add()
11869: stepName = "ps2.Profiles.Add"
11870: profile3 = ps2.Profiles.Add(plane1)
11871: stepName = "profile3.Lines2d.AddBy2Points"
11872: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.005, 0.0, 0), Coordinate(profile3, -0.01, -0.005, 0.0, 1), Coordinate(profile3, 0.01, -0.005, 0.0, 0), Coordinate(profile3, 0.01, -0.005, 0.0, 1))
11873: stepName = "profile3.Dimensions.Constraint"
11874: profile3.Dimensions.Constraint = False
11875: stepName = "profile3.Dimensions.AddLength"
11876: dimension5 = profile3.Dimensions.AddLength(line4)
11877: stepName = "profile3.Arcs2d.AddByCenterStartEnd"
11878: arc6 = profile3.Arcs2d.AddByCenterStartEnd(Coordinate(profile3, 0.01, 0.0, 0.0, 0), Coordinate(profile3, 0.01, 0.0, 0.0, 1), Coordinate(profile3, 0.01, -0.005, 0.0, 0), Coordinate(profile3, 0.01, -0.005, 0.0, 1), Coordinate(profile3, 0.01, 0.005, 0.0, 0), Coordinate(profile3, 0.01, 0.005, 0.0, 1))
11879: stepName = "profile3.Dimensions.Constraint"
11880: profile3.Dimensions.Constraint = False
11881: stepName = "profile3.Dimensions.AddCircularDiameter"
11882: dimension7 = profile3.Dimensions.AddCircularDiameter(arc6)
11883: stepName = "profile3.Lines2d.AddBy2Points"
11884: line8 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.005, 0.0, 0), Coordinate(profile3, 0.01, 0.005, 0.0, 1), Coordinate(profile3, -0.01, 0.005, 0.0, 0), Coordinate(profile3, -0.01, 0.005, 0.0, 1))
11885: stepName = "profile3.Dimensions.Constraint"
11886: profile3.Dimensions.Constraint = False
11887: stepName = "profile3.Dimensions.AddLength"
11888: dimension9 = profile3.Dimensions.AddLength(line8)
11889: stepName = "profile3.Arcs2d.AddByCenterStartEnd"
11890: arc10 = profile3.Arcs2d.AddByCenterStartEnd(Coordinate(profile3, -0.01, 0.0, 0.0, 0), Coordinate(profile3, -0.01, 0.0, 0.0, 1), Coordinate(profile3, -0.01, 0.005, 0.0, 0), Coordinate(profile3, -0.01, 0.005, 0.0, 1), Coordinate(profile3, -0.01, -0.005, 0.0, 0), Coordinate(profile3, -0.01, -0.005, 0.0, 1))
11891: stepName = "profile3.Dimensions.Constraint"
11892: profile3.Dimensions.Constraint = False
11893: stepName = "profile3.Dimensions.AddCircularDiameter"
11894: dimension11 = profile3.Dimensions.AddCircularDiameter(arc10)
11895: stepName = "profile3.Relations2d.AddKeypoint"
11896: profile3.Relations2d.AddKeypoint(line4, 1, arc6, 1)
11897: stepName = "profile3.Relations2d.AddKeypoint"
11898: profile3.Relations2d.AddKeypoint(arc6, 2, line8, 0)
11899: stepName = "profile3.Relations2d.AddKeypoint"
11900: profile3.Relations2d.AddKeypoint(line8, 1, arc10, 1)
11901: stepName = "profile3.Relations2d.AddFix"
11902: profile3.Relations2d.AddFix(line4)
11903: stepName = "profile3.End"
11904: validation12 = profile3.[End](12)
11905: If CInt(validation12) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation12))
11906: stepName = "profile3.Visible"
11907: profile3.Visible = False
11908: stepName = "helpers.BodyVolume"
11909: volume13 = BodyVolume(doc)
11910: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
11911: array252 = TypedArray("Profile", New Object() {profile3})
11912: model = doc.Models.AddFiniteExtrudedProtrusion(1, array252, PlaneSide(plane1, 2, 2), 0.005)
11913: stepName = "helpers.CheckFeature"
11914: CheckFeature(doc, model, volume13, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
11915: stepName = "model.ExtrudedProtrusions.Item"
11916: feature14 = model.ExtrudedProtrusions.Item(1)
            Case "X07a"
11918: stepName = "helpers.BasePlane"
11919: plane1 = BasePlane(doc, "XY")
11920: stepName = "doc.ProfileSets.Add"
11921: ps2 = doc.ProfileSets.Add()
11922: stepName = "ps2.Profiles.Add"
11923: profile3 = ps2.Profiles.Add(plane1)
11924: stepName = "profile3.Lines2d.AddBy2Points"
11925: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
11926: stepName = "profile3.Lines2d.AddBy2Points"
11927: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
11928: stepName = "profile3.Lines2d.AddBy2Points"
11929: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
11930: stepName = "profile3.Lines2d.AddBy2Points"
11931: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
11932: stepName = "profile3.Relations2d.AddKeypoint"
11933: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
11934: stepName = "profile3.Relations2d.AddKeypoint"
11935: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
11936: stepName = "profile3.Relations2d.AddKeypoint"
11937: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
11938: stepName = "profile3.Relations2d.AddKeypoint"
11939: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
11940: stepName = "profile3.Relations2d.AddFix"
11941: profile3.Relations2d.AddFix(line4)
11942: stepName = "profile3.Relations2d.AddFix"
11943: profile3.Relations2d.AddFix(line6)
11944: stepName = "profile3.Dimensions.Constraint"
11945: profile3.Dimensions.Constraint = False
11946: stepName = "profile3.Dimensions.AddLength"
11947: dimension8 = profile3.Dimensions.AddLength(line4)
11948: stepName = "profile3.Dimensions.AddLength"
11949: dimension9 = profile3.Dimensions.AddLength(line5)
11950: stepName = "profile3.Lines2d.AddBy2Points"
11951: line10 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
11952: stepName = "profile3.ToggleConstruction"
11953: profile3.ToggleConstruction(line10)
11954: stepName = "profile3.Relations2d.AddFix"
11955: profile3.Relations2d.AddFix(line10)
11956: stepName = "profile3.Lines2d.AddBy2Points"
11957: line11 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
11958: stepName = "profile3.ToggleConstruction"
11959: profile3.ToggleConstruction(line11)
11960: stepName = "profile3.Relations2d.AddFix"
11961: profile3.Relations2d.AddFix(line11)
11962: stepName = "profile3.End"
11963: validation12 = profile3.[End](1)
11964: If CInt(validation12) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation12))
11965: stepName = "profile3.Visible"
11966: profile3.Visible = False
11967: stepName = "helpers.BodyVolume"
11968: volume13 = BodyVolume(doc)
11969: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
11970: array253 = TypedArray("Profile", New Object() {profile3})
11971: model = doc.Models.AddFiniteExtrudedProtrusion(1, array253, PlaneSide(plane1, 2, 2), 0.01)
11972: stepName = "helpers.CheckFeature"
11973: CheckFeature(doc, model, volume13, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
11974: stepName = "model.ExtrudedProtrusions.Item"
11975: feature14 = model.ExtrudedProtrusions.Item(1)
            Case "X07b"
11977: stepName = "helpers.BasePlane"
11978: plane1 = BasePlane(doc, "XY")
11979: stepName = "doc.ProfileSets.Add"
11980: ps2 = doc.ProfileSets.Add()
11981: stepName = "ps2.Profiles.Add"
11982: profile3 = ps2.Profiles.Add(plane1)
11983: stepName = "profile3.Lines2d.AddBy2Points"
11984: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
11985: stepName = "profile3.Lines2d.AddBy2Points"
11986: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
11987: stepName = "profile3.Lines2d.AddBy2Points"
11988: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
11989: stepName = "profile3.Lines2d.AddBy2Points"
11990: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
11991: stepName = "profile3.Relations2d.AddKeypoint"
11992: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
11993: stepName = "profile3.Relations2d.AddKeypoint"
11994: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
11995: stepName = "profile3.Relations2d.AddKeypoint"
11996: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
11997: stepName = "profile3.Relations2d.AddKeypoint"
11998: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
11999: stepName = "profile3.Relations2d.AddFix"
12000: profile3.Relations2d.AddFix(line4)
12001: stepName = "profile3.Relations2d.AddFix"
12002: profile3.Relations2d.AddFix(line6)
12003: stepName = "profile3.End"
12004: validation8 = profile3.[End](1)
12005: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
12006: stepName = "profile3.Visible"
12007: profile3.Visible = False
12008: stepName = "helpers.BodyVolume"
12009: volume9 = BodyVolume(doc)
12010: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
12011: array254 = TypedArray("Profile", New Object() {profile3})
12012: model = doc.Models.AddFiniteExtrudedProtrusion(1, array254, PlaneSide(plane1, 2, 2), 0.01)
12013: stepName = "helpers.CheckFeature"
12014: CheckFeature(doc, model, volume9, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
12015: stepName = "model.ExtrudedProtrusions.Item"
12016: feature10 = model.ExtrudedProtrusions.Item(1)
            Case "X08a"
12018: stepName = "helpers.BasePlane"
12019: plane1 = BasePlane(doc, "XY")
12020: stepName = "doc.ProfileSets.Add"
12021: ps2 = doc.ProfileSets.Add()
12022: stepName = "ps2.Profiles.Add"
12023: profile3 = ps2.Profiles.Add(plane1)
12024: stepName = "profile3.Lines2d.AddBy2Points"
12025: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
12026: stepName = "profile3.Dimensions.Constraint"
12027: profile3.Dimensions.Constraint = False
12028: stepName = "profile3.Dimensions.AddLength"
12029: dimension5 = profile3.Dimensions.AddLength(line4)
12030: stepName = "profile3.Lines2d.AddBy2Points"
12031: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.012, 0.0, 0), Coordinate(profile3, 0.01, 0.012, 0.0, 1))
12032: stepName = "profile3.Dimensions.Constraint"
12033: profile3.Dimensions.Constraint = False
12034: stepName = "profile3.Dimensions.AddLength"
12035: dimension7 = profile3.Dimensions.AddLength(line6)
12036: stepName = "profile3.Arcs2d.AddByCenterStartEnd"
12037: arc8 = profile3.Arcs2d.AddByCenterStartEnd(Coordinate(profile3, 0.007, 0.012, 0.0, 0), Coordinate(profile3, 0.007, 0.012, 0.0, 1), Coordinate(profile3, 0.01, 0.012, 0.0, 0), Coordinate(profile3, 0.01, 0.012, 0.0, 1), Coordinate(profile3, 0.007, 0.015, 0.0, 0), Coordinate(profile3, 0.007, 0.015, 0.0, 1))
12038: stepName = "profile3.Dimensions.Constraint"
12039: profile3.Dimensions.Constraint = False
12040: stepName = "profile3.Dimensions.AddCircularDiameter"
12041: dimension9 = profile3.Dimensions.AddCircularDiameter(arc8)
12042: stepName = "profile3.Lines2d.AddBy2Points"
12043: line10 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.007, 0.015, 0.0, 0), Coordinate(profile3, 0.007, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
12044: stepName = "profile3.Dimensions.Constraint"
12045: profile3.Dimensions.Constraint = False
12046: stepName = "profile3.Dimensions.AddLength"
12047: dimension11 = profile3.Dimensions.AddLength(line10)
12048: stepName = "profile3.Lines2d.AddBy2Points"
12049: line12 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
12050: stepName = "profile3.Dimensions.Constraint"
12051: profile3.Dimensions.Constraint = False
12052: stepName = "profile3.Dimensions.AddLength"
12053: dimension13 = profile3.Dimensions.AddLength(line12)
12054: stepName = "profile3.Relations2d.AddKeypoint"
12055: profile3.Relations2d.AddKeypoint(line4, 1, line6, 0)
12056: stepName = "profile3.Relations2d.AddKeypoint"
12057: profile3.Relations2d.AddKeypoint(line6, 1, arc8, 1)
12058: stepName = "profile3.Relations2d.AddKeypoint"
12059: profile3.Relations2d.AddKeypoint(arc8, 2, line10, 0)
12060: stepName = "profile3.Relations2d.AddKeypoint"
12061: profile3.Relations2d.AddKeypoint(line10, 1, line12, 0)
12062: stepName = "profile3.Relations2d.AddFix"
12063: profile3.Relations2d.AddFix(line4)
12064: stepName = "profile3.End"
12065: validation14 = profile3.[End](12)
12066: If CInt(validation14) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation14))
12067: stepName = "profile3.Visible"
12068: profile3.Visible = False
12069: stepName = "helpers.BodyVolume"
12070: volume15 = BodyVolume(doc)
12071: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
12072: array255 = TypedArray("Profile", New Object() {profile3})
12073: model = doc.Models.AddFiniteExtrudedProtrusion(1, array255, PlaneSide(plane1, 2, 2), 0.01)
12074: stepName = "helpers.CheckFeature"
12075: CheckFeature(doc, model, volume15, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
12076: stepName = "model.ExtrudedProtrusions.Item"
12077: feature16 = model.ExtrudedProtrusions.Item(1)
            Case "X08b"
12079: stepName = "helpers.BasePlane"
12080: plane1 = BasePlane(doc, "XY")
12081: stepName = "doc.ProfileSets.Add"
12082: ps2 = doc.ProfileSets.Add()
12083: stepName = "ps2.Profiles.Add"
12084: profile3 = ps2.Profiles.Add(plane1)
12085: stepName = "profile3.Lines2d.AddBy2Points"
12086: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
12087: stepName = "profile3.Dimensions.Constraint"
12088: profile3.Dimensions.Constraint = False
12089: stepName = "profile3.Dimensions.AddLength"
12090: dimension5 = profile3.Dimensions.AddLength(line4)
12091: stepName = "profile3.Lines2d.AddBy2Points"
12092: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.01, 0.0, 0), Coordinate(profile3, 0.01, 0.01, 0.0, 1))
12093: stepName = "profile3.Dimensions.Constraint"
12094: profile3.Dimensions.Constraint = False
12095: stepName = "profile3.Dimensions.AddLength"
12096: dimension7 = profile3.Dimensions.AddLength(line6)
12097: stepName = "profile3.Arcs2d.AddByCenterStartEnd"
12098: arc8 = profile3.Arcs2d.AddByCenterStartEnd(Coordinate(profile3, 0.005, 0.01, 0.0, 0), Coordinate(profile3, 0.005, 0.01, 0.0, 1), Coordinate(profile3, 0.01, 0.01, 0.0, 0), Coordinate(profile3, 0.01, 0.01, 0.0, 1), Coordinate(profile3, 0.005, 0.015, 0.0, 0), Coordinate(profile3, 0.005, 0.015, 0.0, 1))
12099: stepName = "profile3.Dimensions.Constraint"
12100: profile3.Dimensions.Constraint = False
12101: stepName = "profile3.Dimensions.AddCircularDiameter"
12102: dimension9 = profile3.Dimensions.AddCircularDiameter(arc8)
12103: stepName = "profile3.Lines2d.AddBy2Points"
12104: line10 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.005, 0.015, 0.0, 0), Coordinate(profile3, 0.005, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
12105: stepName = "profile3.Dimensions.Constraint"
12106: profile3.Dimensions.Constraint = False
12107: stepName = "profile3.Dimensions.AddLength"
12108: dimension11 = profile3.Dimensions.AddLength(line10)
12109: stepName = "profile3.Lines2d.AddBy2Points"
12110: line12 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
12111: stepName = "profile3.Dimensions.Constraint"
12112: profile3.Dimensions.Constraint = False
12113: stepName = "profile3.Dimensions.AddLength"
12114: dimension13 = profile3.Dimensions.AddLength(line12)
12115: stepName = "profile3.Relations2d.AddKeypoint"
12116: profile3.Relations2d.AddKeypoint(line4, 1, line6, 0)
12117: stepName = "profile3.Relations2d.AddKeypoint"
12118: profile3.Relations2d.AddKeypoint(line6, 1, arc8, 1)
12119: stepName = "profile3.Relations2d.AddKeypoint"
12120: profile3.Relations2d.AddKeypoint(arc8, 2, line10, 0)
12121: stepName = "profile3.Relations2d.AddKeypoint"
12122: profile3.Relations2d.AddKeypoint(line10, 1, line12, 0)
12123: stepName = "profile3.Relations2d.AddFix"
12124: profile3.Relations2d.AddFix(line4)
12125: stepName = "profile3.End"
12126: validation14 = profile3.[End](12)
12127: If CInt(validation14) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation14))
12128: stepName = "profile3.Visible"
12129: profile3.Visible = False
12130: stepName = "helpers.BodyVolume"
12131: volume15 = BodyVolume(doc)
12132: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
12133: array256 = TypedArray("Profile", New Object() {profile3})
12134: model = doc.Models.AddFiniteExtrudedProtrusion(1, array256, PlaneSide(plane1, 2, 2), 0.01)
12135: stepName = "helpers.CheckFeature"
12136: CheckFeature(doc, model, volume15, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
12137: stepName = "model.ExtrudedProtrusions.Item"
12138: feature16 = model.ExtrudedProtrusions.Item(1)
            Case "X09a"
12140: stepName = "helpers.BasePlane"
12141: plane1 = BasePlane(doc, "XY")
12142: stepName = "doc.ProfileSets.Add"
12143: ps2 = doc.ProfileSets.Add()
12144: stepName = "ps2.Profiles.Add"
12145: profile3 = ps2.Profiles.Add(plane1)
12146: stepName = "profile3.BSplineCurves2d.AddByPointsWithCloseOption"
12147: array257 = TypedArray("Double", New Object() {Coordinate(profile3, -0.02, 0.0, 0.0, 0), Coordinate(profile3, -0.02, 0.0, 0.0, 1), Coordinate(profile3, 0.0, -0.01, 0.0, 0), Coordinate(profile3, 0.0, -0.01, 0.0, 1), Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1), Coordinate(profile3, 0.0, 0.01, 0.0, 0), Coordinate(profile3, 0.0, 0.01, 0.0, 1)})
12148: spline4 = profile3.BSplineCurves2d.AddByPointsWithCloseOption(4, 4, array257, True)
12149: stepName = "profile3.End"
12150: validation5 = profile3.[End](12)
12151: If CInt(validation5) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation5))
12152: stepName = "profile3.Visible"
12153: profile3.Visible = False
12154: stepName = "helpers.BodyVolume"
12155: volume6 = BodyVolume(doc)
12156: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
12157: array258 = TypedArray("Profile", New Object() {profile3})
12158: model = doc.Models.AddFiniteExtrudedProtrusion(1, array258, PlaneSide(plane1, 2, 2), 0.005)
12159: stepName = "helpers.CheckFeature"
12160: CheckFeature(doc, model, volume6, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
12161: stepName = "model.ExtrudedProtrusions.Item"
12162: feature7 = model.ExtrudedProtrusions.Item(1)
            Case "X10a"
12164: stepName = "helpers.BasePlane"
12165: plane1 = BasePlane(doc, "XY")
12166: stepName = "doc.ProfileSets.Add"
12167: ps2 = doc.ProfileSets.Add()
12168: stepName = "ps2.Profiles.Add"
12169: profile3 = ps2.Profiles.Add(plane1)
12170: stepName = "profile3.Circles2d.AddByCenterRadius"
12171: circle4 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.01, 0.0, 0.0, 0), Coordinate(profile3, 0.01, 0.0, 0.0, 1), 0.001)
12172: stepName = "profile3.Relations2d.AddFix"
12173: profile3.Relations2d.AddFix(circle4)
12174: stepName = "profile3.Dimensions.Constraint"
12175: profile3.Dimensions.Constraint = False
12176: stepName = "profile3.Dimensions.AddCircularDiameter"
12177: dimension5 = profile3.Dimensions.AddCircularDiameter(circle4)
12178: stepName = "profile3.Lines2d.AddBy2Points"
12179: axisline6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.0, 0.1, 0.0, 0), Coordinate(profile3, 0.0, 0.1, 0.0, 1))
12180: stepName = "profile3.SetAxisOfRevolution"
12181: axis7 = profile3.SetAxisOfRevolution(axisline6)
12182: stepName = "profile3.End"
12183: validation8 = profile3.[End](12)
12184: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
12185: stepName = "profile3.Visible"
12186: profile3.Visible = False
12187: stepName = "helpers.BodyVolume"
12188: volume9 = BodyVolume(doc)
12189: stepName = "doc.Models.AddFiniteBaseHelix"
12190: array259 = TypedArray("Profile", New Object() {profile3})
12191: model = doc.Models.AddFiniteBaseHelix(axis7, ApiConstant("FeaturePropertyConstants", "igStart"), 1, array259, ApiConstant("FeaturePropertyConstants", "igLeft"), 0.02, 0.005, 4, ApiConstant("FeaturePropertyConstants", "igRight"))
12192: stepName = "helpers.CheckFeature"
12193: CheckFeature(doc, model, volume9, "add", "doc.Models.AddFiniteBaseHelix", True)
            Case "X10b"
12195: stepName = "helpers.BasePlane"
12196: plane1 = BasePlane(doc, "XY")
12197: stepName = "doc.ProfileSets.Add"
12198: ps2 = doc.ProfileSets.Add()
12199: stepName = "ps2.Profiles.Add"
12200: profile3 = ps2.Profiles.Add(plane1)
12201: stepName = "profile3.Circles2d.AddByCenterRadius"
12202: circle4 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.01, 0.0, 0.0, 0), Coordinate(profile3, 0.01, 0.0, 0.0, 1), 0.001)
12203: stepName = "profile3.Relations2d.AddFix"
12204: profile3.Relations2d.AddFix(circle4)
12205: stepName = "profile3.Dimensions.Constraint"
12206: profile3.Dimensions.Constraint = False
12207: stepName = "profile3.Dimensions.AddCircularDiameter"
12208: dimension5 = profile3.Dimensions.AddCircularDiameter(circle4)
12209: stepName = "profile3.Lines2d.AddBy2Points"
12210: axisline6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.0, 0.1, 0.0, 0), Coordinate(profile3, 0.0, 0.1, 0.0, 1))
12211: stepName = "profile3.SetAxisOfRevolution"
12212: axis7 = profile3.SetAxisOfRevolution(axisline6)
12213: stepName = "profile3.End"
12214: validation8 = profile3.[End](12)
12215: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
12216: stepName = "profile3.Visible"
12217: profile3.Visible = False
12218: stepName = "helpers.BodyVolume"
12219: volume9 = BodyVolume(doc)
12220: stepName = "doc.Models.AddFiniteBaseHelix"
12221: array260 = TypedArray("Profile", New Object() {profile3})
12222: model = doc.Models.AddFiniteBaseHelix(axis7, ApiConstant("FeaturePropertyConstants", "igEnd"), 1, array260, ApiConstant("FeaturePropertyConstants", "igLeft"), 0.02, 0.005, 4, ApiConstant("FeaturePropertyConstants", "igRight"))
12223: stepName = "helpers.CheckFeature"
12224: CheckFeature(doc, model, volume9, "add", "doc.Models.AddFiniteBaseHelix", True)
            Case "X10c"
12226: stepName = "helpers.BasePlane"
12227: plane1 = BasePlane(doc, "XY")
12228: stepName = "doc.ProfileSets.Add"
12229: ps2 = doc.ProfileSets.Add()
12230: stepName = "ps2.Profiles.Add"
12231: profile3 = ps2.Profiles.Add(plane1)
12232: stepName = "profile3.Circles2d.AddByCenterRadius"
12233: circle4 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.01, 0.0, 0.0, 0), Coordinate(profile3, 0.01, 0.0, 0.0, 1), 0.001)
12234: stepName = "profile3.Relations2d.AddFix"
12235: profile3.Relations2d.AddFix(circle4)
12236: stepName = "profile3.Dimensions.Constraint"
12237: profile3.Dimensions.Constraint = False
12238: stepName = "profile3.Dimensions.AddCircularDiameter"
12239: dimension5 = profile3.Dimensions.AddCircularDiameter(circle4)
12240: stepName = "profile3.Lines2d.AddBy2Points"
12241: axisline6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.0, 0.1, 0.0, 0), Coordinate(profile3, 0.0, 0.1, 0.0, 1))
12242: stepName = "profile3.SetAxisOfRevolution"
12243: axis7 = profile3.SetAxisOfRevolution(axisline6)
12244: stepName = "profile3.End"
12245: validation8 = profile3.[End](12)
12246: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
12247: stepName = "profile3.Visible"
12248: profile3.Visible = False
12249: stepName = "helpers.BodyVolume"
12250: volume9 = BodyVolume(doc)
12251: stepName = "doc.Models.AddFiniteBaseHelix"
12252: array261 = TypedArray("Profile", New Object() {profile3})
12253: model = doc.Models.AddFiniteBaseHelix(axis7, ApiConstant("FeaturePropertyConstants", "igStart"), 1, array261, ApiConstant("FeaturePropertyConstants", "igLeft"), 0.02, 0.005, 4, ApiConstant("FeaturePropertyConstants", "igLeft"))
12254: stepName = "helpers.CheckFeature"
12255: CheckFeature(doc, model, volume9, "add", "doc.Models.AddFiniteBaseHelix", True)
            Case "X10d"
12257: stepName = "helpers.BasePlane"
12258: plane1 = BasePlane(doc, "XY")
12259: stepName = "doc.ProfileSets.Add"
12260: ps2 = doc.ProfileSets.Add()
12261: stepName = "ps2.Profiles.Add"
12262: profile3 = ps2.Profiles.Add(plane1)
12263: stepName = "profile3.Circles2d.AddByCenterRadius"
12264: circle4 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.01, 0.0, 0.0, 0), Coordinate(profile3, 0.01, 0.0, 0.0, 1), 0.001)
12265: stepName = "profile3.Relations2d.AddFix"
12266: profile3.Relations2d.AddFix(circle4)
12267: stepName = "profile3.Dimensions.Constraint"
12268: profile3.Dimensions.Constraint = False
12269: stepName = "profile3.Dimensions.AddCircularDiameter"
12270: dimension5 = profile3.Dimensions.AddCircularDiameter(circle4)
12271: stepName = "profile3.Lines2d.AddBy2Points"
12272: axisline6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.0, 0.1, 0.0, 0), Coordinate(profile3, 0.0, 0.1, 0.0, 1))
12273: stepName = "profile3.SetAxisOfRevolution"
12274: axis7 = profile3.SetAxisOfRevolution(axisline6)
12275: stepName = "profile3.End"
12276: validation8 = profile3.[End](12)
12277: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
12278: stepName = "profile3.Visible"
12279: profile3.Visible = False
12280: stepName = "helpers.BodyVolume"
12281: volume9 = BodyVolume(doc)
12282: stepName = "doc.Models.AddFiniteBaseHelix"
12283: array262 = TypedArray("Profile", New Object() {profile3})
12284: model = doc.Models.AddFiniteBaseHelix(axis7, ApiConstant("FeaturePropertyConstants", "igStart"), 1, array262, ApiConstant("FeaturePropertyConstants", "igLeft"), 0.02, 0.005, 4, ApiConstant("FeaturePropertyConstants", "igRight"))
12285: stepName = "helpers.CheckFeature"
12286: CheckFeature(doc, model, volume9, "add", "doc.Models.AddFiniteBaseHelix", True)
            Case "X10e"
12288: stepName = "helpers.BasePlane"
12289: plane1 = BasePlane(doc, "XY")
12290: stepName = "doc.ProfileSets.Add"
12291: ps2 = doc.ProfileSets.Add()
12292: stepName = "ps2.Profiles.Add"
12293: profile3 = ps2.Profiles.Add(plane1)
12294: stepName = "profile3.Circles2d.AddByCenterRadius"
12295: circle4 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.01, 0.0, 0.0, 0), Coordinate(profile3, 0.01, 0.0, 0.0, 1), 0.001)
12296: stepName = "profile3.Relations2d.AddFix"
12297: profile3.Relations2d.AddFix(circle4)
12298: stepName = "profile3.Dimensions.Constraint"
12299: profile3.Dimensions.Constraint = False
12300: stepName = "profile3.Dimensions.AddCircularDiameter"
12301: dimension5 = profile3.Dimensions.AddCircularDiameter(circle4)
12302: stepName = "profile3.Lines2d.AddBy2Points"
12303: axisline6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.0, 0.1, 0.0, 0), Coordinate(profile3, 0.0, 0.1, 0.0, 1))
12304: stepName = "profile3.SetAxisOfRevolution"
12305: axis7 = profile3.SetAxisOfRevolution(axisline6)
12306: stepName = "profile3.End"
12307: validation8 = profile3.[End](12)
12308: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
12309: stepName = "profile3.Visible"
12310: profile3.Visible = False
12311: stepName = "helpers.BodyVolume"
12312: volume9 = BodyVolume(doc)
12313: stepName = "doc.Models.AddFiniteBaseHelix"
12314: array263 = TypedArray("Profile", New Object() {profile3})
12315: model = doc.Models.AddFiniteBaseHelix(axis7, ApiConstant("FeaturePropertyConstants", "igStart"), 1, array263, ApiConstant("FeaturePropertyConstants", "igLeft"), 0.02, 0.005, 4.0, ApiConstant("FeaturePropertyConstants", "igRight"))
12316: stepName = "helpers.CheckFeature"
12317: CheckFeature(doc, model, volume9, "add", "doc.Models.AddFiniteBaseHelix", True)
            Case "X10f"
12319: stepName = "helpers.BasePlane"
12320: plane1 = BasePlane(doc, "XY")
12321: stepName = "doc.ProfileSets.Add"
12322: ps2 = doc.ProfileSets.Add()
12323: stepName = "ps2.Profiles.Add"
12324: profile3 = ps2.Profiles.Add(plane1)
12325: stepName = "profile3.Circles2d.AddByCenterRadius"
12326: circle4 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.01, 0.0, 0.0, 0), Coordinate(profile3, 0.01, 0.0, 0.0, 1), 0.001)
12327: stepName = "profile3.Relations2d.AddFix"
12328: profile3.Relations2d.AddFix(circle4)
12329: stepName = "profile3.Dimensions.Constraint"
12330: profile3.Dimensions.Constraint = False
12331: stepName = "profile3.Dimensions.AddCircularDiameter"
12332: dimension5 = profile3.Dimensions.AddCircularDiameter(circle4)
12333: stepName = "profile3.End"
12334: validation6 = profile3.[End](12)
12335: If CInt(validation6) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation6))
12336: stepName = "profile3.Visible"
12337: profile3.Visible = False
12338: stepName = "helpers.BodyVolume"
12339: volume7 = BodyVolume(doc)
12340: stepName = "helpers.SpiralCoil"
12341: model = SpiralCoil(doc, profile3, "Y", 0.01, 0.0, 0.0, 0.005, 4.0, True)
12342: stepName = "helpers.CheckFeature"
12343: CheckFeature(doc, model, volume7, "add", "doc.Constructions.HelicalCurves.AddSpiralCurve", True)
            Case "X10g"
12345: stepName = "helpers.BasePlane"
12346: plane1 = BasePlane(doc, "XY")
12347: stepName = "doc.ProfileSets.Add"
12348: ps2 = doc.ProfileSets.Add()
12349: stepName = "ps2.Profiles.Add"
12350: profile3 = ps2.Profiles.Add(plane1)
12351: stepName = "profile3.Circles2d.AddByCenterRadius"
12352: circle4 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.008, -0.006, 0.0, 0), Coordinate(profile3, 0.008, -0.006, 0.0, 1), 0.001)
12353: stepName = "profile3.Relations2d.AddFix"
12354: profile3.Relations2d.AddFix(circle4)
12355: stepName = "profile3.Dimensions.Constraint"
12356: profile3.Dimensions.Constraint = False
12357: stepName = "profile3.Dimensions.AddCircularDiameter"
12358: dimension5 = profile3.Dimensions.AddCircularDiameter(circle4)
12359: stepName = "profile3.Lines2d.AddBy2Points"
12360: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.04, 0.0, 0), Coordinate(profile3, 0.03, 0.04, 0.0, 1))
12361: stepName = "profile3.ToggleConstruction"
12362: profile3.ToggleConstruction(line6)
12363: stepName = "profile3.Relations2d.AddFix"
12364: profile3.Relations2d.AddFix(line6)
12365: stepName = "profile3.SetAxisOfRevolution"
12366: axis7 = profile3.SetAxisOfRevolution(line6)
12367: stepName = "profile3.End"
12368: validation8 = profile3.[End](1)
12369: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
12370: stepName = "profile3.Visible"
12371: profile3.Visible = False
12372: stepName = "helpers.BodyVolume"
12373: volume9 = BodyVolume(doc)
12374: stepName = "doc.Models.AddFiniteBaseHelix"
12375: array264 = TypedArray("Profile", New Object() {profile3})
12376: model = doc.Models.AddFiniteBaseHelix(axis7, ApiConstant("FeaturePropertyConstants", "igStart"), 1, array264, ApiConstant("FeaturePropertyConstants", "igLeft"), 0.02, 0.005, 4, ApiConstant("FeaturePropertyConstants", "igRight"))
12377: stepName = "helpers.CheckFeature"
12378: CheckFeature(doc, model, volume9, "add", "doc.Models.AddFiniteBaseHelix", True)
            Case "X11a"
12380: stepName = "helpers.BasePlane"
12381: plane1 = BasePlane(doc, "XY")
12382: stepName = "doc.ProfileSets.Add"
12383: ps2 = doc.ProfileSets.Add()
12384: stepName = "ps2.Profiles.Add"
12385: profile3 = ps2.Profiles.Add(plane1)
12386: stepName = "profile3.Lines2d.AddBy2Points"
12387: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.0, 0.0, 0), Coordinate(profile3, -0.01, 0.0, 0.0, 1), Coordinate(profile3, 0.01, 0.0, 0.0, 0), Coordinate(profile3, 0.01, 0.0, 0.0, 1))
12388: stepName = "profile3.Dimensions.Constraint"
12389: profile3.Dimensions.Constraint = False
12390: stepName = "profile3.Dimensions.AddLength"
12391: dimension5 = profile3.Dimensions.AddLength(line4)
12392: stepName = "profile3.Arcs2d.AddByCenterStartEnd"
12393: arc6 = profile3.Arcs2d.AddByCenterStartEnd(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.01, 0.0, 0.0, 0), Coordinate(profile3, 0.01, 0.0, 0.0, 1), Coordinate(profile3, -0.01, 0.0, 0.0, 0), Coordinate(profile3, -0.01, 0.0, 0.0, 1))
12394: stepName = "profile3.Dimensions.Constraint"
12395: profile3.Dimensions.Constraint = False
12396: stepName = "profile3.Dimensions.AddCircularDiameter"
12397: dimension7 = profile3.Dimensions.AddCircularDiameter(arc6)
12398: stepName = "profile3.Relations2d.AddKeypoint"
12399: profile3.Relations2d.AddKeypoint(line4, 1, arc6, 1)
12400: stepName = "profile3.Relations2d.AddFix"
12401: profile3.Relations2d.AddFix(line4)
12402: stepName = "profile3.End"
12403: validation8 = profile3.[End](12)
12404: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
12405: stepName = "profile3.Visible"
12406: profile3.Visible = False
12407: stepName = "helpers.BodyVolume"
12408: volume9 = BodyVolume(doc)
12409: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
12410: array265 = TypedArray("Profile", New Object() {profile3})
12411: model = doc.Models.AddFiniteExtrudedProtrusion(1, array265, PlaneSide(plane1, 2, 2), 0.03)
12412: stepName = "helpers.CheckFeature"
12413: CheckFeature(doc, model, volume9, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
12414: stepName = "model.ExtrudedProtrusions.Item"
12415: feature10 = model.ExtrudedProtrusions.Item(1)
12416: stepName = "helpers.BasePlane"
12417: plane11 = BasePlane(doc, "XZ")
12418: stepName = "doc.RefPlanes.AddParallelByDistance"
12419: plane12 = doc.RefPlanes.AddParallelByDistance(plane11, 0.03, PlaneSide(plane11, 1, 2))
12420: stepName = "doc.ProfileSets.Add"
12421: ps13 = doc.ProfileSets.Add()
12422: stepName = "ps13.Profiles.Add"
12423: profile14 = ps13.Profiles.Add(plane12)
12424: stepName = "profile14.Lines2d.AddBy2Points"
12425: line15 = profile14.Lines2d.AddBy2Points(Coordinate(profile14, -0.003, 0.03, 0.012, 0), Coordinate(profile14, -0.003, 0.03, 0.012, 1), Coordinate(profile14, 0.003, 0.03, 0.012, 0), Coordinate(profile14, 0.003, 0.03, 0.012, 1))
12426: stepName = "profile14.Lines2d.AddBy2Points"
12427: line16 = profile14.Lines2d.AddBy2Points(Coordinate(profile14, 0.003, 0.03, 0.012, 0), Coordinate(profile14, 0.003, 0.03, 0.012, 1), Coordinate(profile14, 0.003, 0.03, 0.018, 0), Coordinate(profile14, 0.003, 0.03, 0.018, 1))
12428: stepName = "profile14.Lines2d.AddBy2Points"
12429: line17 = profile14.Lines2d.AddBy2Points(Coordinate(profile14, 0.003, 0.03, 0.018, 0), Coordinate(profile14, 0.003, 0.03, 0.018, 1), Coordinate(profile14, -0.003, 0.03, 0.018, 0), Coordinate(profile14, -0.003, 0.03, 0.018, 1))
12430: stepName = "profile14.Lines2d.AddBy2Points"
12431: line18 = profile14.Lines2d.AddBy2Points(Coordinate(profile14, -0.003, 0.03, 0.018, 0), Coordinate(profile14, -0.003, 0.03, 0.018, 1), Coordinate(profile14, -0.003, 0.03, 0.012, 0), Coordinate(profile14, -0.003, 0.03, 0.012, 1))
12432: stepName = "profile14.Relations2d.AddKeypoint"
12433: profile14.Relations2d.AddKeypoint(line15, 1, line16, 0)
12434: stepName = "profile14.Relations2d.AddKeypoint"
12435: profile14.Relations2d.AddKeypoint(line16, 1, line17, 0)
12436: stepName = "profile14.Relations2d.AddKeypoint"
12437: profile14.Relations2d.AddKeypoint(line17, 1, line18, 0)
12438: stepName = "profile14.Relations2d.AddKeypoint"
12439: profile14.Relations2d.AddKeypoint(line18, 1, line15, 0)
12440: stepName = "profile14.Relations2d.AddFix"
12441: profile14.Relations2d.AddFix(line15)
12442: stepName = "profile14.Relations2d.AddFix"
12443: profile14.Relations2d.AddFix(line17)
12444: stepName = "profile14.Dimensions.Constraint"
12445: profile14.Dimensions.Constraint = False
12446: stepName = "profile14.Dimensions.AddLength"
12447: dimension19 = profile14.Dimensions.AddLength(line15)
12448: stepName = "profile14.Dimensions.AddLength"
12449: dimension20 = profile14.Dimensions.AddLength(line16)
12450: stepName = "profile14.End"
12451: validation21 = profile14.[End](12)
12452: If CInt(validation21) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation21))
12453: stepName = "profile14.Visible"
12454: profile14.Visible = False
12455: stepName = "helpers.FaceAt"
12456: face23 = FaceAt(model, 0.0, 0.01, 0.015, 0, 1, 0)
12457: stepName = "helpers.FromToFace"
12458: feature22 = FromToFace(model, "ExtrudedProtrusions", profile14, plane12, face23, PlaneSide(plane12, 1, 1))
            Case "X11b"
12460: stepName = "helpers.BasePlane"
12461: plane1 = BasePlane(doc, "XY")
12462: stepName = "doc.ProfileSets.Add"
12463: ps2 = doc.ProfileSets.Add()
12464: stepName = "ps2.Profiles.Add"
12465: profile3 = ps2.Profiles.Add(plane1)
12466: stepName = "profile3.Lines2d.AddBy2Points"
12467: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.0, 0.0, 0), Coordinate(profile3, -0.01, 0.0, 0.0, 1), Coordinate(profile3, 0.01, 0.0, 0.0, 0), Coordinate(profile3, 0.01, 0.0, 0.0, 1))
12468: stepName = "profile3.Dimensions.Constraint"
12469: profile3.Dimensions.Constraint = False
12470: stepName = "profile3.Dimensions.AddLength"
12471: dimension5 = profile3.Dimensions.AddLength(line4)
12472: stepName = "profile3.Arcs2d.AddByCenterStartEnd"
12473: arc6 = profile3.Arcs2d.AddByCenterStartEnd(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.01, 0.0, 0.0, 0), Coordinate(profile3, 0.01, 0.0, 0.0, 1), Coordinate(profile3, -0.01, 0.0, 0.0, 0), Coordinate(profile3, -0.01, 0.0, 0.0, 1))
12474: stepName = "profile3.Dimensions.Constraint"
12475: profile3.Dimensions.Constraint = False
12476: stepName = "profile3.Dimensions.AddCircularDiameter"
12477: dimension7 = profile3.Dimensions.AddCircularDiameter(arc6)
12478: stepName = "profile3.Relations2d.AddKeypoint"
12479: profile3.Relations2d.AddKeypoint(line4, 1, arc6, 1)
12480: stepName = "profile3.Relations2d.AddFix"
12481: profile3.Relations2d.AddFix(line4)
12482: stepName = "profile3.End"
12483: validation8 = profile3.[End](12)
12484: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
12485: stepName = "profile3.Visible"
12486: profile3.Visible = False
12487: stepName = "helpers.BodyVolume"
12488: volume9 = BodyVolume(doc)
12489: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
12490: array266 = TypedArray("Profile", New Object() {profile3})
12491: model = doc.Models.AddFiniteExtrudedProtrusion(1, array266, PlaneSide(plane1, 2, 2), 0.03)
12492: stepName = "helpers.CheckFeature"
12493: CheckFeature(doc, model, volume9, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
12494: stepName = "model.ExtrudedProtrusions.Item"
12495: feature10 = model.ExtrudedProtrusions.Item(1)
12496: stepName = "helpers.BasePlane"
12497: plane11 = BasePlane(doc, "XZ")
12498: stepName = "doc.RefPlanes.AddParallelByDistance"
12499: plane12 = doc.RefPlanes.AddParallelByDistance(plane11, 0.03, PlaneSide(plane11, 1, 2))
12500: stepName = "doc.ProfileSets.Add"
12501: ps13 = doc.ProfileSets.Add()
12502: stepName = "ps13.Profiles.Add"
12503: profile14 = ps13.Profiles.Add(plane12)
12504: stepName = "profile14.Lines2d.AddBy2Points"
12505: line15 = profile14.Lines2d.AddBy2Points(Coordinate(profile14, -0.003, 0.03, 0.012, 0), Coordinate(profile14, -0.003, 0.03, 0.012, 1), Coordinate(profile14, 0.003, 0.03, 0.012, 0), Coordinate(profile14, 0.003, 0.03, 0.012, 1))
12506: stepName = "profile14.Lines2d.AddBy2Points"
12507: line16 = profile14.Lines2d.AddBy2Points(Coordinate(profile14, 0.003, 0.03, 0.012, 0), Coordinate(profile14, 0.003, 0.03, 0.012, 1), Coordinate(profile14, 0.003, 0.03, 0.018, 0), Coordinate(profile14, 0.003, 0.03, 0.018, 1))
12508: stepName = "profile14.Lines2d.AddBy2Points"
12509: line17 = profile14.Lines2d.AddBy2Points(Coordinate(profile14, 0.003, 0.03, 0.018, 0), Coordinate(profile14, 0.003, 0.03, 0.018, 1), Coordinate(profile14, -0.003, 0.03, 0.018, 0), Coordinate(profile14, -0.003, 0.03, 0.018, 1))
12510: stepName = "profile14.Lines2d.AddBy2Points"
12511: line18 = profile14.Lines2d.AddBy2Points(Coordinate(profile14, -0.003, 0.03, 0.018, 0), Coordinate(profile14, -0.003, 0.03, 0.018, 1), Coordinate(profile14, -0.003, 0.03, 0.012, 0), Coordinate(profile14, -0.003, 0.03, 0.012, 1))
12512: stepName = "profile14.Relations2d.AddKeypoint"
12513: profile14.Relations2d.AddKeypoint(line15, 1, line16, 0)
12514: stepName = "profile14.Relations2d.AddKeypoint"
12515: profile14.Relations2d.AddKeypoint(line16, 1, line17, 0)
12516: stepName = "profile14.Relations2d.AddKeypoint"
12517: profile14.Relations2d.AddKeypoint(line17, 1, line18, 0)
12518: stepName = "profile14.Relations2d.AddKeypoint"
12519: profile14.Relations2d.AddKeypoint(line18, 1, line15, 0)
12520: stepName = "profile14.Relations2d.AddFix"
12521: profile14.Relations2d.AddFix(line15)
12522: stepName = "profile14.Relations2d.AddFix"
12523: profile14.Relations2d.AddFix(line17)
12524: stepName = "profile14.Dimensions.Constraint"
12525: profile14.Dimensions.Constraint = False
12526: stepName = "profile14.Dimensions.AddLength"
12527: dimension19 = profile14.Dimensions.AddLength(line15)
12528: stepName = "profile14.Dimensions.AddLength"
12529: dimension20 = profile14.Dimensions.AddLength(line16)
12530: stepName = "profile14.End"
12531: validation21 = profile14.[End](12)
12532: If CInt(validation21) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation21))
12533: stepName = "profile14.Visible"
12534: profile14.Visible = False
12535: stepName = "helpers.FaceAt"
12536: face23 = FaceAt(model, 0.0, 0.0, 0.015, 0, -1, 0)
12537: stepName = "helpers.FromToFace"
12538: feature22 = FromToFace(model, "ExtrudedProtrusions", profile14, plane12, face23, PlaneSide(plane12, 1, 1))
            Case "X12a"
12540: stepName = "helpers.BasePlane"
12541: plane1 = BasePlane(doc, "XY")
12542: stepName = "doc.ProfileSets.Add"
12543: ps2 = doc.ProfileSets.Add()
12544: stepName = "ps2.Profiles.Add"
12545: profile3 = ps2.Profiles.Add(plane1)
12546: stepName = "profile3.Lines2d.AddBy2Points"
12547: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.03, -0.02, 0.0, 0), Coordinate(profile3, -0.03, -0.02, 0.0, 1), Coordinate(profile3, 0.03, -0.02, 0.0, 0), Coordinate(profile3, 0.03, -0.02, 0.0, 1))
12548: stepName = "profile3.Lines2d.AddBy2Points"
12549: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, -0.02, 0.0, 0), Coordinate(profile3, 0.03, -0.02, 0.0, 1), Coordinate(profile3, 0.03, 0.02, 0.0, 0), Coordinate(profile3, 0.03, 0.02, 0.0, 1))
12550: stepName = "profile3.Lines2d.AddBy2Points"
12551: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.02, 0.0, 0), Coordinate(profile3, 0.03, 0.02, 0.0, 1), Coordinate(profile3, -0.03, 0.02, 0.0, 0), Coordinate(profile3, -0.03, 0.02, 0.0, 1))
12552: stepName = "profile3.Lines2d.AddBy2Points"
12553: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.03, 0.02, 0.0, 0), Coordinate(profile3, -0.03, 0.02, 0.0, 1), Coordinate(profile3, -0.03, -0.02, 0.0, 0), Coordinate(profile3, -0.03, -0.02, 0.0, 1))
12554: stepName = "profile3.Relations2d.AddKeypoint"
12555: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
12556: stepName = "profile3.Relations2d.AddKeypoint"
12557: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
12558: stepName = "profile3.Relations2d.AddKeypoint"
12559: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
12560: stepName = "profile3.Relations2d.AddKeypoint"
12561: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
12562: stepName = "profile3.Relations2d.AddFix"
12563: profile3.Relations2d.AddFix(line4)
12564: stepName = "profile3.Relations2d.AddFix"
12565: profile3.Relations2d.AddFix(line6)
12566: stepName = "profile3.Dimensions.Constraint"
12567: profile3.Dimensions.Constraint = False
12568: stepName = "profile3.Dimensions.AddLength"
12569: dimension8 = profile3.Dimensions.AddLength(line4)
12570: stepName = "profile3.Dimensions.AddLength"
12571: dimension9 = profile3.Dimensions.AddLength(line5)
12572: stepName = "profile3.End"
12573: validation10 = profile3.[End](12)
12574: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
12575: stepName = "profile3.Visible"
12576: profile3.Visible = False
12577: stepName = "helpers.BodyVolume"
12578: volume11 = BodyVolume(doc)
12579: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
12580: array267 = TypedArray("Profile", New Object() {profile3})
12581: model = doc.Models.AddFiniteExtrudedProtrusion(1, array267, PlaneSide(plane1, 2, 2), 0.005)
12582: stepName = "helpers.CheckFeature"
12583: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
12584: stepName = "model.ExtrudedProtrusions.Item"
12585: feature12 = model.ExtrudedProtrusions.Item(1)
12586: stepName = "helpers.FaceAt"
12587: face13 = FaceAt(model, 0.0, 0.0, 0.005, 0, 0, 1)
12588: stepName = "doc.RefPlanes.AddParallelByDistance"
12589: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
12590: stepName = "doc.ProfileSets.Add"
12591: ps15 = doc.ProfileSets.Add()
12592: stepName = "ps15.Profiles.Add"
12593: profile16 = ps15.Profiles.Add(plane14)
12594: stepName = "profile16.Holes2d.Add"
12595: point17 = profile16.Holes2d.Add(Coordinate(profile16, 0.0, 0.0, 0.005, 0), Coordinate(profile16, 0.0, 0.0, 0.005, 1))
12596: stepName = "profile16.End"
12597: validation18 = profile16.[End](1)
12598: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
12599: stepName = "profile16.Visible"
12600: profile16.Visible = False
12601: stepName = "doc.HoleDataCollection.Add"
12602: holedata19 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.004, 0.0, 0.0, 0.0, 0.0, 0)
12603: stepName = "helpers.BodyVolume"
12604: volume21 = BodyVolume(doc)
12605: stepName = "model.Holes.AddThroughAll"
12606: hole20 = model.Holes.AddThroughAll(profile16, 1, holedata19)
12607: stepName = "helpers.CheckFeature"
12608: CheckFeature(doc, hole20, volume21, "change", "model.Holes.AddThroughAll", False)
12609: stepName = "helpers.BasePlane"
12610: plane22 = BasePlane(doc, "XY")
12611: stepName = "helpers.BodyVolume"
12612: volume24 = BodyVolume(doc)
12613: stepName = "model.Patterns.AddByRectangular"
12614: array268 = TypedArray("Hole", New Object() {hole20})
12615: pattern23 = model.Patterns.AddByRectangular(1, array268, plane22, 3, 2, 0.01, 0.01, 0, ApiConstant("PatternOffsetTypeConstants", "sePatternFixedOffset"), 0)
12616: stepName = "helpers.CheckFeature"
12617: CheckFeature(doc, pattern23, volume24, "change", "model.Patterns.AddByRectangular", False)
            Case "X12b"
12619: stepName = "helpers.BasePlane"
12620: plane1 = BasePlane(doc, "XY")
12621: stepName = "doc.ProfileSets.Add"
12622: ps2 = doc.ProfileSets.Add()
12623: stepName = "ps2.Profiles.Add"
12624: profile3 = ps2.Profiles.Add(plane1)
12625: stepName = "profile3.Lines2d.AddBy2Points"
12626: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.03, -0.02, 0.0, 0), Coordinate(profile3, -0.03, -0.02, 0.0, 1), Coordinate(profile3, 0.03, -0.02, 0.0, 0), Coordinate(profile3, 0.03, -0.02, 0.0, 1))
12627: stepName = "profile3.Lines2d.AddBy2Points"
12628: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, -0.02, 0.0, 0), Coordinate(profile3, 0.03, -0.02, 0.0, 1), Coordinate(profile3, 0.03, 0.02, 0.0, 0), Coordinate(profile3, 0.03, 0.02, 0.0, 1))
12629: stepName = "profile3.Lines2d.AddBy2Points"
12630: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.02, 0.0, 0), Coordinate(profile3, 0.03, 0.02, 0.0, 1), Coordinate(profile3, -0.03, 0.02, 0.0, 0), Coordinate(profile3, -0.03, 0.02, 0.0, 1))
12631: stepName = "profile3.Lines2d.AddBy2Points"
12632: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.03, 0.02, 0.0, 0), Coordinate(profile3, -0.03, 0.02, 0.0, 1), Coordinate(profile3, -0.03, -0.02, 0.0, 0), Coordinate(profile3, -0.03, -0.02, 0.0, 1))
12633: stepName = "profile3.Relations2d.AddKeypoint"
12634: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
12635: stepName = "profile3.Relations2d.AddKeypoint"
12636: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
12637: stepName = "profile3.Relations2d.AddKeypoint"
12638: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
12639: stepName = "profile3.Relations2d.AddKeypoint"
12640: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
12641: stepName = "profile3.Relations2d.AddFix"
12642: profile3.Relations2d.AddFix(line4)
12643: stepName = "profile3.Relations2d.AddFix"
12644: profile3.Relations2d.AddFix(line6)
12645: stepName = "profile3.Dimensions.Constraint"
12646: profile3.Dimensions.Constraint = False
12647: stepName = "profile3.Dimensions.AddLength"
12648: dimension8 = profile3.Dimensions.AddLength(line4)
12649: stepName = "profile3.Dimensions.AddLength"
12650: dimension9 = profile3.Dimensions.AddLength(line5)
12651: stepName = "profile3.End"
12652: validation10 = profile3.[End](12)
12653: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
12654: stepName = "profile3.Visible"
12655: profile3.Visible = False
12656: stepName = "helpers.BodyVolume"
12657: volume11 = BodyVolume(doc)
12658: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
12659: array269 = TypedArray("Profile", New Object() {profile3})
12660: model = doc.Models.AddFiniteExtrudedProtrusion(1, array269, PlaneSide(plane1, 2, 2), 0.005)
12661: stepName = "helpers.CheckFeature"
12662: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
12663: stepName = "model.ExtrudedProtrusions.Item"
12664: feature12 = model.ExtrudedProtrusions.Item(1)
12665: stepName = "helpers.FaceAt"
12666: face13 = FaceAt(model, 0.0, 0.0, 0.005, 0, 0, 1)
12667: stepName = "doc.RefPlanes.AddParallelByDistance"
12668: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
12669: stepName = "doc.ProfileSets.Add"
12670: ps15 = doc.ProfileSets.Add()
12671: stepName = "ps15.Profiles.Add"
12672: profile16 = ps15.Profiles.Add(plane14)
12673: stepName = "profile16.Holes2d.Add"
12674: point17 = profile16.Holes2d.Add(Coordinate(profile16, 0.0, 0.0, 0.005, 0), Coordinate(profile16, 0.0, 0.0, 0.005, 1))
12675: stepName = "profile16.End"
12676: validation18 = profile16.[End](1)
12677: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
12678: stepName = "profile16.Visible"
12679: profile16.Visible = False
12680: stepName = "doc.HoleDataCollection.Add"
12681: holedata19 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.004, 0.0, 0.0, 0.0, 0.0, 0)
12682: stepName = "helpers.BodyVolume"
12683: volume21 = BodyVolume(doc)
12684: stepName = "model.Holes.AddThroughAll"
12685: hole20 = model.Holes.AddThroughAll(profile16, 1, holedata19)
12686: stepName = "helpers.CheckFeature"
12687: CheckFeature(doc, hole20, volume21, "change", "model.Holes.AddThroughAll", False)
12688: stepName = "helpers.BasePlane"
12689: plane22 = BasePlane(doc, "XY")
12690: stepName = "helpers.BodyVolume"
12691: volume24 = BodyVolume(doc)
12692: stepName = "model.Patterns.AddByRectangular"
12693: array270 = TypedArray("Hole", New Object() {hole20})
12694: pattern23 = model.Patterns.AddByRectangular(1, array270, plane22, 3, 2, 0.01, 0.01, 0, ApiConstant("PatternOffsetTypeConstants", "sePatternFixedOffset"), 5)
12695: stepName = "helpers.CheckFeature"
12696: CheckFeature(doc, pattern23, volume24, "change", "model.Patterns.AddByRectangular", False)
12697: stepName = "helpers.CheckHolePattern"
12698: CheckHolePattern(model, 0.004, -0.02, 0.0, 0.0, 0.01)
            Case "X12c"
12700: stepName = "helpers.BasePlane"
12701: plane1 = BasePlane(doc, "XY")
12702: stepName = "doc.ProfileSets.Add"
12703: ps2 = doc.ProfileSets.Add()
12704: stepName = "ps2.Profiles.Add"
12705: profile3 = ps2.Profiles.Add(plane1)
12706: stepName = "profile3.Lines2d.AddBy2Points"
12707: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.03, -0.02, 0.0, 0), Coordinate(profile3, -0.03, -0.02, 0.0, 1), Coordinate(profile3, 0.03, -0.02, 0.0, 0), Coordinate(profile3, 0.03, -0.02, 0.0, 1))
12708: stepName = "profile3.Lines2d.AddBy2Points"
12709: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, -0.02, 0.0, 0), Coordinate(profile3, 0.03, -0.02, 0.0, 1), Coordinate(profile3, 0.03, 0.02, 0.0, 0), Coordinate(profile3, 0.03, 0.02, 0.0, 1))
12710: stepName = "profile3.Lines2d.AddBy2Points"
12711: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.02, 0.0, 0), Coordinate(profile3, 0.03, 0.02, 0.0, 1), Coordinate(profile3, -0.03, 0.02, 0.0, 0), Coordinate(profile3, -0.03, 0.02, 0.0, 1))
12712: stepName = "profile3.Lines2d.AddBy2Points"
12713: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.03, 0.02, 0.0, 0), Coordinate(profile3, -0.03, 0.02, 0.0, 1), Coordinate(profile3, -0.03, -0.02, 0.0, 0), Coordinate(profile3, -0.03, -0.02, 0.0, 1))
12714: stepName = "profile3.Relations2d.AddKeypoint"
12715: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
12716: stepName = "profile3.Relations2d.AddKeypoint"
12717: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
12718: stepName = "profile3.Relations2d.AddKeypoint"
12719: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
12720: stepName = "profile3.Relations2d.AddKeypoint"
12721: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
12722: stepName = "profile3.Relations2d.AddFix"
12723: profile3.Relations2d.AddFix(line4)
12724: stepName = "profile3.Relations2d.AddFix"
12725: profile3.Relations2d.AddFix(line6)
12726: stepName = "profile3.Dimensions.Constraint"
12727: profile3.Dimensions.Constraint = False
12728: stepName = "profile3.Dimensions.AddLength"
12729: dimension8 = profile3.Dimensions.AddLength(line4)
12730: stepName = "profile3.Dimensions.AddLength"
12731: dimension9 = profile3.Dimensions.AddLength(line5)
12732: stepName = "profile3.End"
12733: validation10 = profile3.[End](12)
12734: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
12735: stepName = "profile3.Visible"
12736: profile3.Visible = False
12737: stepName = "helpers.BodyVolume"
12738: volume11 = BodyVolume(doc)
12739: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
12740: array271 = TypedArray("Profile", New Object() {profile3})
12741: model = doc.Models.AddFiniteExtrudedProtrusion(1, array271, PlaneSide(plane1, 2, 2), 0.005)
12742: stepName = "helpers.CheckFeature"
12743: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
12744: stepName = "model.ExtrudedProtrusions.Item"
12745: feature12 = model.ExtrudedProtrusions.Item(1)
12746: stepName = "helpers.FaceAt"
12747: face13 = FaceAt(model, 0.0, 0.0, 0.005, 0, 0, 1)
12748: stepName = "doc.RefPlanes.AddParallelByDistance"
12749: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
12750: stepName = "doc.ProfileSets.Add"
12751: ps15 = doc.ProfileSets.Add()
12752: stepName = "ps15.Profiles.Add"
12753: profile16 = ps15.Profiles.Add(plane14)
12754: stepName = "profile16.Holes2d.Add"
12755: point17 = profile16.Holes2d.Add(Coordinate(profile16, 0.0, 0.0, 0.005, 0), Coordinate(profile16, 0.0, 0.0, 0.005, 1))
12756: stepName = "profile16.End"
12757: validation18 = profile16.[End](1)
12758: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
12759: stepName = "profile16.Visible"
12760: profile16.Visible = False
12761: stepName = "doc.HoleDataCollection.Add"
12762: holedata19 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.004, 0.0, 0.0, 0.0, 0.0, 0)
12763: stepName = "helpers.BodyVolume"
12764: volume21 = BodyVolume(doc)
12765: stepName = "model.Holes.AddThroughAll"
12766: hole20 = model.Holes.AddThroughAll(profile16, 1, holedata19)
12767: stepName = "helpers.CheckFeature"
12768: CheckFeature(doc, hole20, volume21, "change", "model.Holes.AddThroughAll", False)
12769: stepName = "helpers.BasePlane"
12770: plane22 = BasePlane(doc, "XY")
12771: stepName = "helpers.BodyVolume"
12772: volume24 = BodyVolume(doc)
12773: stepName = "model.Patterns.AddByRectangular"
12774: array272 = TypedArray("Hole", New Object() {hole20})
12775: pattern23 = model.Patterns.AddByRectangular(1, array272, plane22, 3, 2, 0.01, 0.01, 0, ApiConstant("PatternOffsetTypeConstants", "sePatternFixedOffset"), 2)
12776: stepName = "helpers.CheckFeature"
12777: CheckFeature(doc, pattern23, volume24, "change", "model.Patterns.AddByRectangular", False)
12778: stepName = "helpers.CheckHolePattern"
12779: CheckHolePattern(model, 0.004, 0.0, 0.02, -0.01, 0.0)
            Case "X13a"
12781: stepName = "helpers.BasePlane"
12782: plane1 = BasePlane(doc, "XZ")
12783: stepName = "doc.ProfileSets.Add"
12784: ps2 = doc.ProfileSets.Add()
12785: stepName = "ps2.Profiles.Add"
12786: profile3 = ps2.Profiles.Add(plane1)
12787: stepName = "profile3.Lines2d.AddBy2Points"
12788: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1))
12789: stepName = "profile3.Lines2d.AddBy2Points"
12790: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.04, 0), Coordinate(profile3, 0.03, 0.0, 0.04, 1))
12791: stepName = "profile3.Lines2d.AddBy2Points"
12792: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.0, 0.04, 0), Coordinate(profile3, 0.03, 0.0, 0.04, 1), Coordinate(profile3, 0.02, 0.0, 0.04, 0), Coordinate(profile3, 0.02, 0.0, 0.04, 1))
12793: stepName = "profile3.Lines2d.AddBy2Points"
12794: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.0, 0.04, 0), Coordinate(profile3, 0.02, 0.0, 0.04, 1), Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1))
12795: stepName = "profile3.Relations2d.AddKeypoint"
12796: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
12797: stepName = "profile3.Relations2d.AddKeypoint"
12798: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
12799: stepName = "profile3.Relations2d.AddKeypoint"
12800: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
12801: stepName = "profile3.Relations2d.AddKeypoint"
12802: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
12803: stepName = "profile3.Relations2d.AddFix"
12804: profile3.Relations2d.AddFix(line4)
12805: stepName = "profile3.Relations2d.AddFix"
12806: profile3.Relations2d.AddFix(line6)
12807: stepName = "profile3.Dimensions.Constraint"
12808: profile3.Dimensions.Constraint = False
12809: stepName = "profile3.Dimensions.AddLength"
12810: dimension8 = profile3.Dimensions.AddLength(line4)
12811: stepName = "profile3.Dimensions.AddLength"
12812: dimension9 = profile3.Dimensions.AddLength(line5)
12813: stepName = "profile3.End"
12814: validation10 = profile3.[End](12)
12815: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
12816: stepName = "profile3.Visible"
12817: profile3.Visible = False
12818: stepName = "profile3.Lines2d.AddBy2Points"
12819: axisline11 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.1, 0), Coordinate(profile3, 0.0, 0.0, 0.1, 1))
12820: stepName = "profile3.SetAxisOfRevolution"
12821: axis12 = profile3.SetAxisOfRevolution(axisline11)
12822: stepName = "helpers.BodyVolume"
12823: volume13 = BodyVolume(doc)
12824: stepName = "doc.Models.AddFiniteRevolvedProtrusion"
12825: array273 = TypedArray("Profile", New Object() {profile3})
12826: model = doc.Models.AddFiniteRevolvedProtrusion(1, array273, axis12, 2, 4.71238898038469)
12827: stepName = "helpers.CheckFeature"
12828: CheckFeature(doc, model, volume13, "add", "doc.Models.AddFiniteRevolvedProtrusion", True)
12829: stepName = "model.RevolvedProtrusions.Item"
12830: feature14 = model.RevolvedProtrusions.Item(1)
            Case "X13b"
12832: stepName = "helpers.BasePlane"
12833: plane1 = BasePlane(doc, "XZ")
12834: stepName = "doc.ProfileSets.Add"
12835: ps2 = doc.ProfileSets.Add()
12836: stepName = "ps2.Profiles.Add"
12837: profile3 = ps2.Profiles.Add(plane1)
12838: stepName = "profile3.Lines2d.AddBy2Points"
12839: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1))
12840: stepName = "profile3.Lines2d.AddBy2Points"
12841: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.04, 0), Coordinate(profile3, 0.03, 0.0, 0.04, 1))
12842: stepName = "profile3.Lines2d.AddBy2Points"
12843: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.0, 0.04, 0), Coordinate(profile3, 0.03, 0.0, 0.04, 1), Coordinate(profile3, 0.02, 0.0, 0.04, 0), Coordinate(profile3, 0.02, 0.0, 0.04, 1))
12844: stepName = "profile3.Lines2d.AddBy2Points"
12845: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.0, 0.04, 0), Coordinate(profile3, 0.02, 0.0, 0.04, 1), Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1))
12846: stepName = "profile3.Relations2d.AddKeypoint"
12847: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
12848: stepName = "profile3.Relations2d.AddKeypoint"
12849: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
12850: stepName = "profile3.Relations2d.AddKeypoint"
12851: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
12852: stepName = "profile3.Relations2d.AddKeypoint"
12853: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
12854: stepName = "profile3.Relations2d.AddFix"
12855: profile3.Relations2d.AddFix(line4)
12856: stepName = "profile3.Relations2d.AddFix"
12857: profile3.Relations2d.AddFix(line6)
12858: stepName = "profile3.Dimensions.Constraint"
12859: profile3.Dimensions.Constraint = False
12860: stepName = "profile3.Dimensions.AddLength"
12861: dimension8 = profile3.Dimensions.AddLength(line4)
12862: stepName = "profile3.Dimensions.AddLength"
12863: dimension9 = profile3.Dimensions.AddLength(line5)
12864: stepName = "profile3.End"
12865: validation10 = profile3.[End](12)
12866: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
12867: stepName = "profile3.Visible"
12868: profile3.Visible = False
12869: stepName = "profile3.Lines2d.AddBy2Points"
12870: axisline11 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.1, 0), Coordinate(profile3, 0.0, 0.0, 0.1, 1))
12871: stepName = "profile3.SetAxisOfRevolution"
12872: axis12 = profile3.SetAxisOfRevolution(axisline11)
12873: stepName = "helpers.BodyVolume"
12874: volume13 = BodyVolume(doc)
12875: stepName = "doc.Models.AddFiniteRevolvedProtrusion"
12876: array274 = TypedArray("Profile", New Object() {profile3})
12877: model = doc.Models.AddFiniteRevolvedProtrusion(1, array274, axis12, 1, 4.71238898038469)
12878: stepName = "helpers.CheckFeature"
12879: CheckFeature(doc, model, volume13, "add", "doc.Models.AddFiniteRevolvedProtrusion", True)
12880: stepName = "model.RevolvedProtrusions.Item"
12881: feature14 = model.RevolvedProtrusions.Item(1)
            Case "X14a"
12883: stepName = "helpers.BasePlane"
12884: plane1 = BasePlane(doc, "XY")
12885: stepName = "doc.ProfileSets.Add"
12886: ps2 = doc.ProfileSets.Add()
12887: stepName = "ps2.Profiles.Add"
12888: profile3 = ps2.Profiles.Add(plane1)
12889: stepName = "profile3.Lines2d.AddBy2Points"
12890: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
12891: stepName = "profile3.Lines2d.AddBy2Points"
12892: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
12893: stepName = "profile3.Lines2d.AddBy2Points"
12894: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
12895: stepName = "profile3.Lines2d.AddBy2Points"
12896: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
12897: stepName = "profile3.Relations2d.AddKeypoint"
12898: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
12899: stepName = "profile3.Relations2d.AddKeypoint"
12900: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
12901: stepName = "profile3.Relations2d.AddKeypoint"
12902: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
12903: stepName = "profile3.Relations2d.AddKeypoint"
12904: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
12905: stepName = "profile3.Relations2d.AddFix"
12906: profile3.Relations2d.AddFix(line4)
12907: stepName = "profile3.Relations2d.AddFix"
12908: profile3.Relations2d.AddFix(line6)
12909: stepName = "profile3.Dimensions.Constraint"
12910: profile3.Dimensions.Constraint = False
12911: stepName = "profile3.Dimensions.AddLength"
12912: dimension8 = profile3.Dimensions.AddLength(line4)
12913: stepName = "profile3.Dimensions.AddLength"
12914: dimension9 = profile3.Dimensions.AddLength(line5)
12915: stepName = "profile3.End"
12916: validation10 = profile3.[End](12)
12917: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
12918: stepName = "profile3.Visible"
12919: profile3.Visible = False
12920: stepName = "helpers.BodyVolume"
12921: volume11 = BodyVolume(doc)
12922: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
12923: array275 = TypedArray("Profile", New Object() {profile3})
12924: model = doc.Models.AddFiniteExtrudedProtrusion(1, array275, PlaneSide(plane1, 2, 2), 0.01)
12925: stepName = "helpers.CheckFeature"
12926: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
12927: stepName = "model.ExtrudedProtrusions.Item"
12928: feature12 = model.ExtrudedProtrusions.Item(1)
12929: stepName = "helpers.FaceAt"
12930: face13 = FaceAt(model, 0.0, 0.015, 0.005, 0, 1, 0)
12931: stepName = "doc.RefPlanes.AddParallelByDistance"
12932: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
12933: stepName = "doc.ProfileSets.Add"
12934: ps15 = doc.ProfileSets.Add()
12935: stepName = "ps15.Profiles.Add"
12936: profile16 = ps15.Profiles.Add(plane14)
12937: stepName = "profile16.Lines2d.AddBy2Points"
12938: line17 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, -0.0025, 0.015, 0.0025, 0), Coordinate(profile16, -0.0025, 0.015, 0.0025, 1), Coordinate(profile16, 0.0025, 0.015, 0.0025, 0), Coordinate(profile16, 0.0025, 0.015, 0.0025, 1))
12939: stepName = "profile16.Lines2d.AddBy2Points"
12940: line18 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, 0.0025, 0.015, 0.0025, 0), Coordinate(profile16, 0.0025, 0.015, 0.0025, 1), Coordinate(profile16, 0.0025, 0.015, 0.0075, 0), Coordinate(profile16, 0.0025, 0.015, 0.0075, 1))
12941: stepName = "profile16.Lines2d.AddBy2Points"
12942: line19 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, 0.0025, 0.015, 0.0075, 0), Coordinate(profile16, 0.0025, 0.015, 0.0075, 1), Coordinate(profile16, -0.0025, 0.015, 0.0075, 0), Coordinate(profile16, -0.0025, 0.015, 0.0075, 1))
12943: stepName = "profile16.Lines2d.AddBy2Points"
12944: line20 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, -0.0025, 0.015, 0.0075, 0), Coordinate(profile16, -0.0025, 0.015, 0.0075, 1), Coordinate(profile16, -0.0025, 0.015, 0.0025, 0), Coordinate(profile16, -0.0025, 0.015, 0.0025, 1))
12945: stepName = "profile16.Relations2d.AddKeypoint"
12946: profile16.Relations2d.AddKeypoint(line17, 1, line18, 0)
12947: stepName = "profile16.Relations2d.AddKeypoint"
12948: profile16.Relations2d.AddKeypoint(line18, 1, line19, 0)
12949: stepName = "profile16.Relations2d.AddKeypoint"
12950: profile16.Relations2d.AddKeypoint(line19, 1, line20, 0)
12951: stepName = "profile16.Relations2d.AddKeypoint"
12952: profile16.Relations2d.AddKeypoint(line20, 1, line17, 0)
12953: stepName = "profile16.Relations2d.AddFix"
12954: profile16.Relations2d.AddFix(line17)
12955: stepName = "profile16.Relations2d.AddFix"
12956: profile16.Relations2d.AddFix(line19)
12957: stepName = "profile16.Dimensions.Constraint"
12958: profile16.Dimensions.Constraint = False
12959: stepName = "profile16.Dimensions.AddLength"
12960: dimension21 = profile16.Dimensions.AddLength(line17)
12961: stepName = "profile16.Dimensions.AddLength"
12962: dimension22 = profile16.Dimensions.AddLength(line18)
12963: stepName = "profile16.End"
12964: validation23 = profile16.[End](1)
12965: If CInt(validation23) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation23))
12966: stepName = "profile16.Visible"
12967: profile16.Visible = False
12968: stepName = "helpers.BodyVolume"
12969: volume25 = BodyVolume(doc)
12970: stepName = "model.ExtrudedProtrusions.AddFinite"
12971: feature24 = model.ExtrudedProtrusions.AddFinite(profile16, 1, PlaneSide(plane14, 1, 2), 0.005)
12972: stepName = "helpers.CheckFeature"
12973: CheckFeature(doc, feature24, volume25, "add", "model.ExtrudedProtrusions.AddFinite", False)
12974: stepName = "helpers.EdgeAt"
12975: edge26 = EdgeAt(model, -0.0025, 0.0175, 0.0025, 1)
12976: stepName = "helpers.EdgeAt"
12977: edge27 = EdgeAt(model, -0.0025, 0.0175, 0.0075, 1)
12978: stepName = "helpers.EdgeAt"
12979: edge28 = EdgeAt(model, 0.0025, 0.0175, 0.0025, 1)
12980: stepName = "helpers.EdgeAt"
12981: edge29 = EdgeAt(model, 0.0025, 0.0175, 0.0075, 1)
12982: stepName = "helpers.BodyVolume"
12983: volume31 = BodyVolume(doc)
12984: stepName = "model.Rounds.Add"
12985: array276 = TypedArray("Edge", New Object() {edge26, edge27, edge28, edge29})
12986: array277 = TypedArray("Double", New Object() {0.001, 0.001, 0.001, 0.001})
12987: round30 = model.Rounds.Add(4, array276, array277)
12988: stepName = "helpers.CheckFeature"
12989: CheckFeature(doc, round30, volume31, "change", "model.Rounds.Add", False)
12990: stepName = "helpers.BasePlane"
12991: plane32 = BasePlane(doc, "XZ")
12992: stepName = "helpers.BodyVolume"
12993: volume34 = BodyVolume(doc)
12994: stepName = "model.MirrorCopies.Add"
12995: array278 = TypedArray("Object", New Object() {feature24, round30})
12996: mirror33 = model.MirrorCopies.Add(plane32, 2, array278)
12997: stepName = "helpers.CheckFeature"
12998: CheckFeature(doc, mirror33, volume34, "change", "model.MirrorCopies.Add", False)
            Case "X14b"
13000: stepName = "helpers.BasePlane"
13001: plane1 = BasePlane(doc, "XY")
13002: stepName = "doc.ProfileSets.Add"
13003: ps2 = doc.ProfileSets.Add()
13004: stepName = "ps2.Profiles.Add"
13005: profile3 = ps2.Profiles.Add(plane1)
13006: stepName = "profile3.Lines2d.AddBy2Points"
13007: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
13008: stepName = "profile3.Lines2d.AddBy2Points"
13009: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
13010: stepName = "profile3.Lines2d.AddBy2Points"
13011: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
13012: stepName = "profile3.Lines2d.AddBy2Points"
13013: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
13014: stepName = "profile3.Relations2d.AddKeypoint"
13015: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
13016: stepName = "profile3.Relations2d.AddKeypoint"
13017: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
13018: stepName = "profile3.Relations2d.AddKeypoint"
13019: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
13020: stepName = "profile3.Relations2d.AddKeypoint"
13021: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
13022: stepName = "profile3.Relations2d.AddFix"
13023: profile3.Relations2d.AddFix(line4)
13024: stepName = "profile3.Relations2d.AddFix"
13025: profile3.Relations2d.AddFix(line6)
13026: stepName = "profile3.Dimensions.Constraint"
13027: profile3.Dimensions.Constraint = False
13028: stepName = "profile3.Dimensions.AddLength"
13029: dimension8 = profile3.Dimensions.AddLength(line4)
13030: stepName = "profile3.Dimensions.AddLength"
13031: dimension9 = profile3.Dimensions.AddLength(line5)
13032: stepName = "profile3.End"
13033: validation10 = profile3.[End](12)
13034: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
13035: stepName = "profile3.Visible"
13036: profile3.Visible = False
13037: stepName = "helpers.BodyVolume"
13038: volume11 = BodyVolume(doc)
13039: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
13040: array279 = TypedArray("Profile", New Object() {profile3})
13041: model = doc.Models.AddFiniteExtrudedProtrusion(1, array279, PlaneSide(plane1, 2, 2), 0.01)
13042: stepName = "helpers.CheckFeature"
13043: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
13044: stepName = "model.ExtrudedProtrusions.Item"
13045: feature12 = model.ExtrudedProtrusions.Item(1)
13046: stepName = "helpers.FaceAt"
13047: face13 = FaceAt(model, 0.0, 0.015, 0.005, 0, 1, 0)
13048: stepName = "doc.RefPlanes.AddParallelByDistance"
13049: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
13050: stepName = "doc.ProfileSets.Add"
13051: ps15 = doc.ProfileSets.Add()
13052: stepName = "ps15.Profiles.Add"
13053: profile16 = ps15.Profiles.Add(plane14)
13054: stepName = "profile16.Lines2d.AddBy2Points"
13055: line17 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, -0.0025, 0.015, 0.0025, 0), Coordinate(profile16, -0.0025, 0.015, 0.0025, 1), Coordinate(profile16, 0.0025, 0.015, 0.0025, 0), Coordinate(profile16, 0.0025, 0.015, 0.0025, 1))
13056: stepName = "profile16.Lines2d.AddBy2Points"
13057: line18 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, 0.0025, 0.015, 0.0025, 0), Coordinate(profile16, 0.0025, 0.015, 0.0025, 1), Coordinate(profile16, 0.0025, 0.015, 0.0075, 0), Coordinate(profile16, 0.0025, 0.015, 0.0075, 1))
13058: stepName = "profile16.Lines2d.AddBy2Points"
13059: line19 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, 0.0025, 0.015, 0.0075, 0), Coordinate(profile16, 0.0025, 0.015, 0.0075, 1), Coordinate(profile16, -0.0025, 0.015, 0.0075, 0), Coordinate(profile16, -0.0025, 0.015, 0.0075, 1))
13060: stepName = "profile16.Lines2d.AddBy2Points"
13061: line20 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, -0.0025, 0.015, 0.0075, 0), Coordinate(profile16, -0.0025, 0.015, 0.0075, 1), Coordinate(profile16, -0.0025, 0.015, 0.0025, 0), Coordinate(profile16, -0.0025, 0.015, 0.0025, 1))
13062: stepName = "profile16.Relations2d.AddKeypoint"
13063: profile16.Relations2d.AddKeypoint(line17, 1, line18, 0)
13064: stepName = "profile16.Relations2d.AddKeypoint"
13065: profile16.Relations2d.AddKeypoint(line18, 1, line19, 0)
13066: stepName = "profile16.Relations2d.AddKeypoint"
13067: profile16.Relations2d.AddKeypoint(line19, 1, line20, 0)
13068: stepName = "profile16.Relations2d.AddKeypoint"
13069: profile16.Relations2d.AddKeypoint(line20, 1, line17, 0)
13070: stepName = "profile16.Relations2d.AddFix"
13071: profile16.Relations2d.AddFix(line17)
13072: stepName = "profile16.Relations2d.AddFix"
13073: profile16.Relations2d.AddFix(line19)
13074: stepName = "profile16.Dimensions.Constraint"
13075: profile16.Dimensions.Constraint = False
13076: stepName = "profile16.Dimensions.AddLength"
13077: dimension21 = profile16.Dimensions.AddLength(line17)
13078: stepName = "profile16.Dimensions.AddLength"
13079: dimension22 = profile16.Dimensions.AddLength(line18)
13080: stepName = "profile16.End"
13081: validation23 = profile16.[End](1)
13082: If CInt(validation23) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation23))
13083: stepName = "profile16.Visible"
13084: profile16.Visible = False
13085: stepName = "helpers.BodyVolume"
13086: volume25 = BodyVolume(doc)
13087: stepName = "model.ExtrudedProtrusions.AddFinite"
13088: feature24 = model.ExtrudedProtrusions.AddFinite(profile16, 1, PlaneSide(plane14, 1, 2), 0.005)
13089: stepName = "helpers.CheckFeature"
13090: CheckFeature(doc, feature24, volume25, "add", "model.ExtrudedProtrusions.AddFinite", False)
13091: stepName = "helpers.EdgeAt"
13092: edge26 = EdgeAt(model, -0.0025, 0.0175, 0.0025, 1)
13093: stepName = "helpers.EdgeAt"
13094: edge27 = EdgeAt(model, -0.0025, 0.0175, 0.0075, 1)
13095: stepName = "helpers.EdgeAt"
13096: edge28 = EdgeAt(model, 0.0025, 0.0175, 0.0025, 1)
13097: stepName = "helpers.EdgeAt"
13098: edge29 = EdgeAt(model, 0.0025, 0.0175, 0.0075, 1)
13099: stepName = "helpers.BodyVolume"
13100: volume31 = BodyVolume(doc)
13101: stepName = "model.Rounds.Add"
13102: array280 = TypedArray("Edge", New Object() {edge26, edge27, edge28, edge29})
13103: array281 = TypedArray("Double", New Object() {0.001, 0.001, 0.001, 0.001})
13104: round30 = model.Rounds.Add(4, array280, array281)
13105: stepName = "helpers.CheckFeature"
13106: CheckFeature(doc, round30, volume31, "change", "model.Rounds.Add", False)
13107: stepName = "helpers.BasePlane"
13108: plane32 = BasePlane(doc, "XZ")
13109: stepName = "helpers.BodyVolume"
13110: volume34 = BodyVolume(doc)
13111: stepName = "model.MirrorCopies.Add"
13112: array282 = TypedArray("ExtrudedProtrusion", New Object() {feature24})
13113: mirror33 = model.MirrorCopies.Add(plane32, 1, array282)
13114: stepName = "helpers.CheckFeature"
13115: CheckFeature(doc, mirror33, volume34, "add", "model.MirrorCopies.Add", False)
            Case "X15a"
13117: stepName = "helpers.BasePlane"
13118: plane1 = BasePlane(doc, "XY")
13119: stepName = "doc.ProfileSets.Add"
13120: ps2 = doc.ProfileSets.Add()
13121: stepName = "ps2.Profiles.Add"
13122: profile3 = ps2.Profiles.Add(plane1)
13123: stepName = "profile3.Lines2d.AddBy2Points"
13124: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
13125: stepName = "profile3.Lines2d.AddBy2Points"
13126: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
13127: stepName = "profile3.Lines2d.AddBy2Points"
13128: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
13129: stepName = "profile3.Lines2d.AddBy2Points"
13130: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
13131: stepName = "profile3.Relations2d.AddKeypoint"
13132: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
13133: stepName = "profile3.Relations2d.AddKeypoint"
13134: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
13135: stepName = "profile3.Relations2d.AddKeypoint"
13136: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
13137: stepName = "profile3.Relations2d.AddKeypoint"
13138: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
13139: stepName = "profile3.Relations2d.AddFix"
13140: profile3.Relations2d.AddFix(line4)
13141: stepName = "profile3.Relations2d.AddFix"
13142: profile3.Relations2d.AddFix(line6)
13143: stepName = "profile3.Dimensions.Constraint"
13144: profile3.Dimensions.Constraint = False
13145: stepName = "profile3.Dimensions.AddLength"
13146: dimension8 = profile3.Dimensions.AddLength(line4)
13147: stepName = "profile3.Dimensions.AddLength"
13148: dimension9 = profile3.Dimensions.AddLength(line5)
13149: stepName = "profile3.End"
13150: validation10 = profile3.[End](12)
13151: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
13152: stepName = "profile3.Visible"
13153: profile3.Visible = False
13154: stepName = "helpers.BodyVolume"
13155: volume11 = BodyVolume(doc)
13156: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
13157: array283 = TypedArray("Profile", New Object() {profile3})
13158: model = doc.Models.AddFiniteExtrudedProtrusion(1, array283, PlaneSide(plane1, 2, 2), 0.01)
13159: stepName = "helpers.CheckFeature"
13160: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
13161: stepName = "model.ExtrudedProtrusions.Item"
13162: feature12 = model.ExtrudedProtrusions.Item(1)
13163: stepName = "helpers.EdgeAt"
13164: edge13 = EdgeAt(model, 0.01, 0.0, 0.01, 1)
13165: stepName = "helpers.BodyVolume"
13166: volume15 = BodyVolume(doc)
13167: stepName = "model.Chamfers.AddEqualSetback"
13168: array284 = TypedArray("Edge", New Object() {edge13})
13169: chamfer14 = model.Chamfers.AddEqualSetback(1, array284, 0.001)
13170: stepName = "helpers.CheckFeature"
13171: CheckFeature(doc, chamfer14, volume15, "change", "model.Chamfers.AddEqualSetback", False)
13172: stepName = "helpers.EdgeAt"
13173: edge16 = EdgeAt(model, 0.01, 0.015, 0.005, 2)
13174: stepName = "helpers.BodyVolume"
13175: volume18 = BodyVolume(doc)
13176: stepName = "model.Rounds.Add"
13177: array285 = TypedArray("Edge", New Object() {edge16})
13178: array286 = TypedArray("Double", New Object() {0.002})
13179: round17 = model.Rounds.Add(1, array285, array286)
13180: stepName = "helpers.CheckFeature"
13181: CheckFeature(doc, round17, volume18, "change", "model.Rounds.Add", False)
            Case "X15b"
13183: stepName = "helpers.BasePlane"
13184: plane1 = BasePlane(doc, "XY")
13185: stepName = "doc.ProfileSets.Add"
13186: ps2 = doc.ProfileSets.Add()
13187: stepName = "ps2.Profiles.Add"
13188: profile3 = ps2.Profiles.Add(plane1)
13189: stepName = "profile3.Lines2d.AddBy2Points"
13190: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
13191: stepName = "profile3.Lines2d.AddBy2Points"
13192: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
13193: stepName = "profile3.Lines2d.AddBy2Points"
13194: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
13195: stepName = "profile3.Lines2d.AddBy2Points"
13196: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
13197: stepName = "profile3.Relations2d.AddKeypoint"
13198: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
13199: stepName = "profile3.Relations2d.AddKeypoint"
13200: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
13201: stepName = "profile3.Relations2d.AddKeypoint"
13202: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
13203: stepName = "profile3.Relations2d.AddKeypoint"
13204: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
13205: stepName = "profile3.Relations2d.AddFix"
13206: profile3.Relations2d.AddFix(line4)
13207: stepName = "profile3.Relations2d.AddFix"
13208: profile3.Relations2d.AddFix(line6)
13209: stepName = "profile3.Dimensions.Constraint"
13210: profile3.Dimensions.Constraint = False
13211: stepName = "profile3.Dimensions.AddLength"
13212: dimension8 = profile3.Dimensions.AddLength(line4)
13213: stepName = "profile3.Dimensions.AddLength"
13214: dimension9 = profile3.Dimensions.AddLength(line5)
13215: stepName = "profile3.End"
13216: validation10 = profile3.[End](12)
13217: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
13218: stepName = "profile3.Visible"
13219: profile3.Visible = False
13220: stepName = "helpers.BodyVolume"
13221: volume11 = BodyVolume(doc)
13222: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
13223: array287 = TypedArray("Profile", New Object() {profile3})
13224: model = doc.Models.AddFiniteExtrudedProtrusion(1, array287, PlaneSide(plane1, 2, 2), 0.01)
13225: stepName = "helpers.CheckFeature"
13226: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
13227: stepName = "model.ExtrudedProtrusions.Item"
13228: feature12 = model.ExtrudedProtrusions.Item(1)
13229: stepName = "helpers.EdgeAt"
13230: edge13 = EdgeAt(model, 0.01, 0.015, 0.005, 2)
13231: stepName = "helpers.BodyVolume"
13232: volume15 = BodyVolume(doc)
13233: stepName = "model.Rounds.Add"
13234: array288 = TypedArray("Edge", New Object() {edge13})
13235: array289 = TypedArray("Double", New Object() {0.002})
13236: round14 = model.Rounds.Add(1, array288, array289)
13237: stepName = "helpers.CheckFeature"
13238: CheckFeature(doc, round14, volume15, "change", "model.Rounds.Add", False)
            Case "E01a"
13240: stepName = "helpers.BasePlane"
13241: plane1 = BasePlane(doc, "XY")
13242: stepName = "doc.RefPlanes.AddParallelByDistance"
13243: plane2 = doc.RefPlanes.AddParallelByDistance(plane1, 0.012, PlaneSide(plane1, 2, 2))
13244: stepName = "helpers.BasePlane"
13245: plane3 = BasePlane(doc, "XY")
13246: stepName = "doc.RefPlanes.AddParallelByDistance"
13247: plane4 = doc.RefPlanes.AddParallelByDistance(plane3, 0.003, PlaneSide(plane3, 2, 1))
13248: stepName = "helpers.BasePlane"
13249: plane5 = BasePlane(doc, "XY")
13250: stepName = "doc.ProfileSets.Add"
13251: ps6 = doc.ProfileSets.Add()
13252: stepName = "ps6.Profiles.Add"
13253: profile7 = ps6.Profiles.Add(plane5)
13254: stepName = "profile7.Lines2d.AddBy2Points"
13255: line8 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, -0.01, -0.015, 0.0, 0), Coordinate(profile7, -0.01, -0.015, 0.0, 1), Coordinate(profile7, 0.01, -0.015, 0.0, 0), Coordinate(profile7, 0.01, -0.015, 0.0, 1))
13256: stepName = "profile7.Lines2d.AddBy2Points"
13257: line9 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, 0.01, -0.015, 0.0, 0), Coordinate(profile7, 0.01, -0.015, 0.0, 1), Coordinate(profile7, 0.01, 0.015, 0.0, 0), Coordinate(profile7, 0.01, 0.015, 0.0, 1))
13258: stepName = "profile7.Lines2d.AddBy2Points"
13259: line10 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, 0.01, 0.015, 0.0, 0), Coordinate(profile7, 0.01, 0.015, 0.0, 1), Coordinate(profile7, -0.01, 0.015, 0.0, 0), Coordinate(profile7, -0.01, 0.015, 0.0, 1))
13260: stepName = "profile7.Lines2d.AddBy2Points"
13261: line11 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, -0.01, 0.015, 0.0, 0), Coordinate(profile7, -0.01, 0.015, 0.0, 1), Coordinate(profile7, -0.01, -0.015, 0.0, 0), Coordinate(profile7, -0.01, -0.015, 0.0, 1))
13262: stepName = "profile7.Relations2d.AddKeypoint"
13263: profile7.Relations2d.AddKeypoint(line8, 1, line9, 0)
13264: stepName = "profile7.Relations2d.AddKeypoint"
13265: profile7.Relations2d.AddKeypoint(line9, 1, line10, 0)
13266: stepName = "profile7.Relations2d.AddKeypoint"
13267: profile7.Relations2d.AddKeypoint(line10, 1, line11, 0)
13268: stepName = "profile7.Relations2d.AddKeypoint"
13269: profile7.Relations2d.AddKeypoint(line11, 1, line8, 0)
13270: stepName = "profile7.Relations2d.AddFix"
13271: profile7.Relations2d.AddFix(line8)
13272: stepName = "profile7.Relations2d.AddFix"
13273: profile7.Relations2d.AddFix(line10)
13274: stepName = "profile7.Dimensions.Constraint"
13275: profile7.Dimensions.Constraint = False
13276: stepName = "profile7.Dimensions.AddLength"
13277: dimension12 = profile7.Dimensions.AddLength(line8)
13278: stepName = "profile7.Dimensions.AddLength"
13279: dimension13 = profile7.Dimensions.AddLength(line9)
13280: stepName = "profile7.End"
13281: validation14 = profile7.[End](12)
13282: If CInt(validation14) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation14))
13283: stepName = "profile7.Visible"
13284: profile7.Visible = False
13285: stepName = "helpers.BodyVolume"
13286: volume15 = BodyVolume(doc)
13287: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
13288: array290 = TypedArray("Profile", New Object() {profile7})
13289: model = doc.Models.AddFiniteExtrudedProtrusion(1, array290, PlaneSide(plane5, 2, 2), 0.01)
13290: stepName = "helpers.CheckFeature"
13291: CheckFeature(doc, model, volume15, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
13292: stepName = "model.ExtrudedProtrusions.Item"
13293: feature16 = model.ExtrudedProtrusions.Item(1)
            Case "E01b"
13295: stepName = "helpers.BasePlane"
13296: plane1 = BasePlane(doc, "XY")
13297: stepName = "doc.RefPlanes.AddParallelByDistance"
13298: plane2 = doc.RefPlanes.AddParallelByDistance(plane1, 0.012, PlaneSide(plane1, 2, 2))
13299: stepName = "helpers.BasePlane"
13300: plane3 = BasePlane(doc, "XY")
13301: stepName = "doc.RefPlanes.AddParallelByDistance"
13302: plane4 = doc.RefPlanes.AddParallelByDistance(plane3, 0.003, PlaneSide(plane3, 2, 1))
13303: stepName = "helpers.BasePlane"
13304: plane5 = BasePlane(doc, "XY")
13305: stepName = "doc.ProfileSets.Add"
13306: ps6 = doc.ProfileSets.Add()
13307: stepName = "ps6.Profiles.Add"
13308: profile7 = ps6.Profiles.Add(plane5)
13309: stepName = "profile7.Lines2d.AddBy2Points"
13310: line8 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, -0.01, -0.015, 0.0, 0), Coordinate(profile7, -0.01, -0.015, 0.0, 1), Coordinate(profile7, 0.01, -0.015, 0.0, 0), Coordinate(profile7, 0.01, -0.015, 0.0, 1))
13311: stepName = "profile7.Lines2d.AddBy2Points"
13312: line9 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, 0.01, -0.015, 0.0, 0), Coordinate(profile7, 0.01, -0.015, 0.0, 1), Coordinate(profile7, 0.01, 0.015, 0.0, 0), Coordinate(profile7, 0.01, 0.015, 0.0, 1))
13313: stepName = "profile7.Lines2d.AddBy2Points"
13314: line10 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, 0.01, 0.015, 0.0, 0), Coordinate(profile7, 0.01, 0.015, 0.0, 1), Coordinate(profile7, -0.01, 0.015, 0.0, 0), Coordinate(profile7, -0.01, 0.015, 0.0, 1))
13315: stepName = "profile7.Lines2d.AddBy2Points"
13316: line11 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, -0.01, 0.015, 0.0, 0), Coordinate(profile7, -0.01, 0.015, 0.0, 1), Coordinate(profile7, -0.01, -0.015, 0.0, 0), Coordinate(profile7, -0.01, -0.015, 0.0, 1))
13317: stepName = "profile7.Relations2d.AddKeypoint"
13318: profile7.Relations2d.AddKeypoint(line8, 1, line9, 0)
13319: stepName = "profile7.Relations2d.AddKeypoint"
13320: profile7.Relations2d.AddKeypoint(line9, 1, line10, 0)
13321: stepName = "profile7.Relations2d.AddKeypoint"
13322: profile7.Relations2d.AddKeypoint(line10, 1, line11, 0)
13323: stepName = "profile7.Relations2d.AddKeypoint"
13324: profile7.Relations2d.AddKeypoint(line11, 1, line8, 0)
13325: stepName = "profile7.Relations2d.AddFix"
13326: profile7.Relations2d.AddFix(line8)
13327: stepName = "profile7.Relations2d.AddFix"
13328: profile7.Relations2d.AddFix(line10)
13329: stepName = "profile7.Dimensions.Constraint"
13330: profile7.Dimensions.Constraint = False
13331: stepName = "profile7.Dimensions.AddLength"
13332: dimension12 = profile7.Dimensions.AddLength(line8)
13333: stepName = "profile7.Dimensions.AddLength"
13334: dimension13 = profile7.Dimensions.AddLength(line9)
13335: stepName = "profile7.End"
13336: validation14 = profile7.[End](12)
13337: If CInt(validation14) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation14))
13338: stepName = "profile7.Visible"
13339: profile7.Visible = False
13340: stepName = "helpers.BodyVolume"
13341: volume15 = BodyVolume(doc)
13342: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
13343: array291 = TypedArray("Profile", New Object() {profile7})
13344: model = doc.Models.AddFiniteExtrudedProtrusion(1, array291, PlaneSide(plane5, 2, 3), 0.01)
13345: stepName = "helpers.CheckFeature"
13346: CheckFeature(doc, model, volume15, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
13347: stepName = "model.ExtrudedProtrusions.Item"
13348: feature16 = model.ExtrudedProtrusions.Item(1)
            Case "E01c"
13350: stepName = "helpers.BasePlane"
13351: plane1 = BasePlane(doc, "XY")
13352: stepName = "doc.RefPlanes.AddParallelByDistance"
13353: plane2 = doc.RefPlanes.AddParallelByDistance(plane1, 0.012, PlaneSide(plane1, 2, 2))
13354: stepName = "helpers.BasePlane"
13355: plane3 = BasePlane(doc, "XY")
13356: stepName = "doc.RefPlanes.AddParallelByDistance"
13357: plane4 = doc.RefPlanes.AddParallelByDistance(plane3, 0.003, PlaneSide(plane3, 2, 1))
13358: stepName = "helpers.BasePlane"
13359: plane5 = BasePlane(doc, "XY")
13360: stepName = "doc.ProfileSets.Add"
13361: ps6 = doc.ProfileSets.Add()
13362: stepName = "ps6.Profiles.Add"
13363: profile7 = ps6.Profiles.Add(plane5)
13364: stepName = "profile7.Lines2d.AddBy2Points"
13365: line8 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, -0.01, -0.015, 0.0, 0), Coordinate(profile7, -0.01, -0.015, 0.0, 1), Coordinate(profile7, 0.01, -0.015, 0.0, 0), Coordinate(profile7, 0.01, -0.015, 0.0, 1))
13366: stepName = "profile7.Lines2d.AddBy2Points"
13367: line9 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, 0.01, -0.015, 0.0, 0), Coordinate(profile7, 0.01, -0.015, 0.0, 1), Coordinate(profile7, 0.01, 0.015, 0.0, 0), Coordinate(profile7, 0.01, 0.015, 0.0, 1))
13368: stepName = "profile7.Lines2d.AddBy2Points"
13369: line10 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, 0.01, 0.015, 0.0, 0), Coordinate(profile7, 0.01, 0.015, 0.0, 1), Coordinate(profile7, -0.01, 0.015, 0.0, 0), Coordinate(profile7, -0.01, 0.015, 0.0, 1))
13370: stepName = "profile7.Lines2d.AddBy2Points"
13371: line11 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, -0.01, 0.015, 0.0, 0), Coordinate(profile7, -0.01, 0.015, 0.0, 1), Coordinate(profile7, -0.01, -0.015, 0.0, 0), Coordinate(profile7, -0.01, -0.015, 0.0, 1))
13372: stepName = "profile7.Relations2d.AddKeypoint"
13373: profile7.Relations2d.AddKeypoint(line8, 1, line9, 0)
13374: stepName = "profile7.Relations2d.AddKeypoint"
13375: profile7.Relations2d.AddKeypoint(line9, 1, line10, 0)
13376: stepName = "profile7.Relations2d.AddKeypoint"
13377: profile7.Relations2d.AddKeypoint(line10, 1, line11, 0)
13378: stepName = "profile7.Relations2d.AddKeypoint"
13379: profile7.Relations2d.AddKeypoint(line11, 1, line8, 0)
13380: stepName = "profile7.Relations2d.AddFix"
13381: profile7.Relations2d.AddFix(line8)
13382: stepName = "profile7.Relations2d.AddFix"
13383: profile7.Relations2d.AddFix(line10)
13384: stepName = "profile7.Dimensions.Constraint"
13385: profile7.Dimensions.Constraint = False
13386: stepName = "profile7.Dimensions.AddLength"
13387: dimension12 = profile7.Dimensions.AddLength(line8)
13388: stepName = "profile7.Dimensions.AddLength"
13389: dimension13 = profile7.Dimensions.AddLength(line9)
13390: stepName = "profile7.End"
13391: validation14 = profile7.[End](12)
13392: If CInt(validation14) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation14))
13393: stepName = "profile7.Visible"
13394: profile7.Visible = False
13395: stepName = "helpers.BodyVolume"
13396: volume15 = BodyVolume(doc)
13397: stepName = "helpers.ExtrudeTwoSided"
13398: model = ExtrudeTwoSided(doc, profile7, 0.01, 0.004)
13399: stepName = "helpers.CheckFeature"
13400: CheckFeature(doc, model, volume15, "add", "two-sided extrusion", True)
13401: stepName = "model.ExtrudedProtrusions.Item"
13402: feature16 = model.ExtrudedProtrusions.Item(1)
            Case "E01d"
13404: stepName = "helpers.BasePlane"
13405: plane1 = BasePlane(doc, "XY")
13406: stepName = "doc.RefPlanes.AddParallelByDistance"
13407: plane2 = doc.RefPlanes.AddParallelByDistance(plane1, 0.012, PlaneSide(plane1, 2, 2))
13408: stepName = "helpers.BasePlane"
13409: plane3 = BasePlane(doc, "XY")
13410: stepName = "doc.RefPlanes.AddParallelByDistance"
13411: plane4 = doc.RefPlanes.AddParallelByDistance(plane3, 0.003, PlaneSide(plane3, 2, 1))
13412: stepName = "helpers.BasePlane"
13413: plane5 = BasePlane(doc, "XY")
13414: stepName = "doc.ProfileSets.Add"
13415: ps6 = doc.ProfileSets.Add()
13416: stepName = "ps6.Profiles.Add"
13417: profile7 = ps6.Profiles.Add(plane5)
13418: stepName = "profile7.Lines2d.AddBy2Points"
13419: line8 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, -0.01, -0.015, 0.0, 0), Coordinate(profile7, -0.01, -0.015, 0.0, 1), Coordinate(profile7, 0.01, -0.015, 0.0, 0), Coordinate(profile7, 0.01, -0.015, 0.0, 1))
13420: stepName = "profile7.Lines2d.AddBy2Points"
13421: line9 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, 0.01, -0.015, 0.0, 0), Coordinate(profile7, 0.01, -0.015, 0.0, 1), Coordinate(profile7, 0.01, 0.015, 0.0, 0), Coordinate(profile7, 0.01, 0.015, 0.0, 1))
13422: stepName = "profile7.Lines2d.AddBy2Points"
13423: line10 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, 0.01, 0.015, 0.0, 0), Coordinate(profile7, 0.01, 0.015, 0.0, 1), Coordinate(profile7, -0.01, 0.015, 0.0, 0), Coordinate(profile7, -0.01, 0.015, 0.0, 1))
13424: stepName = "profile7.Lines2d.AddBy2Points"
13425: line11 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, -0.01, 0.015, 0.0, 0), Coordinate(profile7, -0.01, 0.015, 0.0, 1), Coordinate(profile7, -0.01, -0.015, 0.0, 0), Coordinate(profile7, -0.01, -0.015, 0.0, 1))
13426: stepName = "profile7.Relations2d.AddKeypoint"
13427: profile7.Relations2d.AddKeypoint(line8, 1, line9, 0)
13428: stepName = "profile7.Relations2d.AddKeypoint"
13429: profile7.Relations2d.AddKeypoint(line9, 1, line10, 0)
13430: stepName = "profile7.Relations2d.AddKeypoint"
13431: profile7.Relations2d.AddKeypoint(line10, 1, line11, 0)
13432: stepName = "profile7.Relations2d.AddKeypoint"
13433: profile7.Relations2d.AddKeypoint(line11, 1, line8, 0)
13434: stepName = "profile7.Relations2d.AddFix"
13435: profile7.Relations2d.AddFix(line8)
13436: stepName = "profile7.Relations2d.AddFix"
13437: profile7.Relations2d.AddFix(line10)
13438: stepName = "profile7.Dimensions.Constraint"
13439: profile7.Dimensions.Constraint = False
13440: stepName = "profile7.Dimensions.AddLength"
13441: dimension12 = profile7.Dimensions.AddLength(line8)
13442: stepName = "profile7.Dimensions.AddLength"
13443: dimension13 = profile7.Dimensions.AddLength(line9)
13444: stepName = "profile7.End"
13445: validation14 = profile7.[End](12)
13446: If CInt(validation14) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation14))
13447: stepName = "profile7.Visible"
13448: profile7.Visible = False
13449: stepName = "helpers.BasePlane"
13450: plane15 = BasePlane(doc, "XY")
13451: stepName = "doc.RefPlanes.AddParallelByDistance"
13452: plane16 = doc.RefPlanes.AddParallelByDistance(plane15, 0.012, PlaneSide(plane15, 2, 2))
13453: stepName = "helpers.BodyVolume"
13454: volume17 = BodyVolume(doc)
13455: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
13456: array292 = TypedArray("Profile", New Object() {profile7})
13457: model = doc.Models.AddFiniteExtrudedProtrusion(1, array292, PlaneSide(plane5, 2, 2), 0.01, System.Reflection.Missing.Value, System.Reflection.Missing.Value, plane5, plane16)
13458: stepName = "helpers.CheckFeature"
13459: CheckFeature(doc, model, volume17, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
13460: stepName = "model.ExtrudedProtrusions.Item"
13461: feature18 = model.ExtrudedProtrusions.Item(1)
            Case "E01e"
13463: stepName = "helpers.BasePlane"
13464: plane1 = BasePlane(doc, "XY")
13465: stepName = "doc.RefPlanes.AddParallelByDistance"
13466: plane2 = doc.RefPlanes.AddParallelByDistance(plane1, 0.012, PlaneSide(plane1, 2, 2))
13467: stepName = "helpers.BasePlane"
13468: plane3 = BasePlane(doc, "XY")
13469: stepName = "doc.RefPlanes.AddParallelByDistance"
13470: plane4 = doc.RefPlanes.AddParallelByDistance(plane3, 0.003, PlaneSide(plane3, 2, 1))
13471: stepName = "helpers.BasePlane"
13472: plane5 = BasePlane(doc, "XY")
13473: stepName = "doc.ProfileSets.Add"
13474: ps6 = doc.ProfileSets.Add()
13475: stepName = "ps6.Profiles.Add"
13476: profile7 = ps6.Profiles.Add(plane5)
13477: stepName = "profile7.Lines2d.AddBy2Points"
13478: line8 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, -0.01, -0.015, 0.0, 0), Coordinate(profile7, -0.01, -0.015, 0.0, 1), Coordinate(profile7, 0.01, -0.015, 0.0, 0), Coordinate(profile7, 0.01, -0.015, 0.0, 1))
13479: stepName = "profile7.Lines2d.AddBy2Points"
13480: line9 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, 0.01, -0.015, 0.0, 0), Coordinate(profile7, 0.01, -0.015, 0.0, 1), Coordinate(profile7, 0.01, 0.015, 0.0, 0), Coordinate(profile7, 0.01, 0.015, 0.0, 1))
13481: stepName = "profile7.Lines2d.AddBy2Points"
13482: line10 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, 0.01, 0.015, 0.0, 0), Coordinate(profile7, 0.01, 0.015, 0.0, 1), Coordinate(profile7, -0.01, 0.015, 0.0, 0), Coordinate(profile7, -0.01, 0.015, 0.0, 1))
13483: stepName = "profile7.Lines2d.AddBy2Points"
13484: line11 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, -0.01, 0.015, 0.0, 0), Coordinate(profile7, -0.01, 0.015, 0.0, 1), Coordinate(profile7, -0.01, -0.015, 0.0, 0), Coordinate(profile7, -0.01, -0.015, 0.0, 1))
13485: stepName = "profile7.Relations2d.AddKeypoint"
13486: profile7.Relations2d.AddKeypoint(line8, 1, line9, 0)
13487: stepName = "profile7.Relations2d.AddKeypoint"
13488: profile7.Relations2d.AddKeypoint(line9, 1, line10, 0)
13489: stepName = "profile7.Relations2d.AddKeypoint"
13490: profile7.Relations2d.AddKeypoint(line10, 1, line11, 0)
13491: stepName = "profile7.Relations2d.AddKeypoint"
13492: profile7.Relations2d.AddKeypoint(line11, 1, line8, 0)
13493: stepName = "profile7.Relations2d.AddFix"
13494: profile7.Relations2d.AddFix(line8)
13495: stepName = "profile7.Relations2d.AddFix"
13496: profile7.Relations2d.AddFix(line10)
13497: stepName = "profile7.Dimensions.Constraint"
13498: profile7.Dimensions.Constraint = False
13499: stepName = "profile7.Dimensions.AddLength"
13500: dimension12 = profile7.Dimensions.AddLength(line8)
13501: stepName = "profile7.Dimensions.AddLength"
13502: dimension13 = profile7.Dimensions.AddLength(line9)
13503: stepName = "profile7.End"
13504: validation14 = profile7.[End](12)
13505: If CInt(validation14) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation14))
13506: stepName = "profile7.Visible"
13507: profile7.Visible = False
13508: stepName = "helpers.BasePlane"
13509: plane15 = BasePlane(doc, "XY")
13510: stepName = "doc.RefPlanes.AddParallelByDistance"
13511: plane16 = doc.RefPlanes.AddParallelByDistance(plane15, 0.012, PlaneSide(plane15, 2, 2))
13512: stepName = "helpers.BasePlane"
13513: plane17 = BasePlane(doc, "XY")
13514: stepName = "doc.RefPlanes.AddParallelByDistance"
13515: plane18 = doc.RefPlanes.AddParallelByDistance(plane17, 0.003, PlaneSide(plane17, 2, 1))
13516: stepName = "helpers.BodyVolume"
13517: volume19 = BodyVolume(doc)
13518: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
13519: array293 = TypedArray("Profile", New Object() {profile7})
13520: model = doc.Models.AddFiniteExtrudedProtrusion(1, array293, PlaneSide(plane5, 2, 2), 0.01, System.Reflection.Missing.Value, System.Reflection.Missing.Value, plane18, plane16)
13521: stepName = "helpers.CheckFeature"
13522: CheckFeature(doc, model, volume19, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
13523: stepName = "model.ExtrudedProtrusions.Item"
13524: feature20 = model.ExtrudedProtrusions.Item(1)
            Case "E01f"
13526: stepName = "helpers.BasePlane"
13527: plane1 = BasePlane(doc, "XY")
13528: stepName = "doc.RefPlanes.AddParallelByDistance"
13529: plane2 = doc.RefPlanes.AddParallelByDistance(plane1, 0.012, PlaneSide(plane1, 2, 2))
13530: stepName = "helpers.BasePlane"
13531: plane3 = BasePlane(doc, "XY")
13532: stepName = "doc.RefPlanes.AddParallelByDistance"
13533: plane4 = doc.RefPlanes.AddParallelByDistance(plane3, 0.003, PlaneSide(plane3, 2, 1))
13534: stepName = "helpers.BasePlane"
13535: plane5 = BasePlane(doc, "XY")
13536: stepName = "doc.ProfileSets.Add"
13537: ps6 = doc.ProfileSets.Add()
13538: stepName = "ps6.Profiles.Add"
13539: profile7 = ps6.Profiles.Add(plane5)
13540: stepName = "profile7.Lines2d.AddBy2Points"
13541: line8 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, -0.01, -0.015, 0.0, 0), Coordinate(profile7, -0.01, -0.015, 0.0, 1), Coordinate(profile7, 0.01, -0.015, 0.0, 0), Coordinate(profile7, 0.01, -0.015, 0.0, 1))
13542: stepName = "profile7.Lines2d.AddBy2Points"
13543: line9 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, 0.01, -0.015, 0.0, 0), Coordinate(profile7, 0.01, -0.015, 0.0, 1), Coordinate(profile7, 0.01, 0.015, 0.0, 0), Coordinate(profile7, 0.01, 0.015, 0.0, 1))
13544: stepName = "profile7.Lines2d.AddBy2Points"
13545: line10 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, 0.01, 0.015, 0.0, 0), Coordinate(profile7, 0.01, 0.015, 0.0, 1), Coordinate(profile7, -0.01, 0.015, 0.0, 0), Coordinate(profile7, -0.01, 0.015, 0.0, 1))
13546: stepName = "profile7.Lines2d.AddBy2Points"
13547: line11 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, -0.01, 0.015, 0.0, 0), Coordinate(profile7, -0.01, 0.015, 0.0, 1), Coordinate(profile7, -0.01, -0.015, 0.0, 0), Coordinate(profile7, -0.01, -0.015, 0.0, 1))
13548: stepName = "profile7.Relations2d.AddKeypoint"
13549: profile7.Relations2d.AddKeypoint(line8, 1, line9, 0)
13550: stepName = "profile7.Relations2d.AddKeypoint"
13551: profile7.Relations2d.AddKeypoint(line9, 1, line10, 0)
13552: stepName = "profile7.Relations2d.AddKeypoint"
13553: profile7.Relations2d.AddKeypoint(line10, 1, line11, 0)
13554: stepName = "profile7.Relations2d.AddKeypoint"
13555: profile7.Relations2d.AddKeypoint(line11, 1, line8, 0)
13556: stepName = "profile7.Relations2d.AddFix"
13557: profile7.Relations2d.AddFix(line8)
13558: stepName = "profile7.Relations2d.AddFix"
13559: profile7.Relations2d.AddFix(line10)
13560: stepName = "profile7.Dimensions.Constraint"
13561: profile7.Dimensions.Constraint = False
13562: stepName = "profile7.Dimensions.AddLength"
13563: dimension12 = profile7.Dimensions.AddLength(line8)
13564: stepName = "profile7.Dimensions.AddLength"
13565: dimension13 = profile7.Dimensions.AddLength(line9)
13566: stepName = "profile7.End"
13567: validation14 = profile7.[End](12)
13568: If CInt(validation14) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation14))
13569: stepName = "profile7.Visible"
13570: profile7.Visible = False
13571: stepName = "helpers.BodyVolume"
13572: volume15 = BodyVolume(doc)
13573: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
13574: array294 = TypedArray("Profile", New Object() {profile7})
13575: model = doc.Models.AddFiniteExtrudedProtrusion(1, array294, PlaneSide(plane5, 2, 2), 0.01)
13576: stepName = "helpers.CheckFeature"
13577: CheckFeature(doc, model, volume15, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
13578: stepName = "model.ExtrudedProtrusions.Item"
13579: feature16 = model.ExtrudedProtrusions.Item(1)
13580: stepName = "helpers.BodyVolume"
13581: volume17 = BodyVolume(doc)
13582: stepName = "helpers.TaperExtrusion"
13583: TaperExtrusion(doc, feature16, 0.08726646259971647, True)
13584: stepName = "helpers.CheckFeature"
13585: CheckFeature(doc, model, volume17, "change", "taper", True)
            Case "E02a"
13587: stepName = "helpers.BasePlane"
13588: plane1 = BasePlane(doc, "XY")
13589: stepName = "doc.ProfileSets.Add"
13590: ps2 = doc.ProfileSets.Add()
13591: stepName = "ps2.Profiles.Add"
13592: profile3 = ps2.Profiles.Add(plane1)
13593: stepName = "profile3.Lines2d.AddBy2Points"
13594: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
13595: stepName = "profile3.Lines2d.AddBy2Points"
13596: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
13597: stepName = "profile3.Lines2d.AddBy2Points"
13598: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
13599: stepName = "profile3.Lines2d.AddBy2Points"
13600: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
13601: stepName = "profile3.Relations2d.AddKeypoint"
13602: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
13603: stepName = "profile3.Relations2d.AddKeypoint"
13604: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
13605: stepName = "profile3.Relations2d.AddKeypoint"
13606: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
13607: stepName = "profile3.Relations2d.AddKeypoint"
13608: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
13609: stepName = "profile3.Relations2d.AddFix"
13610: profile3.Relations2d.AddFix(line4)
13611: stepName = "profile3.Relations2d.AddFix"
13612: profile3.Relations2d.AddFix(line6)
13613: stepName = "profile3.Dimensions.Constraint"
13614: profile3.Dimensions.Constraint = False
13615: stepName = "profile3.Dimensions.AddLength"
13616: dimension8 = profile3.Dimensions.AddLength(line4)
13617: stepName = "profile3.Dimensions.AddLength"
13618: dimension9 = profile3.Dimensions.AddLength(line5)
13619: stepName = "profile3.End"
13620: validation10 = profile3.[End](12)
13621: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
13622: stepName = "profile3.Visible"
13623: profile3.Visible = False
13624: stepName = "helpers.BodyVolume"
13625: volume11 = BodyVolume(doc)
13626: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
13627: array295 = TypedArray("Profile", New Object() {profile3})
13628: model = doc.Models.AddFiniteExtrudedProtrusion(1, array295, PlaneSide(plane1, 2, 2), 0.01)
13629: stepName = "helpers.CheckFeature"
13630: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
13631: stepName = "model.ExtrudedProtrusions.Item"
13632: feature12 = model.ExtrudedProtrusions.Item(1)
13633: stepName = "helpers.BasePlane"
13634: plane13 = BasePlane(doc, "XY")
13635: stepName = "doc.ProfileSets.Add"
13636: ps14 = doc.ProfileSets.Add()
13637: stepName = "ps14.Profiles.Add"
13638: profile15 = ps14.Profiles.Add(plane13)
13639: stepName = "profile15.Circles2d.AddByCenterRadius"
13640: circle16 = profile15.Circles2d.AddByCenterRadius(Coordinate(profile15, 0.0, 0.0, 0.0, 0), Coordinate(profile15, 0.0, 0.0, 0.0, 1), 0.008)
13641: stepName = "profile15.Relations2d.AddFix"
13642: profile15.Relations2d.AddFix(circle16)
13643: stepName = "profile15.Dimensions.Constraint"
13644: profile15.Dimensions.Constraint = False
13645: stepName = "profile15.Dimensions.AddCircularDiameter"
13646: dimension17 = profile15.Dimensions.AddCircularDiameter(circle16)
13647: stepName = "profile15.End"
13648: validation18 = profile15.[End](12)
13649: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
13650: stepName = "profile15.Visible"
13651: profile15.Visible = False
13652: stepName = "helpers.NewBody"
13653: NewBody(doc, "Body3")
13654: stepName = "helpers.BodyVolume"
13655: volume19 = BodyVolume(doc)
13656: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
13657: array296 = TypedArray("Profile", New Object() {profile15})
13658: model = doc.Models.AddFiniteExtrudedProtrusion(1, array296, PlaneSide(plane13, 2, 2), 0.015)
13659: stepName = "helpers.CheckFeature"
13660: CheckFeature(doc, model, volume19, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
            Case "E02b"
13662: stepName = "helpers.BasePlane"
13663: plane1 = BasePlane(doc, "XY")
13664: stepName = "doc.ProfileSets.Add"
13665: ps2 = doc.ProfileSets.Add()
13666: stepName = "ps2.Profiles.Add"
13667: profile3 = ps2.Profiles.Add(plane1)
13668: stepName = "profile3.Lines2d.AddBy2Points"
13669: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
13670: stepName = "profile3.Lines2d.AddBy2Points"
13671: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
13672: stepName = "profile3.Lines2d.AddBy2Points"
13673: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
13674: stepName = "profile3.Lines2d.AddBy2Points"
13675: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
13676: stepName = "profile3.Relations2d.AddKeypoint"
13677: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
13678: stepName = "profile3.Relations2d.AddKeypoint"
13679: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
13680: stepName = "profile3.Relations2d.AddKeypoint"
13681: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
13682: stepName = "profile3.Relations2d.AddKeypoint"
13683: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
13684: stepName = "profile3.Relations2d.AddFix"
13685: profile3.Relations2d.AddFix(line4)
13686: stepName = "profile3.Relations2d.AddFix"
13687: profile3.Relations2d.AddFix(line6)
13688: stepName = "profile3.Dimensions.Constraint"
13689: profile3.Dimensions.Constraint = False
13690: stepName = "profile3.Dimensions.AddLength"
13691: dimension8 = profile3.Dimensions.AddLength(line4)
13692: stepName = "profile3.Dimensions.AddLength"
13693: dimension9 = profile3.Dimensions.AddLength(line5)
13694: stepName = "profile3.End"
13695: validation10 = profile3.[End](12)
13696: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
13697: stepName = "profile3.Visible"
13698: profile3.Visible = False
13699: stepName = "helpers.BodyVolume"
13700: volume11 = BodyVolume(doc)
13701: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
13702: array297 = TypedArray("Profile", New Object() {profile3})
13703: model = doc.Models.AddFiniteExtrudedProtrusion(1, array297, PlaneSide(plane1, 2, 2), 0.01)
13704: stepName = "helpers.CheckFeature"
13705: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
13706: stepName = "model.ExtrudedProtrusions.Item"
13707: feature12 = model.ExtrudedProtrusions.Item(1)
13708: stepName = "helpers.BasePlane"
13709: plane13 = BasePlane(doc, "XY")
13710: stepName = "doc.ProfileSets.Add"
13711: ps14 = doc.ProfileSets.Add()
13712: stepName = "ps14.Profiles.Add"
13713: profile15 = ps14.Profiles.Add(plane13)
13714: stepName = "profile15.Circles2d.AddByCenterRadius"
13715: circle16 = profile15.Circles2d.AddByCenterRadius(Coordinate(profile15, 0.0, 0.0, 0.0, 0), Coordinate(profile15, 0.0, 0.0, 0.0, 1), 0.008)
13716: stepName = "profile15.Relations2d.AddFix"
13717: profile15.Relations2d.AddFix(circle16)
13718: stepName = "profile15.Dimensions.Constraint"
13719: profile15.Dimensions.Constraint = False
13720: stepName = "profile15.Dimensions.AddCircularDiameter"
13721: dimension17 = profile15.Dimensions.AddCircularDiameter(circle16)
13722: stepName = "profile15.End"
13723: validation18 = profile15.[End](12)
13724: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
13725: stepName = "profile15.Visible"
13726: profile15.Visible = False
13727: stepName = "helpers.BodyVolume"
13728: volume20 = BodyVolume(doc)
13729: stepName = "model.ExtrudedProtrusions.AddFinite"
13730: feature19 = model.ExtrudedProtrusions.AddFinite(profile15, 1, PlaneSide(plane13, 2, 2), 0.015)
13731: stepName = "helpers.CheckFeature"
13732: CheckFeature(doc, feature19, volume20, "add", "model.ExtrudedProtrusions.AddFinite", False)
            Case "E02c"
13734: stepName = "helpers.BasePlane"
13735: plane1 = BasePlane(doc, "XY")
13736: stepName = "doc.ProfileSets.Add"
13737: ps2 = doc.ProfileSets.Add()
13738: stepName = "ps2.Profiles.Add"
13739: profile3 = ps2.Profiles.Add(plane1)
13740: stepName = "profile3.Lines2d.AddBy2Points"
13741: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
13742: stepName = "profile3.Lines2d.AddBy2Points"
13743: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
13744: stepName = "profile3.Lines2d.AddBy2Points"
13745: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
13746: stepName = "profile3.Lines2d.AddBy2Points"
13747: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
13748: stepName = "profile3.Relations2d.AddKeypoint"
13749: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
13750: stepName = "profile3.Relations2d.AddKeypoint"
13751: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
13752: stepName = "profile3.Relations2d.AddKeypoint"
13753: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
13754: stepName = "profile3.Relations2d.AddKeypoint"
13755: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
13756: stepName = "profile3.Relations2d.AddFix"
13757: profile3.Relations2d.AddFix(line4)
13758: stepName = "profile3.Relations2d.AddFix"
13759: profile3.Relations2d.AddFix(line6)
13760: stepName = "profile3.Dimensions.Constraint"
13761: profile3.Dimensions.Constraint = False
13762: stepName = "profile3.Dimensions.AddLength"
13763: dimension8 = profile3.Dimensions.AddLength(line4)
13764: stepName = "profile3.Dimensions.AddLength"
13765: dimension9 = profile3.Dimensions.AddLength(line5)
13766: stepName = "profile3.End"
13767: validation10 = profile3.[End](12)
13768: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
13769: stepName = "profile3.Visible"
13770: profile3.Visible = False
13771: stepName = "helpers.BodyVolume"
13772: volume11 = BodyVolume(doc)
13773: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
13774: array298 = TypedArray("Profile", New Object() {profile3})
13775: model = doc.Models.AddFiniteExtrudedProtrusion(1, array298, PlaneSide(plane1, 2, 2), 0.01)
13776: stepName = "helpers.CheckFeature"
13777: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
13778: stepName = "model.ExtrudedProtrusions.Item"
13779: feature12 = model.ExtrudedProtrusions.Item(1)
13780: stepName = "helpers.BasePlane"
13781: plane13 = BasePlane(doc, "XY")
13782: stepName = "doc.ProfileSets.Add"
13783: ps14 = doc.ProfileSets.Add()
13784: stepName = "ps14.Profiles.Add"
13785: profile15 = ps14.Profiles.Add(plane13)
13786: stepName = "profile15.Circles2d.AddByCenterRadius"
13787: circle16 = profile15.Circles2d.AddByCenterRadius(Coordinate(profile15, 0.0, 0.0, 0.0, 0), Coordinate(profile15, 0.0, 0.0, 0.0, 1), 0.008)
13788: stepName = "profile15.Relations2d.AddFix"
13789: profile15.Relations2d.AddFix(circle16)
13790: stepName = "profile15.Dimensions.Constraint"
13791: profile15.Dimensions.Constraint = False
13792: stepName = "profile15.Dimensions.AddCircularDiameter"
13793: dimension17 = profile15.Dimensions.AddCircularDiameter(circle16)
13794: stepName = "profile15.End"
13795: validation18 = profile15.[End](12)
13796: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
13797: stepName = "profile15.Visible"
13798: profile15.Visible = False
13799: stepName = "helpers.BodyVolume"
13800: volume20 = BodyVolume(doc)
13801: stepName = "model.ExtrudedCutouts.AddFinite"
13802: feature19 = model.ExtrudedCutouts.AddFinite(profile15, 1, PlaneSide(plane13, 2, 2), 0.015)
13803: stepName = "helpers.CheckFeature"
13804: CheckFeature(doc, feature19, volume20, "change", "model.ExtrudedCutouts.AddFinite", False)
            Case "E02d"
13806: stepName = "helpers.BasePlane"
13807: plane1 = BasePlane(doc, "XY")
13808: stepName = "doc.ProfileSets.Add"
13809: ps2 = doc.ProfileSets.Add()
13810: stepName = "ps2.Profiles.Add"
13811: profile3 = ps2.Profiles.Add(plane1)
13812: stepName = "profile3.Lines2d.AddBy2Points"
13813: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
13814: stepName = "profile3.Lines2d.AddBy2Points"
13815: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
13816: stepName = "profile3.Lines2d.AddBy2Points"
13817: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
13818: stepName = "profile3.Lines2d.AddBy2Points"
13819: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
13820: stepName = "profile3.Relations2d.AddKeypoint"
13821: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
13822: stepName = "profile3.Relations2d.AddKeypoint"
13823: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
13824: stepName = "profile3.Relations2d.AddKeypoint"
13825: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
13826: stepName = "profile3.Relations2d.AddKeypoint"
13827: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
13828: stepName = "profile3.Relations2d.AddFix"
13829: profile3.Relations2d.AddFix(line4)
13830: stepName = "profile3.Relations2d.AddFix"
13831: profile3.Relations2d.AddFix(line6)
13832: stepName = "profile3.Dimensions.Constraint"
13833: profile3.Dimensions.Constraint = False
13834: stepName = "profile3.Dimensions.AddLength"
13835: dimension8 = profile3.Dimensions.AddLength(line4)
13836: stepName = "profile3.Dimensions.AddLength"
13837: dimension9 = profile3.Dimensions.AddLength(line5)
13838: stepName = "profile3.End"
13839: validation10 = profile3.[End](12)
13840: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
13841: stepName = "profile3.Visible"
13842: profile3.Visible = False
13843: stepName = "helpers.BodyVolume"
13844: volume11 = BodyVolume(doc)
13845: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
13846: array299 = TypedArray("Profile", New Object() {profile3})
13847: model = doc.Models.AddFiniteExtrudedProtrusion(1, array299, PlaneSide(plane1, 2, 2), 0.01)
13848: stepName = "helpers.CheckFeature"
13849: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
13850: stepName = "model.ExtrudedProtrusions.Item"
13851: feature12 = model.ExtrudedProtrusions.Item(1)
13852: stepName = "helpers.BasePlane"
13853: plane13 = BasePlane(doc, "XY")
13854: stepName = "doc.ProfileSets.Add"
13855: ps14 = doc.ProfileSets.Add()
13856: stepName = "ps14.Profiles.Add"
13857: profile15 = ps14.Profiles.Add(plane13)
13858: stepName = "profile15.Circles2d.AddByCenterRadius"
13859: circle16 = profile15.Circles2d.AddByCenterRadius(Coordinate(profile15, 0.0, 0.0, 0.0, 0), Coordinate(profile15, 0.0, 0.0, 0.0, 1), 0.008)
13860: stepName = "profile15.Relations2d.AddFix"
13861: profile15.Relations2d.AddFix(circle16)
13862: stepName = "profile15.Dimensions.Constraint"
13863: profile15.Dimensions.Constraint = False
13864: stepName = "profile15.Dimensions.AddCircularDiameter"
13865: dimension17 = profile15.Dimensions.AddCircularDiameter(circle16)
13866: stepName = "profile15.End"
13867: validation18 = profile15.[End](12)
13868: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
13869: stepName = "profile15.Visible"
13870: profile15.Visible = False
13871: stepName = "helpers.NewBody"
13872: NewBody(doc, "Body3")
13873: stepName = "helpers.BodyVolume"
13874: volume19 = BodyVolume(doc)
13875: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
13876: array300 = TypedArray("Profile", New Object() {profile15})
13877: model = doc.Models.AddFiniteExtrudedProtrusion(1, array300, PlaneSide(plane13, 2, 2), 0.015)
13878: stepName = "helpers.CheckFeature"
13879: CheckFeature(doc, model, volume19, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
13880: stepName = "helpers.BodyVolume"
13881: volume20 = BodyVolume(doc)
13882: stepName = "helpers.IntersectBodies"
13883: IntersectBodies(doc, 1, 2)
13884: stepName = "helpers.CheckFeature"
13885: CheckFeature(doc, model, volume20, "change", "intersect", True)
            Case "E02e"
13887: stepName = "helpers.BasePlane"
13888: plane1 = BasePlane(doc, "XY")
13889: stepName = "doc.ProfileSets.Add"
13890: ps2 = doc.ProfileSets.Add()
13891: stepName = "ps2.Profiles.Add"
13892: profile3 = ps2.Profiles.Add(plane1)
13893: stepName = "profile3.Lines2d.AddBy2Points"
13894: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
13895: stepName = "profile3.Lines2d.AddBy2Points"
13896: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
13897: stepName = "profile3.Lines2d.AddBy2Points"
13898: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
13899: stepName = "profile3.Lines2d.AddBy2Points"
13900: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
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
13927: array301 = TypedArray("Profile", New Object() {profile3})
13928: model = doc.Models.AddFiniteExtrudedProtrusion(1, array301, PlaneSide(plane1, 2, 2), 0.01)
13929: stepName = "helpers.CheckFeature"
13930: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
13931: stepName = "model.ExtrudedProtrusions.Item"
13932: feature12 = model.ExtrudedProtrusions.Item(1)
13933: stepName = "helpers.BasePlane"
13934: plane13 = BasePlane(doc, "XY")
13935: stepName = "doc.ProfileSets.Add"
13936: ps14 = doc.ProfileSets.Add()
13937: stepName = "ps14.Profiles.Add"
13938: profile15 = ps14.Profiles.Add(plane13)
13939: stepName = "profile15.Circles2d.AddByCenterRadius"
13940: circle16 = profile15.Circles2d.AddByCenterRadius(Coordinate(profile15, 0.0, 0.0, 0.0, 0), Coordinate(profile15, 0.0, 0.0, 0.0, 1), 0.008)
13941: stepName = "profile15.Relations2d.AddFix"
13942: profile15.Relations2d.AddFix(circle16)
13943: stepName = "profile15.Dimensions.Constraint"
13944: profile15.Dimensions.Constraint = False
13945: stepName = "profile15.Dimensions.AddCircularDiameter"
13946: dimension17 = profile15.Dimensions.AddCircularDiameter(circle16)
13947: stepName = "profile15.End"
13948: validation18 = profile15.[End](12)
13949: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
13950: stepName = "profile15.Visible"
13951: profile15.Visible = False
13952: stepName = "helpers.BodyVolume"
13953: volume20 = BodyVolume(doc)
13954: stepName = "model.ExtrudedCutouts.AddThroughAll"
13955: feature19 = model.ExtrudedCutouts.AddThroughAll(profile15, 1, PlaneSide(plane13, 2, 2))
13956: stepName = "helpers.CheckFeature"
13957: CheckFeature(doc, feature19, volume20, "change", "model.ExtrudedCutouts.AddThroughAll", False)
            Case "E03a"
13959: stepName = "helpers.BasePlane"
13960: plane1 = BasePlane(doc, "XY")
13961: stepName = "doc.ProfileSets.Add"
13962: ps2 = doc.ProfileSets.Add()
13963: stepName = "ps2.Profiles.Add"
13964: profile3 = ps2.Profiles.Add(plane1)
13965: stepName = "profile3.Lines2d.AddBy2Points"
13966: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
13967: stepName = "profile3.Lines2d.AddBy2Points"
13968: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
13969: stepName = "profile3.Lines2d.AddBy2Points"
13970: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
13971: stepName = "profile3.Lines2d.AddBy2Points"
13972: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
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
13999: array302 = TypedArray("Profile", New Object() {profile3})
14000: model = doc.Models.AddFiniteExtrudedProtrusion(1, array302, PlaneSide(plane1, 2, 2), 0.01)
14001: stepName = "helpers.CheckFeature"
14002: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
14003: stepName = "model.ExtrudedProtrusions.Item"
14004: feature12 = model.ExtrudedProtrusions.Item(1)
14005: stepName = "helpers.BasePlane"
14006: plane13 = BasePlane(doc, "YZ")
14007: stepName = "doc.RefPlanes.AddParallelByDistance"
14008: plane14 = doc.RefPlanes.AddParallelByDistance(plane13, 0.03, PlaneSide(plane13, 0, 2))
14009: stepName = "helpers.BasePlane"
14010: plane15 = BasePlane(doc, "YZ")
14011: stepName = "doc.RefPlanes.AddParallelByDistance"
14012: plane16 = doc.RefPlanes.AddParallelByDistance(plane15, 0.03, PlaneSide(plane15, 0, 2))
14013: stepName = "helpers.SplitBody"
14014: SplitBody(doc, model, plane16)
            Case "E03b"
14016: stepName = "helpers.BasePlane"
14017: plane1 = BasePlane(doc, "XY")
14018: stepName = "doc.ProfileSets.Add"
14019: ps2 = doc.ProfileSets.Add()
14020: stepName = "ps2.Profiles.Add"
14021: profile3 = ps2.Profiles.Add(plane1)
14022: stepName = "profile3.Lines2d.AddBy2Points"
14023: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
14024: stepName = "profile3.Lines2d.AddBy2Points"
14025: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
14026: stepName = "profile3.Lines2d.AddBy2Points"
14027: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
14028: stepName = "profile3.Lines2d.AddBy2Points"
14029: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
14030: stepName = "profile3.Relations2d.AddKeypoint"
14031: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
14032: stepName = "profile3.Relations2d.AddKeypoint"
14033: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
14034: stepName = "profile3.Relations2d.AddKeypoint"
14035: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
14036: stepName = "profile3.Relations2d.AddKeypoint"
14037: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
14038: stepName = "profile3.Relations2d.AddFix"
14039: profile3.Relations2d.AddFix(line4)
14040: stepName = "profile3.Relations2d.AddFix"
14041: profile3.Relations2d.AddFix(line6)
14042: stepName = "profile3.Dimensions.Constraint"
14043: profile3.Dimensions.Constraint = False
14044: stepName = "profile3.Dimensions.AddLength"
14045: dimension8 = profile3.Dimensions.AddLength(line4)
14046: stepName = "profile3.Dimensions.AddLength"
14047: dimension9 = profile3.Dimensions.AddLength(line5)
14048: stepName = "profile3.End"
14049: validation10 = profile3.[End](12)
14050: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
14051: stepName = "profile3.Visible"
14052: profile3.Visible = False
14053: stepName = "helpers.BodyVolume"
14054: volume11 = BodyVolume(doc)
14055: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
14056: array303 = TypedArray("Profile", New Object() {profile3})
14057: model = doc.Models.AddFiniteExtrudedProtrusion(1, array303, PlaneSide(plane1, 2, 2), 0.01)
14058: stepName = "helpers.CheckFeature"
14059: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
14060: stepName = "model.ExtrudedProtrusions.Item"
14061: feature12 = model.ExtrudedProtrusions.Item(1)
14062: stepName = "helpers.BasePlane"
14063: plane13 = BasePlane(doc, "YZ")
14064: stepName = "doc.RefPlanes.AddParallelByDistance"
14065: plane14 = doc.RefPlanes.AddParallelByDistance(plane13, 0.03, PlaneSide(plane13, 0, 2))
14066: stepName = "helpers.BodyVolume"
14067: volume15 = BodyVolume(doc)
14068: stepName = "helpers.BasePlane"
14069: plane16 = BasePlane(doc, "YZ")
14070: stepName = "doc.RefPlanes.AddParallelByDistance"
14071: plane17 = doc.RefPlanes.AddParallelByDistance(plane16, 0.03, PlaneSide(plane16, 0, 2))
14072: stepName = "helpers.TrimBody"
14073: TrimBody(model, plane17, 5)
14074: stepName = "helpers.CheckFeature"
14075: CheckFeature(doc, model, volume15, "change", "trim", True)
            Case "E03c"
14077: stepName = "helpers.BasePlane"
14078: plane1 = BasePlane(doc, "XY")
14079: stepName = "doc.ProfileSets.Add"
14080: ps2 = doc.ProfileSets.Add()
14081: stepName = "ps2.Profiles.Add"
14082: profile3 = ps2.Profiles.Add(plane1)
14083: stepName = "profile3.Lines2d.AddBy2Points"
14084: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
14085: stepName = "profile3.Lines2d.AddBy2Points"
14086: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
14087: stepName = "profile3.Lines2d.AddBy2Points"
14088: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
14089: stepName = "profile3.Lines2d.AddBy2Points"
14090: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
14091: stepName = "profile3.Relations2d.AddKeypoint"
14092: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
14093: stepName = "profile3.Relations2d.AddKeypoint"
14094: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
14095: stepName = "profile3.Relations2d.AddKeypoint"
14096: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
14097: stepName = "profile3.Relations2d.AddKeypoint"
14098: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
14099: stepName = "profile3.Relations2d.AddFix"
14100: profile3.Relations2d.AddFix(line4)
14101: stepName = "profile3.Relations2d.AddFix"
14102: profile3.Relations2d.AddFix(line6)
14103: stepName = "profile3.Dimensions.Constraint"
14104: profile3.Dimensions.Constraint = False
14105: stepName = "profile3.Dimensions.AddLength"
14106: dimension8 = profile3.Dimensions.AddLength(line4)
14107: stepName = "profile3.Dimensions.AddLength"
14108: dimension9 = profile3.Dimensions.AddLength(line5)
14109: stepName = "profile3.End"
14110: validation10 = profile3.[End](12)
14111: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
14112: stepName = "profile3.Visible"
14113: profile3.Visible = False
14114: stepName = "helpers.BodyVolume"
14115: volume11 = BodyVolume(doc)
14116: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
14117: array304 = TypedArray("Profile", New Object() {profile3})
14118: model = doc.Models.AddFiniteExtrudedProtrusion(1, array304, PlaneSide(plane1, 2, 2), 0.01)
14119: stepName = "helpers.CheckFeature"
14120: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
14121: stepName = "model.ExtrudedProtrusions.Item"
14122: feature12 = model.ExtrudedProtrusions.Item(1)
14123: stepName = "helpers.BasePlane"
14124: plane13 = BasePlane(doc, "YZ")
14125: stepName = "doc.RefPlanes.AddParallelByDistance"
14126: plane14 = doc.RefPlanes.AddParallelByDistance(plane13, 0.03, PlaneSide(plane13, 0, 2))
14127: stepName = "helpers.BodyVolume"
14128: volume15 = BodyVolume(doc)
14129: stepName = "helpers.BasePlane"
14130: plane16 = BasePlane(doc, "YZ")
14131: stepName = "doc.RefPlanes.AddParallelByDistance"
14132: plane17 = doc.RefPlanes.AddParallelByDistance(plane16, 0.03, PlaneSide(plane16, 0, 2))
14133: stepName = "helpers.TrimBody"
14134: TrimBody(model, plane17, 4)
14135: stepName = "helpers.CheckFeature"
14136: CheckFeature(doc, model, volume15, "change", "trim", True)
            Case "E03d"
14138: stepName = "helpers.BasePlane"
14139: plane1 = BasePlane(doc, "XY")
14140: stepName = "doc.ProfileSets.Add"
14141: ps2 = doc.ProfileSets.Add()
14142: stepName = "ps2.Profiles.Add"
14143: profile3 = ps2.Profiles.Add(plane1)
14144: stepName = "profile3.Lines2d.AddBy2Points"
14145: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
14146: stepName = "profile3.Lines2d.AddBy2Points"
14147: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
14148: stepName = "profile3.Lines2d.AddBy2Points"
14149: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
14150: stepName = "profile3.Lines2d.AddBy2Points"
14151: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
14152: stepName = "profile3.Relations2d.AddKeypoint"
14153: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
14154: stepName = "profile3.Relations2d.AddKeypoint"
14155: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
14156: stepName = "profile3.Relations2d.AddKeypoint"
14157: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
14158: stepName = "profile3.Relations2d.AddKeypoint"
14159: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
14160: stepName = "profile3.Relations2d.AddFix"
14161: profile3.Relations2d.AddFix(line4)
14162: stepName = "profile3.Relations2d.AddFix"
14163: profile3.Relations2d.AddFix(line6)
14164: stepName = "profile3.Dimensions.Constraint"
14165: profile3.Dimensions.Constraint = False
14166: stepName = "profile3.Dimensions.AddLength"
14167: dimension8 = profile3.Dimensions.AddLength(line4)
14168: stepName = "profile3.Dimensions.AddLength"
14169: dimension9 = profile3.Dimensions.AddLength(line5)
14170: stepName = "profile3.End"
14171: validation10 = profile3.[End](12)
14172: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
14173: stepName = "profile3.Visible"
14174: profile3.Visible = False
14175: stepName = "helpers.BodyVolume"
14176: volume11 = BodyVolume(doc)
14177: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
14178: array305 = TypedArray("Profile", New Object() {profile3})
14179: model = doc.Models.AddFiniteExtrudedProtrusion(1, array305, PlaneSide(plane1, 2, 2), 0.01)
14180: stepName = "helpers.CheckFeature"
14181: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
14182: stepName = "model.ExtrudedProtrusions.Item"
14183: feature12 = model.ExtrudedProtrusions.Item(1)
14184: stepName = "helpers.BasePlane"
14185: plane13 = BasePlane(doc, "YZ")
14186: stepName = "doc.RefPlanes.AddParallelByDistance"
14187: plane14 = doc.RefPlanes.AddParallelByDistance(plane13, 0.03, PlaneSide(plane13, 0, 2))
14188: stepName = "helpers.FaceAt"
14189: face15 = FaceAt(model, 0.05, 0.03, 0.01, 0, 0, 1)
14190: stepName = "helpers.BasePlane"
14191: plane16 = BasePlane(doc, "YZ")
14192: stepName = "doc.RefPlanes.AddParallelByDistance"
14193: plane17 = doc.RefPlanes.AddParallelByDistance(plane16, 0.03, PlaneSide(plane16, 0, 2))
14194: stepName = "helpers.SplitFaceBy"
14195: SplitFaceBy(model, face15, plane17)
            Case "E03e"
14197: stepName = "helpers.BasePlane"
14198: plane1 = BasePlane(doc, "XY")
14199: stepName = "doc.ProfileSets.Add"
14200: ps2 = doc.ProfileSets.Add()
14201: stepName = "ps2.Profiles.Add"
14202: profile3 = ps2.Profiles.Add(plane1)
14203: stepName = "profile3.Lines2d.AddBy2Points"
14204: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
14205: stepName = "profile3.Lines2d.AddBy2Points"
14206: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
14207: stepName = "profile3.Lines2d.AddBy2Points"
14208: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
14209: stepName = "profile3.Lines2d.AddBy2Points"
14210: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
14211: stepName = "profile3.Relations2d.AddKeypoint"
14212: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
14213: stepName = "profile3.Relations2d.AddKeypoint"
14214: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
14215: stepName = "profile3.Relations2d.AddKeypoint"
14216: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
14217: stepName = "profile3.Relations2d.AddKeypoint"
14218: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
14219: stepName = "profile3.Relations2d.AddFix"
14220: profile3.Relations2d.AddFix(line4)
14221: stepName = "profile3.Relations2d.AddFix"
14222: profile3.Relations2d.AddFix(line6)
14223: stepName = "profile3.Dimensions.Constraint"
14224: profile3.Dimensions.Constraint = False
14225: stepName = "profile3.Dimensions.AddLength"
14226: dimension8 = profile3.Dimensions.AddLength(line4)
14227: stepName = "profile3.Dimensions.AddLength"
14228: dimension9 = profile3.Dimensions.AddLength(line5)
14229: stepName = "profile3.End"
14230: validation10 = profile3.[End](12)
14231: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
14232: stepName = "profile3.Visible"
14233: profile3.Visible = False
14234: stepName = "helpers.BodyVolume"
14235: volume11 = BodyVolume(doc)
14236: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
14237: array306 = TypedArray("Profile", New Object() {profile3})
14238: model = doc.Models.AddFiniteExtrudedProtrusion(1, array306, PlaneSide(plane1, 2, 2), 0.01)
14239: stepName = "helpers.CheckFeature"
14240: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
14241: stepName = "model.ExtrudedProtrusions.Item"
14242: feature12 = model.ExtrudedProtrusions.Item(1)
14243: stepName = "helpers.BasePlane"
14244: plane13 = BasePlane(doc, "YZ")
14245: stepName = "doc.RefPlanes.AddParallelByDistance"
14246: plane14 = doc.RefPlanes.AddParallelByDistance(plane13, 0.03, PlaneSide(plane13, 0, 2))
14247: stepName = "helpers.BasePlane"
14248: plane15 = BasePlane(doc, "XY")
14249: stepName = "doc.ProfileSets.Add"
14250: ps16 = doc.ProfileSets.Add()
14251: stepName = "ps16.Profiles.Add"
14252: profile17 = ps16.Profiles.Add(plane15)
14253: stepName = "profile17.Lines2d.AddBy2Points"
14254: line18 = profile17.Lines2d.AddBy2Points(Coordinate(profile17, 0.03, -0.01, 0.0, 0), Coordinate(profile17, 0.03, -0.01, 0.0, 1), Coordinate(profile17, 0.03, 0.07, 0.0, 0), Coordinate(profile17, 0.03, 0.07, 0.0, 1))
14255: stepName = "profile17.Dimensions.Constraint"
14256: profile17.Dimensions.Constraint = False
14257: stepName = "profile17.Dimensions.AddLength"
14258: dimension19 = profile17.Dimensions.AddLength(line18)
14259: stepName = "profile17.Relations2d.AddFix"
14260: profile17.Relations2d.AddFix(line18)
14261: stepName = "profile17.End"
14262: validation20 = profile17.[End](12)
14263: If CInt(validation20) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation20))
14264: stepName = "profile17.Visible"
14265: profile17.Visible = False
14266: stepName = "helpers.SurfaceBody"
14267: surface21 = SurfaceBody(doc, profile17, PlaneSide(plane15, 2, 3), 0.03)
14268: stepName = "helpers.SplitBody"
14269: SplitBody(doc, model, surface21)
            Case "F01a"
14271: stepName = "helpers.BasePlane"
14272: plane1 = BasePlane(doc, "XY")
14273: stepName = "doc.ProfileSets.Add"
14274: ps2 = doc.ProfileSets.Add()
14275: stepName = "ps2.Profiles.Add"
14276: profile3 = ps2.Profiles.Add(plane1)
14277: stepName = "profile3.Lines2d.AddBy2Points"
14278: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
14279: stepName = "profile3.Lines2d.AddBy2Points"
14280: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
14281: stepName = "profile3.Lines2d.AddBy2Points"
14282: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
14283: stepName = "profile3.Lines2d.AddBy2Points"
14284: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
14285: stepName = "profile3.Relations2d.AddKeypoint"
14286: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
14287: stepName = "profile3.Relations2d.AddKeypoint"
14288: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
14289: stepName = "profile3.Relations2d.AddKeypoint"
14290: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
14291: stepName = "profile3.Relations2d.AddKeypoint"
14292: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
14293: stepName = "profile3.Relations2d.AddFix"
14294: profile3.Relations2d.AddFix(line4)
14295: stepName = "profile3.Relations2d.AddFix"
14296: profile3.Relations2d.AddFix(line6)
14297: stepName = "profile3.Dimensions.Constraint"
14298: profile3.Dimensions.Constraint = False
14299: stepName = "profile3.Dimensions.AddLength"
14300: dimension8 = profile3.Dimensions.AddLength(line4)
14301: stepName = "profile3.Dimensions.AddLength"
14302: dimension9 = profile3.Dimensions.AddLength(line5)
14303: stepName = "profile3.End"
14304: validation10 = profile3.[End](12)
14305: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
14306: stepName = "profile3.Visible"
14307: profile3.Visible = False
14308: stepName = "helpers.BodyVolume"
14309: volume11 = BodyVolume(doc)
14310: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
14311: array307 = TypedArray("Profile", New Object() {profile3})
14312: model = doc.Models.AddFiniteExtrudedProtrusion(1, array307, PlaneSide(plane1, 2, 2), 0.01)
14313: stepName = "helpers.CheckFeature"
14314: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
14315: stepName = "model.ExtrudedProtrusions.Item"
14316: feature12 = model.ExtrudedProtrusions.Item(1)
            Case "F01b"
14318: stepName = "helpers.BasePlane"
14319: plane1 = BasePlane(doc, "XY")
14320: stepName = "doc.ProfileSets.Add"
14321: ps2 = doc.ProfileSets.Add()
14322: stepName = "ps2.Profiles.Add"
14323: profile3 = ps2.Profiles.Add(plane1)
14324: stepName = "profile3.Lines2d.AddBy2Points"
14325: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
14326: stepName = "profile3.Lines2d.AddBy2Points"
14327: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
14328: stepName = "profile3.Lines2d.AddBy2Points"
14329: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
14330: stepName = "profile3.Lines2d.AddBy2Points"
14331: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
14332: stepName = "profile3.Relations2d.AddKeypoint"
14333: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
14334: stepName = "profile3.Relations2d.AddKeypoint"
14335: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
14336: stepName = "profile3.Relations2d.AddKeypoint"
14337: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
14338: stepName = "profile3.Relations2d.AddKeypoint"
14339: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
14340: stepName = "profile3.Relations2d.AddFix"
14341: profile3.Relations2d.AddFix(line4)
14342: stepName = "profile3.Relations2d.AddFix"
14343: profile3.Relations2d.AddFix(line6)
14344: stepName = "profile3.Dimensions.Constraint"
14345: profile3.Dimensions.Constraint = False
14346: stepName = "profile3.Dimensions.AddLength"
14347: dimension8 = profile3.Dimensions.AddLength(line4)
14348: stepName = "profile3.Dimensions.AddLength"
14349: dimension9 = profile3.Dimensions.AddLength(line5)
14350: stepName = "profile3.End"
14351: validation10 = profile3.[End](12)
14352: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
14353: stepName = "profile3.Visible"
14354: profile3.Visible = False
14355: stepName = "helpers.BodyVolume"
14356: volume11 = BodyVolume(doc)
14357: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
14358: array308 = TypedArray("Profile", New Object() {profile3})
14359: model = doc.Models.AddFiniteExtrudedProtrusion(1, array308, PlaneSide(plane1, 2, 2), 0.012)
14360: stepName = "helpers.CheckFeature"
14361: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
14362: stepName = "model.ExtrudedProtrusions.Item"
14363: feature12 = model.ExtrudedProtrusions.Item(1)
            Case "F04a"
14365: stepName = "helpers.BasePlane"
14366: plane1 = BasePlane(doc, "XY")
14367: stepName = "doc.ProfileSets.Add"
14368: ps2 = doc.ProfileSets.Add()
14369: stepName = "ps2.Profiles.Add"
14370: profile3 = ps2.Profiles.Add(plane1)
14371: stepName = "profile3.Lines2d.AddBy2Points"
14372: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
14373: stepName = "profile3.Lines2d.AddBy2Points"
14374: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
14375: stepName = "profile3.Lines2d.AddBy2Points"
14376: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
14377: stepName = "profile3.Lines2d.AddBy2Points"
14378: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
14379: stepName = "profile3.Relations2d.AddKeypoint"
14380: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
14381: stepName = "profile3.Relations2d.AddKeypoint"
14382: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
14383: stepName = "profile3.Relations2d.AddKeypoint"
14384: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
14385: stepName = "profile3.Relations2d.AddKeypoint"
14386: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
14387: stepName = "profile3.Relations2d.AddFix"
14388: profile3.Relations2d.AddFix(line4)
14389: stepName = "profile3.Relations2d.AddFix"
14390: profile3.Relations2d.AddFix(line6)
14391: stepName = "profile3.Dimensions.Constraint"
14392: profile3.Dimensions.Constraint = False
14393: stepName = "profile3.Dimensions.AddLength"
14394: dimension8 = profile3.Dimensions.AddLength(line4)
14395: stepName = "profile3.Dimensions.AddLength"
14396: dimension9 = profile3.Dimensions.AddLength(line5)
14397: stepName = "profile3.End"
14398: validation10 = profile3.[End](12)
14399: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
14400: stepName = "profile3.Visible"
14401: profile3.Visible = False
14402: stepName = "helpers.BodyVolume"
14403: volume11 = BodyVolume(doc)
14404: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
14405: array309 = TypedArray("Profile", New Object() {profile3})
14406: model = doc.Models.AddFiniteExtrudedProtrusion(1, array309, PlaneSide(plane1, 2, 2), 0.01)
14407: stepName = "helpers.CheckFeature"
14408: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
14409: stepName = "model.ExtrudedProtrusions.Item"
14410: feature12 = model.ExtrudedProtrusions.Item(1)
14411: stepName = "helpers.FaceAt"
14412: face13 = FaceAt(model, 0.0, 0.0, 0.01, 0, 0, 1)
14413: stepName = "doc.RefPlanes.AddParallelByDistance"
14414: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
14415: stepName = "doc.ProfileSets.Add"
14416: ps15 = doc.ProfileSets.Add()
14417: stepName = "ps15.Profiles.Add"
14418: profile16 = ps15.Profiles.Add(plane14)
14419: stepName = "profile16.Holes2d.Add"
14420: point17 = profile16.Holes2d.Add(Coordinate(profile16, 0.0, 0.0, 0.01, 0), Coordinate(profile16, 0.0, 0.0, 0.01, 1))
14421: stepName = "profile16.End"
14422: validation18 = profile16.[End](1)
14423: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
14424: stepName = "profile16.Visible"
14425: profile16.Visible = False
14426: stepName = "doc.HoleDataCollection.Add"
14427: holedata19 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.005, 0.0, 0.0, 0.0, 0.0, 0)
14428: stepName = "helpers.BodyVolume"
14429: volume21 = BodyVolume(doc)
14430: stepName = "model.Holes.AddThroughAll"
14431: hole20 = model.Holes.AddThroughAll(profile16, 1, holedata19)
14432: stepName = "helpers.CheckFeature"
14433: CheckFeature(doc, hole20, volume21, "change", "model.Holes.AddThroughAll", False)
            Case "F04b"
14435: stepName = "helpers.BasePlane"
14436: plane1 = BasePlane(doc, "XY")
14437: stepName = "doc.ProfileSets.Add"
14438: ps2 = doc.ProfileSets.Add()
14439: stepName = "ps2.Profiles.Add"
14440: profile3 = ps2.Profiles.Add(plane1)
14441: stepName = "profile3.Lines2d.AddBy2Points"
14442: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
14443: stepName = "profile3.Lines2d.AddBy2Points"
14444: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
14445: stepName = "profile3.Lines2d.AddBy2Points"
14446: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
14447: stepName = "profile3.Lines2d.AddBy2Points"
14448: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
14449: stepName = "profile3.Relations2d.AddKeypoint"
14450: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
14451: stepName = "profile3.Relations2d.AddKeypoint"
14452: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
14453: stepName = "profile3.Relations2d.AddKeypoint"
14454: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
14455: stepName = "profile3.Relations2d.AddKeypoint"
14456: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
14457: stepName = "profile3.Relations2d.AddFix"
14458: profile3.Relations2d.AddFix(line4)
14459: stepName = "profile3.Relations2d.AddFix"
14460: profile3.Relations2d.AddFix(line6)
14461: stepName = "profile3.Dimensions.Constraint"
14462: profile3.Dimensions.Constraint = False
14463: stepName = "profile3.Dimensions.AddLength"
14464: dimension8 = profile3.Dimensions.AddLength(line4)
14465: stepName = "profile3.Dimensions.AddLength"
14466: dimension9 = profile3.Dimensions.AddLength(line5)
14467: stepName = "profile3.End"
14468: validation10 = profile3.[End](12)
14469: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
14470: stepName = "profile3.Visible"
14471: profile3.Visible = False
14472: stepName = "helpers.BodyVolume"
14473: volume11 = BodyVolume(doc)
14474: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
14475: array310 = TypedArray("Profile", New Object() {profile3})
14476: model = doc.Models.AddFiniteExtrudedProtrusion(1, array310, PlaneSide(plane1, 2, 2), 0.01)
14477: stepName = "helpers.CheckFeature"
14478: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
14479: stepName = "model.ExtrudedProtrusions.Item"
14480: feature12 = model.ExtrudedProtrusions.Item(1)
14481: stepName = "helpers.FaceAt"
14482: face13 = FaceAt(model, 0.0, 0.0, 0.01, 0, 0, 1)
14483: stepName = "doc.RefPlanes.AddParallelByDistance"
14484: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
14485: stepName = "doc.ProfileSets.Add"
14486: ps15 = doc.ProfileSets.Add()
14487: stepName = "ps15.Profiles.Add"
14488: profile16 = ps15.Profiles.Add(plane14)
14489: stepName = "profile16.Holes2d.Add"
14490: point17 = profile16.Holes2d.Add(Coordinate(profile16, 0.0, 0.0, 0.01, 0), Coordinate(profile16, 0.0, 0.0, 0.01, 1))
14491: stepName = "profile16.End"
14492: validation18 = profile16.[End](1)
14493: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
14494: stepName = "profile16.Visible"
14495: profile16.Visible = False
14496: stepName = "doc.HoleDataCollection.Add"
14497: holedata19 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igCounterboreHole"), 0.005, 0.009, 0.003, 0.0, 0.0, 0)
14498: stepName = "helpers.BodyVolume"
14499: volume21 = BodyVolume(doc)
14500: stepName = "model.Holes.AddThroughAll"
14501: hole20 = model.Holes.AddThroughAll(profile16, 1, holedata19)
14502: stepName = "helpers.CheckFeature"
14503: CheckFeature(doc, hole20, volume21, "change", "model.Holes.AddThroughAll", False)
            Case "F04c"
14505: stepName = "helpers.BasePlane"
14506: plane1 = BasePlane(doc, "XY")
14507: stepName = "doc.ProfileSets.Add"
14508: ps2 = doc.ProfileSets.Add()
14509: stepName = "ps2.Profiles.Add"
14510: profile3 = ps2.Profiles.Add(plane1)
14511: stepName = "profile3.Lines2d.AddBy2Points"
14512: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
14513: stepName = "profile3.Lines2d.AddBy2Points"
14514: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
14515: stepName = "profile3.Lines2d.AddBy2Points"
14516: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
14517: stepName = "profile3.Lines2d.AddBy2Points"
14518: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
14519: stepName = "profile3.Relations2d.AddKeypoint"
14520: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
14521: stepName = "profile3.Relations2d.AddKeypoint"
14522: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
14523: stepName = "profile3.Relations2d.AddKeypoint"
14524: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
14525: stepName = "profile3.Relations2d.AddKeypoint"
14526: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
14527: stepName = "profile3.Relations2d.AddFix"
14528: profile3.Relations2d.AddFix(line4)
14529: stepName = "profile3.Relations2d.AddFix"
14530: profile3.Relations2d.AddFix(line6)
14531: stepName = "profile3.Dimensions.Constraint"
14532: profile3.Dimensions.Constraint = False
14533: stepName = "profile3.Dimensions.AddLength"
14534: dimension8 = profile3.Dimensions.AddLength(line4)
14535: stepName = "profile3.Dimensions.AddLength"
14536: dimension9 = profile3.Dimensions.AddLength(line5)
14537: stepName = "profile3.End"
14538: validation10 = profile3.[End](12)
14539: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
14540: stepName = "profile3.Visible"
14541: profile3.Visible = False
14542: stepName = "helpers.BodyVolume"
14543: volume11 = BodyVolume(doc)
14544: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
14545: array311 = TypedArray("Profile", New Object() {profile3})
14546: model = doc.Models.AddFiniteExtrudedProtrusion(1, array311, PlaneSide(plane1, 2, 2), 0.01)
14547: stepName = "helpers.CheckFeature"
14548: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
14549: stepName = "model.ExtrudedProtrusions.Item"
14550: feature12 = model.ExtrudedProtrusions.Item(1)
14551: stepName = "helpers.FaceAt"
14552: face13 = FaceAt(model, 0.0, 0.0, 0.01, 0, 0, 1)
14553: stepName = "doc.RefPlanes.AddParallelByDistance"
14554: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
14555: stepName = "doc.ProfileSets.Add"
14556: ps15 = doc.ProfileSets.Add()
14557: stepName = "ps15.Profiles.Add"
14558: profile16 = ps15.Profiles.Add(plane14)
14559: stepName = "profile16.Holes2d.Add"
14560: point17 = profile16.Holes2d.Add(Coordinate(profile16, 0.0, 0.0, 0.01, 0), Coordinate(profile16, 0.0, 0.0, 0.01, 1))
14561: stepName = "profile16.End"
14562: validation18 = profile16.[End](1)
14563: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
14564: stepName = "profile16.Visible"
14565: profile16.Visible = False
14566: stepName = "doc.HoleDataCollection.Add"
14567: holedata19 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.005, 0.0, 0.0, 0.0, 0.0, 0)
14568: stepName = "helpers.BodyVolume"
14569: volume21 = BodyVolume(doc)
14570: stepName = "model.Holes.AddFinite"
14571: hole20 = model.Holes.AddFinite(profile16, 1, 0.006, holedata19)
14572: stepName = "helpers.CheckFeature"
14573: CheckFeature(doc, hole20, volume21, "change", "model.Holes.AddFinite", False)
            Case "F04d"
14575: stepName = "helpers.BasePlane"
14576: plane1 = BasePlane(doc, "XY")
14577: stepName = "doc.ProfileSets.Add"
14578: ps2 = doc.ProfileSets.Add()
14579: stepName = "ps2.Profiles.Add"
14580: profile3 = ps2.Profiles.Add(plane1)
14581: stepName = "profile3.Lines2d.AddBy2Points"
14582: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
14583: stepName = "profile3.Lines2d.AddBy2Points"
14584: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
14585: stepName = "profile3.Lines2d.AddBy2Points"
14586: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
14587: stepName = "profile3.Lines2d.AddBy2Points"
14588: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
14589: stepName = "profile3.Relations2d.AddKeypoint"
14590: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
14591: stepName = "profile3.Relations2d.AddKeypoint"
14592: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
14593: stepName = "profile3.Relations2d.AddKeypoint"
14594: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
14595: stepName = "profile3.Relations2d.AddKeypoint"
14596: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
14597: stepName = "profile3.Relations2d.AddFix"
14598: profile3.Relations2d.AddFix(line4)
14599: stepName = "profile3.Relations2d.AddFix"
14600: profile3.Relations2d.AddFix(line6)
14601: stepName = "profile3.Dimensions.Constraint"
14602: profile3.Dimensions.Constraint = False
14603: stepName = "profile3.Dimensions.AddLength"
14604: dimension8 = profile3.Dimensions.AddLength(line4)
14605: stepName = "profile3.Dimensions.AddLength"
14606: dimension9 = profile3.Dimensions.AddLength(line5)
14607: stepName = "profile3.End"
14608: validation10 = profile3.[End](12)
14609: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
14610: stepName = "profile3.Visible"
14611: profile3.Visible = False
14612: stepName = "helpers.BodyVolume"
14613: volume11 = BodyVolume(doc)
14614: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
14615: array312 = TypedArray("Profile", New Object() {profile3})
14616: model = doc.Models.AddFiniteExtrudedProtrusion(1, array312, PlaneSide(plane1, 2, 2), 0.01)
14617: stepName = "helpers.CheckFeature"
14618: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
14619: stepName = "model.ExtrudedProtrusions.Item"
14620: feature12 = model.ExtrudedProtrusions.Item(1)
14621: stepName = "helpers.FaceAt"
14622: face13 = FaceAt(model, 0.0, 0.0, 0.01, 0, 0, 1)
14623: stepName = "doc.RefPlanes.AddParallelByDistance"
14624: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
14625: stepName = "doc.ProfileSets.Add"
14626: ps15 = doc.ProfileSets.Add()
14627: stepName = "ps15.Profiles.Add"
14628: profile16 = ps15.Profiles.Add(plane14)
14629: stepName = "profile16.Holes2d.Add"
14630: point17 = profile16.Holes2d.Add(Coordinate(profile16, 0.0, 0.0, 0.01, 0), Coordinate(profile16, 0.0, 0.0, 0.01, 1))
14631: stepName = "profile16.End"
14632: validation18 = profile16.[End](1)
14633: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
14634: stepName = "profile16.Visible"
14635: profile16.Visible = False
14636: stepName = "doc.HoleDataCollection.Add"
14637: holedata19 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.005, 0.0, 0.0, 0.0, 0.0, 0)
14638: stepName = "helpers.FaceAt"
14639: face21 = FaceAt(model, 0.0, 0.0, 0.01, 0, 0, 1)
14640: stepName = "helpers.FaceAt"
14641: face22 = FaceAt(model, 0.0, 0.0, 0.0, 0, 0, -1)
14642: stepName = "helpers.BodyVolume"
14643: volume23 = BodyVolume(doc)
14644: stepName = "model.Holes.AddFromTo"
14645: hole20 = model.Holes.AddFromTo(profile16, face21, face22, holedata19)
14646: stepName = "helpers.CheckFeature"
14647: CheckFeature(doc, hole20, volume23, "change", "model.Holes.AddFromTo", False)
            Case "F04e"
14649: stepName = "helpers.BasePlane"
14650: plane1 = BasePlane(doc, "XY")
14651: stepName = "doc.ProfileSets.Add"
14652: ps2 = doc.ProfileSets.Add()
14653: stepName = "ps2.Profiles.Add"
14654: profile3 = ps2.Profiles.Add(plane1)
14655: stepName = "profile3.Lines2d.AddBy2Points"
14656: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
14657: stepName = "profile3.Lines2d.AddBy2Points"
14658: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
14659: stepName = "profile3.Lines2d.AddBy2Points"
14660: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
14661: stepName = "profile3.Lines2d.AddBy2Points"
14662: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
14663: stepName = "profile3.Relations2d.AddKeypoint"
14664: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
14665: stepName = "profile3.Relations2d.AddKeypoint"
14666: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
14667: stepName = "profile3.Relations2d.AddKeypoint"
14668: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
14669: stepName = "profile3.Relations2d.AddKeypoint"
14670: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
14671: stepName = "profile3.Relations2d.AddFix"
14672: profile3.Relations2d.AddFix(line4)
14673: stepName = "profile3.Relations2d.AddFix"
14674: profile3.Relations2d.AddFix(line6)
14675: stepName = "profile3.Dimensions.Constraint"
14676: profile3.Dimensions.Constraint = False
14677: stepName = "profile3.Dimensions.AddLength"
14678: dimension8 = profile3.Dimensions.AddLength(line4)
14679: stepName = "profile3.Dimensions.AddLength"
14680: dimension9 = profile3.Dimensions.AddLength(line5)
14681: stepName = "profile3.End"
14682: validation10 = profile3.[End](12)
14683: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
14684: stepName = "profile3.Visible"
14685: profile3.Visible = False
14686: stepName = "helpers.BodyVolume"
14687: volume11 = BodyVolume(doc)
14688: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
14689: array313 = TypedArray("Profile", New Object() {profile3})
14690: model = doc.Models.AddFiniteExtrudedProtrusion(1, array313, PlaneSide(plane1, 2, 2), 0.01)
14691: stepName = "helpers.CheckFeature"
14692: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
14693: stepName = "model.ExtrudedProtrusions.Item"
14694: feature12 = model.ExtrudedProtrusions.Item(1)
14695: stepName = "helpers.FaceAt"
14696: face13 = FaceAt(model, 0.0, 0.0, 0.01, 0, 0, 1)
14697: stepName = "doc.RefPlanes.AddParallelByDistance"
14698: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
14699: stepName = "doc.ProfileSets.Add"
14700: ps15 = doc.ProfileSets.Add()
14701: stepName = "ps15.Profiles.Add"
14702: profile16 = ps15.Profiles.Add(plane14)
14703: stepName = "profile16.Holes2d.Add"
14704: point17 = profile16.Holes2d.Add(Coordinate(profile16, 0.0, 0.0, 0.01, 0), Coordinate(profile16, 0.0, 0.0, 0.01, 1))
14705: stepName = "profile16.End"
14706: validation18 = profile16.[End](1)
14707: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
14708: stepName = "profile16.Visible"
14709: profile16.Visible = False
14710: stepName = "doc.HoleDataCollection.Add"
14711: holedata19 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.005, 0.0, 0.0, 0.0, 0.0, 118)
14712: stepName = "helpers.BodyVolume"
14713: volume21 = BodyVolume(doc)
14714: stepName = "model.Holes.AddFinite"
14715: hole20 = model.Holes.AddFinite(profile16, 1, 0.006, holedata19)
14716: stepName = "helpers.CheckFeature"
14717: CheckFeature(doc, hole20, volume21, "change", "model.Holes.AddFinite", False)
            Case "F10a"
14719: stepName = "helpers.ComponentFile"
14720: filename1 = ComponentFile(doc, "F10a-block")
14721: stepName = "doc.Occurrences.AddByFilename"
14722: occurrence2 = doc.Occurrences.AddByFilename(filename1)
14723: stepName = "helpers.ClearInitialRelations"
14724: ClearInitialRelations(occurrence2)
14725: stepName = "occurrence2.PutTransform"
14726: occurrence2.PutTransform(0, 0, 0, 0, 0, 0)
14727: stepName = "doc.Relations3d.AddGround"
14728: ground3 = doc.Relations3d.AddGround(occurrence2)
14729: stepName = "helpers.ComponentFile"
14730: filename4 = ComponentFile(doc, "F10a-pin")
14731: stepName = "doc.Occurrences.AddByFilename"
14732: occurrence5 = doc.Occurrences.AddByFilename(filename4)
14733: stepName = "helpers.ClearInitialRelations"
14734: ClearInitialRelations(occurrence5)
14735: stepName = "occurrence5.PutTransform"
14736: occurrence5.PutTransform(0, 0, 0, 0, 0, 0)
14737: stepName = "helpers.FusionJoint"
14738: FusionJoint(doc, occurrence2, occurrence5, "rigid", 0.0)
14739: stepName = "helpers.CheckAssembly"
14740: CheckAssembly(doc, 2, 4, 3)
            Case "F10b"
14742: stepName = "helpers.ComponentFile"
14743: filename1 = ComponentFile(doc, "F10b-block")
14744: stepName = "doc.Occurrences.AddByFilename"
14745: occurrence2 = doc.Occurrences.AddByFilename(filename1)
14746: stepName = "helpers.ClearInitialRelations"
14747: ClearInitialRelations(occurrence2)
14748: stepName = "occurrence2.PutTransform"
14749: occurrence2.PutTransform(0, 0, 0, 0, 0, 0)
14750: stepName = "doc.Relations3d.AddGround"
14751: ground3 = doc.Relations3d.AddGround(occurrence2)
14752: stepName = "helpers.ComponentFile"
14753: filename4 = ComponentFile(doc, "F10b-pin")
14754: stepName = "doc.Occurrences.AddByFilename"
14755: occurrence5 = doc.Occurrences.AddByFilename(filename4)
14756: stepName = "helpers.ClearInitialRelations"
14757: ClearInitialRelations(occurrence5)
14758: stepName = "occurrence5.PutTransform"
14759: occurrence5.PutTransform(0, 0, 0, 0, 0, 0)
14760: stepName = "helpers.FusionJoint"
14761: FusionJoint(doc, occurrence2, occurrence5, "revolute", 0.0)
14762: stepName = "helpers.CheckAssembly"
14763: CheckAssembly(doc, 2, 3, 2)
            Case "F10c"
14765: stepName = "helpers.ComponentFile"
14766: filename1 = ComponentFile(doc, "F10c-block")
14767: stepName = "doc.Occurrences.AddByFilename"
14768: occurrence2 = doc.Occurrences.AddByFilename(filename1)
14769: stepName = "helpers.ClearInitialRelations"
14770: ClearInitialRelations(occurrence2)
14771: stepName = "occurrence2.PutTransform"
14772: occurrence2.PutTransform(0, 0, 0, 0, 0, 0)
14773: stepName = "doc.Relations3d.AddGround"
14774: ground3 = doc.Relations3d.AddGround(occurrence2)
14775: stepName = "helpers.ComponentFile"
14776: filename4 = ComponentFile(doc, "F10c-pin")
14777: stepName = "doc.Occurrences.AddByFilename"
14778: occurrence5 = doc.Occurrences.AddByFilename(filename4)
14779: stepName = "helpers.ClearInitialRelations"
14780: ClearInitialRelations(occurrence5)
14781: stepName = "occurrence5.PutTransform"
14782: occurrence5.PutTransform(0, 0, 0, 0, 0, 0)
14783: stepName = "helpers.FusionJoint"
14784: FusionJoint(doc, occurrence2, occurrence5, "slider", 0.0)
14785: stepName = "helpers.CheckAssembly"
14786: CheckAssembly(doc, 2, 3, 2)
            Case "F10d"
14788: stepName = "helpers.ComponentFile"
14789: filename1 = ComponentFile(doc, "F10d-block")
14790: stepName = "doc.Occurrences.AddByFilename"
14791: occurrence2 = doc.Occurrences.AddByFilename(filename1)
14792: stepName = "helpers.ClearInitialRelations"
14793: ClearInitialRelations(occurrence2)
14794: stepName = "occurrence2.PutTransform"
14795: occurrence2.PutTransform(0, 0, 0, 0, 0, 0)
14796: stepName = "doc.Relations3d.AddGround"
14797: ground3 = doc.Relations3d.AddGround(occurrence2)
14798: stepName = "helpers.ComponentFile"
14799: filename4 = ComponentFile(doc, "F10d-pin")
14800: stepName = "doc.Occurrences.AddByFilename"
14801: occurrence5 = doc.Occurrences.AddByFilename(filename4)
14802: stepName = "helpers.ClearInitialRelations"
14803: ClearInitialRelations(occurrence5)
14804: stepName = "occurrence5.PutTransform"
14805: occurrence5.PutTransform(0, 0, 0, 0, 0, 0)
14806: stepName = "helpers.FusionJoint"
14807: FusionJoint(doc, occurrence2, occurrence5, "rigid", 0.0)
14808: stepName = "ground3.Delete"
14809: ground3.Delete()
14810: stepName = "helpers.CheckAssembly"
14811: CheckAssembly(doc, 2, 3, 3)
            Case "F10e"
14813: stepName = "helpers.ComponentFile"
14814: filename1 = ComponentFile(doc, "F10e-block")
14815: stepName = "doc.Occurrences.AddByFilename"
14816: occurrence2 = doc.Occurrences.AddByFilename(filename1)
14817: stepName = "helpers.ClearInitialRelations"
14818: ClearInitialRelations(occurrence2)
14819: stepName = "occurrence2.PutTransform"
14820: occurrence2.PutTransform(0, 0, 0, 0, 0, 0)
14821: stepName = "doc.Relations3d.AddGround"
14822: ground3 = doc.Relations3d.AddGround(occurrence2)
14823: stepName = "helpers.ComponentFile"
14824: filename4 = ComponentFile(doc, "F10e-pin")
14825: stepName = "doc.Occurrences.AddByFilename"
14826: occurrence5 = doc.Occurrences.AddByFilename(filename4)
14827: stepName = "helpers.ClearInitialRelations"
14828: ClearInitialRelations(occurrence5)
14829: stepName = "occurrence5.PutTransform"
14830: occurrence5.PutTransform(0, 0, 0, 0, 0, 0)
14831: stepName = "helpers.FusionJoint"
14832: FusionJoint(doc, occurrence2, occurrence5, "rigid", 0.0)
14833: stepName = "occurrence5.Visible"
14834: occurrence5.Visible = False
14835: stepName = "helpers.CheckAssembly"
14836: CheckAssembly(doc, 2, 4, 3)
            Case "F10f"
14838: stepName = "helpers.ComponentFile"
14839: filename1 = ComponentFile(doc, "F10f-block")
14840: stepName = "doc.Occurrences.AddByFilename"
14841: occurrence2 = doc.Occurrences.AddByFilename(filename1)
14842: stepName = "helpers.ClearInitialRelations"
14843: ClearInitialRelations(occurrence2)
14844: stepName = "occurrence2.PutTransform"
14845: occurrence2.PutTransform(0, 0, 0, 0, 0, 0)
14846: stepName = "doc.Relations3d.AddGround"
14847: ground3 = doc.Relations3d.AddGround(occurrence2)
14848: stepName = "helpers.ComponentFile"
14849: filename4 = ComponentFile(doc, "F10f-pin")
14850: stepName = "doc.Occurrences.AddByFilename"
14851: occurrence5 = doc.Occurrences.AddByFilename(filename4)
14852: stepName = "helpers.ClearInitialRelations"
14853: ClearInitialRelations(occurrence5)
14854: stepName = "occurrence5.PutTransform"
14855: occurrence5.PutTransform(0, 0, 0, 0, 0, 0)
14856: stepName = "helpers.FusionJoint"
14857: FusionJoint(doc, occurrence2, occurrence5, "slider", 0.0)
14858: stepName = "helpers.DriveJoint"
14859: DriveJoint(occurrence5, "slider", 0.005, 0)
14860: stepName = "helpers.CheckAssembly"
14861: CheckAssembly(doc, 2, 3, 2)
            Case "F10g"
14863: stepName = "helpers.ComponentFile"
14864: filename1 = ComponentFile(doc, "F10g-block")
14865: stepName = "doc.Occurrences.AddByFilename"
14866: occurrence2 = doc.Occurrences.AddByFilename(filename1)
14867: stepName = "helpers.ClearInitialRelations"
14868: ClearInitialRelations(occurrence2)
14869: stepName = "occurrence2.PutTransform"
14870: occurrence2.PutTransform(0, 0, 0, 0, 0, 0)
14871: stepName = "doc.Relations3d.AddGround"
14872: ground3 = doc.Relations3d.AddGround(occurrence2)
14873: stepName = "helpers.ComponentFile"
14874: filename4 = ComponentFile(doc, "F10g-pin")
14875: stepName = "doc.Occurrences.AddByFilename"
14876: occurrence5 = doc.Occurrences.AddByFilename(filename4)
14877: stepName = "helpers.ClearInitialRelations"
14878: ClearInitialRelations(occurrence5)
14879: stepName = "occurrence5.PutTransform"
14880: occurrence5.PutTransform(0, 0, 0, 0, 0, 0)
14881: stepName = "helpers.FusionJoint"
14882: FusionJoint(doc, occurrence2, occurrence5, "revolute", 0.0)
14883: stepName = "helpers.DriveJoint"
14884: DriveJoint(occurrence5, "revolute", 0.0, 90)
14885: stepName = "helpers.CheckAssembly"
14886: CheckAssembly(doc, 2, 3, 2)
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
14900: stepName = "helpers.BasePlane"
14901: plane1 = BasePlane(doc, "XZ")
14902: stepName = "doc.ProfileSets.Add"
14903: ps2 = doc.ProfileSets.Add()
14904: stepName = "ps2.Profiles.Add"
14905: profile3 = ps2.Profiles.Add(plane1)
14906: stepName = "profile3.Lines2d.AddBy2Points"
14907: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.04, 0.0, 0.0, 0), Coordinate(profile3, 0.04, 0.0, 0.0, 1))
14908: stepName = "profile3.Dimensions.Constraint"
14909: profile3.Dimensions.Constraint = False
14910: stepName = "profile3.Dimensions.AddLength"
14911: dimension5 = profile3.Dimensions.AddLength(line4)
14912: stepName = "profile3.Lines2d.AddBy2Points"
14913: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.04, 0.0, 0.0, 0), Coordinate(profile3, 0.04, 0.0, 0.0, 1), Coordinate(profile3, 0.04, 0.0, 0.005, 0), Coordinate(profile3, 0.04, 0.0, 0.005, 1))
14914: stepName = "profile3.Dimensions.Constraint"
14915: profile3.Dimensions.Constraint = False
14916: stepName = "profile3.Dimensions.AddLength"
14917: dimension7 = profile3.Dimensions.AddLength(line6)
14918: stepName = "profile3.Lines2d.AddBy2Points"
14919: line8 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.04, 0.0, 0.005, 0), Coordinate(profile3, 0.04, 0.0, 0.005, 1), Coordinate(profile3, 0.005, 0.0, 0.005, 0), Coordinate(profile3, 0.005, 0.0, 0.005, 1))
14920: stepName = "profile3.Dimensions.Constraint"
14921: profile3.Dimensions.Constraint = False
14922: stepName = "profile3.Dimensions.AddLength"
14923: dimension9 = profile3.Dimensions.AddLength(line8)
14924: stepName = "profile3.Lines2d.AddBy2Points"
14925: line10 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.005, 0.0, 0.005, 0), Coordinate(profile3, 0.005, 0.0, 0.005, 1), Coordinate(profile3, 0.005, 0.0, 0.03, 0), Coordinate(profile3, 0.005, 0.0, 0.03, 1))
14926: stepName = "profile3.Dimensions.Constraint"
14927: profile3.Dimensions.Constraint = False
14928: stepName = "profile3.Dimensions.AddLength"
14929: dimension11 = profile3.Dimensions.AddLength(line10)
14930: stepName = "profile3.Lines2d.AddBy2Points"
14931: line12 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.005, 0.0, 0.03, 0), Coordinate(profile3, 0.005, 0.0, 0.03, 1), Coordinate(profile3, 0.0, 0.0, 0.03, 0), Coordinate(profile3, 0.0, 0.0, 0.03, 1))
14932: stepName = "profile3.Dimensions.Constraint"
14933: profile3.Dimensions.Constraint = False
14934: stepName = "profile3.Dimensions.AddLength"
14935: dimension13 = profile3.Dimensions.AddLength(line12)
14936: stepName = "profile3.Lines2d.AddBy2Points"
14937: line14 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.03, 0), Coordinate(profile3, 0.0, 0.0, 0.03, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
14938: stepName = "profile3.Dimensions.Constraint"
14939: profile3.Dimensions.Constraint = False
14940: stepName = "profile3.Dimensions.AddLength"
14941: dimension15 = profile3.Dimensions.AddLength(line14)
14942: stepName = "profile3.Relations2d.AddKeypoint"
14943: profile3.Relations2d.AddKeypoint(line4, 1, line6, 0)
14944: stepName = "profile3.Relations2d.AddKeypoint"
14945: profile3.Relations2d.AddKeypoint(line6, 1, line8, 0)
14946: stepName = "profile3.Relations2d.AddKeypoint"
14947: profile3.Relations2d.AddKeypoint(line8, 1, line10, 0)
14948: stepName = "profile3.Relations2d.AddKeypoint"
14949: profile3.Relations2d.AddKeypoint(line10, 1, line12, 0)
14950: stepName = "profile3.Relations2d.AddKeypoint"
14951: profile3.Relations2d.AddKeypoint(line12, 1, line14, 0)
14952: stepName = "profile3.Relations2d.AddFix"
14953: profile3.Relations2d.AddFix(line4)
14954: stepName = "profile3.End"
14955: validation16 = profile3.[End](12)
14956: If CInt(validation16) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation16))
14957: stepName = "profile3.Visible"
14958: profile3.Visible = False
14959: stepName = "helpers.BodyVolume"
14960: volume17 = BodyVolume(doc)
14961: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
14962: array314 = TypedArray("Profile", New Object() {profile3})
14963: model = doc.Models.AddFiniteExtrudedProtrusion(1, array314, PlaneSide(plane1, 1, 2), 0.03)
14964: stepName = "helpers.CheckFeature"
14965: CheckFeature(doc, model, volume17, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
14966: stepName = "model.ExtrudedProtrusions.Item"
14967: feature18 = model.ExtrudedProtrusions.Item(1)
14968: stepName = "helpers.FaceAt"
14969: face19 = FaceAt(model, 0.025, 0.015, 0.005, 0, 0, 1)
14970: stepName = "doc.RefPlanes.AddParallelByDistance"
14971: plane20 = doc.RefPlanes.AddParallelByDistance(face19, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
14972: stepName = "doc.ProfileSets.Add"
14973: ps21 = doc.ProfileSets.Add()
14974: stepName = "ps21.Profiles.Add"
14975: profile22 = ps21.Profiles.Add(plane20)
14976: stepName = "profile22.Holes2d.Add"
14977: point23 = profile22.Holes2d.Add(Coordinate(profile22, 0.025, 0.015, 0.005, 0), Coordinate(profile22, 0.025, 0.015, 0.005, 1))
14978: stepName = "profile22.End"
14979: validation24 = profile22.[End](1)
14980: If CInt(validation24) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation24))
14981: stepName = "profile22.Visible"
14982: profile22.Visible = False
14983: stepName = "doc.HoleDataCollection.Add"
14984: holedata25 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.006, 0.0, 0.0, 0.0, 0.0, 0)
14985: stepName = "helpers.BodyVolume"
14986: volume27 = BodyVolume(doc)
14987: stepName = "model.Holes.AddThroughAll"
14988: hole26 = model.Holes.AddThroughAll(profile22, 1, holedata25)
14989: stepName = "helpers.CheckFeature"
14990: CheckFeature(doc, hole26, volume27, "change", "model.Holes.AddThroughAll", False)
            Case "D05a"
            Case "D06a"
14993: stepName = "helpers.BasePlane"
14994: plane1 = BasePlane(doc, "XY")
14995: stepName = "doc.ProfileSets.Add"
14996: ps2 = doc.ProfileSets.Add()
14997: stepName = "ps2.Profiles.Add"
14998: profile3 = ps2.Profiles.Add(plane1)
14999: stepName = "profile3.Lines2d.AddBy2Points"
15000: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.06, 0.0, 0.0, 0), Coordinate(profile3, 0.06, 0.0, 0.0, 1))
15001: stepName = "profile3.Dimensions.Constraint"
15002: profile3.Dimensions.Constraint = False
15003: stepName = "profile3.Dimensions.AddLength"
15004: dimension5 = profile3.Dimensions.AddLength(line4)
15005: stepName = "profile3.Lines2d.AddBy2Points"
15006: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.06, 0.0, 0.0, 0), Coordinate(profile3, 0.06, 0.0, 0.0, 1), Coordinate(profile3, 0.06, 0.02, 0.0, 0), Coordinate(profile3, 0.06, 0.02, 0.0, 1))
15007: stepName = "profile3.Dimensions.Constraint"
15008: profile3.Dimensions.Constraint = False
15009: stepName = "profile3.Dimensions.AddLength"
15010: dimension7 = profile3.Dimensions.AddLength(line6)
15011: stepName = "profile3.Lines2d.AddBy2Points"
15012: line8 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.06, 0.02, 0.0, 0), Coordinate(profile3, 0.06, 0.02, 0.0, 1), Coordinate(profile3, 0.04, 0.04, 0.0, 0), Coordinate(profile3, 0.04, 0.04, 0.0, 1))
15013: stepName = "profile3.Dimensions.Constraint"
15014: profile3.Dimensions.Constraint = False
15015: stepName = "profile3.Dimensions.AddLength"
15016: dimension9 = profile3.Dimensions.AddLength(line8)
15017: stepName = "profile3.Lines2d.AddBy2Points"
15018: line10 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.04, 0.04, 0.0, 0), Coordinate(profile3, 0.04, 0.04, 0.0, 1), Coordinate(profile3, 0.0, 0.04, 0.0, 0), Coordinate(profile3, 0.0, 0.04, 0.0, 1))
15019: stepName = "profile3.Dimensions.Constraint"
15020: profile3.Dimensions.Constraint = False
15021: stepName = "profile3.Dimensions.AddLength"
15022: dimension11 = profile3.Dimensions.AddLength(line10)
15023: stepName = "profile3.Lines2d.AddBy2Points"
15024: line12 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.04, 0.0, 0), Coordinate(profile3, 0.0, 0.04, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
15025: stepName = "profile3.Dimensions.Constraint"
15026: profile3.Dimensions.Constraint = False
15027: stepName = "profile3.Dimensions.AddLength"
15028: dimension13 = profile3.Dimensions.AddLength(line12)
15029: stepName = "profile3.Relations2d.AddKeypoint"
15030: profile3.Relations2d.AddKeypoint(line4, 1, line6, 0)
15031: stepName = "profile3.Relations2d.AddKeypoint"
15032: profile3.Relations2d.AddKeypoint(line6, 1, line8, 0)
15033: stepName = "profile3.Relations2d.AddKeypoint"
15034: profile3.Relations2d.AddKeypoint(line8, 1, line10, 0)
15035: stepName = "profile3.Relations2d.AddKeypoint"
15036: profile3.Relations2d.AddKeypoint(line10, 1, line12, 0)
15037: stepName = "profile3.Relations2d.AddFix"
15038: profile3.Relations2d.AddFix(line4)
15039: stepName = "profile3.End"
15040: validation14 = profile3.[End](12)
15041: If CInt(validation14) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation14))
15042: stepName = "profile3.Visible"
15043: profile3.Visible = False
15044: stepName = "helpers.BodyVolume"
15045: volume15 = BodyVolume(doc)
15046: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
15047: array315 = TypedArray("Profile", New Object() {profile3})
15048: model = doc.Models.AddFiniteExtrudedProtrusion(1, array315, PlaneSide(plane1, 2, 2), 0.01)
15049: stepName = "helpers.CheckFeature"
15050: CheckFeature(doc, model, volume15, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
15051: stepName = "model.ExtrudedProtrusions.Item"
15052: feature16 = model.ExtrudedProtrusions.Item(1)
15053: stepName = "helpers.FaceAt"
15054: face17 = FaceAt(model, 0.02, 0.02, 0.01, 0, 0, 1)
15055: stepName = "doc.RefPlanes.AddParallelByDistance"
15056: plane18 = doc.RefPlanes.AddParallelByDistance(face17, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
15057: stepName = "doc.ProfileSets.Add"
15058: ps19 = doc.ProfileSets.Add()
15059: stepName = "ps19.Profiles.Add"
15060: profile20 = ps19.Profiles.Add(plane18)
15061: stepName = "profile20.Holes2d.Add"
15062: point21 = profile20.Holes2d.Add(Coordinate(profile20, 0.02, 0.02, 0.01, 0), Coordinate(profile20, 0.02, 0.02, 0.01, 1))
15063: stepName = "profile20.End"
15064: validation22 = profile20.[End](1)
15065: If CInt(validation22) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation22))
15066: stepName = "profile20.Visible"
15067: profile20.Visible = False
15068: stepName = "doc.HoleDataCollection.Add"
15069: holedata23 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.01, 0.0, 0.0, 0.0, 0.0, 0)
15070: stepName = "helpers.BodyVolume"
15071: volume25 = BodyVolume(doc)
15072: stepName = "model.Holes.AddThroughAll"
15073: hole24 = model.Holes.AddThroughAll(profile20, 1, holedata23)
15074: stepName = "helpers.CheckFeature"
15075: CheckFeature(doc, hole24, volume25, "change", "model.Holes.AddThroughAll", False)
            Case "D08a"
            Case "D08b"
            Case "D09a"
            Case "D09b"
            Case "D11a"
            Case "A12a/A12-sub"
15082: stepName = "helpers.Dependency"
15083: filename1 = Dependency("P01a")
15084: stepName = "doc.Occurrences.AddByFilename"
15085: occurrence2 = doc.Occurrences.AddByFilename(filename1)
15086: stepName = "helpers.ClearInitialRelations"
15087: ClearInitialRelations(occurrence2)
15088: stepName = "occurrence2.PutTransform"
15089: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
15090: stepName = "doc.Relations3d.AddGround"
15091: ground3 = doc.Relations3d.AddGround(occurrence2)
15092: stepName = "helpers.Dependency"
15093: filename4 = Dependency("P16a")
15094: stepName = "doc.Occurrences.AddByFilename"
15095: occurrence5 = doc.Occurrences.AddByFilename(filename4)
15096: stepName = "helpers.ClearInitialRelations"
15097: ClearInitialRelations(occurrence5)
15098: stepName = "occurrence5.PutTransform"
15099: occurrence5.PutTransform(0.0, 0.0, 0.01, 0, 0, 0)
15100: stepName = "doc.Relations3d.AddGround"
15101: ground6 = doc.Relations3d.AddGround(occurrence5)
15102: stepName = "helpers.CheckAssembly"
15103: CheckAssembly(doc, 2, 2, 0)
            Case "A12b/A12-sub"
15105: stepName = "helpers.Dependency"
15106: filename1 = Dependency("P01a")
15107: stepName = "doc.Occurrences.AddByFilename"
15108: occurrence2 = doc.Occurrences.AddByFilename(filename1)
15109: stepName = "helpers.ClearInitialRelations"
15110: ClearInitialRelations(occurrence2)
15111: stepName = "occurrence2.PutTransform"
15112: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
15113: stepName = "doc.Relations3d.AddGround"
15114: ground3 = doc.Relations3d.AddGround(occurrence2)
15115: stepName = "helpers.Dependency"
15116: filename4 = Dependency("P16a")
15117: stepName = "doc.Occurrences.AddByFilename"
15118: occurrence5 = doc.Occurrences.AddByFilename(filename4)
15119: stepName = "helpers.ClearInitialRelations"
15120: ClearInitialRelations(occurrence5)
15121: stepName = "occurrence5.PutTransform"
15122: occurrence5.PutTransform(0.0, 0.0, 0.01, 0, 0, 0)
15123: stepName = "doc.Relations3d.AddGround"
15124: ground6 = doc.Relations3d.AddGround(occurrence5)
15125: stepName = "helpers.CheckAssembly"
15126: CheckAssembly(doc, 2, 2, 0)
            Case "A12c/A12-sub"
15128: stepName = "helpers.Dependency"
15129: filename1 = Dependency("P01a")
15130: stepName = "doc.Occurrences.AddByFilename"
15131: occurrence2 = doc.Occurrences.AddByFilename(filename1)
15132: stepName = "helpers.ClearInitialRelations"
15133: ClearInitialRelations(occurrence2)
15134: stepName = "occurrence2.PutTransform"
15135: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
15136: stepName = "doc.Relations3d.AddGround"
15137: ground3 = doc.Relations3d.AddGround(occurrence2)
15138: stepName = "helpers.Dependency"
15139: filename4 = Dependency("P16a")
15140: stepName = "doc.Occurrences.AddByFilename"
15141: occurrence5 = doc.Occurrences.AddByFilename(filename4)
15142: stepName = "helpers.ClearInitialRelations"
15143: ClearInitialRelations(occurrence5)
15144: stepName = "occurrence5.PutTransform"
15145: occurrence5.PutTransform(0.0, 0.0, 0.01, 0, 0, 0)
15146: stepName = "doc.Relations3d.AddGround"
15147: ground6 = doc.Relations3d.AddGround(occurrence5)
15148: stepName = "helpers.CheckAssembly"
15149: CheckAssembly(doc, 2, 2, 0)
            Case "A13a/A13-pair"
15151: stepName = "helpers.Dependency"
15152: filename1 = Dependency("P01a")
15153: stepName = "doc.Occurrences.AddByFilename"
15154: occurrence2 = doc.Occurrences.AddByFilename(filename1)
15155: stepName = "helpers.ClearInitialRelations"
15156: ClearInitialRelations(occurrence2)
15157: stepName = "occurrence2.PutTransform"
15158: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
15159: stepName = "doc.Relations3d.AddGround"
15160: ground3 = doc.Relations3d.AddGround(occurrence2)
15161: stepName = "helpers.Dependency"
15162: filename4 = Dependency("P16a")
15163: stepName = "doc.Occurrences.AddByFilename"
15164: occurrence5 = doc.Occurrences.AddByFilename(filename4)
15165: stepName = "helpers.ClearInitialRelations"
15166: ClearInitialRelations(occurrence5)
15167: stepName = "occurrence5.PutTransform"
15168: occurrence5.PutTransform(0.0, 0.0, 0.01, 0, 0, 0)
15169: stepName = "doc.Relations3d.AddGround"
15170: ground6 = doc.Relations3d.AddGround(occurrence5)
15171: stepName = "helpers.CheckAssembly"
15172: CheckAssembly(doc, 2, 2, 0)
            Case "A13a/A13-mid"
15174: stepName = "helpers.Dependency"
15175: filename1 = Dependency("P02a")
15176: stepName = "doc.Occurrences.AddByFilename"
15177: occurrence2 = doc.Occurrences.AddByFilename(filename1)
15178: stepName = "helpers.ClearInitialRelations"
15179: ClearInitialRelations(occurrence2)
15180: stepName = "occurrence2.PutTransform"
15181: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
15182: stepName = "doc.Relations3d.AddGround"
15183: ground3 = doc.Relations3d.AddGround(occurrence2)
15184: stepName = "helpers.SubAssemblyFile"
15185: filename4 = SubAssemblyFile(doc, "A13a/A13-pair", "A13-pair")
15186: stepName = "doc.Occurrences.AddByFilename"
15187: occurrence5 = doc.Occurrences.AddByFilename(filename4)
15188: stepName = "helpers.ClearInitialRelations"
15189: ClearInitialRelations(occurrence5)
15190: stepName = "occurrence5.PutTransform"
15191: occurrence5.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
15192: stepName = "doc.Relations3d.AddGround"
15193: ground6 = doc.Relations3d.AddGround(occurrence5)
15194: stepName = "helpers.CheckAssembly"
15195: CheckAssembly(doc, 2, 2, 0)
            Case "A13b/A13-pair"
15197: stepName = "helpers.Dependency"
15198: filename1 = Dependency("P01a")
15199: stepName = "doc.Occurrences.AddByFilename"
15200: occurrence2 = doc.Occurrences.AddByFilename(filename1)
15201: stepName = "helpers.ClearInitialRelations"
15202: ClearInitialRelations(occurrence2)
15203: stepName = "occurrence2.PutTransform"
15204: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
15205: stepName = "doc.Relations3d.AddGround"
15206: ground3 = doc.Relations3d.AddGround(occurrence2)
15207: stepName = "helpers.Dependency"
15208: filename4 = Dependency("P16a")
15209: stepName = "doc.Occurrences.AddByFilename"
15210: occurrence5 = doc.Occurrences.AddByFilename(filename4)
15211: stepName = "helpers.ClearInitialRelations"
15212: ClearInitialRelations(occurrence5)
15213: stepName = "occurrence5.PutTransform"
15214: occurrence5.PutTransform(0.0, 0.0, 0.01, 0, 0, 0)
15215: stepName = "doc.Relations3d.AddGround"
15216: ground6 = doc.Relations3d.AddGround(occurrence5)
15217: stepName = "helpers.CheckAssembly"
15218: CheckAssembly(doc, 2, 2, 0)
            Case "A13b/A13-mid"
15220: stepName = "helpers.Dependency"
15221: filename1 = Dependency("P02a")
15222: stepName = "doc.Occurrences.AddByFilename"
15223: occurrence2 = doc.Occurrences.AddByFilename(filename1)
15224: stepName = "helpers.ClearInitialRelations"
15225: ClearInitialRelations(occurrence2)
15226: stepName = "occurrence2.PutTransform"
15227: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
15228: stepName = "doc.Relations3d.AddGround"
15229: ground3 = doc.Relations3d.AddGround(occurrence2)
15230: stepName = "helpers.SubAssemblyFile"
15231: filename4 = SubAssemblyFile(doc, "A13b/A13-pair", "A13-pair")
15232: stepName = "doc.Occurrences.AddByFilename"
15233: occurrence5 = doc.Occurrences.AddByFilename(filename4)
15234: stepName = "helpers.ClearInitialRelations"
15235: ClearInitialRelations(occurrence5)
15236: stepName = "occurrence5.PutTransform"
15237: occurrence5.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
15238: stepName = "doc.Relations3d.AddGround"
15239: ground6 = doc.Relations3d.AddGround(occurrence5)
15240: stepName = "helpers.CheckAssembly"
15241: CheckAssembly(doc, 2, 2, 0)
            Case "A21a/A21-pair"
15243: stepName = "helpers.Dependency"
15244: filename1 = Dependency("P01a")
15245: stepName = "doc.Occurrences.AddByFilename"
15246: occurrence2 = doc.Occurrences.AddByFilename(filename1)
15247: stepName = "helpers.ClearInitialRelations"
15248: ClearInitialRelations(occurrence2)
15249: stepName = "occurrence2.PutTransform"
15250: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
15251: stepName = "doc.Relations3d.AddGround"
15252: ground3 = doc.Relations3d.AddGround(occurrence2)
15253: stepName = "helpers.Dependency"
15254: filename4 = Dependency("P16a")
15255: stepName = "doc.Occurrences.AddByFilename"
15256: occurrence5 = doc.Occurrences.AddByFilename(filename4)
15257: stepName = "helpers.ClearInitialRelations"
15258: ClearInitialRelations(occurrence5)
15259: stepName = "occurrence5.PutTransform"
15260: occurrence5.PutTransform(0.0, 0.0, 0.01, 0, 0, 0)
15261: stepName = "doc.Relations3d.AddGround"
15262: ground6 = doc.Relations3d.AddGround(occurrence5)
15263: stepName = "helpers.CheckAssembly"
15264: CheckAssembly(doc, 2, 2, 0)
            Case "A21b/A21-pair"
15266: stepName = "helpers.Dependency"
15267: filename1 = Dependency("P01a")
15268: stepName = "doc.Occurrences.AddByFilename"
15269: occurrence2 = doc.Occurrences.AddByFilename(filename1)
15270: stepName = "helpers.ClearInitialRelations"
15271: ClearInitialRelations(occurrence2)
15272: stepName = "occurrence2.PutTransform"
15273: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
15274: stepName = "doc.Relations3d.AddGround"
15275: ground3 = doc.Relations3d.AddGround(occurrence2)
15276: stepName = "helpers.Dependency"
15277: filename4 = Dependency("P16a")
15278: stepName = "doc.Occurrences.AddByFilename"
15279: occurrence5 = doc.Occurrences.AddByFilename(filename4)
15280: stepName = "helpers.ClearInitialRelations"
15281: ClearInitialRelations(occurrence5)
15282: stepName = "occurrence5.PutTransform"
15283: occurrence5.PutTransform(0.0, 0.0, 0.01, 0, 0, 0)
15284: stepName = "doc.Relations3d.AddGround"
15285: ground6 = doc.Relations3d.AddGround(occurrence5)
15286: stepName = "helpers.CheckAssembly"
15287: CheckAssembly(doc, 2, 2, 0)
            Case "A21c/A21-pair"
15289: stepName = "helpers.Dependency"
15290: filename1 = Dependency("P01a")
15291: stepName = "doc.Occurrences.AddByFilename"
15292: occurrence2 = doc.Occurrences.AddByFilename(filename1)
15293: stepName = "helpers.ClearInitialRelations"
15294: ClearInitialRelations(occurrence2)
15295: stepName = "occurrence2.PutTransform"
15296: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
15297: stepName = "doc.Relations3d.AddGround"
15298: ground3 = doc.Relations3d.AddGround(occurrence2)
15299: stepName = "helpers.Dependency"
15300: filename4 = Dependency("P16a")
15301: stepName = "doc.Occurrences.AddByFilename"
15302: occurrence5 = doc.Occurrences.AddByFilename(filename4)
15303: stepName = "helpers.ClearInitialRelations"
15304: ClearInitialRelations(occurrence5)
15305: stepName = "occurrence5.PutTransform"
15306: occurrence5.PutTransform(0.0, 0.0, 0.01, 0, 0, 0)
15307: stepName = "doc.Relations3d.AddGround"
15308: ground6 = doc.Relations3d.AddGround(occurrence5)
15309: stepName = "helpers.CheckAssembly"
15310: CheckAssembly(doc, 2, 2, 0)
            Case "A22a/A21-pair"
15312: stepName = "helpers.Dependency"
15313: filename1 = Dependency("P01a")
15314: stepName = "doc.Occurrences.AddByFilename"
15315: occurrence2 = doc.Occurrences.AddByFilename(filename1)
15316: stepName = "helpers.ClearInitialRelations"
15317: ClearInitialRelations(occurrence2)
15318: stepName = "occurrence2.PutTransform"
15319: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
15320: stepName = "doc.Relations3d.AddGround"
15321: ground3 = doc.Relations3d.AddGround(occurrence2)
15322: stepName = "helpers.Dependency"
15323: filename4 = Dependency("P16a")
15324: stepName = "doc.Occurrences.AddByFilename"
15325: occurrence5 = doc.Occurrences.AddByFilename(filename4)
15326: stepName = "helpers.ClearInitialRelations"
15327: ClearInitialRelations(occurrence5)
15328: stepName = "occurrence5.PutTransform"
15329: occurrence5.PutTransform(0.0, 0.0, 0.01, 0, 0, 0)
15330: stepName = "doc.Relations3d.AddGround"
15331: ground6 = doc.Relations3d.AddGround(occurrence5)
15332: stepName = "helpers.CheckAssembly"
15333: CheckAssembly(doc, 2, 2, 0)
            Case "A22b/A21-pair"
15335: stepName = "helpers.Dependency"
15336: filename1 = Dependency("P01a")
15337: stepName = "doc.Occurrences.AddByFilename"
15338: occurrence2 = doc.Occurrences.AddByFilename(filename1)
15339: stepName = "helpers.ClearInitialRelations"
15340: ClearInitialRelations(occurrence2)
15341: stepName = "occurrence2.PutTransform"
15342: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
15343: stepName = "doc.Relations3d.AddGround"
15344: ground3 = doc.Relations3d.AddGround(occurrence2)
15345: stepName = "helpers.Dependency"
15346: filename4 = Dependency("P16a")
15347: stepName = "doc.Occurrences.AddByFilename"
15348: occurrence5 = doc.Occurrences.AddByFilename(filename4)
15349: stepName = "helpers.ClearInitialRelations"
15350: ClearInitialRelations(occurrence5)
15351: stepName = "occurrence5.PutTransform"
15352: occurrence5.PutTransform(0.0, 0.0, 0.01, 0, 0, 0)
15353: stepName = "doc.Relations3d.AddGround"
15354: ground6 = doc.Relations3d.AddGround(occurrence5)
15355: stepName = "helpers.CheckAssembly"
15356: CheckAssembly(doc, 2, 2, 0)
            Case "A24a/A24-pair"
15358: stepName = "helpers.Dependency"
15359: filename1 = Dependency("P01a")
15360: stepName = "doc.Occurrences.AddByFilename"
15361: occurrence2 = doc.Occurrences.AddByFilename(filename1)
15362: stepName = "helpers.ClearInitialRelations"
15363: ClearInitialRelations(occurrence2)
15364: stepName = "occurrence2.PutTransform"
15365: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
15366: stepName = "doc.Relations3d.AddGround"
15367: ground3 = doc.Relations3d.AddGround(occurrence2)
15368: stepName = "helpers.Dependency"
15369: filename4 = Dependency("P16a")
15370: stepName = "doc.Occurrences.AddByFilename"
15371: occurrence5 = doc.Occurrences.AddByFilename(filename4)
15372: stepName = "helpers.ClearInitialRelations"
15373: ClearInitialRelations(occurrence5)
15374: stepName = "occurrence5.PutTransform"
15375: occurrence5.PutTransform(0.0, 0.0, 0.01, 0, 0, 0)
15376: stepName = "occurrence5.OccurrenceDocument.Models.Item"
15377: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
15378: stepName = "helpers.FaceAt"
15379: face7 = FaceAt(componentmodel6, 0.0, 0.0, 0.0, 0, 0, -1)
15380: stepName = "doc.CreateReference"
15381: reference8 = doc.CreateReference(occurrence5, face7)
15382: stepName = "occurrence2.OccurrenceDocument.Models.Item"
15383: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
15384: stepName = "helpers.FaceAt"
15385: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.01, 0, 0, 1)
15386: stepName = "doc.CreateReference"
15387: reference11 = doc.CreateReference(occurrence2, face10)
15388: stepName = "doc.Relations3d.AddPlanar"
15389: array316 = TypedArray("Double", New Object() {0.0, 0.0, 0.0})
15390: array317 = TypedArray("Double", New Object() {0.0, 0.0, 0.01})
15391: relation12 = doc.Relations3d.AddPlanar(reference8, reference11, False, array316, array317)
15392: stepName = "relation12.FixedOffset"
15393: relation12.FixedOffset = True
15394: stepName = "relation12.Offset"
15395: relation12.Offset = 0.0
15396: stepName = "relation12.NormalsAligned"
15397: relation12.NormalsAligned = False
15398: stepName = "helpers.CheckJoint"
15399: CheckJoint(relation12, "planar", 0.0, 0.0, False)
15400: stepName = "helpers.CheckAssembly"
15401: CheckAssembly(doc, 2, 2, 1)
            Case "A24b/A24-pair"
15403: stepName = "helpers.Dependency"
15404: filename1 = Dependency("P01a")
15405: stepName = "doc.Occurrences.AddByFilename"
15406: occurrence2 = doc.Occurrences.AddByFilename(filename1)
15407: stepName = "helpers.ClearInitialRelations"
15408: ClearInitialRelations(occurrence2)
15409: stepName = "occurrence2.PutTransform"
15410: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
15411: stepName = "doc.Relations3d.AddGround"
15412: ground3 = doc.Relations3d.AddGround(occurrence2)
15413: stepName = "helpers.Dependency"
15414: filename4 = Dependency("P16a")
15415: stepName = "doc.Occurrences.AddByFilename"
15416: occurrence5 = doc.Occurrences.AddByFilename(filename4)
15417: stepName = "helpers.ClearInitialRelations"
15418: ClearInitialRelations(occurrence5)
15419: stepName = "occurrence5.PutTransform"
15420: occurrence5.PutTransform(0.0, 0.0, 0.01, 0, 0, 0)
15421: stepName = "occurrence5.OccurrenceDocument.Models.Item"
15422: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
15423: stepName = "helpers.FaceAt"
15424: face7 = FaceAt(componentmodel6, 0.0, 0.0, 0.0, 0, 0, -1)
15425: stepName = "doc.CreateReference"
15426: reference8 = doc.CreateReference(occurrence5, face7)
15427: stepName = "occurrence2.OccurrenceDocument.Models.Item"
15428: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
15429: stepName = "helpers.FaceAt"
15430: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.01, 0, 0, 1)
15431: stepName = "doc.CreateReference"
15432: reference11 = doc.CreateReference(occurrence2, face10)
15433: stepName = "doc.Relations3d.AddPlanar"
15434: array318 = TypedArray("Double", New Object() {0.0, 0.0, 0.0})
15435: array319 = TypedArray("Double", New Object() {0.0, 0.0, 0.01})
15436: relation12 = doc.Relations3d.AddPlanar(reference8, reference11, False, array318, array319)
15437: stepName = "relation12.FixedOffset"
15438: relation12.FixedOffset = True
15439: stepName = "relation12.Offset"
15440: relation12.Offset = 0.0
15441: stepName = "relation12.NormalsAligned"
15442: relation12.NormalsAligned = False
15443: stepName = "helpers.CheckJoint"
15444: CheckJoint(relation12, "planar", 0.0, 0.0, False)
15445: stepName = "helpers.CheckAssembly"
15446: CheckAssembly(doc, 2, 2, 1)
            Case "F10a-block"
15448: stepName = "helpers.BasePlane"
15449: plane1 = BasePlane(doc, "XY")
15450: stepName = "doc.ProfileSets.Add"
15451: ps2 = doc.ProfileSets.Add()
15452: stepName = "ps2.Profiles.Add"
15453: profile3 = ps2.Profiles.Add(plane1)
15454: stepName = "profile3.Lines2d.AddBy2Points"
15455: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
15456: stepName = "profile3.Lines2d.AddBy2Points"
15457: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
15458: stepName = "profile3.Lines2d.AddBy2Points"
15459: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
15460: stepName = "profile3.Lines2d.AddBy2Points"
15461: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
15462: stepName = "profile3.Relations2d.AddKeypoint"
15463: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
15464: stepName = "profile3.Relations2d.AddKeypoint"
15465: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
15466: stepName = "profile3.Relations2d.AddKeypoint"
15467: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
15468: stepName = "profile3.Relations2d.AddKeypoint"
15469: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
15470: stepName = "profile3.Relations2d.AddFix"
15471: profile3.Relations2d.AddFix(line4)
15472: stepName = "profile3.Relations2d.AddFix"
15473: profile3.Relations2d.AddFix(line6)
15474: stepName = "profile3.Dimensions.Constraint"
15475: profile3.Dimensions.Constraint = False
15476: stepName = "profile3.Dimensions.AddLength"
15477: dimension8 = profile3.Dimensions.AddLength(line4)
15478: stepName = "profile3.Dimensions.AddLength"
15479: dimension9 = profile3.Dimensions.AddLength(line5)
15480: stepName = "profile3.End"
15481: validation10 = profile3.[End](12)
15482: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
15483: stepName = "profile3.Visible"
15484: profile3.Visible = False
15485: stepName = "helpers.BodyVolume"
15486: volume11 = BodyVolume(doc)
15487: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
15488: array320 = TypedArray("Profile", New Object() {profile3})
15489: model = doc.Models.AddFiniteExtrudedProtrusion(1, array320, PlaneSide(plane1, 2, 2), 0.01)
15490: stepName = "helpers.CheckFeature"
15491: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
15492: stepName = "model.ExtrudedProtrusions.Item"
15493: feature12 = model.ExtrudedProtrusions.Item(1)
            Case "F10a-pin"
15495: stepName = "helpers.BasePlane"
15496: plane1 = BasePlane(doc, "XY")
15497: stepName = "doc.ProfileSets.Add"
15498: ps2 = doc.ProfileSets.Add()
15499: stepName = "ps2.Profiles.Add"
15500: profile3 = ps2.Profiles.Add(plane1)
15501: stepName = "profile3.Circles2d.AddByCenterRadius"
15502: circle4 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), 0.0025)
15503: stepName = "profile3.Relations2d.AddFix"
15504: profile3.Relations2d.AddFix(circle4)
15505: stepName = "profile3.Dimensions.Constraint"
15506: profile3.Dimensions.Constraint = False
15507: stepName = "profile3.Dimensions.AddCircularDiameter"
15508: dimension5 = profile3.Dimensions.AddCircularDiameter(circle4)
15509: stepName = "profile3.End"
15510: validation6 = profile3.[End](12)
15511: If CInt(validation6) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation6))
15512: stepName = "profile3.Visible"
15513: profile3.Visible = False
15514: stepName = "helpers.BodyVolume"
15515: volume7 = BodyVolume(doc)
15516: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
15517: array321 = TypedArray("Profile", New Object() {profile3})
15518: model = doc.Models.AddFiniteExtrudedProtrusion(1, array321, PlaneSide(plane1, 2, 2), 0.02)
15519: stepName = "helpers.CheckFeature"
15520: CheckFeature(doc, model, volume7, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
15521: stepName = "model.ExtrudedProtrusions.Item"
15522: feature8 = model.ExtrudedProtrusions.Item(1)
            Case "F10b-block"
15524: stepName = "helpers.BasePlane"
15525: plane1 = BasePlane(doc, "XY")
15526: stepName = "doc.ProfileSets.Add"
15527: ps2 = doc.ProfileSets.Add()
15528: stepName = "ps2.Profiles.Add"
15529: profile3 = ps2.Profiles.Add(plane1)
15530: stepName = "profile3.Lines2d.AddBy2Points"
15531: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
15532: stepName = "profile3.Lines2d.AddBy2Points"
15533: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
15534: stepName = "profile3.Lines2d.AddBy2Points"
15535: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
15536: stepName = "profile3.Lines2d.AddBy2Points"
15537: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
15538: stepName = "profile3.Relations2d.AddKeypoint"
15539: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
15540: stepName = "profile3.Relations2d.AddKeypoint"
15541: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
15542: stepName = "profile3.Relations2d.AddKeypoint"
15543: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
15544: stepName = "profile3.Relations2d.AddKeypoint"
15545: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
15546: stepName = "profile3.Relations2d.AddFix"
15547: profile3.Relations2d.AddFix(line4)
15548: stepName = "profile3.Relations2d.AddFix"
15549: profile3.Relations2d.AddFix(line6)
15550: stepName = "profile3.Dimensions.Constraint"
15551: profile3.Dimensions.Constraint = False
15552: stepName = "profile3.Dimensions.AddLength"
15553: dimension8 = profile3.Dimensions.AddLength(line4)
15554: stepName = "profile3.Dimensions.AddLength"
15555: dimension9 = profile3.Dimensions.AddLength(line5)
15556: stepName = "profile3.End"
15557: validation10 = profile3.[End](12)
15558: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
15559: stepName = "profile3.Visible"
15560: profile3.Visible = False
15561: stepName = "helpers.BodyVolume"
15562: volume11 = BodyVolume(doc)
15563: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
15564: array322 = TypedArray("Profile", New Object() {profile3})
15565: model = doc.Models.AddFiniteExtrudedProtrusion(1, array322, PlaneSide(plane1, 2, 2), 0.01)
15566: stepName = "helpers.CheckFeature"
15567: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
15568: stepName = "model.ExtrudedProtrusions.Item"
15569: feature12 = model.ExtrudedProtrusions.Item(1)
            Case "F10b-pin"
15571: stepName = "helpers.BasePlane"
15572: plane1 = BasePlane(doc, "XY")
15573: stepName = "doc.ProfileSets.Add"
15574: ps2 = doc.ProfileSets.Add()
15575: stepName = "ps2.Profiles.Add"
15576: profile3 = ps2.Profiles.Add(plane1)
15577: stepName = "profile3.Circles2d.AddByCenterRadius"
15578: circle4 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), 0.0025)
15579: stepName = "profile3.Relations2d.AddFix"
15580: profile3.Relations2d.AddFix(circle4)
15581: stepName = "profile3.Dimensions.Constraint"
15582: profile3.Dimensions.Constraint = False
15583: stepName = "profile3.Dimensions.AddCircularDiameter"
15584: dimension5 = profile3.Dimensions.AddCircularDiameter(circle4)
15585: stepName = "profile3.End"
15586: validation6 = profile3.[End](12)
15587: If CInt(validation6) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation6))
15588: stepName = "profile3.Visible"
15589: profile3.Visible = False
15590: stepName = "helpers.BodyVolume"
15591: volume7 = BodyVolume(doc)
15592: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
15593: array323 = TypedArray("Profile", New Object() {profile3})
15594: model = doc.Models.AddFiniteExtrudedProtrusion(1, array323, PlaneSide(plane1, 2, 2), 0.02)
15595: stepName = "helpers.CheckFeature"
15596: CheckFeature(doc, model, volume7, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
15597: stepName = "model.ExtrudedProtrusions.Item"
15598: feature8 = model.ExtrudedProtrusions.Item(1)
            Case "F10c-block"
15600: stepName = "helpers.BasePlane"
15601: plane1 = BasePlane(doc, "XY")
15602: stepName = "doc.ProfileSets.Add"
15603: ps2 = doc.ProfileSets.Add()
15604: stepName = "ps2.Profiles.Add"
15605: profile3 = ps2.Profiles.Add(plane1)
15606: stepName = "profile3.Lines2d.AddBy2Points"
15607: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
15608: stepName = "profile3.Lines2d.AddBy2Points"
15609: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
15610: stepName = "profile3.Lines2d.AddBy2Points"
15611: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
15612: stepName = "profile3.Lines2d.AddBy2Points"
15613: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
15614: stepName = "profile3.Relations2d.AddKeypoint"
15615: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
15616: stepName = "profile3.Relations2d.AddKeypoint"
15617: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
15618: stepName = "profile3.Relations2d.AddKeypoint"
15619: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
15620: stepName = "profile3.Relations2d.AddKeypoint"
15621: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
15622: stepName = "profile3.Relations2d.AddFix"
15623: profile3.Relations2d.AddFix(line4)
15624: stepName = "profile3.Relations2d.AddFix"
15625: profile3.Relations2d.AddFix(line6)
15626: stepName = "profile3.Dimensions.Constraint"
15627: profile3.Dimensions.Constraint = False
15628: stepName = "profile3.Dimensions.AddLength"
15629: dimension8 = profile3.Dimensions.AddLength(line4)
15630: stepName = "profile3.Dimensions.AddLength"
15631: dimension9 = profile3.Dimensions.AddLength(line5)
15632: stepName = "profile3.End"
15633: validation10 = profile3.[End](12)
15634: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
15635: stepName = "profile3.Visible"
15636: profile3.Visible = False
15637: stepName = "helpers.BodyVolume"
15638: volume11 = BodyVolume(doc)
15639: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
15640: array324 = TypedArray("Profile", New Object() {profile3})
15641: model = doc.Models.AddFiniteExtrudedProtrusion(1, array324, PlaneSide(plane1, 2, 2), 0.01)
15642: stepName = "helpers.CheckFeature"
15643: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
15644: stepName = "model.ExtrudedProtrusions.Item"
15645: feature12 = model.ExtrudedProtrusions.Item(1)
            Case "F10c-pin"
15647: stepName = "helpers.BasePlane"
15648: plane1 = BasePlane(doc, "XY")
15649: stepName = "doc.ProfileSets.Add"
15650: ps2 = doc.ProfileSets.Add()
15651: stepName = "ps2.Profiles.Add"
15652: profile3 = ps2.Profiles.Add(plane1)
15653: stepName = "profile3.Circles2d.AddByCenterRadius"
15654: circle4 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), 0.0025)
15655: stepName = "profile3.Relations2d.AddFix"
15656: profile3.Relations2d.AddFix(circle4)
15657: stepName = "profile3.Dimensions.Constraint"
15658: profile3.Dimensions.Constraint = False
15659: stepName = "profile3.Dimensions.AddCircularDiameter"
15660: dimension5 = profile3.Dimensions.AddCircularDiameter(circle4)
15661: stepName = "profile3.End"
15662: validation6 = profile3.[End](12)
15663: If CInt(validation6) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation6))
15664: stepName = "profile3.Visible"
15665: profile3.Visible = False
15666: stepName = "helpers.BodyVolume"
15667: volume7 = BodyVolume(doc)
15668: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
15669: array325 = TypedArray("Profile", New Object() {profile3})
15670: model = doc.Models.AddFiniteExtrudedProtrusion(1, array325, PlaneSide(plane1, 2, 2), 0.02)
15671: stepName = "helpers.CheckFeature"
15672: CheckFeature(doc, model, volume7, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
15673: stepName = "model.ExtrudedProtrusions.Item"
15674: feature8 = model.ExtrudedProtrusions.Item(1)
            Case "F10d-block"
15676: stepName = "helpers.BasePlane"
15677: plane1 = BasePlane(doc, "XY")
15678: stepName = "doc.ProfileSets.Add"
15679: ps2 = doc.ProfileSets.Add()
15680: stepName = "ps2.Profiles.Add"
15681: profile3 = ps2.Profiles.Add(plane1)
15682: stepName = "profile3.Lines2d.AddBy2Points"
15683: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
15684: stepName = "profile3.Lines2d.AddBy2Points"
15685: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
15686: stepName = "profile3.Lines2d.AddBy2Points"
15687: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
15688: stepName = "profile3.Lines2d.AddBy2Points"
15689: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
15690: stepName = "profile3.Relations2d.AddKeypoint"
15691: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
15692: stepName = "profile3.Relations2d.AddKeypoint"
15693: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
15694: stepName = "profile3.Relations2d.AddKeypoint"
15695: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
15696: stepName = "profile3.Relations2d.AddKeypoint"
15697: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
15698: stepName = "profile3.Relations2d.AddFix"
15699: profile3.Relations2d.AddFix(line4)
15700: stepName = "profile3.Relations2d.AddFix"
15701: profile3.Relations2d.AddFix(line6)
15702: stepName = "profile3.Dimensions.Constraint"
15703: profile3.Dimensions.Constraint = False
15704: stepName = "profile3.Dimensions.AddLength"
15705: dimension8 = profile3.Dimensions.AddLength(line4)
15706: stepName = "profile3.Dimensions.AddLength"
15707: dimension9 = profile3.Dimensions.AddLength(line5)
15708: stepName = "profile3.End"
15709: validation10 = profile3.[End](12)
15710: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
15711: stepName = "profile3.Visible"
15712: profile3.Visible = False
15713: stepName = "helpers.BodyVolume"
15714: volume11 = BodyVolume(doc)
15715: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
15716: array326 = TypedArray("Profile", New Object() {profile3})
15717: model = doc.Models.AddFiniteExtrudedProtrusion(1, array326, PlaneSide(plane1, 2, 2), 0.01)
15718: stepName = "helpers.CheckFeature"
15719: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
15720: stepName = "model.ExtrudedProtrusions.Item"
15721: feature12 = model.ExtrudedProtrusions.Item(1)
            Case "F10d-pin"
15723: stepName = "helpers.BasePlane"
15724: plane1 = BasePlane(doc, "XY")
15725: stepName = "doc.ProfileSets.Add"
15726: ps2 = doc.ProfileSets.Add()
15727: stepName = "ps2.Profiles.Add"
15728: profile3 = ps2.Profiles.Add(plane1)
15729: stepName = "profile3.Circles2d.AddByCenterRadius"
15730: circle4 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), 0.0025)
15731: stepName = "profile3.Relations2d.AddFix"
15732: profile3.Relations2d.AddFix(circle4)
15733: stepName = "profile3.Dimensions.Constraint"
15734: profile3.Dimensions.Constraint = False
15735: stepName = "profile3.Dimensions.AddCircularDiameter"
15736: dimension5 = profile3.Dimensions.AddCircularDiameter(circle4)
15737: stepName = "profile3.End"
15738: validation6 = profile3.[End](12)
15739: If CInt(validation6) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation6))
15740: stepName = "profile3.Visible"
15741: profile3.Visible = False
15742: stepName = "helpers.BodyVolume"
15743: volume7 = BodyVolume(doc)
15744: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
15745: array327 = TypedArray("Profile", New Object() {profile3})
15746: model = doc.Models.AddFiniteExtrudedProtrusion(1, array327, PlaneSide(plane1, 2, 2), 0.02)
15747: stepName = "helpers.CheckFeature"
15748: CheckFeature(doc, model, volume7, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
15749: stepName = "model.ExtrudedProtrusions.Item"
15750: feature8 = model.ExtrudedProtrusions.Item(1)
            Case "F10e-block"
15752: stepName = "helpers.BasePlane"
15753: plane1 = BasePlane(doc, "XY")
15754: stepName = "doc.ProfileSets.Add"
15755: ps2 = doc.ProfileSets.Add()
15756: stepName = "ps2.Profiles.Add"
15757: profile3 = ps2.Profiles.Add(plane1)
15758: stepName = "profile3.Lines2d.AddBy2Points"
15759: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
15760: stepName = "profile3.Lines2d.AddBy2Points"
15761: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
15762: stepName = "profile3.Lines2d.AddBy2Points"
15763: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
15764: stepName = "profile3.Lines2d.AddBy2Points"
15765: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
15766: stepName = "profile3.Relations2d.AddKeypoint"
15767: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
15768: stepName = "profile3.Relations2d.AddKeypoint"
15769: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
15770: stepName = "profile3.Relations2d.AddKeypoint"
15771: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
15772: stepName = "profile3.Relations2d.AddKeypoint"
15773: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
15774: stepName = "profile3.Relations2d.AddFix"
15775: profile3.Relations2d.AddFix(line4)
15776: stepName = "profile3.Relations2d.AddFix"
15777: profile3.Relations2d.AddFix(line6)
15778: stepName = "profile3.Dimensions.Constraint"
15779: profile3.Dimensions.Constraint = False
15780: stepName = "profile3.Dimensions.AddLength"
15781: dimension8 = profile3.Dimensions.AddLength(line4)
15782: stepName = "profile3.Dimensions.AddLength"
15783: dimension9 = profile3.Dimensions.AddLength(line5)
15784: stepName = "profile3.End"
15785: validation10 = profile3.[End](12)
15786: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
15787: stepName = "profile3.Visible"
15788: profile3.Visible = False
15789: stepName = "helpers.BodyVolume"
15790: volume11 = BodyVolume(doc)
15791: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
15792: array328 = TypedArray("Profile", New Object() {profile3})
15793: model = doc.Models.AddFiniteExtrudedProtrusion(1, array328, PlaneSide(plane1, 2, 2), 0.01)
15794: stepName = "helpers.CheckFeature"
15795: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
15796: stepName = "model.ExtrudedProtrusions.Item"
15797: feature12 = model.ExtrudedProtrusions.Item(1)
            Case "F10e-pin"
15799: stepName = "helpers.BasePlane"
15800: plane1 = BasePlane(doc, "XY")
15801: stepName = "doc.ProfileSets.Add"
15802: ps2 = doc.ProfileSets.Add()
15803: stepName = "ps2.Profiles.Add"
15804: profile3 = ps2.Profiles.Add(plane1)
15805: stepName = "profile3.Circles2d.AddByCenterRadius"
15806: circle4 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), 0.0025)
15807: stepName = "profile3.Relations2d.AddFix"
15808: profile3.Relations2d.AddFix(circle4)
15809: stepName = "profile3.Dimensions.Constraint"
15810: profile3.Dimensions.Constraint = False
15811: stepName = "profile3.Dimensions.AddCircularDiameter"
15812: dimension5 = profile3.Dimensions.AddCircularDiameter(circle4)
15813: stepName = "profile3.End"
15814: validation6 = profile3.[End](12)
15815: If CInt(validation6) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation6))
15816: stepName = "profile3.Visible"
15817: profile3.Visible = False
15818: stepName = "helpers.BodyVolume"
15819: volume7 = BodyVolume(doc)
15820: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
15821: array329 = TypedArray("Profile", New Object() {profile3})
15822: model = doc.Models.AddFiniteExtrudedProtrusion(1, array329, PlaneSide(plane1, 2, 2), 0.02)
15823: stepName = "helpers.CheckFeature"
15824: CheckFeature(doc, model, volume7, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
15825: stepName = "model.ExtrudedProtrusions.Item"
15826: feature8 = model.ExtrudedProtrusions.Item(1)
            Case "F10f-block"
15828: stepName = "helpers.BasePlane"
15829: plane1 = BasePlane(doc, "XY")
15830: stepName = "doc.ProfileSets.Add"
15831: ps2 = doc.ProfileSets.Add()
15832: stepName = "ps2.Profiles.Add"
15833: profile3 = ps2.Profiles.Add(plane1)
15834: stepName = "profile3.Lines2d.AddBy2Points"
15835: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
15836: stepName = "profile3.Lines2d.AddBy2Points"
15837: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
15838: stepName = "profile3.Lines2d.AddBy2Points"
15839: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
15840: stepName = "profile3.Lines2d.AddBy2Points"
15841: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
15842: stepName = "profile3.Relations2d.AddKeypoint"
15843: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
15844: stepName = "profile3.Relations2d.AddKeypoint"
15845: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
15846: stepName = "profile3.Relations2d.AddKeypoint"
15847: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
15848: stepName = "profile3.Relations2d.AddKeypoint"
15849: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
15850: stepName = "profile3.Relations2d.AddFix"
15851: profile3.Relations2d.AddFix(line4)
15852: stepName = "profile3.Relations2d.AddFix"
15853: profile3.Relations2d.AddFix(line6)
15854: stepName = "profile3.Dimensions.Constraint"
15855: profile3.Dimensions.Constraint = False
15856: stepName = "profile3.Dimensions.AddLength"
15857: dimension8 = profile3.Dimensions.AddLength(line4)
15858: stepName = "profile3.Dimensions.AddLength"
15859: dimension9 = profile3.Dimensions.AddLength(line5)
15860: stepName = "profile3.End"
15861: validation10 = profile3.[End](12)
15862: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
15863: stepName = "profile3.Visible"
15864: profile3.Visible = False
15865: stepName = "helpers.BodyVolume"
15866: volume11 = BodyVolume(doc)
15867: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
15868: array330 = TypedArray("Profile", New Object() {profile3})
15869: model = doc.Models.AddFiniteExtrudedProtrusion(1, array330, PlaneSide(plane1, 2, 2), 0.01)
15870: stepName = "helpers.CheckFeature"
15871: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
15872: stepName = "model.ExtrudedProtrusions.Item"
15873: feature12 = model.ExtrudedProtrusions.Item(1)
            Case "F10f-pin"
15875: stepName = "helpers.BasePlane"
15876: plane1 = BasePlane(doc, "XY")
15877: stepName = "doc.ProfileSets.Add"
15878: ps2 = doc.ProfileSets.Add()
15879: stepName = "ps2.Profiles.Add"
15880: profile3 = ps2.Profiles.Add(plane1)
15881: stepName = "profile3.Circles2d.AddByCenterRadius"
15882: circle4 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), 0.0025)
15883: stepName = "profile3.Relations2d.AddFix"
15884: profile3.Relations2d.AddFix(circle4)
15885: stepName = "profile3.Dimensions.Constraint"
15886: profile3.Dimensions.Constraint = False
15887: stepName = "profile3.Dimensions.AddCircularDiameter"
15888: dimension5 = profile3.Dimensions.AddCircularDiameter(circle4)
15889: stepName = "profile3.End"
15890: validation6 = profile3.[End](12)
15891: If CInt(validation6) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation6))
15892: stepName = "profile3.Visible"
15893: profile3.Visible = False
15894: stepName = "helpers.BodyVolume"
15895: volume7 = BodyVolume(doc)
15896: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
15897: array331 = TypedArray("Profile", New Object() {profile3})
15898: model = doc.Models.AddFiniteExtrudedProtrusion(1, array331, PlaneSide(plane1, 2, 2), 0.02)
15899: stepName = "helpers.CheckFeature"
15900: CheckFeature(doc, model, volume7, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
15901: stepName = "model.ExtrudedProtrusions.Item"
15902: feature8 = model.ExtrudedProtrusions.Item(1)
            Case "F10g-block"
15904: stepName = "helpers.BasePlane"
15905: plane1 = BasePlane(doc, "XY")
15906: stepName = "doc.ProfileSets.Add"
15907: ps2 = doc.ProfileSets.Add()
15908: stepName = "ps2.Profiles.Add"
15909: profile3 = ps2.Profiles.Add(plane1)
15910: stepName = "profile3.Lines2d.AddBy2Points"
15911: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
15912: stepName = "profile3.Lines2d.AddBy2Points"
15913: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
15914: stepName = "profile3.Lines2d.AddBy2Points"
15915: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
15916: stepName = "profile3.Lines2d.AddBy2Points"
15917: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
15918: stepName = "profile3.Relations2d.AddKeypoint"
15919: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
15920: stepName = "profile3.Relations2d.AddKeypoint"
15921: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
15922: stepName = "profile3.Relations2d.AddKeypoint"
15923: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
15924: stepName = "profile3.Relations2d.AddKeypoint"
15925: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
15926: stepName = "profile3.Relations2d.AddFix"
15927: profile3.Relations2d.AddFix(line4)
15928: stepName = "profile3.Relations2d.AddFix"
15929: profile3.Relations2d.AddFix(line6)
15930: stepName = "profile3.Dimensions.Constraint"
15931: profile3.Dimensions.Constraint = False
15932: stepName = "profile3.Dimensions.AddLength"
15933: dimension8 = profile3.Dimensions.AddLength(line4)
15934: stepName = "profile3.Dimensions.AddLength"
15935: dimension9 = profile3.Dimensions.AddLength(line5)
15936: stepName = "profile3.End"
15937: validation10 = profile3.[End](12)
15938: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
15939: stepName = "profile3.Visible"
15940: profile3.Visible = False
15941: stepName = "helpers.BodyVolume"
15942: volume11 = BodyVolume(doc)
15943: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
15944: array332 = TypedArray("Profile", New Object() {profile3})
15945: model = doc.Models.AddFiniteExtrudedProtrusion(1, array332, PlaneSide(plane1, 2, 2), 0.01)
15946: stepName = "helpers.CheckFeature"
15947: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
15948: stepName = "model.ExtrudedProtrusions.Item"
15949: feature12 = model.ExtrudedProtrusions.Item(1)
            Case "F10g-pin"
15951: stepName = "helpers.BasePlane"
15952: plane1 = BasePlane(doc, "XY")
15953: stepName = "doc.ProfileSets.Add"
15954: ps2 = doc.ProfileSets.Add()
15955: stepName = "ps2.Profiles.Add"
15956: profile3 = ps2.Profiles.Add(plane1)
15957: stepName = "profile3.Circles2d.AddByCenterRadius"
15958: circle4 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), 0.0025)
15959: stepName = "profile3.Relations2d.AddFix"
15960: profile3.Relations2d.AddFix(circle4)
15961: stepName = "profile3.Dimensions.Constraint"
15962: profile3.Dimensions.Constraint = False
15963: stepName = "profile3.Dimensions.AddCircularDiameter"
15964: dimension5 = profile3.Dimensions.AddCircularDiameter(circle4)
15965: stepName = "profile3.End"
15966: validation6 = profile3.[End](12)
15967: If CInt(validation6) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation6))
15968: stepName = "profile3.Visible"
15969: profile3.Visible = False
15970: stepName = "helpers.BodyVolume"
15971: volume7 = BodyVolume(doc)
15972: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
15973: array333 = TypedArray("Profile", New Object() {profile3})
15974: model = doc.Models.AddFiniteExtrudedProtrusion(1, array333, PlaneSide(plane1, 2, 2), 0.02)
15975: stepName = "helpers.CheckFeature"
15976: CheckFeature(doc, model, volume7, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
15977: stepName = "model.ExtrudedProtrusions.Item"
15978: feature8 = model.ExtrudedProtrusions.Item(1)
            Case "D09a-D09-part"
15980: stepName = "helpers.BasePlane"
15981: plane1 = BasePlane(doc, "XY")
15982: stepName = "doc.ProfileSets.Add"
15983: ps2 = doc.ProfileSets.Add()
15984: stepName = "ps2.Profiles.Add"
15985: profile3 = ps2.Profiles.Add(plane1)
15986: stepName = "profile3.Lines2d.AddBy2Points"
15987: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
15988: stepName = "profile3.Lines2d.AddBy2Points"
15989: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
15990: stepName = "profile3.Lines2d.AddBy2Points"
15991: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
15992: stepName = "profile3.Lines2d.AddBy2Points"
15993: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
15994: stepName = "profile3.Relations2d.AddKeypoint"
15995: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
15996: stepName = "profile3.Relations2d.AddKeypoint"
15997: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
15998: stepName = "profile3.Relations2d.AddKeypoint"
15999: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
16000: stepName = "profile3.Relations2d.AddKeypoint"
16001: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
16002: stepName = "profile3.Relations2d.AddFix"
16003: profile3.Relations2d.AddFix(line4)
16004: stepName = "profile3.Relations2d.AddFix"
16005: profile3.Relations2d.AddFix(line6)
16006: stepName = "profile3.Dimensions.Constraint"
16007: profile3.Dimensions.Constraint = False
16008: stepName = "profile3.Dimensions.AddLength"
16009: dimension8 = profile3.Dimensions.AddLength(line4)
16010: stepName = "profile3.Dimensions.AddLength"
16011: dimension9 = profile3.Dimensions.AddLength(line5)
16012: stepName = "profile3.End"
16013: validation10 = profile3.[End](12)
16014: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
16015: stepName = "profile3.Visible"
16016: profile3.Visible = False
16017: stepName = "helpers.BodyVolume"
16018: volume11 = BodyVolume(doc)
16019: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
16020: array334 = TypedArray("Profile", New Object() {profile3})
16021: model = doc.Models.AddFiniteExtrudedProtrusion(1, array334, PlaneSide(plane1, 2, 2), 0.01)
16022: stepName = "helpers.CheckFeature"
16023: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
16024: stepName = "model.ExtrudedProtrusions.Item"
16025: feature12 = model.ExtrudedProtrusions.Item(1)
            Case "D09b-D09-part"
16027: stepName = "helpers.BasePlane"
16028: plane1 = BasePlane(doc, "XY")
16029: stepName = "doc.ProfileSets.Add"
16030: ps2 = doc.ProfileSets.Add()
16031: stepName = "ps2.Profiles.Add"
16032: profile3 = ps2.Profiles.Add(plane1)
16033: stepName = "profile3.Lines2d.AddBy2Points"
16034: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
16035: stepName = "profile3.Lines2d.AddBy2Points"
16036: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
16037: stepName = "profile3.Lines2d.AddBy2Points"
16038: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
16039: stepName = "profile3.Lines2d.AddBy2Points"
16040: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
16041: stepName = "profile3.Relations2d.AddKeypoint"
16042: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
16043: stepName = "profile3.Relations2d.AddKeypoint"
16044: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
16045: stepName = "profile3.Relations2d.AddKeypoint"
16046: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
16047: stepName = "profile3.Relations2d.AddKeypoint"
16048: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
16049: stepName = "profile3.Relations2d.AddFix"
16050: profile3.Relations2d.AddFix(line4)
16051: stepName = "profile3.Relations2d.AddFix"
16052: profile3.Relations2d.AddFix(line6)
16053: stepName = "profile3.Dimensions.Constraint"
16054: profile3.Dimensions.Constraint = False
16055: stepName = "profile3.Dimensions.AddLength"
16056: dimension8 = profile3.Dimensions.AddLength(line4)
16057: stepName = "profile3.Dimensions.AddLength"
16058: dimension9 = profile3.Dimensions.AddLength(line5)
16059: stepName = "profile3.End"
16060: validation10 = profile3.[End](12)
16061: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
16062: stepName = "profile3.Visible"
16063: profile3.Visible = False
16064: stepName = "helpers.BodyVolume"
16065: volume11 = BodyVolume(doc)
16066: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
16067: array335 = TypedArray("Profile", New Object() {profile3})
16068: model = doc.Models.AddFiniteExtrudedProtrusion(1, array335, PlaneSide(plane1, 2, 2), 0.01)
16069: stepName = "helpers.CheckFeature"
16070: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
16071: stepName = "model.ExtrudedProtrusions.Item"
16072: feature12 = model.ExtrudedProtrusions.Item(1)
            Case Else
16074: Throw New Exception("No emitted design: " & id)
        End Select
        Catch ex As Exception
16077: If flangeDiagnosticText <> "" Then LogMessage(id & ": " & flangeDiagnosticText)
16078: If Not ex.Data.Contains("FixtureLine") Then ex.Data("FixtureLine") = Erl()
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
16089: Return ConvertLibrary(DirectCast(library, System.Runtime.InteropServices.ComTypes.ITypeLib))
    End Function
    Public Shared Function ConvertLibrary(ByVal library As System.Runtime.InteropServices.ComTypes.ITypeLib) As System.Reflection.Assembly
16092: Dim name As String = System.Runtime.InteropServices.Marshal.GetTypeLibName(library)
16093: If Cache.ContainsKey(name) Then Return Cache(name)
16094: Dim converter As New System.Runtime.InteropServices.TypeLibConverter()
16095: Dim result As System.Reflection.Assembly = converter.ConvertTypeLibToAssembly(library, "Interop." & name & ".dll", System.Runtime.InteropServices.TypeLibImporterFlags.None, New InteropSink(), Nothing, Nothing, "Interop." & name, Nothing)
        Cache.Add(name, result)
16097: Return result
    End Function
End Class

'@
Add-Type -TypeDefinition $source -Language VisualBasic -ReferencedAssemblies 'System.dll','System.Core.dll','Microsoft.VisualBasic.dll','System.Web.Extensions.dll'
[SolidEdgeFixtureBuilder]::DiagnoseFlange($OutputFolder)
