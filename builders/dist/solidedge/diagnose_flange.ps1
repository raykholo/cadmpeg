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
    Public Const BuilderVersion As String = "2026.11.24.2"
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
    Private Function SafeError(ByVal ex As Exception) As String
        While ex.InnerException IsNot Nothing
            ex = ex.InnerException
        End While
2172: Dim message As String = ex.Message
        message = System.Text.RegularExpressions.Regex.Replace(message, "(?i)[A-Z]:\\[^\r\n""<>|]*|\\\\[^\r\n""<>|]+", "<path>")
        message = System.Text.RegularExpressions.Regex.Replace(message, "/(?:[^\s/]+/)+[^\s]*", "<path>")
        For Each value As String In New String() {Environment.UserName, Environment.MachineName}
2176: If value.Length > 0 Then message = System.Text.RegularExpressions.Regex.Replace(message, "(?i)\b" & System.Text.RegularExpressions.Regex.Escape(value) & "\b", "<private>")
        Next
2178: Return message
    End Function

    Private Sub BlankProperties(ByVal doc As Object)
2182: Dim sets As Object = doc.Properties
2183: Dim summary As Object = doc.SummaryInfo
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
2198: If prop Is Nothing Then Continue For
                Try
2200: Dim key As String = CStr(prop.Name).Replace(" ", "").Replace("-", "").ToLowerInvariant()
2201: If New List(Of String)(New String() {"author", "company", "lastauthor", "lastsavedby", "manager", "username", "hardware"}).Contains(key) Then prop.Value = ""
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
2213: Dim low() As Double = {Double.PositiveInfinity, Double.PositiveInfinity, Double.PositiveInfinity}
2214: Dim high() As Double = {Double.NegativeInfinity, Double.NegativeInfinity, Double.NegativeInfinity}
2215: Dim volume As Double = 0, bodies As Integer = 0, faces As Integer = 0, edges As Integer = 0
2216: Dim vertices As New SortedSet(Of String)()
2217: Dim readable As New List(Of Object)()
        For i As Integer = 1 To CInt(doc.Models.Count)
            Try
2220: Dim candidate As Object = doc.Models.Item(i).Body
2221: Dim probe(2), probe2(2) As Double
2222: candidate.GetExactRange(probe, probe2)
                readable.Add(candidate)
            Catch readFailure As System.Runtime.InteropServices.COMException
                LogMessage("model " & CStr(i) & " has no readable body; skipped in the measurement")
            End Try
        Next
        For Each body As Object In readable
2229: Dim a(2), b(2) As Double
            body.GetExactRange(a, b)
            ' Measured on z87: with several bodies the exact physical-properties call reports the whole part for each body,
            ' so each body is read with its own Body.Volume (exact for planar and cylindrical solids) instead.
            volume += If(readable.Count > 1, CDbl(body.Volume), ExactVolume(body)) * 1000000000.0
            bodies += 1
            faces += CInt(body.Faces(ApiConstant("FeatureTopologyQueryTypeConstants", "igQueryAll")).Count)
            edges += CInt(body.Edges(ApiConstant("FeatureTopologyQueryTypeConstants", "igQueryAll")).Count)
            For j As Integer=1 To CInt(body.Vertices.Count)
2238: Dim point(2) As Double
                body.Vertices.Item(j).GetPointData(point)
                vertices.Add(String.Join(",",Array.ConvertAll(point,Function(v) Math.Round(v*1000,6).ToString("F6",Globalization.CultureInfo.InvariantCulture))))
            Next
            For k As Integer = 0 To 2
                low(k) = Math.Min(low(k), a(k) * 1000.0)
                high(k) = Math.Max(high(k), b(k) * 1000.0)
            Next
        Next
2247: If bodies = 0 OrElse Double.IsNaN(volume) OrElse Double.IsInfinity(volume) OrElse volume <= 0 Then Throw New Exception("Invalid measured solid volume")
        For k As Integer = 0 To 2
2249: If Double.IsNaN(low(k)) OrElse Double.IsInfinity(low(k)) OrElse Double.IsNaN(high(k)) OrElse Double.IsInfinity(high(k)) OrElse low(k) > high(k) Then Throw New Exception("Invalid measured bounds")
        Next
2251: Dim fingerprint As String
        Using hash As System.Security.Cryptography.SHA256=System.Security.Cryptography.SHA256.Create()
            fingerprint=Convert.ToBase64String(hash.ComputeHash(System.Text.Encoding.UTF8.GetBytes(String.Join(";",vertices))))
        End Using
2255: Return New Dictionary(Of String, Object) From {{"vertex_fingerprint",fingerprint},{"volume", volume}, {"bbox", New Object() {low, high}}, {"size", New Double() {high(0)-low(0), high(1)-low(1), high(2)-low(2)}}, {"bodies", bodies}, {"faces", faces}, {"edges", edges}}
    End Function
    Private acceptedMeasurements As New Dictionary(Of String,Dictionary(Of String,Object))()
    Private Sub MeasureSheet(ByVal doc As Object, ByVal measured As Dictionary(Of String,Object))
2259: Dim settings As New Dictionary(Of String,Object)()
        For Each entry As String() In New String()(){New String(){"thickness","seSheetMetalGlobalMaterialThickness"},New String(){"bend_radius","seSheetMetalGlobalBendRadius"},New String(){"k_factor","seSheetMetalGlobalNeutralFactor"}}
2261: Dim value As Object=Nothing
            doc.GetGlobalParameter(ApiConstant("SheetMetalGlobalConstants",entry(1)),value)
            settings(entry(0))=CDbl(value)*If(entry(0)="k_factor",1,1000)
        Next
        measured("solidworks_sheet")=settings
2266: If CInt(doc.FlatPatternModels.Count)>0 Then
2267: Dim low(2),high(2) As Double
            doc.FlatPatternModels.Item(1).Body.GetExactRange(low,high)
2269: Dim sizes() As Double={(high(0)-low(0))*1000,(high(1)-low(1))*1000,(high(2)-low(2))*1000}
            Array.Sort(sizes)
            measured("flat")=New Double(){sizes(2),sizes(1)}
        End If
    End Sub
    Private Sub CompareTwin(ByVal id As String, ByVal measured As Dictionary(Of String,Object), ByVal expected As Object, ByVal misses As List(Of String))
2275: Dim baseId As String=Nothing
2276: If expected.ContainsKey("differs_from") Then baseId=id.Substring(0,id.Length-1) & CStr(expected("differs_from"))
2277: If expected.ContainsKey("manual") AndAlso (id="P05d" OrElse id="P05f") Then baseId=If(id="P05d","P05c","P05e")
2278: If baseId Is Nothing Then Return
2279: If Not acceptedMeasurements.ContainsKey(baseId) Then
            misses.Add("differs_from: measured missing successful " & baseId & ", expected own base measurement")
            Return
        End If
2283: Dim previous As Dictionary(Of String,Object)=acceptedMeasurements(baseId)
2284: Dim same As Boolean=CDbl(previous("faces"))=CDbl(measured("faces")) AndAlso Math.Abs(CDbl(previous("volume"))-CDbl(measured("volume")))<=Math.Abs(CDbl(previous("volume")))*VolumeTolerance
        For i As Integer=0 To 1
            For k As Integer=0 To 2
2287: If Math.Abs(CDbl(previous("bbox")(i)(k))-CDbl(measured("bbox")(i)(k)))>LengthTolerance Then same=False
            Next
        Next
2290: If CStr(previous("vertex_fingerprint"))<>CStr(measured("vertex_fingerprint")) Then same=False
2291: If same Then misses.Add("differs_from " & baseId & ": measured identical volume=" & measured("volume") & ", faces=" & measured("faces") & " and bounds/vertices; expected changed geometry")
    End Sub

    Private Sub CompareNumber(ByVal misses As List(Of String), ByVal label As String, ByVal actual As Object, ByVal expected As Object, ByVal tolerance As Double)
2295: If expected Is Nothing Then Return
2296: Dim a As Double = CDbl(actual), b As Double = CDbl(expected)
2297: If Double.IsNaN(a) OrElse Double.IsInfinity(a) OrElse Math.Abs(a-b) > tolerance Then misses.Add(label & ": measured " & a.ToString("R", Globalization.CultureInfo.InvariantCulture) & ", expected " & b.ToString("R", Globalization.CultureInfo.InvariantCulture))
    End Sub
    Private Function ImportTemplate(ByVal pattern As String) As String
        ' STEP import needs a template; any installed metric template of the right kind works, ANSI Metric preferred.
2301: Dim root As String = Path.Combine(Path.GetDirectoryName(programFolder), "Template")
2302: If Not Directory.Exists(root) Then Return Nothing
2303: Dim found As New List(Of String)(Directory.GetFiles(root, pattern, SearchOption.AllDirectories))
        found.Sort(StringComparer.OrdinalIgnoreCase)
        For Each candidate As String In found
2306: If candidate.IndexOf("ANSI Metric", StringComparison.OrdinalIgnoreCase) >= 0 Then Return candidate
        Next
2308: Return If(found.Count > 0, found(0), Nothing)
    End Function
    Private Function BytesContain(ByVal data As Byte(), ByVal needle As Byte()) As Boolean
        For i As Integer = 0 To data.Length - needle.Length
2312: If data(i) = needle(0) Then
2313: Dim j As Integer = 1
                While j < needle.Length AndAlso data(i + j) = needle(j)
                    j += 1
                End While
2317: If j = needle.Length Then Return True
            End If
        Next
2320: Return False
    End Function
    Private Function StepSolidCount(ByVal stepPath As String) As Integer
2323: Return System.Text.RegularExpressions.Regex.Matches(File.ReadAllText(stepPath), "=\s*MANIFOLD_SOLID_BREP\s*\(").Count
    End Function
    ' Measured on z87 (Solid Edge 2026): the STEP export of a part split into two bodies writes only one of them (E03a holds
    ' 42000 + 18000 mm3; its STEP held one 18000 solid; the Parasolid export holds both; hiding, activating, renaming or
    ' recomputing a body changes nothing). When the STEP holds fewer solids than the part has bodies, every body is exported
    ' on its own (Model.SaveBody to Parasolid, re-entered through the metric part template, saved as STEP by Solid Edge) and
    ' those solids are joined into one shape representation of one STEP file.
    Private Sub CompleteStepBodies(ByVal app As Object, ByVal doc As Object, ByVal id As String, ByVal row As Dictionary(Of String, Object))
        ' The bodies are the models MeasurePart counts: a model whose body has no readable range (the tool body an
        ' intersect consumed, E02d) is not a body of the part.
2333: Dim models As New List(Of Object)()
        For i As Integer = 1 To CInt(doc.Models.Count)
            Try
2336: Dim probe(2), probe2(2) As Double
                doc.Models.Item(i).Body.GetExactRange(probe, probe2)
                models.Add(doc.Models.Item(i))
            Catch unreadable As System.Runtime.InteropServices.COMException
            End Try
        Next
2342: Dim bodies As Integer = models.Count
2343: Dim stepPath As String = Path.Combine(RunFolder, id & ".step")
2344: If bodies <= 1 OrElse StepSolidCount(stepPath) >= bodies Then Return
2345: stepName = "STEP/each body"
2346: Dim written As Integer = StepSolidCount(stepPath)
2347: Dim template As String = ImportTemplate("*metric part.par")
2348: If template Is Nothing Then Throw New Exception("the STEP holds " & CStr(written) & " of " & CStr(bodies) & " bodies, and no installed metric part template can re-enter one body")
2349: Dim pieces As New List(Of String)()
2350: Dim scratch As New List(Of String)()
        Try
            For i As Integer = 1 To bodies
2353: Dim stem As String = Path.Combine(RunFolder, id & "-body" & CStr(i))
                models(i - 1).SaveBody(stem, System.Reflection.Missing.Value, System.Reflection.Missing.Value)
2355: Dim xt As String = stem & ".x_t"
2356: If Not File.Exists(xt) Then xt = stem
2357: If Not File.Exists(xt) Then Throw New Exception("Model.SaveBody wrote no Parasolid file for body " & CStr(i))
                scratch.Add(xt)
                scratch.Add(stem & ".log")
                scratch.Add(stem & ".step")
2361: Dim one As Object = app.Documents.OpenWithTemplate(xt, template, False)
                Try
2363: BlankProperties(one)
                    one.SaveAs(stem & ".step")
                Finally
                    one.Close(False, System.Reflection.Missing.Value, False)
                End Try
2368: If StepSolidCount(stem & ".step") <> 1 Then Throw New Exception("the STEP of body " & CStr(i) & " alone holds " & CStr(StepSolidCount(stem & ".step")) & " solids")
                pieces.Add(File.ReadAllText(stem & ".step"))
            Next
            File.WriteAllText(stepPath, MergeStepSolids(pieces), New System.Text.UTF8Encoding(False))
        Finally
            For Each f As String In scratch
                Try
2375: If File.Exists(f) Then File.Delete(f)
                Catch
                End Try
            Next
        End Try
2380: If StepSolidCount(stepPath) <> bodies Then Throw New Exception("the joined STEP holds " & CStr(StepSolidCount(stepPath)) & " solids, expected " & CStr(bodies))
        row("step_note") = "Solid Edge's STEP export wrote " & CStr(written) & " of the " & CStr(bodies) & " bodies; the STEP joins each body's own Solid Edge STEP"
        LogMessage(id & ": " & CStr(row("step_note")))
    End Sub
    ' Joins the solids of several STEP files written by Solid Edge into the first file: every entity reachable from each
    ' further MANIFOLD_SOLID_BREP is renumbered past the first file's numbers and appended, and the solids are added to the
    ' first file's ADVANCED_BREP_SHAPE_REPRESENTATION. Units and context are the first file's (every piece is a metric part).
    Private Function MergeStepSolids(ByVal texts As List(Of String)) As String
2388: Dim entityPattern As New System.Text.RegularExpressions.Regex("#(\d+)\s*=\s*(.*?);\s*(?=#\d+\s*=|ENDSEC\s*;)", System.Text.RegularExpressions.RegexOptions.Singleline)
2389: Dim refPattern As New System.Text.RegularExpressions.Regex("#(\d+)")
2390: Dim baseText As String = texts(0)
2391: Dim maxId As Integer = 0
        For Each m As System.Text.RegularExpressions.Match In entityPattern.Matches(baseText)
            maxId = Math.Max(maxId, CInt(m.Groups(1).Value))
        Next
2395: Dim added As New System.Text.StringBuilder()
2396: Dim newSolids As New List(Of String)()
        For t As Integer = 1 To texts.Count - 1
2398: Dim entities As New Dictionary(Of Integer, String)()
            For Each m As System.Text.RegularExpressions.Match In entityPattern.Matches(texts(t))
                entities(CInt(m.Groups(1).Value)) = m.Groups(2).Value
            Next
2402: Dim keep As New SortedSet(Of Integer)()
2403: Dim todo As New Stack(Of Integer)()
            For Each kv As KeyValuePair(Of Integer, String) In entities
2405: If System.Text.RegularExpressions.Regex.IsMatch(kv.Value, "^MANIFOLD_SOLID_BREP\s*\(") Then
                    todo.Push(kv.Key)
                    newSolids.Add("#" & CStr(kv.Key + maxId))
                End If
            Next
2410: If todo.Count = 0 Then Throw New Exception("a body's STEP holds no MANIFOLD_SOLID_BREP")
            While todo.Count > 0
2412: Dim n As Integer = todo.Pop()
2413: If keep.Contains(n) Then Continue While
2414: If Not entities.ContainsKey(n) Then Throw New Exception("a body's STEP refers to #" & CStr(n) & ", which it does not define")
                keep.Add(n)
                For Each r As System.Text.RegularExpressions.Match In refPattern.Matches(entities(n))
                    todo.Push(CInt(r.Groups(1).Value))
                Next
            End While
2420: Dim offset As Integer = maxId
            For Each n As Integer In keep
2422: Dim body As String = refPattern.Replace(entities(n), Function(r As System.Text.RegularExpressions.Match) "#" & CStr(CInt(r.Groups(1).Value) + offset))
                added.Append("#" & CStr(n + offset) & "=" & body & ";" & vbLf)
            Next
            For Each kv As KeyValuePair(Of Integer, String) In entities
                maxId = Math.Max(maxId, offset + kv.Key)
            Next
        Next
2429: Dim shape As New System.Text.RegularExpressions.Regex("(=\s*ADVANCED_BREP_SHAPE_REPRESENTATION\s*\(\s*'[^']*'\s*,\s*\()([^)]*)(\))")
2430: If shape.Matches(baseText).Count <> 1 Then Throw New Exception("the first body's STEP has " & CStr(shape.Matches(baseText).Count) & " ADVANCED_BREP_SHAPE_REPRESENTATION entities, expected 1")
2431: Dim merged As String = shape.Replace(baseText, Function(m As System.Text.RegularExpressions.Match) m.Groups(1).Value & m.Groups(2).Value & "," & String.Join(",", newSolids.ToArray()) & m.Groups(3).Value)
2432: Dim dataEnd As Integer = merged.LastIndexOf("ENDSEC;")
2433: If dataEnd < 0 Then Throw New Exception("the first body's STEP has no ENDSEC")
2434: Return merged.Substring(0, dataEnd) & added.ToString() & merged.Substring(dataEnd)
    End Function
    Private Sub Readback(ByVal app As Object, ByVal id As String, ByVal nativeSuffix As String, ByVal row As Dictionary(Of String, Object))
        ' Reopen what was just saved (native, then the STEP translated back in) and compare with the pre-save measurement.
2438: Dim measured As Dictionary(Of String, Object) = CType(row("measured"), Dictionary(Of String, Object))
2439: Dim report As New Dictionary(Of String, Object)()
        For Each suffix As String In New String() {nativeSuffix, ".step"}
2441: Dim doc As Object = Nothing
2442: Dim misses As New List(Of String)()
2443: Dim kind As String = If(suffix = ".step", "STEP", "native")
            Try
2445: stepName = "readback/open " & kind
2446: Dim target As String = Path.Combine(RunFolder, id & suffix)
2447: If suffix <> ".step" AndAlso nativeSuffix <> ".asm" Then
                    ' A saved part or sheet metal file always carries its solid in the PARASOLID storage (stream STREAM0.P_B, stored as UTF-16 names in the
                    ' directory). A file without it opens as an empty part (a loft once saved that way), so it never counts as built.
2450: If Not BytesContain(File.ReadAllBytes(target), System.Text.Encoding.Unicode.GetBytes("STREAM0.P_B")) Then Throw New Exception(id & " saved native file has no solid body stream (PARASOLID/STREAM0.P_B)")
                End If
2452: If suffix = ".step" Then
2453: Dim template As String = ImportTemplate(If(nativeSuffix = ".asm", "*metric assembly.asm", "*metric part.par"))
2454: If template Is Nothing Then
                        report(kind) = "skipped: no installed metric template for STEP import"
                        Continue For
                    End If
2458: doc = app.Documents.OpenWithTemplate(target, template, False)
                Else
2460: doc = app.Documents.Open(target)
                End If
2462: stepName = "readback/measure " & kind
2463: If nativeSuffix = ".asm" Then
                    ' A suppressed or excluded occurrence is not counted by the live session but is stored in the file, so a
                    ' reopened assembly may hold more occurrences, never fewer.
2466: If CInt(doc.Occurrences.Count) < CInt(measured("components")) Then misses.Add(id & " " & kind & " components: measured " & CStr(doc.Occurrences.Count) & ", expected at least " & CStr(measured("components")))
2467: If suffix <> ".step" Then CompareNumber(misses, id & " native relationships", doc.Relations3d.Count, measured("relationships"), 0)
                    report(kind) = New Dictionary(Of String, Object) From {{"components", CInt(doc.Occurrences.Count)}}
                Else
2470: Dim got As Dictionary(Of String, Object) = MeasurePart(doc)
2471: If suffix = ".step" AndAlso CInt(measured("bodies")) > 1 Then
                        ' Measured on z87: Solid Edge re-enters a STEP of several bodies as one body (Import Boolean Solids joins them), so the
                        ' reopened STEP only has to be a solid no bigger than the part; the file itself must hold one solid per body.
2474: Dim solids As Integer = StepSolidCount(target)
2475: If solids <> CInt(measured("bodies")) Then misses.Add(id & " STEP solids: " & CStr(solids) & " in the file, expected " & CStr(measured("bodies")))
2476: If CDbl(got("volume")) <= 0 OrElse CDbl(got("volume")) > CDbl(measured("volume")) * 1.0001 Then misses.Add(id & " STEP volume: measured " & CStr(got("volume")) & ", expected a solid of at most " & CStr(measured("volume")))
                        report(kind) = New Dictionary(Of String, Object) From {{"volume", got("volume")}, {"bbox", got("bbox")}, {"faces", got("faces")}, {"solids", solids}, {"note", "several-body part: the file holds one solid per body; Solid Edge re-enters it as one body, so only a size bound is checked on the reopened STEP"}}
2478: If misses.Count > 0 Then Throw New Exception("saved " & kind & " readback differs: " & String.Join("; ", misses.ToArray()))
                        Continue For
                    End If
                    CompareNumber(misses, id & " " & kind & " volume", got("volume"), measured("volume"), Math.Abs(CDbl(measured("volume"))) * 0.0001)
2482: Dim lowGot As Double() = DirectCast(DirectCast(got("bbox"), Object())(0), Double()), highGot As Double() = DirectCast(DirectCast(got("bbox"), Object())(1), Double())
2483: Dim lowWant As Double() = DirectCast(DirectCast(measured("bbox"), Object())(0), Double()), highWant As Double() = DirectCast(DirectCast(measured("bbox"), Object())(1), Double())
                    For k As Integer = 0 To 2
                        CompareNumber(misses, id & " " & kind & " bbox low[" & CStr(k) & "]", lowGot(k), lowWant(k), 0.01)
                        CompareNumber(misses, id & " " & kind & " bbox high[" & CStr(k) & "]", highGot(k), highWant(k), 0.01)
                    Next
2488: If suffix <> ".step" Then CompareNumber(misses, id & " native faces", got("faces"), measured("faces"), 0)
                    report(kind) = New Dictionary(Of String, Object) From {{"volume", got("volume")}, {"bbox", got("bbox")}, {"faces", got("faces")}}
                End If
            Finally
2492: If doc IsNot Nothing Then doc.Close(False, System.Reflection.Missing.Value, False)
            End Try
2494: If misses.Count > 0 Then Throw New Exception("saved " & kind & " readback differs: " & String.Join("; ", misses.ToArray()))
        Next
        row("readback") = report
    End Sub
    Private Function CompareExpected(ByVal measured As Dictionary(Of String, Object), ByVal expected As Object) As List(Of String)
2499: Dim misses As New List(Of String)()
2500: If expected.ContainsKey("volume") AndAlso expected("volume") IsNot Nothing Then CompareNumber(misses, "volume", measured("volume"), expected("volume"), Math.Abs(CDbl(expected("volume"))) * VolumeTolerance)
2501: If expected.ContainsKey("bbox") AndAlso expected("bbox") IsNot Nothing Then
            For i As Integer = 0 To 1
                For k As Integer = 0 To 2
                    CompareNumber(misses, "bbox[" & i & "][" & k & "]", measured("bbox")(i)(k), expected("bbox")(i)(k), LengthTolerance)
                Next
            Next
        End If
2508: If expected.ContainsKey("size") AndAlso expected("size") IsNot Nothing Then
            For k As Integer = 0 To 2
                CompareNumber(misses, "size[" & k & "]", measured("size")(k), expected("size")(k), LengthTolerance)
            Next
        End If
        For Each key As String In New String() {"bodies", "faces", "edges"}
2514: If expected.ContainsKey(key) Then CompareNumber(misses, key, measured(key), expected(key), 0)
        Next
2516: If expected.ContainsKey("solidworks_sheet") Then
2517: If Not measured.ContainsKey("solidworks_sheet") Then
                misses.Add("sheet settings: measured missing, expected native sheet settings")
            Else
                For Each key As String In New String(){"thickness","bend_radius","k_factor"}
2521: If expected("solidworks_sheet").ContainsKey(key) Then CompareNumber(misses,"sheet." & key,measured("solidworks_sheet")(key),expected("solidworks_sheet")(key),If(key="k_factor",0.00000001,LengthTolerance))
                Next
            End If
        End If
2525: If expected.ContainsKey("flat") AndAlso expected("flat") IsNot Nothing Then
2526: If Not measured.ContainsKey("flat") Then
                misses.Add("flat: measured missing, expected flat dimensions")
            Else
                For k As Integer=0 To 1
                    CompareNumber(misses,"flat[" & k & "]",measured("flat")(k),expected("flat")(k),LengthTolerance)
                Next
            End If
        End If
2534: Return misses
    End Function

    ' ---- Drawings (Draft documents). Everything below is read by the emitter from solidedge_draft.vb. Lengths are metres in the API.
    Private draftDims As New List(Of Object)()

    Private Function DNum(ByVal v As Object) As Double
2541: Return Convert.ToDouble(v, Globalization.CultureInfo.InvariantCulture)
    End Function
    Private Function DDict(ByVal v As Object) As Dictionary(Of String, Object)
2544: Return CType(v, Dictionary(Of String, Object))
    End Function
    Private Function DList(ByVal v As Object) As Object()
2547: If v Is Nothing Then Return New Object() {}
2548: Return CType(v, Object())
    End Function
    Private Function DHas(ByVal d As Dictionary(Of String, Object), ByVal key As String) As Boolean
2551: Return d.ContainsKey(key) AndAlso d(key) IsNot Nothing
    End Function
    Private Function DScale(ByVal text As Object) As Double
2554: If text Is Nothing Then Return 1.0
2555: Dim p As String() = CStr(text).Split(":"c)
2556: Return DNum(p(0)) / DNum(p(1))
    End Function
    Private Function DSheetCode(ByVal size As String, ByVal orientation As String) As Integer
2559: Dim tall As Boolean = orientation.StartsWith("portrait")
2560: If size = "A4" Then Return If(tall, 28, 29)
2561: If size = "A3" Then Return If(tall, 30, 31)
2562: If size = "Letter" Then Return If(tall, 12, 13)
2563: Throw New Exception("Sheet size " & size & " is not mapped")
    End Function
    Private Function DTemplate() As String
2566: Dim p As String = Path.Combine(Path.GetDirectoryName(programFolder), "Template", "ISO Metric", "iso metric draft.dft")
2567: If Not File.Exists(p) Then Throw New Exception("The installed Solid Edge has no ISO Metric draft template")
2568: Return p
    End Function
    Private Sub DBuildPart(ByVal app As Object, ByVal partId As String)
2571: Dim target As String = Path.Combine(RunFolder, partId & ".par")
2572: If File.Exists(target) Then Return
2573: Dim doc As Object = Nothing
        Try
2575: stepName = "draft model " & partId
            currentRecipe = partId
2577: doc = app.Documents.Add("SolidEdge.PartDocument")
2578: doc.ModelingMode = 2
            InitializeInterop(app)
2580: BuildDesign(doc, partId)
2581: BlankProperties(doc)
2582: doc.SaveAs(target)
            ' The STEP copy is the reference a reader's result is compared with, as for every other recipe.
2584: stepName = "draft model STEP " & partId
2585: BlankProperties(doc)
2586: doc.SaveAs(Path.ChangeExtension(target, ".step"))
        Finally
            currentRecipe = ""
2589: If doc IsNot Nothing Then doc.Close(False, System.Reflection.Missing.Value, False)
        End Try
    End Sub
    Private Sub DBuildModel(ByVal app As Object, ByVal model As Dictionary(Of String, Object))
        For Each part As Object In DList(model("parts"))
            DBuildPart(app, CStr(DDict(part)("id")))
        Next
2596: If CStr(model("kind")) <> "assembly" Then Return
2597: Dim target As String = Path.Combine(RunFolder, CStr(model("file")))
2598: If File.Exists(target) Then Return
2599: Dim doc As Object = Nothing
        Try
2601: stepName = "draft assembly " & CStr(model("name"))
2602: doc = app.Documents.Add("SolidEdge.AssemblyDocument")
2603: BlankProperties(doc)
2604: doc.SaveAs(target)
            For Each c As Object In DList(model("components"))
2606: Dim comp As Dictionary(Of String, Object) = DDict(c)
2607: Dim occ As Object = doc.Occurrences.AddByFilename(Dependency(Path.GetFileNameWithoutExtension(CStr(comp("file")))))
                ClearInitialRelations(occ)
2609: Dim at As Object() = DList(comp("at"))
                occ.PutTransform(DNum(at(0)) / 1000, DNum(at(1)) / 1000, DNum(at(2)) / 1000, 0, 0, 0)
2611: If CBool(comp("grounded")) Then doc.Relations3d.AddGround(occ)
            Next
2613: BlankProperties(doc)
2614: doc.SaveAs(target)
2615: stepName = "draft assembly STEP " & CStr(model("name"))
2616: BlankProperties(doc)
2617: doc.SaveAs(Path.ChangeExtension(target, ".step"))
        Finally
2619: If doc IsNot Nothing Then doc.Close(False, System.Reflection.Missing.Value, False)
        End Try
    End Sub
    Private Function DLines(ByVal view As Object) As List(Of Double())
        ' straight edges of a view: x1,y1,x2,y2 in metres in the view's own sheet frame
2624: Dim result As New List(Of Double())()
2625: Dim lines As Object = view.DVLines2d
        For i As Integer = 1 To CInt(lines.Count)
2627: Dim x1, y1, x2, y2 As Double
            lines.Item(i).GetStartPoint(x1, y1)
            lines.Item(i).GetEndPoint(x2, y2)
            result.Add(New Double() {x1, y1, x2, y2})
        Next
2632: Return result
    End Function
    Private Function DLineIndex(ByVal view As Object, ByVal horizontal As Boolean, ByVal length As Double, ByVal pick As String) As Integer
        ' index (1 based) of the horizontal or vertical edge of the wanted length; pick = min/max of the cross coordinate
2636: Dim best As Integer = 0, bestCross As Double = 0
2637: Dim all As List(Of Double()) = DLines(view)
        For i As Integer = 0 To all.Count - 1
2639: Dim l As Double() = all(i)
2640: Dim len As Double = Math.Sqrt((l(2) - l(0)) ^ 2 + (l(3) - l(1)) ^ 2)
2641: Dim isH As Boolean = Math.Abs(l(3) - l(1)) < 0.0000001
2642: Dim isV As Boolean = Math.Abs(l(2) - l(0)) < 0.0000001
2643: If Math.Abs(len - length) > 0.00001 Then Continue For
2644: If horizontal AndAlso Not isH Then Continue For
2645: If Not horizontal AndAlso Not isV Then Continue For
2646: Dim cross As Double = If(horizontal, l(1), l(0))
2647: If best = 0 OrElse (pick = "min" AndAlso cross < bestCross) OrElse (pick = "max" AndAlso cross > bestCross) Then
                best = i + 1
                bestCross = cross
            End If
        Next
2652: If best = 0 Then Throw New Exception("no " & If(horizontal, "horizontal", "vertical") & " edge of length " & CStr(Math.Round(length * 1000, 3)) & " mm in the view")
2653: Return best
    End Function
    Private Function DDump(ByVal view As Object) As String
2656: Dim parts As New List(Of String)()
        For Each l As Double() In DLines(view)
            parts.Add("(" & CStr(Math.Round(l(0) * 1000, 2)) & "," & CStr(Math.Round(l(1) * 1000, 2)) & ")-(" & CStr(Math.Round(l(2) * 1000, 2)) & "," & CStr(Math.Round(l(3) * 1000, 2)) & ")")
        Next
2660: Dim circles As Object = view.DVCircles2d
        For i As Integer = 1 To CInt(circles.Count)
2662: Dim cx, cy As Double
            circles.Item(i).GetCenterPoint(cx, cy)
            parts.Add("circle@" & CStr(Math.Round(cx * 1000, 2)) & "," & CStr(Math.Round(cy * 1000, 2)))
        Next
2666: Return String.Join(" ", parts.ToArray())
    End Function
    Private Function DDimValue(ByVal d As Object) As Double
2669: Return CDbl(d.Value)
    End Function
    Private Sub DMakeHoleCenterline(ByVal sh As Object, ByVal view As Object)
        ' The centerline of a hole seen in section: Centerlines.AddBetweenTwoParallelLines on the two wall edges (the two vertical edges closest to the view centre line).
2673: Dim all As List(Of Double()) = DLines(view)
2674: Dim first As Integer = 0, second As Integer = 0
        For i As Integer = 0 To all.Count - 1
2676: If Math.Abs(all(i)(2) - all(i)(0)) < 0.0000001 AndAlso Math.Abs(all(i)(3) - all(i)(1)) > 0.0000001 Then
2677: If first = 0 OrElse Math.Abs(all(i)(0)) < Math.Abs(all(first - 1)(0)) - 0.0000001 Then
                    second = first
                    first = i + 1
                ElseIf second = 0 OrElse Math.Abs(all(i)(0)) < Math.Abs(all(second - 1)(0)) - 0.0000001 Then
                    second = i + 1
                End If
            End If
        Next
2685: If first = 0 OrElse second = 0 Then Throw New Exception("the section view shows no pair of hole wall edges for a centerline")
        ' Measured on Solid Edge 2026: AddBetweenTwoParallelLines, AddBetweenTwoLines, AddByStart(End) and CenterMarks all raise the TabletPC
        ' inking error and leave the document unsaveable; Add with two points saves and reads back. The line runs along the hole axis (the middle
        ' of the two walls), 2 mm past the walls at both ends, in sheet coordinates (the edge lists are relative to the view origin).
2689: Dim ox, oy As Double
        view.GetOrigin(ox, oy)
2691: Dim axisX As Double = (all(first - 1)(0) + all(second - 1)(0)) / 2
2692: Dim lowY As Double = Math.Min(Math.Min(all(first - 1)(1), all(first - 1)(3)), Math.Min(all(second - 1)(1), all(second - 1)(3)))
2693: Dim highY As Double = Math.Max(Math.Max(all(first - 1)(1), all(first - 1)(3)), Math.Max(all(second - 1)(1), all(second - 1)(3)))
        sh.CenterLines.Add(ox + axisX, oy + lowY - 0.002, 0, ox + axisX, oy + highY + 0.002, 0)
    End Sub
    Private Function DMakeDimension(ByVal sh As Object, ByVal views As List(Of Object), ByVal spec As Dictionary(Of String, Object), ByVal model As String) As Dictionary(Of String, Object)
2697: Dim kind As String = CStr(spec("type"))
2698: stepName = "dimension " & kind & If(DHas(spec, "across"), " across the hole", If(DHas(spec, "between"), " between points", ""))
2699: Dim want As Double = If(DHas(spec, "value"), DNum(spec("value")), 0.0)
2700: Dim view As Object = views(0)
2701: Dim d As Object = Nothing
2702: Dim record As New Dictionary(Of String, Object) From {{"type", kind}, {"want", want}}
2703: If DHas(spec, "view") AndAlso views.Count > 1 Then view = views(views.Count - 1)
2704: If DHas(spec, "across") Then
            ' distance between the two wall edges of the hole in the section view
2706: Dim verticals As New List(Of Integer)()
2707: Dim all As List(Of Double()) = DLines(view)
            For i As Integer = 0 To all.Count - 1
2709: If Math.Abs(all(i)(2) - all(i)(0)) < 0.0000001 AndAlso Math.Abs(Math.Abs(all(i)(3) - all(i)(1)) - 0.01) < 0.00001 AndAlso Math.Abs(all(i)(0)) < want / 1000 * 0.51 Then verticals.Add(i + 1)
            Next
2711: If verticals.Count < 2 Then Throw New Exception("the section view shows " & CStr(verticals.Count) & " hole wall edges, expected 2")
2712: Dim a As Object = view.DVLines2d.Item(verticals(0)), b As Object = view.DVLines2d.Item(verticals(1))
            ' Measured on Solid Edge 2026: with keyPoint False the call reads the whole 10 mm height of the walls, not the gap between them;
            ' with keyPoint True on the lower end point of each wall it reads the gap (5 mm).
2715: Dim xa, ya, xb, yb, xe, ye As Double
            a.GetStartPoint(xa, ya)
            a.GetEndPoint(xe, ye)
2718: If ye < ya Then
                xa = xe
                ya = ye
            End If
            b.GetStartPoint(xb, yb)
            b.GetEndPoint(xe, ye)
2724: If ye < yb Then
                xb = xe
                yb = ye
            End If
            d = sh.Dimensions.AddDistanceBetweenObjects(a, xa, ya, 0, True, b, xb, yb, 0, True)
        ElseIf kind = "radius" Then
            For Each candidate As Object In views
2731: If CInt(candidate.DVCircles2d.Count) > 0 Then view = candidate
            Next
2733: Dim circles As Object = view.DVCircles2d
2734: If CInt(circles.Count) < 1 Then Throw New Exception("the view shows no circle for a radius dimension")
            d = sh.Dimensions.AddRadius(circles.Item(1))
        ElseIf kind = "angle" Then
2737: Dim all As List(Of Double()) = DLines(view)
2738: Dim topIdx As Integer = 0, slopeIdx As Integer = 0
            For i As Integer = 0 To all.Count - 1
2740: Dim l As Double() = all(i)
2741: If Math.Abs(l(3) - l(1)) < 0.0000001 AndAlso (topIdx = 0 OrElse l(1) > all(topIdx - 1)(1)) Then topIdx = i + 1
2742: If Math.Abs(l(3) - l(1)) > 0.0000001 AndAlso Math.Abs(l(2) - l(0)) > 0.0000001 Then slopeIdx = i + 1
            Next
2744: If topIdx = 0 OrElse slopeIdx = 0 Then Throw New Exception("the view has no sloped edge or top edge for an angle")
2745: Dim t As Object = view.DVLines2d.Item(topIdx), s As Object = view.DVLines2d.Item(slopeIdx)
2746: Dim tx, ty, sx, sy As Double
            t.GetStartPoint(tx, ty)
            s.GetEndPoint(sx, sy)
            d = sh.Dimensions.AddAngleBetweenObjects(t, tx, ty, 0, False, s, sx, sy, 0, False)
        ElseIf kind = "aligned" Then
2751: Dim all As List(Of Double()) = DLines(view)
2752: Dim idx As Integer = 0
            For i As Integer = 0 To all.Count - 1
2754: Dim l As Double() = all(i)
2755: If Math.Abs(l(3) - l(1)) > 0.0000001 AndAlso Math.Abs(l(2) - l(0)) > 0.0000001 Then idx = i + 1
            Next
2757: If idx = 0 Then Throw New Exception("the view shows no sloped edge")
            d = sh.Dimensions.AddLength(view.DVLines2d.Item(idx))
        ElseIf DHas(spec, "between") Then
2760: Dim p As Object() = DList(spec("between"))
2761: Dim p0 As Object() = DList(p(0)), p1 As Object() = DList(p(1))
2762: Dim dx As Double = Math.Abs(DNum(p1(0)) - DNum(p0(0))), dy As Double = Math.Abs(DNum(p1(1)) - DNum(p0(1))), dz As Double = Math.Abs(DNum(p1(2)) - DNum(p0(2)))
2763: If model = "D04a" AndAlso Math.Abs(DNum(p0(1)) - 15) < 0.001 AndAlso Math.Abs(DNum(p1(1)) - 15) < 0.001 Then
                For Each candidate As Object In views
2765: If CInt(candidate.DVCircles2d.Count) > 0 Then view = candidate
                Next
                ' hole centre from the back face (x = 0): in the top view, the left edge to the circle centre. Measured on Solid Edge 2026: keyPoint True on both
                ' objects reads the horizontal distance (25); keyPoint False on the edge reads 15 (the distance to the far edge).
2769: Dim circles As Object = view.DVCircles2d
2770: If CInt(circles.Count) < 1 Then Throw New Exception("the view shows no hole circle")
2771: Dim cx, cy As Double
                circles.Item(1).GetCenterPoint(cx, cy)
2773: Dim all As List(Of Double()) = DLines(view)
2774: Dim li As Integer = 0
                For i As Integer = 0 To all.Count - 1
2776: If Math.Abs(all(i)(2) - all(i)(0)) < 0.0000001 AndAlso (li = 0 OrElse all(i)(0) < all(li - 1)(0)) Then li = i + 1
                Next
2778: Dim le As Object = view.DVLines2d.Item(li)
2779: Dim lx, ly As Double
                le.GetStartPoint(lx, ly)
                d = sh.Dimensions.AddDistanceBetweenObjects(le, lx, cy, 0, True, circles.Item(1), cx, cy, 0, True)
            Else
                ' an edge of the model: pick the horizontal / vertical edge of that length, in the view that shows it
2784: Dim horizontal As Boolean = (dx > dz)
2785: Dim length As Double = Math.Max(dx, dz) / 1000
2786: Dim pickView As Object = view
2787: Dim index As Integer = 0
                For Each candidate As Object In views
                    Try
                        index = DLineIndex(candidate, horizontal, length, If(horizontal, "min", If(dz > 0 AndAlso Math.Abs(DNum(p0(0))) < 0.001, "min", "max")))
                        pickView = candidate
                        Exit For
                    Catch
                    End Try
                Next
2796: If index = 0 Then Throw New Exception("no view shows an edge of " & CStr(Math.Max(dx, dz)) & " mm")
                d = sh.Dimensions.AddLength(pickView.DVLines2d.Item(index))
            End If
        Else
            ' linear: width (horizontal) or height (vertical) of the view; without an axis, the bottom horizontal edge of that length
2801: Dim horizontal As Boolean = (Not DHas(spec, "axis")) OrElse (CStr(spec("axis")) = "width")
2802: Dim index As Integer = DLineIndex(view, horizontal, want / 1000, "min")
            d = sh.Dimensions.AddLength(view.DVLines2d.Item(index))
        End If
2805: Dim got As Double = DDimValue(d)
2806: If kind = "angle" Then
            record("got") = got * 180.0 / Math.PI
            record("unit") = "deg"
        Else
            record("got") = got * 1000
            record("unit") = "mm"
        End If
2813: Dim wantCmp As Double = want
2814: If kind = "angle" Then
            ' between the top edge and the sloped edge of the plate: 135 degrees inside the part (45 as the supplement)
2816: Dim g As Double = CDbl(record("got"))
            record("want") = 135.0
2818: If Math.Abs(g - 135.0) > 0.05 AndAlso Math.Abs(g - 45.0) > 0.05 Then Throw New Exception("angle dimension reads " & CStr(Math.Round(g, 4)) & " degrees, expected 135 (or 45)")
        Else
2820: If Math.Abs(CDbl(record("got")) - want) > 0.01 Then Throw New Exception(kind & " dimension reads " & CStr(Math.Round(CDbl(record("got")), 4)) & " mm, expected " & CStr(want) & "; view edges " & DDump(view))
        End If
2822: Return record
    End Function

    Private Sub DDraftRun(ByVal app As Object, ByVal id As String, ByVal data As Dictionary(Of String, Object), ByVal row As Dictionary(Of String, Object))
2826: Dim notes As New List(Of String)()
2827: Dim models As New Dictionary(Of String, Dictionary(Of String, Object))()
        For Each m As Object In DList(data("models"))
2829: Dim md As Dictionary(Of String, Object) = DDict(m)
            models(CStr(md("name"))) = md
            DBuildModel(app, md)
        Next
2833: Dim dft As Object = Nothing
2834: Dim sheetsData As Object() = DList(data("sheets"))
2835: Dim dftPath As String = Path.Combine(RunFolder, id & ".dft")
2836: Dim pdfPath As String = Path.Combine(RunFolder, id & ".pdf")
2837: Dim files As New List(Of String)()
2838: Dim dimRecords As New List(Of Object)()
2839: Dim viewCounts As New List(Of Object)()
2840: Dim extentBefore As String = ""
        Try
2842: stepName = "Documents.Add draft"
            dft = app.Documents.Add("SolidEdge.DraftDocument", DTemplate())
2844: Dim links As New Dictionary(Of String, Object)()
2845: Dim projection As String = ""
            Try
2847: Dim pv As Integer = CInt(dft.FilePreferences.DVProjectionAngle)
                projection = Convert.ToString([Enum].GetName(ApiType("DrawingViewProjectionAngleConstants"), pv)) & "=" & CStr(pv)
            Catch ex As Exception
                projection = "unknown"
            End Try
            notes.Add("projection angle " & projection)
2853: Dim firstAngle As Boolean = projection.ToLowerInvariant().Contains("first")
2854: Dim number As Integer = 0
            For Each s As Object In sheetsData
                number += 1
2857: Dim sd As Dictionary(Of String, Object) = DDict(s)
2858: stepName = "sheet " & CStr(number)
2859: Dim sh As Object
2860: If number = 1 Then
                    sh = dft.ActiveSheet
                Else
                    sh = dft.Sheets.Add("Sheet" & CStr(number), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value)
                    sh.Activate()
                End If
                sh.SheetSetup.SheetSizeOption = DSheetCode(CStr(sd("size")), CStr(sd("orientation")))
2867: Dim w As Double = CDbl(sh.SheetSetup.SheetWidth), h As Double = CDbl(sh.SheetSetup.SheetHeight)
2868: Dim modelName As String = CStr(sd("model"))
2869: Dim model As Dictionary(Of String, Object) = models(modelName)
2870: Dim modelPath As String = Path.Combine(RunFolder, CStr(model("file")))
2871: If Not links.ContainsKey(modelPath) Then links(modelPath) = dft.ModelLinks.Add(modelPath)
2872: Dim ml As Object = links(modelPath)
2873: Dim isAssembly As Boolean = (CStr(model("kind")) = "assembly")
2874: Dim viewObjs As New List(Of Object)()
2875: Dim baseView As Object = Nothing
2876: Dim baseScale As Double = 1.0
2877: Dim bw As Double = 0, bh As Double = 0
2878: Dim bx As Double = 0, by As Double = h * 0.5
                For Each vv As Object In DList(sd("views"))
2880: Dim v As Dictionary(Of String, Object) = DDict(vv)
2881: Dim t As String = CStr(v("type"))
2882: stepName = "sheet " & CStr(number) & " view " & t
2883: Dim scale As Double = If(DHas(v, "scale"), DScale(v("scale")), baseScale)
2884: Dim dv As Object = Nothing
2885: If t = "base" Then
2886: Dim orient As Integer = 4
2887: If DHas(v, "orientation") Then
2888: Dim o As String = CStr(v("orientation"))
2889: If o = "Top" Then orient = 1
2890: If o = "Front" Then orient = 4
                        ElseIf modelName = "D06a" Then
                            orient = 1
                        End If
                        bx = 0.05 + 0.04
2895: If baseView Is Nothing AndAlso viewObjs.Count = 0 Then
                            bx = If(w > 0.25, w * 0.30, w * 0.38)
                        End If
2898: If isAssembly Then
                            dv = sh.DrawingViews.AddAssemblyView(ml, orient, scale, bx, by, 0, "", False, 0)
                        Else
                            dv = sh.DrawingViews.AddPartView(ml, orient, scale, bx, by, 0)
                        End If
2903: If baseView Is Nothing Then
                            baseView = dv
                            baseScale = scale
                        End If
2907: Dim x0, y0, x1, y1 As Double
                        dv.Range(x0, y0, x1, y1)
                        bw = x1 - x0
                        bh = y1 - y0
                    ElseIf t = "projected" Then
2912: If baseView Is Nothing Then Throw New Exception("a projected view needs a base view")
2913: Dim ratio As Double = scale / baseScale
2914: Dim fold As Integer
2915: Dim px As Double, py As Double
2916: Dim dir As String = If(DHas(v, "direction"), CStr(v("direction")), If(CStr(v("orientation")) = "Top", "vertical", If(CStr(v("orientation")) = "Right", "beside", "iso")))
2917: If dir = "iso" Then
                            dv = sh.DrawingViews.AddPartView(ml, 9, scale, w * 0.75, h * 0.62, 0)
                        Else
2920: Dim wantTop As Boolean = (dir = "vertical")
2921: If wantTop Then
                                fold = If(firstAngle AndAlso DHas(v, "orientation"), 2, 1)
                                px = bx
                                py = by + If(fold = 1, 1, -1) * (bh / 2 + Math.Max(bw, bh) * ratio / 2 + 0.02)
                            Else
                                fold = If(firstAngle AndAlso DHas(v, "orientation"), 4, 3)
                                px = bx + If(fold = 3, 1, -1) * (bw / 2 + Math.Max(bw, bh) * ratio / 2 + 0.02)
                                py = by
                            End If
                            dv = sh.DrawingViews.AddByFold(baseView, fold, px, py)
2931: If Math.Abs(ratio - 1.0) > 0.000001 Then
                                dv.ScaleFactor = scale
                            End If
                        End If
                    ElseIf t = "section" Then
2936: Dim cp As Object = baseView.CuttingPlanes.Add()
2937: Dim bx0, by0 As Double
                        baseView.GetOrigin(bx0, by0)
2939: Dim lx As Double = bx0 + DNum(DDict(v("line"))("x")) / 1000 * baseScale
                        cp.Profile.Lines2d.AddBy2Points(lx, by0 - bh / 2 - 0.01, lx, by0 + bh / 2 + 0.01)
                        cp.Caption = "A"
                        dv = cp.CreateView(0)
                        dv.SetOrigin(bx0 + bw / 2 + 0.04 + bw / 2, by0)
                    ElseIf t = "detail" Then
2945: Dim bx0, by0 As Double
                        baseView.GetOrigin(bx0, by0)
2947: Dim radius As Double = DNum(v("diameter")) / 2000 * baseScale
2948: Dim cx As Double = bx0 + bw / 2, cy As Double = by0 + bh / 2
                        dv = sh.DrawingViews.AddDetailView(baseView, cx, cy, radius, scale, bx0 + bw / 2 + 0.05, by0 + bh / 2 + 0.03, False)
                    Else
2951: Throw New Exception("view type " & t)
                    End If
                    viewObjs.Add(dv)
2954: If DHas(v, "labels") AndAlso CBool(v("labels")) Then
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
2969: stepName = "sheet " & CStr(number) & " dimension"
2970: Dim spec As Dictionary(Of String, Object) = DDict(dd)
2971: Dim target As New List(Of Object)()
2972: If DHas(spec, "view") AndAlso viewObjs.Count > 1 Then target.Add(viewObjs(0))
                    target.Add(viewObjs(If(DHas(spec, "view") AndAlso viewObjs.Count > 1, viewObjs.Count - 1, 0)))
2974: If Not DHas(spec, "view") Then
                        target.Clear()
                        For Each vo As Object In viewObjs
                            target.Add(vo)
                        Next
                    End If
                    dimRecords.Add(DMakeDimension(sh, target, spec, modelName))
                Next
                For Each cc As Object In DList(sd("centerlines"))
2983: stepName = "sheet " & CStr(number) & " centerline"
2984: Dim cview As Object = viewObjs(viewObjs.Count - 1)
                    DMakeHoleCenterline(sh, cview)
                Next
2987: If DHas(sd, "note") Then
2988: stepName = "sheet " & CStr(number) & " note"
2989: Dim note As Dictionary(Of String, Object) = DDict(sd("note"))
2990: Dim x0, y0, x1, y1 As Double
                    baseView.Range(x0, y0, x1, y1)
2992: Dim topIdx As Integer = 0
2993: Dim allLines As List(Of Double()) = DLines(baseView)
                    For i As Integer = 0 To allLines.Count - 1
2995: If Math.Abs(allLines(i)(3) - allLines(i)(1)) < 0.0000001 AndAlso (topIdx = 0 OrElse allLines(i)(1) > allLines(topIdx - 1)(1)) Then topIdx = i + 1
                    Next
2997: If topIdx = 0 Then Throw New Exception("the base view has no horizontal top edge")
2998: Dim tl As Object = baseView.DVLines2d.Item(topIdx)
2999: Dim tx, ty As Double
                    tl.GetStartPoint(tx, ty)
                    ' The note: a rectangle balloon whose text is the note and whose leader ends on the top edge. Measured on Solid Edge 2026:
                    ' Leaders.Add leaves the document unsaveable (TabletPC inking error), the rectangle balloon saves, exports to PDF and reads back.
3003: Dim balloonTypes As Type = ApiType("DimBalloonTypeConstants")
3004: Dim calloutType As Object = [Enum].Parse(balloonTypes, "igDimBalloonRectangle")
                    notes.Add("note drawn as a rectangle balloon with a leader to the top edge")
3006: Dim bal As Object = sh.Balloons.AddByTerminator(tl, (x0 + x1) / 2, ty, 0, True)
                    bal.BalloonType = CInt(calloutType)
                    bal.BalloonText = CStr(note("text"))
                    bal.SetFreeSpacePoint(x1 + 0.03, y1 + 0.02, 0)
                End If
3011: If DHas(sd, "parts_list") Then
3012: stepName = "sheet " & CStr(number) & " parts list"
3013: Dim pls As Object = Nothing
3014: Dim last As String = ""
                    For Each holder As Object In New Object() {dft, sh, baseView}
                        Try
                            pls = holder.PartsLists
3018: If pls IsNot Nothing Then Exit For
                        Catch ex As Exception
                            last = ex.Message
                        End Try
                    Next
3023: If pls Is Nothing Then Throw New Exception("no PartsLists collection on the draft document, sheet or view: " & last)
3024: Dim balloons As Integer = If(DList(sd("balloons")).Length > 0, 1, 0)
3025: Dim pl As Object = pls.Add(baseView, "", balloons, 1)
                    pl.SetOrigin(w - 0.12, h - 0.03)
                    pl.Update()
                End If
            Next
3030: If DHas(data, "edit") Then
3031: stepName = "edit the part and update the drawing"
3032: Dim edit As Dictionary(Of String, Object) = DDict(data("edit"))
3033: Dim v1 As Object = dft.Sheets.Item(1).DrawingViews.Item(1)
3034: Dim a0, b0, a1, b1 As Double
                v1.Range(a0, b0, a1, b1)
                extentBefore = CStr(Math.Round((a1 - a0) * 1000, 3)) & " x " & CStr(Math.Round((b1 - b0) * 1000, 3))
3037: Dim partFile As String = Path.Combine(RunFolder, CStr(DDict(DList(data("models"))(0))("file")))
3038: Dim partDoc As Object = app.Documents.Open(partFile)
                Try
3040: Dim ext As Object = partDoc.Models.Item(1).ExtrudedProtrusions.Item(1)
                    Try
                        ext.Depth = DNum(edit("distance")) / 1000
                    Catch ex As Exception
3044: Dim names As New List(Of String)()
                        For Each mi As System.Reflection.MemberInfo In ApiType("ExtrudedProtrusion").GetMembers()
3046: If System.Text.RegularExpressions.Regex.IsMatch(mi.Name, "Depth|Length|Distance|Extent|Dimension|Offset") Then names.Add(mi.Name)
                        Next
3048: Throw New Exception("ExtrudedProtrusion length not settable (" & ex.Message & "); members: " & String.Join(" ", names.ToArray()))
                    End Try
3050: BlankProperties(partDoc)
                    partDoc.Save()
                    ' The part's STEP copy follows the edit, so it stays the reference for the saved part.
3053: BlankProperties(partDoc)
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
3066: Dim extentAfter As String = CStr(Math.Round((a1 - a0) * 1000, 3)) & " x " & CStr(Math.Round((b1 - b0) * 1000, 3))
                notes.Add("view extent before the part edit " & extentBefore & " mm, after " & extentAfter & " mm")
3068: If extentBefore = extentAfter Then Throw New Exception("the drawing view did not change when its part was edited (" & extentBefore & " mm)")
            End If
            ' title block fields: the recipe's own values; author and company are the fixed builder identity
3071: stepName = "title block"
3072: BlankProperties(dft)
            dft.SummaryInfo.Author = "Fixture Builder"
            dft.SummaryInfo.Company = "Fixture Builder"
3075: Dim tb2 As Object = data("title_block")
3076: If TypeOf tb2 Is Dictionary(Of String, Object) Then
3077: Dim t2 As Dictionary(Of String, Object) = DDict(tb2)
3078: If DHas(t2, "title") Then dft.SummaryInfo.Title = CStr(t2("title"))
3079: If DHas(t2, "part_number") Then dft.SummaryInfo.DocumentNumber = CStr(t2("part_number"))
3080: If DHas(t2, "designer") Then dft.SummaryInfo.Manager = CStr(t2("designer"))
            End If
3082: stepName = "SaveAs draft"
            dft.SaveAs(dftPath)
            files.Add(id & ".dft")
3085: stepName = "SaveAs PDF"
            dft.SaveAs(pdfPath)
            files.Add(id & ".pdf")
3088: If DHas(data, "export") Then
3089: stepName = "export DXF"
                files.AddRange(DExportDxf(dft, id, sheetsData.Length))
            End If
        Finally
3093: If dft IsNot Nothing Then dft.Close(False, System.Reflection.Missing.Value, False)
        End Try
3095: stepName = "draft readback"
3096: Dim problems As List(Of String) = DReadback(app, id, dftPath, data, dimRecords, notes, pdfPath)
3097: Dim pdfInfo As New FileInfo(pdfPath)
3098: If Not pdfInfo.Exists OrElse pdfInfo.Length < 600 Then problems.Add("the exported PDF is empty (" & CStr(If(pdfInfo.Exists, pdfInfo.Length, -1)) & " bytes)")
        row("measured") = New Dictionary(Of String, Object) From {{"sheets", sheetsData.Length}, {"views", viewCounts.ToArray()}, {"dimensions", dimRecords.ToArray()}, {"pdf_bytes", pdfInfo.Length}}
        row("observations") = notes.ToArray()
3101: If problems.Count > 0 Then
            row("status") = "fail"
            row("mismatches") = problems
3104: Throw New Exception(String.Join("; ", problems.ToArray()))
        End If
        For Each m As Object In DList(data("models"))
3107: Dim md As Dictionary(Of String, Object) = DDict(m)
            For Each part As Object In DList(md("parts"))
                files.Add(CStr(DDict(part)("id")) & ".par")
3110: If File.Exists(Path.Combine(RunFolder, CStr(DDict(part)("id")) & ".step")) Then files.Add(CStr(DDict(part)("id")) & ".step")
            Next
3112: If CStr(md("kind")) = "assembly" Then
                files.Add(CStr(md("file")))
3114: If File.Exists(Path.Combine(RunFolder, Path.ChangeExtension(CStr(md("file")), ".step"))) Then files.Add(Path.ChangeExtension(CStr(md("file")), ".step"))
            End If
        Next
        row("files") = files.ToArray()
    End Sub
    Private Function DExportDxf(ByVal dft As Object, ByVal id As String, ByVal sheetCount As Integer) As List(Of String)
3120: Dim made As New List(Of String)()
3121: If sheetCount <= 1 Then
            dft.SaveCopyAs(Path.Combine(RunFolder, id & ".dxf"))
            made.Add(id & ".dxf")
        Else
3125: Dim folder As String = Path.Combine(RunFolder, id & "-dxf")
            Directory.CreateDirectory(folder)
            For n As Integer = 1 To sheetCount
                dft.Sheets.Item(n).Activate()
                dft.SaveCopyAs(Path.Combine(folder, id & "-sheet" & CStr(n) & ".dxf"))
            Next
3131: Dim asm As System.Reflection.Assembly = System.Reflection.Assembly.Load("System.IO.Compression.FileSystem, Version=4.0.0.0, Culture=neutral, PublicKeyToken=b77a5c561934e089")
3132: Dim zipType As Type = asm.GetType("System.IO.Compression.ZipFile")
            zipType.GetMethod("CreateFromDirectory", New Type() {GetType(String), GetType(String)}).Invoke(Nothing, New Object() {folder, Path.Combine(RunFolder, id & ".zip")})
            made.Add(id & ".zip")
        End If
        For Each f As String In made
3137: If New FileInfo(Path.Combine(RunFolder, f)).Length = 0 Then Throw New Exception("export " & f & " is empty")
        Next
3139: Return made
    End Function
    Private Function DReadback(ByVal app As Object, ByVal id As String, ByVal path As String, ByVal data As Dictionary(Of String, Object), ByVal dimRecords As List(Of Object), ByVal notes As List(Of String), ByVal pdfPath As String) As List(Of String)
3142: Dim problems As New List(Of String)()
3143: Dim doc As Object = Nothing
        Try
3145: doc = app.Documents.Open(path)
3146: Dim sheetsData As Object() = DList(data("sheets"))
3147: Dim sheetCount As Integer = CInt(doc.Sheets.Count)
3148: Dim workSheets As New List(Of Object)()
            For i As Integer = 1 To sheetCount
3150: Dim sh As Object = doc.Sheets.Item(i)
3151: If CInt(sh.SectionType) = 0 Then workSheets.Add(sh)
            Next
3153: If workSheets.Count <> sheetsData.Length Then problems.Add("sheets: read back " & CStr(workSheets.Count) & ", expected " & CStr(sheetsData.Length))
3154: Dim dimsTotal As Integer = 0
            For i As Integer = 0 To Math.Min(workSheets.Count, sheetsData.Length) - 1
3156: Dim sh As Object = workSheets(i)
3157: Dim sd As Dictionary(Of String, Object) = DDict(sheetsData(i))
3158: Dim expectViews As Integer = DList(sd("views")).Length
3159: Dim gotViews As Integer = CInt(sh.DrawingViews.Count)
3160: If gotViews <> expectViews Then problems.Add("sheet " & CStr(i + 1) & " views: read back " & CStr(gotViews) & ", expected " & CStr(expectViews))
3161: Dim code As Integer = DSheetCode(CStr(sd("size")), CStr(sd("orientation")))
3162: If CInt(sh.SheetSetup.SheetSizeOption) <> code Then problems.Add("sheet " & CStr(i + 1) & " size code: read back " & CStr(sh.SheetSetup.SheetSizeOption) & ", expected " & CStr(code))
3163: Dim types As New List(Of String)()
                For k As Integer = 1 To gotViews
3165: Dim vw As Object = sh.DrawingViews.Item(k)
3166: Dim cap As String = ""
3167: If CInt(vw.DrawingViewType) = 4 Then
                        Try
                            cap = " caption " & CStr(vw.CaptionDisplayedTextPrimary)
                        Catch ex As Exception
                        End Try
                    End If
                    types.Add(CStr(CInt(vw.DrawingViewType)) & "@" & CStr(Math.Round(CDbl(vw.ScaleFactor), 4)) & cap)
                Next
                notes.Add("sheet " & CStr(i + 1) & " " & CStr(sd("size")) & " " & CStr(sd("orientation")) & " " & CStr(Math.Round(CDbl(sh.SheetSetup.SheetWidth) * 1000, 1)) & "x" & CStr(Math.Round(CDbl(sh.SheetSetup.SheetHeight) * 1000, 1)) & " mm, view type@scale: " & String.Join(", ", types.ToArray()))
3176: Dim expectScales As New List(Of Double)()
3177: Dim baseScale As Double = 1.0
                For Each vv As Object In DList(sd("views"))
3179: Dim v As Dictionary(Of String, Object) = DDict(vv)
3180: If DHas(v, "scale") Then
                        expectScales.Add(DScale(v("scale")))
3182: If CStr(v("type")) = "base" Then baseScale = DScale(v("scale"))
                    ElseIf CStr(v("type")) = "projected" OrElse CStr(v("type")) = "section" Then
                        expectScales.Add(baseScale)
                    End If
                Next
3187: Dim expectCenterlines As Integer = DList(sd("centerlines")).Length
3188: If expectCenterlines > 0 AndAlso CInt(sh.CenterLines.Count) <> expectCenterlines Then problems.Add("sheet " & CStr(i + 1) & " centerlines: read back " & CStr(sh.CenterLines.Count) & ", expected " & CStr(expectCenterlines))
3189: Dim gotDims As Integer = CInt(sh.Dimensions.Count)
                dimsTotal += gotDims
3191: Dim expectDims As Integer = DList(sd("dimensions")).Length
3192: If gotDims <> expectDims Then problems.Add("sheet " & CStr(i + 1) & " dimensions: read back " & CStr(gotDims) & ", expected " & CStr(expectDims))
3193: If DHas(sd, "note") Then
3194: Dim found As Boolean = False
                    For k As Integer = 1 To CInt(sh.Balloons.Count)
3196: If CStr(sh.Balloons.Item(k).BalloonText).Contains(CStr(DDict(sd("note"))("text"))) Then found = True
                    Next
3198: If Not found Then problems.Add("note text " & CStr(DDict(sd("note"))("text")) & " not found on the reopened sheet")
                End If
3200: If DHas(sd, "parts_list") Then
3201: Dim plc As Integer = 0
                    For Each holder As Object In New Object() {doc, sh}
                        Try
                            plc = Math.Max(plc, CInt(holder.PartsLists.Count))
                        Catch ex As Exception
                        End Try
                    Next
3208: If plc < 1 Then problems.Add("parts list missing after reopen")
3209: Dim expectBalloons As Integer = DList(sd("balloons")).Length
3210: If expectBalloons > 0 Then
3211: Dim bc As Integer = CInt(sh.Balloons.Count)
3212: If bc < expectBalloons Then problems.Add("balloons: read back " & CStr(bc) & ", expected " & CStr(expectBalloons))
                    End If
                End If
                ' dimension values as stored
3216: Dim stored As New List(Of String)()
                For k As Integer = 1 To gotDims
3218: Dim dm As Object = sh.Dimensions.Item(k)
                    stored.Add(CStr(Math.Round(CDbl(dm.Value) * 1000, 4)))
                Next
                notes.Add("sheet " & CStr(i + 1) & " dimension values as stored (m x 1000; an angle is in radians x 1000): " & String.Join(", ", stored.ToArray()))
3222: Dim recorded As Integer = 0
                For Each rec As Object In dimRecords
                    recorded += 1
                Next
            Next
3227: Dim tbd As Object = data("title_block")
3228: If TypeOf tbd Is Dictionary(Of String, Object) Then
3229: Dim t2 As Dictionary(Of String, Object) = DDict(tbd)
3230: If DHas(t2, "title") AndAlso CStr(doc.SummaryInfo.Title) <> CStr(t2("title")) Then problems.Add("title: read back " & CStr(doc.SummaryInfo.Title) & ", expected " & CStr(t2("title")))
3231: If DHas(t2, "part_number") AndAlso CStr(doc.SummaryInfo.DocumentNumber) <> CStr(t2("part_number")) Then problems.Add("part number: read back " & CStr(doc.SummaryInfo.DocumentNumber) & ", expected " & CStr(t2("part_number")))
3232: If DHas(t2, "designer") AndAlso CStr(doc.SummaryInfo.Manager) <> CStr(t2("designer")) Then problems.Add("designer: read back " & CStr(doc.SummaryInfo.Manager) & ", expected " & CStr(t2("designer")))
            End If
            notes.Add("author/company read back: " & CStr(doc.SummaryInfo.Author) & " / " & CStr(doc.SummaryInfo.Company))
3235: If DHas(data, "edit") Then
                ' Measured on Solid Edge 2026: a PDF saved from the drawing in the session that updated it after a part edit is 16 bytes;
                ' the same export from the reopened drawing is the full page.
                doc.UpdateAll(True)
3239: doc.SaveAs(pdfPath)
            End If
        Finally
3242: If doc IsNot Nothing Then doc.Close(False, System.Reflection.Missing.Value, False)
        End Try
3244: Return problems
    End Function

    Public Sub Run(ByVal output As String, ByVal payload As String)
3248: Dim app As Object = System.Runtime.InteropServices.Marshal.GetActiveObject("SolidEdge.Application")
3249: Dim oldAlerts As Boolean = CBool(app.DisplayAlerts)
3250: Dim serializer As New JavaScriptSerializer()
        serializer.MaxJsonLength = Integer.MaxValue
3252: Dim rows As New List(Of Object)()
        acceptedMeasurements.Clear()
        Try
            app.DisplayAlerts = False
3256: Dim version As String = CStr(app.Version)
3257: Dim parts As String() = version.Split("."c)
3258: If parts.Length <> 4 Then Throw New Exception("Expected Solid Edge aa.bb.cc.dd version")
3259: Dim build As String = parts(2) & "." & parts(3)
            ' Never reuse, empty or overwrite an existing folder: take the first free build_solidedge-<version>[-n].
3261: Dim stem As String = "build_solidedge-SolidEdge-" & BuilderVersion
3262: Dim attempt As Integer = 1
            Do
                RunFolder = Path.Combine(output, If(attempt = 1, stem, stem & "-" & CStr(attempt)))
3265: If Not Directory.Exists(RunFolder) AndAlso Not File.Exists(RunFolder) AndAlso Not File.Exists(RunFolder & ".zip") Then Exit Do
                attempt += 1
            Loop
            Directory.CreateDirectory(RunFolder)
            RunFolder = Path.GetFullPath(RunFolder)
            LogMessage("Output folder: " & RunFolder)
            For Each design As Object In CType(serializer.DeserializeObject(payload), Object())
3272: Dim id As String = CStr(design("id"))
                currentRecipe=id
                cardNotes.Clear()
3275: Dim row As New Dictionary(Of String, Object) From {{"id", id}, {"app", "SolidEdge"}, {"version", version}, {"build", build}, {"output", System.IO.Path.GetFileName(RunFolder)}, {"status", "not_scripted"}, {"error", CStr(design("why_not"))}, {"files", New String() {}}, {"seconds", 0.0}}
3276: Dim nativeSuffix As String = CStr(design("suffix"))
3277: Dim clock As System.Diagnostics.Stopwatch = System.Diagnostics.Stopwatch.StartNew()
3278: Dim doc As Object = Nothing
                Try
3280: If CBool(design("scripted")) AndAlso design.ContainsKey("draft") Then
                        DDraftRun(app, id, CType(design("draft"), Dictionary(Of String, Object)), row)
                        row("status") = "ok"
                        row("error") = ""
                    ElseIf CBool(design("scripted")) Then
3285: stepName = "Documents.Add"
3286: doc = app.Documents.Add(CStr(design("progid")))
3287: stepName = "ModelingMode"
3288: If CStr(design("suffix")) <> ".asm" Then doc.ModelingMode = 2
3289: stepName = "runtime interop"
                        InitializeInterop(app)
3291: If nativeSuffix=".asm" Then
                            stepName="privacy/initial assembly save"
3293: BlankProperties(doc)
3294: doc.SaveAs(Path.Combine(RunFolder,id & nativeSuffix))
                        End If
3296: BuildDesign(doc, id)
3297: If nativeSuffix=".asm" Then row("measured")=New Dictionary(Of String,Object) From {{"components",CInt(doc.Occurrences.Count)},{"relationships",CInt(doc.Relations3d.Count)},{"joints",jointRecords.ToArray()}}
3298: If cardNotes.Count>0 Then row("notes")=cardNotes.ToArray()
3299: stepName = "measure/expect"
3300: If nativeSuffix <> ".asm" Then
3301: Dim measured As Dictionary(Of String, Object) = MeasurePart(doc)
3302: If nativeSuffix=".psm" Then MeasureSheet(doc,measured)
                            row("measured") = measured
3304: Dim misses As List(Of String) = CompareExpected(measured, design("expect"))
                            CompareTwin(id,measured,design("expect"),misses)
                            row("mismatches") = misses
3307: If misses.Count > 0 Then
                                row("status") = "fail"
3309: Throw New Exception(String.Join("; ", misses.ToArray()))
                            End If
                        End If
3312: stepName = "privacy/native"
3313: BlankProperties(doc)
3314: stepName = "SaveAs/native"
3315: doc.SaveAs(Path.Combine(RunFolder, id & nativeSuffix))
3316: stepName = "privacy/STEP"
3317: BlankProperties(doc)
3318: stepName = "SaveAs/STEP"
3319: doc.SaveAs(Path.Combine(RunFolder, id & ".step"))
3320: If nativeSuffix <> ".asm" Then CompleteStepBodies(app, doc, id, row)
                        For Each suffix As String In New String() {nativeSuffix, ".step"}
3322: Dim saved As New FileInfo(Path.Combine(RunFolder, id & suffix))
3323: If Not saved.Exists OrElse saved.Length = 0 Then Throw New Exception("Save did not produce " & id & suffix)
                        Next
                        row("status") = "ok"
                        row("error") = ""
                        row("files") = New String() {id & nativeSuffix, id & ".step"}
3328: If nativeSuffix<>".asm" Then acceptedMeasurements(id)=CType(row("measured"),Dictionary(Of String,Object))
                    End If
                Catch ex As Exception
                    LogDispatchFailure(ex, stepName)
3332: Dim location As Integer = Erl()
3333: If ex.Data.Contains("FixtureLine") Then location = CInt(ex.Data("FixtureLine"))
3334: Dim errorText As String = id & ": " & stepName & ": line " & CStr(location) & ": " & SafeError(ex)
                    File.AppendAllText(Path.Combine(RunFolder, "FixtureBuilder.log"), errorText & Environment.NewLine)
3336: If CStr(row("status")) <> "fail" Then row("status") = If(ex.Data.Contains("ExpectationMismatch"),"fail",If(ex.Data.Contains("NotScripted"),"not_scripted","failed"))
3337: If nativeSuffix=".asm" Then row("joints")=jointRecords.ToArray()
                    row("error") = If(ex.Data.Contains("NotScripted"), SafeError(ex), errorText)
                Finally
3340: If doc IsNot Nothing Then
                        Try
3342: stepName = "Close"
3343: doc.Close(False, System.Reflection.Missing.Value, False)
                        Catch ex As Exception
3345: Dim errorText As String = id & ": Close: line " & CStr(Erl()) & ": " & SafeError(ex)
                            File.AppendAllText(Path.Combine(RunFolder, "FixtureBuilder.log"), errorText & Environment.NewLine)
                            row("status") = "failed"
                            row("error") = If(CStr(row("error")) = "", errorText, CStr(row("error")) & "; " & errorText)
                        End Try
                    End If
3351: If CStr(row("status")) = "ok" AndAlso nativeSuffix <> ".dft" Then
                        Try
                            Readback(app, id, nativeSuffix, row)
                        Catch ex As Exception
3355: Dim location As Integer = Erl()
3356: If ex.Data.Contains("FixtureLine") Then location = CInt(ex.Data("FixtureLine"))
3357: Dim errorText As String = id & ": " & stepName & ": line " & CStr(location) & ": " & SafeError(ex)
                            File.AppendAllText(Path.Combine(RunFolder, "FixtureBuilder.log"), errorText & Environment.NewLine)
                            row("status") = "failed"
                            row("error") = errorText
                        End Try
                    End If
3363: If CStr(row("status")) = "failed" OrElse CStr(row("status")) = "fail" OrElse (CStr(row("status")) = "not_scripted" AndAlso CBool(design("scripted"))) Then
                        ' Close first: Windows may lock a partially saved document.
                        For Each suffix As String In New String() {nativeSuffix, ".step", ".pdf", ".dxf", ".zip"}
                            Try
                                File.Delete(Path.Combine(RunFolder, id & suffix))
                            Catch ex As Exception
3369: Dim errorText As String = id & ": cleanup: line " & CStr(Erl()) & ": " & SafeError(ex)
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
3391: Dim arc10, arc6, arc8, axial18, axial6, axis12, axis7, axisline11, axisline6, bend18, bend21, bend34, chamfer14, chamfer15, chamfer16, circle10, circle14, circle15, circle16, circle4, circle5, componentmodel10, componentmodel12, componentmodel13, componentmodel15, componentmodel16, componentmodel19, componentmodel20, componentmodel22, componentmodel23, componentmodel6, componentmodel7, componentmodel9, corner13, diagnostic13, diagnostic16, dimension11, dimension12, dimension13, dimension14, dimension15, dimension16, dimension17, dimension18, dimension19, dimension20, dimension21, dimension22, dimension24, dimension25, dimension28, dimension29, dimension5, dimension6, dimension7, dimension8, dimension9, edge10, edge12, edge13, edge14, edge15, edge16, edge23, edge26, edge27, edge28, edge29, edge7, extent13, face10, face11, face12, face13, face14, face15, face16, face17, face19, face20, face21, face22, face23, face24, face7, face8, face9, feature10, feature12, feature14, feature16, feature18, feature19, feature20, feature22, feature24, feature25, feature27, feature31, feature7, feature8, feature9, filename1, filename13, filename2, filename4, filename5, flange14, flange17, ground15, ground3, ground4, ground5, ground6, hem17, hole16, hole19, hole20, hole24, hole26, holedata15, holedata18, holedata19, holedata23, holedata25, line10, line11, line12, line13, line14, line15, line16, line17, line18, line19, line20, line21, line22, line23, line24, line25, line26, line27, line4, line5, line6, line7, line8, line9, mirror20, mirror27, mirror28, mirror33, model, occurrence14, occurrence2, occurrence3, occurrence4, occurrence5, occurrence6, path1, pattern19, pattern22, pattern23, plane1, plane10, plane11, plane12, plane13, plane14, plane15, plane16, plane17, plane18, plane19, plane2, plane20, plane21, plane22, plane24, plane25, plane26, plane27, plane3, plane32, plane4, plane5, point13, point16, point17, point21, point23, profile12, profile13, profile14, profile15, profile16, profile17, profile19, profile20, profile22, profile23, profile3, profile4, profile7, ps11, ps12, ps13, ps14, ps15, ps16, ps18, ps19, ps2, ps21, ps22, ps3, ps6, rebend20, rebend33, reference11, reference12, reference14, reference15, reference17, reference18, reference21, reference22, reference24, reference25, reference8, reference9, relation12, relation13, relation14, relation19, relation25, relation26, relation7, round13, round14, round15, round16, round17, round30, spline4, surface21, thinwall13, unbend16, validation10, validation12, validation14, validation16, validation17, validation18, validation20, validation21, validation22, validation23, validation24, validation26, validation30, validation5, validation6, validation7, validation8, vertex14, vertex15, volume11, volume12, volume13, volume14, volume15, volume16, volume17, volume18, volume19, volume20, volume21, volume22, volume23, volume24, volume25, volume26, volume27, volume28, volume29, volume31, volume32, volume34, volume35, volume6, volume7, volume8, volume9, width114, width215 As Object
3392: Dim array1, array10, array100, array101, array102, array103, array104, array105, array106, array107, array108, array109, array11, array110, array111, array112, array113, array114, array115, array116, array117, array118, array119, array12, array120, array121, array122, array123, array124, array125, array126, array127, array128, array129, array13, array130, array131, array132, array133, array134, array135, array136, array137, array138, array139, array14, array140, array141, array142, array143, array144, array145, array146, array147, array148, array149, array15, array150, array151, array152, array153, array154, array155, array156, array157, array158, array159, array16, array160, array161, array162, array163, array164, array165, array166, array167, array168, array169, array17, array170, array171, array172, array173, array174, array175, array176, array177, array178, array179, array18, array180, array181, array182, array183, array184, array185, array186, array187, array188, array189, array19, array190, array191, array192, array193, array194, array195, array196, array197, array198, array199, array2, array20, array200, array201, array202, array203, array204, array205, array206, array207, array208, array209, array21, array210, array211, array212, array213, array214, array215, array216, array217, array218, array219, array22, array220, array221, array222, array223, array224, array225, array226, array227, array228, array229, array23, array230, array231, array232, array233, array234, array235, array236, array237, array238, array239, array24, array240, array241, array242, array243, array244, array245, array246, array247, array248, array249, array25, array250, array251, array252, array253, array254, array255, array256, array257, array258, array259, array26, array260, array261, array262, array263, array264, array265, array266, array267, array268, array269, array27, array270, array271, array272, array273, array274, array275, array276, array277, array278, array279, array28, array280, array281, array282, array283, array284, array285, array286, array287, array288, array289, array29, array290, array291, array292, array293, array294, array295, array296, array297, array298, array299, array3, array30, array300, array301, array302, array303, array304, array305, array306, array307, array308, array309, array31, array310, array311, array312, array313, array314, array315, array316, array317, array318, array319, array32, array320, array321, array322, array323, array324, array325, array326, array327, array328, array329, array33, array330, array331, array332, array333, array334, array335, array34, array35, array36, array37, array38, array39, array4, array40, array41, array42, array43, array44, array45, array46, array47, array48, array49, array5, array50, array51, array52, array53, array54, array55, array56, array57, array58, array59, array6, array60, array61, array62, array63, array64, array65, array66, array67, array68, array69, array7, array70, array71, array72, array73, array74, array75, array76, array77, array78, array79, array8, array80, array81, array82, array83, array84, array85, array86, array87, array88, array89, array9, array90, array91, array92, array93, array94, array95, array96, array97, array98, array99 As Array
        Try
        flangeDiagnosticText = ""
        jointRecords.Clear()
        Select Case id
            Case "P01a"
3398: stepName = "helpers.BasePlane"
3399: plane1 = BasePlane(doc, "XY")
3400: stepName = "doc.ProfileSets.Add"
3401: ps2 = doc.ProfileSets.Add()
3402: stepName = "ps2.Profiles.Add"
3403: profile3 = ps2.Profiles.Add(plane1)
3404: stepName = "profile3.Lines2d.AddBy2Points"
3405: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
3406: stepName = "profile3.Lines2d.AddBy2Points"
3407: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
3408: stepName = "profile3.Lines2d.AddBy2Points"
3409: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
3410: stepName = "profile3.Lines2d.AddBy2Points"
3411: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
3412: stepName = "profile3.Relations2d.AddKeypoint"
3413: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
3414: stepName = "profile3.Relations2d.AddKeypoint"
3415: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
3416: stepName = "profile3.Relations2d.AddKeypoint"
3417: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
3418: stepName = "profile3.Relations2d.AddKeypoint"
3419: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
3420: stepName = "profile3.Relations2d.AddFix"
3421: profile3.Relations2d.AddFix(line4)
3422: stepName = "profile3.Relations2d.AddFix"
3423: profile3.Relations2d.AddFix(line6)
3424: stepName = "profile3.Dimensions.Constraint"
3425: profile3.Dimensions.Constraint = False
3426: stepName = "profile3.Dimensions.AddLength"
3427: dimension8 = profile3.Dimensions.AddLength(line4)
3428: stepName = "profile3.Dimensions.AddLength"
3429: dimension9 = profile3.Dimensions.AddLength(line5)
3430: stepName = "profile3.End"
3431: validation10 = profile3.[End](12)
3432: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
3433: stepName = "profile3.Visible"
3434: profile3.Visible = False
3435: stepName = "helpers.BodyVolume"
3436: volume11 = BodyVolume(doc)
3437: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
3438: array1 = TypedArray("Profile", New Object() {profile3})
3439: model = doc.Models.AddFiniteExtrudedProtrusion(1, array1, PlaneSide(plane1, 2, 2), 0.01)
3440: stepName = "helpers.CheckFeature"
3441: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
3442: stepName = "model.ExtrudedProtrusions.Item"
3443: feature12 = model.ExtrudedProtrusions.Item(1)
            Case "P01b"
3445: stepName = "helpers.BasePlane"
3446: plane1 = BasePlane(doc, "XY")
3447: stepName = "doc.ProfileSets.Add"
3448: ps2 = doc.ProfileSets.Add()
3449: stepName = "ps2.Profiles.Add"
3450: profile3 = ps2.Profiles.Add(plane1)
3451: stepName = "profile3.Lines2d.AddBy2Points"
3452: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
3453: stepName = "profile3.Lines2d.AddBy2Points"
3454: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
3455: stepName = "profile3.Lines2d.AddBy2Points"
3456: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
3457: stepName = "profile3.Lines2d.AddBy2Points"
3458: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
3459: stepName = "profile3.Relations2d.AddKeypoint"
3460: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
3461: stepName = "profile3.Relations2d.AddKeypoint"
3462: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
3463: stepName = "profile3.Relations2d.AddKeypoint"
3464: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
3465: stepName = "profile3.Relations2d.AddKeypoint"
3466: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
3467: stepName = "profile3.Relations2d.AddFix"
3468: profile3.Relations2d.AddFix(line4)
3469: stepName = "profile3.Relations2d.AddFix"
3470: profile3.Relations2d.AddFix(line6)
3471: stepName = "profile3.Dimensions.Constraint"
3472: profile3.Dimensions.Constraint = False
3473: stepName = "profile3.Dimensions.AddLength"
3474: dimension8 = profile3.Dimensions.AddLength(line4)
3475: stepName = "profile3.Dimensions.AddLength"
3476: dimension9 = profile3.Dimensions.AddLength(line5)
3477: stepName = "profile3.End"
3478: validation10 = profile3.[End](12)
3479: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
3480: stepName = "profile3.Visible"
3481: profile3.Visible = False
3482: stepName = "helpers.BodyVolume"
3483: volume11 = BodyVolume(doc)
3484: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
3485: array2 = TypedArray("Profile", New Object() {profile3})
3486: model = doc.Models.AddFiniteExtrudedProtrusion(1, array2, PlaneSide(plane1, 2, 2), 0.012)
3487: stepName = "helpers.CheckFeature"
3488: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
3489: stepName = "model.ExtrudedProtrusions.Item"
3490: feature12 = model.ExtrudedProtrusions.Item(1)
            Case "P02a"
3492: stepName = "helpers.BasePlane"
3493: plane1 = BasePlane(doc, "XZ")
3494: stepName = "doc.ProfileSets.Add"
3495: ps2 = doc.ProfileSets.Add()
3496: stepName = "ps2.Profiles.Add"
3497: profile3 = ps2.Profiles.Add(plane1)
3498: stepName = "profile3.Lines2d.AddBy2Points"
3499: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1))
3500: stepName = "profile3.Lines2d.AddBy2Points"
3501: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.04, 0), Coordinate(profile3, 0.03, 0.0, 0.04, 1))
3502: stepName = "profile3.Lines2d.AddBy2Points"
3503: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.0, 0.04, 0), Coordinate(profile3, 0.03, 0.0, 0.04, 1), Coordinate(profile3, 0.02, 0.0, 0.04, 0), Coordinate(profile3, 0.02, 0.0, 0.04, 1))
3504: stepName = "profile3.Lines2d.AddBy2Points"
3505: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.0, 0.04, 0), Coordinate(profile3, 0.02, 0.0, 0.04, 1), Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1))
3506: stepName = "profile3.Relations2d.AddKeypoint"
3507: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
3508: stepName = "profile3.Relations2d.AddKeypoint"
3509: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
3510: stepName = "profile3.Relations2d.AddKeypoint"
3511: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
3512: stepName = "profile3.Relations2d.AddKeypoint"
3513: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
3514: stepName = "profile3.Relations2d.AddFix"
3515: profile3.Relations2d.AddFix(line4)
3516: stepName = "profile3.Relations2d.AddFix"
3517: profile3.Relations2d.AddFix(line6)
3518: stepName = "profile3.Dimensions.Constraint"
3519: profile3.Dimensions.Constraint = False
3520: stepName = "profile3.Dimensions.AddLength"
3521: dimension8 = profile3.Dimensions.AddLength(line4)
3522: stepName = "profile3.Dimensions.AddLength"
3523: dimension9 = profile3.Dimensions.AddLength(line5)
3524: stepName = "profile3.End"
3525: validation10 = profile3.[End](12)
3526: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
3527: stepName = "profile3.Visible"
3528: profile3.Visible = False
3529: stepName = "profile3.Lines2d.AddBy2Points"
3530: axisline11 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.1, 0), Coordinate(profile3, 0.0, 0.0, 0.1, 1))
3531: stepName = "profile3.SetAxisOfRevolution"
3532: axis12 = profile3.SetAxisOfRevolution(axisline11)
3533: stepName = "helpers.BodyVolume"
3534: volume13 = BodyVolume(doc)
3535: stepName = "doc.Models.AddFiniteRevolvedProtrusion"
3536: array3 = TypedArray("Profile", New Object() {profile3})
3537: model = doc.Models.AddFiniteRevolvedProtrusion(1, array3, axis12, 2, 6.283185307179586)
3538: stepName = "helpers.CheckFeature"
3539: CheckFeature(doc, model, volume13, "add", "doc.Models.AddFiniteRevolvedProtrusion", True)
3540: stepName = "model.RevolvedProtrusions.Item"
3541: feature14 = model.RevolvedProtrusions.Item(1)
            Case "P02b"
3543: stepName = "helpers.BasePlane"
3544: plane1 = BasePlane(doc, "XZ")
3545: stepName = "doc.ProfileSets.Add"
3546: ps2 = doc.ProfileSets.Add()
3547: stepName = "ps2.Profiles.Add"
3548: profile3 = ps2.Profiles.Add(plane1)
3549: stepName = "profile3.Lines2d.AddBy2Points"
3550: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1))
3551: stepName = "profile3.Lines2d.AddBy2Points"
3552: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.04, 0), Coordinate(profile3, 0.03, 0.0, 0.04, 1))
3553: stepName = "profile3.Lines2d.AddBy2Points"
3554: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.0, 0.04, 0), Coordinate(profile3, 0.03, 0.0, 0.04, 1), Coordinate(profile3, 0.02, 0.0, 0.04, 0), Coordinate(profile3, 0.02, 0.0, 0.04, 1))
3555: stepName = "profile3.Lines2d.AddBy2Points"
3556: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.0, 0.04, 0), Coordinate(profile3, 0.02, 0.0, 0.04, 1), Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1))
3557: stepName = "profile3.Relations2d.AddKeypoint"
3558: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
3559: stepName = "profile3.Relations2d.AddKeypoint"
3560: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
3561: stepName = "profile3.Relations2d.AddKeypoint"
3562: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
3563: stepName = "profile3.Relations2d.AddKeypoint"
3564: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
3565: stepName = "profile3.Relations2d.AddFix"
3566: profile3.Relations2d.AddFix(line4)
3567: stepName = "profile3.Relations2d.AddFix"
3568: profile3.Relations2d.AddFix(line6)
3569: stepName = "profile3.Dimensions.Constraint"
3570: profile3.Dimensions.Constraint = False
3571: stepName = "profile3.Dimensions.AddLength"
3572: dimension8 = profile3.Dimensions.AddLength(line4)
3573: stepName = "profile3.Dimensions.AddLength"
3574: dimension9 = profile3.Dimensions.AddLength(line5)
3575: stepName = "profile3.End"
3576: validation10 = profile3.[End](12)
3577: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
3578: stepName = "profile3.Visible"
3579: profile3.Visible = False
3580: stepName = "profile3.Lines2d.AddBy2Points"
3581: axisline11 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.1, 0), Coordinate(profile3, 0.0, 0.0, 0.1, 1))
3582: stepName = "profile3.SetAxisOfRevolution"
3583: axis12 = profile3.SetAxisOfRevolution(axisline11)
3584: stepName = "helpers.BodyVolume"
3585: volume13 = BodyVolume(doc)
3586: stepName = "doc.Models.AddFiniteRevolvedProtrusion"
3587: array4 = TypedArray("Profile", New Object() {profile3})
3588: model = doc.Models.AddFiniteRevolvedProtrusion(1, array4, axis12, 2, 4.71238898038469)
3589: stepName = "helpers.CheckFeature"
3590: CheckFeature(doc, model, volume13, "add", "doc.Models.AddFiniteRevolvedProtrusion", True)
3591: stepName = "model.RevolvedProtrusions.Item"
3592: feature14 = model.RevolvedProtrusions.Item(1)
            Case "P03a"
3594: stepName = "helpers.BasePlane"
3595: plane1 = BasePlane(doc, "XY")
3596: stepName = "doc.ProfileSets.Add"
3597: ps2 = doc.ProfileSets.Add()
3598: stepName = "ps2.Profiles.Add"
3599: profile3 = ps2.Profiles.Add(plane1)
3600: stepName = "profile3.Lines2d.AddBy2Points"
3601: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
3602: stepName = "profile3.Lines2d.AddBy2Points"
3603: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
3604: stepName = "profile3.Lines2d.AddBy2Points"
3605: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
3606: stepName = "profile3.Lines2d.AddBy2Points"
3607: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
3608: stepName = "profile3.Relations2d.AddKeypoint"
3609: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
3610: stepName = "profile3.Relations2d.AddKeypoint"
3611: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
3612: stepName = "profile3.Relations2d.AddKeypoint"
3613: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
3614: stepName = "profile3.Relations2d.AddKeypoint"
3615: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
3616: stepName = "profile3.Relations2d.AddFix"
3617: profile3.Relations2d.AddFix(line4)
3618: stepName = "profile3.Relations2d.AddFix"
3619: profile3.Relations2d.AddFix(line6)
3620: stepName = "profile3.Dimensions.Constraint"
3621: profile3.Dimensions.Constraint = False
3622: stepName = "profile3.Dimensions.AddLength"
3623: dimension8 = profile3.Dimensions.AddLength(line4)
3624: stepName = "profile3.Dimensions.AddLength"
3625: dimension9 = profile3.Dimensions.AddLength(line5)
3626: stepName = "profile3.End"
3627: validation10 = profile3.[End](12)
3628: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
3629: stepName = "profile3.Visible"
3630: profile3.Visible = False
3631: stepName = "helpers.BodyVolume"
3632: volume11 = BodyVolume(doc)
3633: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
3634: array5 = TypedArray("Profile", New Object() {profile3})
3635: model = doc.Models.AddFiniteExtrudedProtrusion(1, array5, PlaneSide(plane1, 2, 2), 0.01)
3636: stepName = "helpers.CheckFeature"
3637: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
3638: stepName = "model.ExtrudedProtrusions.Item"
3639: feature12 = model.ExtrudedProtrusions.Item(1)
3640: stepName = "helpers.FaceAt"
3641: face13 = FaceAt(model, 0.0, 0.0, 0.01, 0, 0, 1)
3642: stepName = "doc.RefPlanes.AddParallelByDistance"
3643: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
3644: stepName = "doc.ProfileSets.Add"
3645: ps15 = doc.ProfileSets.Add()
3646: stepName = "ps15.Profiles.Add"
3647: profile16 = ps15.Profiles.Add(plane14)
3648: stepName = "profile16.Holes2d.Add"
3649: point17 = profile16.Holes2d.Add(Coordinate(profile16, 0.0, 0.0, 0.01, 0), Coordinate(profile16, 0.0, 0.0, 0.01, 1))
3650: stepName = "profile16.End"
3651: validation18 = profile16.[End](1)
3652: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
3653: stepName = "profile16.Visible"
3654: profile16.Visible = False
3655: stepName = "doc.HoleDataCollection.Add"
3656: holedata19 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.005, 0.0, 0.0, 0.0, 0.0, 0)
3657: stepName = "helpers.BodyVolume"
3658: volume21 = BodyVolume(doc)
3659: stepName = "model.Holes.AddThroughAll"
3660: hole20 = model.Holes.AddThroughAll(profile16, 1, holedata19)
3661: stepName = "helpers.CheckFeature"
3662: CheckFeature(doc, hole20, volume21, "change", "model.Holes.AddThroughAll", False)
            Case "P03b"
3664: stepName = "helpers.BasePlane"
3665: plane1 = BasePlane(doc, "XY")
3666: stepName = "doc.ProfileSets.Add"
3667: ps2 = doc.ProfileSets.Add()
3668: stepName = "ps2.Profiles.Add"
3669: profile3 = ps2.Profiles.Add(plane1)
3670: stepName = "profile3.Lines2d.AddBy2Points"
3671: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
3672: stepName = "profile3.Lines2d.AddBy2Points"
3673: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
3674: stepName = "profile3.Lines2d.AddBy2Points"
3675: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
3676: stepName = "profile3.Lines2d.AddBy2Points"
3677: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
3678: stepName = "profile3.Relations2d.AddKeypoint"
3679: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
3680: stepName = "profile3.Relations2d.AddKeypoint"
3681: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
3682: stepName = "profile3.Relations2d.AddKeypoint"
3683: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
3684: stepName = "profile3.Relations2d.AddKeypoint"
3685: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
3686: stepName = "profile3.Relations2d.AddFix"
3687: profile3.Relations2d.AddFix(line4)
3688: stepName = "profile3.Relations2d.AddFix"
3689: profile3.Relations2d.AddFix(line6)
3690: stepName = "profile3.Dimensions.Constraint"
3691: profile3.Dimensions.Constraint = False
3692: stepName = "profile3.Dimensions.AddLength"
3693: dimension8 = profile3.Dimensions.AddLength(line4)
3694: stepName = "profile3.Dimensions.AddLength"
3695: dimension9 = profile3.Dimensions.AddLength(line5)
3696: stepName = "profile3.End"
3697: validation10 = profile3.[End](12)
3698: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
3699: stepName = "profile3.Visible"
3700: profile3.Visible = False
3701: stepName = "helpers.BodyVolume"
3702: volume11 = BodyVolume(doc)
3703: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
3704: array6 = TypedArray("Profile", New Object() {profile3})
3705: model = doc.Models.AddFiniteExtrudedProtrusion(1, array6, PlaneSide(plane1, 2, 2), 0.01)
3706: stepName = "helpers.CheckFeature"
3707: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
3708: stepName = "model.ExtrudedProtrusions.Item"
3709: feature12 = model.ExtrudedProtrusions.Item(1)
3710: stepName = "helpers.FaceAt"
3711: face13 = FaceAt(model, 0.0, 0.0, 0.01, 0, 0, 1)
3712: stepName = "doc.RefPlanes.AddParallelByDistance"
3713: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
3714: stepName = "doc.ProfileSets.Add"
3715: ps15 = doc.ProfileSets.Add()
3716: stepName = "ps15.Profiles.Add"
3717: profile16 = ps15.Profiles.Add(plane14)
3718: stepName = "profile16.Holes2d.Add"
3719: point17 = profile16.Holes2d.Add(Coordinate(profile16, 0.0, 0.0, 0.01, 0), Coordinate(profile16, 0.0, 0.0, 0.01, 1))
3720: stepName = "profile16.End"
3721: validation18 = profile16.[End](1)
3722: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
3723: stepName = "profile16.Visible"
3724: profile16.Visible = False
3725: stepName = "doc.HoleDataCollection.Add"
3726: holedata19 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igCounterboreHole"), 0.005, 0.009, 0.003, 0.0, 0.0, 0)
3727: stepName = "helpers.BodyVolume"
3728: volume21 = BodyVolume(doc)
3729: stepName = "model.Holes.AddThroughAll"
3730: hole20 = model.Holes.AddThroughAll(profile16, 1, holedata19)
3731: stepName = "helpers.CheckFeature"
3732: CheckFeature(doc, hole20, volume21, "change", "model.Holes.AddThroughAll", False)
            Case "P04a"
3734: stepName = "helpers.BasePlane"
3735: plane1 = BasePlane(doc, "XY")
3736: stepName = "doc.ProfileSets.Add"
3737: ps2 = doc.ProfileSets.Add()
3738: stepName = "ps2.Profiles.Add"
3739: profile3 = ps2.Profiles.Add(plane1)
3740: stepName = "profile3.Lines2d.AddBy2Points"
3741: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
3742: stepName = "profile3.Lines2d.AddBy2Points"
3743: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
3744: stepName = "profile3.Lines2d.AddBy2Points"
3745: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
3746: stepName = "profile3.Lines2d.AddBy2Points"
3747: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
3748: stepName = "profile3.Relations2d.AddKeypoint"
3749: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
3750: stepName = "profile3.Relations2d.AddKeypoint"
3751: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
3752: stepName = "profile3.Relations2d.AddKeypoint"
3753: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
3754: stepName = "profile3.Relations2d.AddKeypoint"
3755: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
3756: stepName = "profile3.Relations2d.AddFix"
3757: profile3.Relations2d.AddFix(line4)
3758: stepName = "profile3.Relations2d.AddFix"
3759: profile3.Relations2d.AddFix(line6)
3760: stepName = "profile3.Dimensions.Constraint"
3761: profile3.Dimensions.Constraint = False
3762: stepName = "profile3.Dimensions.AddLength"
3763: dimension8 = profile3.Dimensions.AddLength(line4)
3764: stepName = "profile3.Dimensions.AddLength"
3765: dimension9 = profile3.Dimensions.AddLength(line5)
3766: stepName = "profile3.End"
3767: validation10 = profile3.[End](12)
3768: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
3769: stepName = "profile3.Visible"
3770: profile3.Visible = False
3771: stepName = "helpers.BodyVolume"
3772: volume11 = BodyVolume(doc)
3773: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
3774: array7 = TypedArray("Profile", New Object() {profile3})
3775: model = doc.Models.AddFiniteExtrudedProtrusion(1, array7, PlaneSide(plane1, 2, 2), 0.01)
3776: stepName = "helpers.CheckFeature"
3777: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
3778: stepName = "model.ExtrudedProtrusions.Item"
3779: feature12 = model.ExtrudedProtrusions.Item(1)
3780: stepName = "helpers.EdgeAt"
3781: edge13 = EdgeAt(model, 0.01, 0.015, 0.005, 2)
3782: stepName = "helpers.BodyVolume"
3783: volume15 = BodyVolume(doc)
3784: stepName = "model.Rounds.Add"
3785: array8 = TypedArray("Edge", New Object() {edge13})
3786: array9 = TypedArray("Double", New Object() {0.002})
3787: round14 = model.Rounds.Add(1, array8, array9)
3788: stepName = "helpers.CheckFeature"
3789: CheckFeature(doc, round14, volume15, "change", "model.Rounds.Add", False)
            Case "P04b"
3791: stepName = "helpers.BasePlane"
3792: plane1 = BasePlane(doc, "XY")
3793: stepName = "doc.ProfileSets.Add"
3794: ps2 = doc.ProfileSets.Add()
3795: stepName = "ps2.Profiles.Add"
3796: profile3 = ps2.Profiles.Add(plane1)
3797: stepName = "profile3.Lines2d.AddBy2Points"
3798: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
3799: stepName = "profile3.Lines2d.AddBy2Points"
3800: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
3801: stepName = "profile3.Lines2d.AddBy2Points"
3802: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
3803: stepName = "profile3.Lines2d.AddBy2Points"
3804: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
3805: stepName = "profile3.Relations2d.AddKeypoint"
3806: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
3807: stepName = "profile3.Relations2d.AddKeypoint"
3808: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
3809: stepName = "profile3.Relations2d.AddKeypoint"
3810: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
3811: stepName = "profile3.Relations2d.AddKeypoint"
3812: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
3813: stepName = "profile3.Relations2d.AddFix"
3814: profile3.Relations2d.AddFix(line4)
3815: stepName = "profile3.Relations2d.AddFix"
3816: profile3.Relations2d.AddFix(line6)
3817: stepName = "profile3.Dimensions.Constraint"
3818: profile3.Dimensions.Constraint = False
3819: stepName = "profile3.Dimensions.AddLength"
3820: dimension8 = profile3.Dimensions.AddLength(line4)
3821: stepName = "profile3.Dimensions.AddLength"
3822: dimension9 = profile3.Dimensions.AddLength(line5)
3823: stepName = "profile3.End"
3824: validation10 = profile3.[End](12)
3825: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
3826: stepName = "profile3.Visible"
3827: profile3.Visible = False
3828: stepName = "helpers.BodyVolume"
3829: volume11 = BodyVolume(doc)
3830: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
3831: array10 = TypedArray("Profile", New Object() {profile3})
3832: model = doc.Models.AddFiniteExtrudedProtrusion(1, array10, PlaneSide(plane1, 2, 2), 0.01)
3833: stepName = "helpers.CheckFeature"
3834: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
3835: stepName = "model.ExtrudedProtrusions.Item"
3836: feature12 = model.ExtrudedProtrusions.Item(1)
3837: stepName = "helpers.EdgeAt"
3838: edge13 = EdgeAt(model, 0.01, 0.015, 0.005, 2)
3839: stepName = "helpers.BodyVolume"
3840: volume15 = BodyVolume(doc)
3841: stepName = "model.Rounds.Add"
3842: array11 = TypedArray("Edge", New Object() {edge13})
3843: array12 = TypedArray("Double", New Object() {0.003})
3844: round14 = model.Rounds.Add(1, array11, array12)
3845: stepName = "helpers.CheckFeature"
3846: CheckFeature(doc, round14, volume15, "change", "model.Rounds.Add", False)
            Case "P04c"
3848: stepName = "helpers.BasePlane"
3849: plane1 = BasePlane(doc, "XY")
3850: stepName = "doc.ProfileSets.Add"
3851: ps2 = doc.ProfileSets.Add()
3852: stepName = "ps2.Profiles.Add"
3853: profile3 = ps2.Profiles.Add(plane1)
3854: stepName = "profile3.Lines2d.AddBy2Points"
3855: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
3856: stepName = "profile3.Lines2d.AddBy2Points"
3857: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
3858: stepName = "profile3.Lines2d.AddBy2Points"
3859: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
3860: stepName = "profile3.Lines2d.AddBy2Points"
3861: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
3862: stepName = "profile3.Relations2d.AddKeypoint"
3863: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
3864: stepName = "profile3.Relations2d.AddKeypoint"
3865: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
3866: stepName = "profile3.Relations2d.AddKeypoint"
3867: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
3868: stepName = "profile3.Relations2d.AddKeypoint"
3869: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
3870: stepName = "profile3.Relations2d.AddFix"
3871: profile3.Relations2d.AddFix(line4)
3872: stepName = "profile3.Relations2d.AddFix"
3873: profile3.Relations2d.AddFix(line6)
3874: stepName = "profile3.Dimensions.Constraint"
3875: profile3.Dimensions.Constraint = False
3876: stepName = "profile3.Dimensions.AddLength"
3877: dimension8 = profile3.Dimensions.AddLength(line4)
3878: stepName = "profile3.Dimensions.AddLength"
3879: dimension9 = profile3.Dimensions.AddLength(line5)
3880: stepName = "profile3.End"
3881: validation10 = profile3.[End](12)
3882: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
3883: stepName = "profile3.Visible"
3884: profile3.Visible = False
3885: stepName = "helpers.BodyVolume"
3886: volume11 = BodyVolume(doc)
3887: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
3888: array13 = TypedArray("Profile", New Object() {profile3})
3889: model = doc.Models.AddFiniteExtrudedProtrusion(1, array13, PlaneSide(plane1, 2, 2), 0.01)
3890: stepName = "helpers.CheckFeature"
3891: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
3892: stepName = "model.ExtrudedProtrusions.Item"
3893: feature12 = model.ExtrudedProtrusions.Item(1)
3894: stepName = "helpers.EdgeAt"
3895: edge13 = EdgeAt(model, 0.01, 0.015, 0.005, 2)
3896: stepName = "helpers.EdgeAt"
3897: edge14 = EdgeAt(model, -0.01, 0.015, 0.005, 2)
3898: stepName = "helpers.BodyVolume"
3899: volume16 = BodyVolume(doc)
3900: stepName = "model.Rounds.Add"
3901: array14 = TypedArray("Edge", New Object() {edge13, edge14})
3902: array15 = TypedArray("Double", New Object() {0.002, 0.002})
3903: round15 = model.Rounds.Add(2, array14, array15)
3904: stepName = "helpers.CheckFeature"
3905: CheckFeature(doc, round15, volume16, "change", "model.Rounds.Add", False)
            Case "P04d"
3907: stepName = "helpers.BasePlane"
3908: plane1 = BasePlane(doc, "XY")
3909: stepName = "doc.ProfileSets.Add"
3910: ps2 = doc.ProfileSets.Add()
3911: stepName = "ps2.Profiles.Add"
3912: profile3 = ps2.Profiles.Add(plane1)
3913: stepName = "profile3.Lines2d.AddBy2Points"
3914: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
3915: stepName = "profile3.Lines2d.AddBy2Points"
3916: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
3917: stepName = "profile3.Lines2d.AddBy2Points"
3918: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
3919: stepName = "profile3.Lines2d.AddBy2Points"
3920: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
3921: stepName = "profile3.Relations2d.AddKeypoint"
3922: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
3923: stepName = "profile3.Relations2d.AddKeypoint"
3924: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
3925: stepName = "profile3.Relations2d.AddKeypoint"
3926: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
3927: stepName = "profile3.Relations2d.AddKeypoint"
3928: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
3929: stepName = "profile3.Relations2d.AddFix"
3930: profile3.Relations2d.AddFix(line4)
3931: stepName = "profile3.Relations2d.AddFix"
3932: profile3.Relations2d.AddFix(line6)
3933: stepName = "profile3.Dimensions.Constraint"
3934: profile3.Dimensions.Constraint = False
3935: stepName = "profile3.Dimensions.AddLength"
3936: dimension8 = profile3.Dimensions.AddLength(line4)
3937: stepName = "profile3.Dimensions.AddLength"
3938: dimension9 = profile3.Dimensions.AddLength(line5)
3939: stepName = "profile3.End"
3940: validation10 = profile3.[End](12)
3941: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
3942: stepName = "profile3.Visible"
3943: profile3.Visible = False
3944: stepName = "helpers.BodyVolume"
3945: volume11 = BodyVolume(doc)
3946: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
3947: array16 = TypedArray("Profile", New Object() {profile3})
3948: model = doc.Models.AddFiniteExtrudedProtrusion(1, array16, PlaneSide(plane1, 2, 2), 0.01)
3949: stepName = "helpers.CheckFeature"
3950: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
3951: stepName = "model.ExtrudedProtrusions.Item"
3952: feature12 = model.ExtrudedProtrusions.Item(1)
3953: stepName = "helpers.EdgeAt"
3954: edge13 = EdgeAt(model, 0.01, 0.015, 0.005, 2)
3955: stepName = "helpers.VertexAt"
3956: vertex14 = VertexAt(edge13, 0.01, 0.015, 0.0)
3957: stepName = "helpers.VertexAt"
3958: vertex15 = VertexAt(edge13, 0.01, 0.015, 0.01)
3959: stepName = "helpers.BodyVolume"
3960: volume17 = BodyVolume(doc)
3961: stepName = "model.Rounds.AddVariable"
3962: array17 = TypedArray("Edge", New Object() {edge13})
3963: array18 = TypedArray("Vertex", New Object() {vertex14, vertex15})
3964: array19 = TypedArray("Double", New Object() {0.001, 0.003})
3965: round16 = model.Rounds.AddVariable(1, array17, 2, array18, array19)
3966: stepName = "helpers.CheckFeature"
3967: CheckFeature(doc, round16, volume17, "change", "model.Rounds.AddVariable", False)
            Case "P04e"
3969: stepName = "helpers.BasePlane"
3970: plane1 = BasePlane(doc, "XY")
3971: stepName = "doc.ProfileSets.Add"
3972: ps2 = doc.ProfileSets.Add()
3973: stepName = "ps2.Profiles.Add"
3974: profile3 = ps2.Profiles.Add(plane1)
3975: stepName = "profile3.Lines2d.AddBy2Points"
3976: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
3977: stepName = "profile3.Lines2d.AddBy2Points"
3978: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
3979: stepName = "profile3.Lines2d.AddBy2Points"
3980: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
3981: stepName = "profile3.Lines2d.AddBy2Points"
3982: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
3983: stepName = "profile3.Relations2d.AddKeypoint"
3984: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
3985: stepName = "profile3.Relations2d.AddKeypoint"
3986: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
3987: stepName = "profile3.Relations2d.AddKeypoint"
3988: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
3989: stepName = "profile3.Relations2d.AddKeypoint"
3990: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
3991: stepName = "profile3.Relations2d.AddFix"
3992: profile3.Relations2d.AddFix(line4)
3993: stepName = "profile3.Relations2d.AddFix"
3994: profile3.Relations2d.AddFix(line6)
3995: stepName = "profile3.Dimensions.Constraint"
3996: profile3.Dimensions.Constraint = False
3997: stepName = "profile3.Dimensions.AddLength"
3998: dimension8 = profile3.Dimensions.AddLength(line4)
3999: stepName = "profile3.Dimensions.AddLength"
4000: dimension9 = profile3.Dimensions.AddLength(line5)
4001: stepName = "profile3.End"
4002: validation10 = profile3.[End](12)
4003: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
4004: stepName = "profile3.Visible"
4005: profile3.Visible = False
4006: stepName = "helpers.BodyVolume"
4007: volume11 = BodyVolume(doc)
4008: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
4009: array20 = TypedArray("Profile", New Object() {profile3})
4010: model = doc.Models.AddFiniteExtrudedProtrusion(1, array20, PlaneSide(plane1, 2, 2), 0.01)
4011: stepName = "helpers.CheckFeature"
4012: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
4013: stepName = "model.ExtrudedProtrusions.Item"
4014: feature12 = model.ExtrudedProtrusions.Item(1)
4015: stepName = "helpers.EdgeAt"
4016: edge13 = EdgeAt(model, 0.01, 0.015, 0.005, 2)
4017: stepName = "helpers.VertexAt"
4018: vertex14 = VertexAt(edge13, 0.01, 0.015, 0.0)
4019: stepName = "helpers.VertexAt"
4020: vertex15 = VertexAt(edge13, 0.01, 0.015, 0.01)
4021: stepName = "helpers.BodyVolume"
4022: volume17 = BodyVolume(doc)
4023: stepName = "model.Rounds.AddVariable"
4024: array21 = TypedArray("Edge", New Object() {edge13})
4025: array22 = TypedArray("Vertex", New Object() {vertex14, vertex15})
4026: array23 = TypedArray("Double", New Object() {0.003, 0.001})
4027: round16 = model.Rounds.AddVariable(1, array21, 2, array22, array23)
4028: stepName = "helpers.CheckFeature"
4029: CheckFeature(doc, round16, volume17, "change", "model.Rounds.AddVariable", False)
            Case "P05a"
4031: stepName = "helpers.BasePlane"
4032: plane1 = BasePlane(doc, "XY")
4033: stepName = "doc.ProfileSets.Add"
4034: ps2 = doc.ProfileSets.Add()
4035: stepName = "ps2.Profiles.Add"
4036: profile3 = ps2.Profiles.Add(plane1)
4037: stepName = "profile3.Lines2d.AddBy2Points"
4038: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
4039: stepName = "profile3.Lines2d.AddBy2Points"
4040: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
4041: stepName = "profile3.Lines2d.AddBy2Points"
4042: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
4043: stepName = "profile3.Lines2d.AddBy2Points"
4044: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
4045: stepName = "profile3.Relations2d.AddKeypoint"
4046: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
4047: stepName = "profile3.Relations2d.AddKeypoint"
4048: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
4049: stepName = "profile3.Relations2d.AddKeypoint"
4050: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
4051: stepName = "profile3.Relations2d.AddKeypoint"
4052: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
4053: stepName = "profile3.Relations2d.AddFix"
4054: profile3.Relations2d.AddFix(line4)
4055: stepName = "profile3.Relations2d.AddFix"
4056: profile3.Relations2d.AddFix(line6)
4057: stepName = "profile3.Dimensions.Constraint"
4058: profile3.Dimensions.Constraint = False
4059: stepName = "profile3.Dimensions.AddLength"
4060: dimension8 = profile3.Dimensions.AddLength(line4)
4061: stepName = "profile3.Dimensions.AddLength"
4062: dimension9 = profile3.Dimensions.AddLength(line5)
4063: stepName = "profile3.End"
4064: validation10 = profile3.[End](12)
4065: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
4066: stepName = "profile3.Visible"
4067: profile3.Visible = False
4068: stepName = "helpers.BodyVolume"
4069: volume11 = BodyVolume(doc)
4070: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
4071: array24 = TypedArray("Profile", New Object() {profile3})
4072: model = doc.Models.AddFiniteExtrudedProtrusion(1, array24, PlaneSide(plane1, 2, 2), 0.01)
4073: stepName = "helpers.CheckFeature"
4074: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
4075: stepName = "model.ExtrudedProtrusions.Item"
4076: feature12 = model.ExtrudedProtrusions.Item(1)
4077: stepName = "helpers.EdgeAt"
4078: edge13 = EdgeAt(model, 0.0, 0.015, 0.01, 0)
4079: stepName = "helpers.BodyVolume"
4080: volume15 = BodyVolume(doc)
4081: stepName = "model.Chamfers.AddEqualSetback"
4082: array25 = TypedArray("Edge", New Object() {edge13})
4083: chamfer14 = model.Chamfers.AddEqualSetback(1, array25, 0.001)
4084: stepName = "helpers.CheckFeature"
4085: CheckFeature(doc, chamfer14, volume15, "change", "model.Chamfers.AddEqualSetback", False)
            Case "P05b"
4087: stepName = "helpers.BasePlane"
4088: plane1 = BasePlane(doc, "XY")
4089: stepName = "doc.ProfileSets.Add"
4090: ps2 = doc.ProfileSets.Add()
4091: stepName = "ps2.Profiles.Add"
4092: profile3 = ps2.Profiles.Add(plane1)
4093: stepName = "profile3.Lines2d.AddBy2Points"
4094: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
4095: stepName = "profile3.Lines2d.AddBy2Points"
4096: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
4097: stepName = "profile3.Lines2d.AddBy2Points"
4098: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
4099: stepName = "profile3.Lines2d.AddBy2Points"
4100: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
4101: stepName = "profile3.Relations2d.AddKeypoint"
4102: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
4103: stepName = "profile3.Relations2d.AddKeypoint"
4104: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
4105: stepName = "profile3.Relations2d.AddKeypoint"
4106: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
4107: stepName = "profile3.Relations2d.AddKeypoint"
4108: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
4109: stepName = "profile3.Relations2d.AddFix"
4110: profile3.Relations2d.AddFix(line4)
4111: stepName = "profile3.Relations2d.AddFix"
4112: profile3.Relations2d.AddFix(line6)
4113: stepName = "profile3.Dimensions.Constraint"
4114: profile3.Dimensions.Constraint = False
4115: stepName = "profile3.Dimensions.AddLength"
4116: dimension8 = profile3.Dimensions.AddLength(line4)
4117: stepName = "profile3.Dimensions.AddLength"
4118: dimension9 = profile3.Dimensions.AddLength(line5)
4119: stepName = "profile3.End"
4120: validation10 = profile3.[End](12)
4121: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
4122: stepName = "profile3.Visible"
4123: profile3.Visible = False
4124: stepName = "helpers.BodyVolume"
4125: volume11 = BodyVolume(doc)
4126: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
4127: array26 = TypedArray("Profile", New Object() {profile3})
4128: model = doc.Models.AddFiniteExtrudedProtrusion(1, array26, PlaneSide(plane1, 2, 2), 0.01)
4129: stepName = "helpers.CheckFeature"
4130: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
4131: stepName = "model.ExtrudedProtrusions.Item"
4132: feature12 = model.ExtrudedProtrusions.Item(1)
4133: stepName = "helpers.EdgeAt"
4134: edge13 = EdgeAt(model, 0.0, 0.015, 0.01, 0)
4135: stepName = "helpers.BodyVolume"
4136: volume15 = BodyVolume(doc)
4137: stepName = "model.Chamfers.AddEqualSetback"
4138: array27 = TypedArray("Edge", New Object() {edge13})
4139: chamfer14 = model.Chamfers.AddEqualSetback(1, array27, 0.0015)
4140: stepName = "helpers.CheckFeature"
4141: CheckFeature(doc, chamfer14, volume15, "change", "model.Chamfers.AddEqualSetback", False)
            Case "P05c"
4143: stepName = "helpers.BasePlane"
4144: plane1 = BasePlane(doc, "XY")
4145: stepName = "doc.ProfileSets.Add"
4146: ps2 = doc.ProfileSets.Add()
4147: stepName = "ps2.Profiles.Add"
4148: profile3 = ps2.Profiles.Add(plane1)
4149: stepName = "profile3.Lines2d.AddBy2Points"
4150: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
4151: stepName = "profile3.Lines2d.AddBy2Points"
4152: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
4153: stepName = "profile3.Lines2d.AddBy2Points"
4154: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
4155: stepName = "profile3.Lines2d.AddBy2Points"
4156: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
4157: stepName = "profile3.Relations2d.AddKeypoint"
4158: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
4159: stepName = "profile3.Relations2d.AddKeypoint"
4160: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
4161: stepName = "profile3.Relations2d.AddKeypoint"
4162: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
4163: stepName = "profile3.Relations2d.AddKeypoint"
4164: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
4165: stepName = "profile3.Relations2d.AddFix"
4166: profile3.Relations2d.AddFix(line4)
4167: stepName = "profile3.Relations2d.AddFix"
4168: profile3.Relations2d.AddFix(line6)
4169: stepName = "profile3.Dimensions.Constraint"
4170: profile3.Dimensions.Constraint = False
4171: stepName = "profile3.Dimensions.AddLength"
4172: dimension8 = profile3.Dimensions.AddLength(line4)
4173: stepName = "profile3.Dimensions.AddLength"
4174: dimension9 = profile3.Dimensions.AddLength(line5)
4175: stepName = "profile3.End"
4176: validation10 = profile3.[End](12)
4177: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
4178: stepName = "profile3.Visible"
4179: profile3.Visible = False
4180: stepName = "helpers.BodyVolume"
4181: volume11 = BodyVolume(doc)
4182: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
4183: array28 = TypedArray("Profile", New Object() {profile3})
4184: model = doc.Models.AddFiniteExtrudedProtrusion(1, array28, PlaneSide(plane1, 2, 2), 0.01)
4185: stepName = "helpers.CheckFeature"
4186: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
4187: stepName = "model.ExtrudedProtrusions.Item"
4188: feature12 = model.ExtrudedProtrusions.Item(1)
4189: stepName = "helpers.EdgeAt"
4190: edge13 = EdgeAt(model, 0.0, 0.015, 0.01, 0)
4191: stepName = "helpers.ChamferFace"
4192: face14 = ChamferFace(model, edge13, False)
4193: stepName = "helpers.BodyVolume"
4194: volume16 = BodyVolume(doc)
4195: stepName = "model.Chamfers.AddUnequalSetback"
4196: array29 = TypedArray("Edge", New Object() {edge13})
4197: chamfer15 = model.Chamfers.AddUnequalSetback(face14, 1, array29, 0.001, 0.002)
4198: stepName = "helpers.CheckFeature"
4199: CheckFeature(doc, chamfer15, volume16, "change", "model.Chamfers.AddUnequalSetback", False)
            Case "P05d"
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
4241: array30 = TypedArray("Profile", New Object() {profile3})
4242: model = doc.Models.AddFiniteExtrudedProtrusion(1, array30, PlaneSide(plane1, 2, 2), 0.01)
4243: stepName = "helpers.CheckFeature"
4244: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
4245: stepName = "model.ExtrudedProtrusions.Item"
4246: feature12 = model.ExtrudedProtrusions.Item(1)
4247: stepName = "helpers.EdgeAt"
4248: edge13 = EdgeAt(model, 0.0, 0.015, 0.01, 0)
4249: stepName = "helpers.ChamferFace"
4250: face14 = ChamferFace(model, edge13, True)
4251: stepName = "helpers.BodyVolume"
4252: volume16 = BodyVolume(doc)
4253: stepName = "model.Chamfers.AddUnequalSetback"
4254: array31 = TypedArray("Edge", New Object() {edge13})
4255: chamfer15 = model.Chamfers.AddUnequalSetback(face14, 1, array31, 0.001, 0.002)
4256: stepName = "helpers.CheckFeature"
4257: CheckFeature(doc, chamfer15, volume16, "change", "model.Chamfers.AddUnequalSetback", False)
            Case "P05e"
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
4299: array32 = TypedArray("Profile", New Object() {profile3})
4300: model = doc.Models.AddFiniteExtrudedProtrusion(1, array32, PlaneSide(plane1, 2, 2), 0.01)
4301: stepName = "helpers.CheckFeature"
4302: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
4303: stepName = "model.ExtrudedProtrusions.Item"
4304: feature12 = model.ExtrudedProtrusions.Item(1)
4305: stepName = "helpers.EdgeAt"
4306: edge13 = EdgeAt(model, 0.0, 0.015, 0.01, 0)
4307: stepName = "helpers.FaceAt"
4308: face14 = FaceAt(model, 0.0, 0.0, 0.01, 0, 0, 1)
4309: stepName = "helpers.BodyVolume"
4310: volume16 = BodyVolume(doc)
4311: stepName = "model.Chamfers.AddSetbackAngle"
4312: array33 = TypedArray("Edge", New Object() {edge13})
4313: chamfer15 = model.Chamfers.AddSetbackAngle(face14, 1, array33, 0.002, 0.5235987755982988)
4314: stepName = "helpers.CheckFeature"
4315: CheckFeature(doc, chamfer15, volume16, "change", "model.Chamfers.AddSetbackAngle", False)
            Case "P05f"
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
4357: array34 = TypedArray("Profile", New Object() {profile3})
4358: model = doc.Models.AddFiniteExtrudedProtrusion(1, array34, PlaneSide(plane1, 2, 2), 0.01)
4359: stepName = "helpers.CheckFeature"
4360: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
4361: stepName = "model.ExtrudedProtrusions.Item"
4362: feature12 = model.ExtrudedProtrusions.Item(1)
4363: stepName = "helpers.EdgeAt"
4364: edge13 = EdgeAt(model, 0.0, 0.015, 0.01, 0)
4365: stepName = "helpers.FaceAt"
4366: face14 = FaceAt(model, 0.0, 0.0, 0.01, 0, 0, 1)
4367: stepName = "helpers.OtherFace"
4368: face15 = OtherFace(model, edge13, face14)
4369: stepName = "helpers.BodyVolume"
4370: volume17 = BodyVolume(doc)
4371: stepName = "model.Chamfers.AddSetbackAngle"
4372: array35 = TypedArray("Edge", New Object() {edge13})
4373: chamfer16 = model.Chamfers.AddSetbackAngle(face15, 1, array35, 0.002, 0.5235987755982988)
4374: stepName = "helpers.CheckFeature"
4375: CheckFeature(doc, chamfer16, volume17, "change", "model.Chamfers.AddSetbackAngle", False)
            Case "P06a"
4377: stepName = "helpers.BasePlane"
4378: plane1 = BasePlane(doc, "XY")
4379: stepName = "doc.ProfileSets.Add"
4380: ps2 = doc.ProfileSets.Add()
4381: stepName = "ps2.Profiles.Add"
4382: profile3 = ps2.Profiles.Add(plane1)
4383: stepName = "profile3.Lines2d.AddBy2Points"
4384: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
4385: stepName = "profile3.Lines2d.AddBy2Points"
4386: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
4387: stepName = "profile3.Lines2d.AddBy2Points"
4388: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
4389: stepName = "profile3.Lines2d.AddBy2Points"
4390: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
4391: stepName = "profile3.Relations2d.AddKeypoint"
4392: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
4393: stepName = "profile3.Relations2d.AddKeypoint"
4394: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
4395: stepName = "profile3.Relations2d.AddKeypoint"
4396: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
4397: stepName = "profile3.Relations2d.AddKeypoint"
4398: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
4399: stepName = "profile3.Relations2d.AddFix"
4400: profile3.Relations2d.AddFix(line4)
4401: stepName = "profile3.Relations2d.AddFix"
4402: profile3.Relations2d.AddFix(line6)
4403: stepName = "profile3.Dimensions.Constraint"
4404: profile3.Dimensions.Constraint = False
4405: stepName = "profile3.Dimensions.AddLength"
4406: dimension8 = profile3.Dimensions.AddLength(line4)
4407: stepName = "profile3.Dimensions.AddLength"
4408: dimension9 = profile3.Dimensions.AddLength(line5)
4409: stepName = "profile3.End"
4410: validation10 = profile3.[End](12)
4411: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
4412: stepName = "profile3.Visible"
4413: profile3.Visible = False
4414: stepName = "helpers.BodyVolume"
4415: volume11 = BodyVolume(doc)
4416: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
4417: array36 = TypedArray("Profile", New Object() {profile3})
4418: model = doc.Models.AddFiniteExtrudedProtrusion(1, array36, PlaneSide(plane1, 2, 2), 0.01)
4419: stepName = "helpers.CheckFeature"
4420: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
4421: stepName = "model.ExtrudedProtrusions.Item"
4422: feature12 = model.ExtrudedProtrusions.Item(1)
4423: stepName = "helpers.FaceAt"
4424: face14 = FaceAt(model, 0.0, 0.0, 0.01, 0, 0, 1)
4425: stepName = "helpers.BodyVolume"
4426: volume15 = BodyVolume(doc)
4427: stepName = "model.Thinwalls.Add"
4428: array37 = TypedArray("Face", New Object() {face14})
4429: thinwall13 = model.Thinwalls.Add(ApiConstant("FeaturePropertyConstants", "igInside"), 0.0015, array37)
4430: stepName = "helpers.CheckFeature"
4431: CheckFeature(doc, thinwall13, volume15, "change", "model.Thinwalls.Add", False)
            Case "P06b"
4433: stepName = "helpers.BasePlane"
4434: plane1 = BasePlane(doc, "XY")
4435: stepName = "doc.ProfileSets.Add"
4436: ps2 = doc.ProfileSets.Add()
4437: stepName = "ps2.Profiles.Add"
4438: profile3 = ps2.Profiles.Add(plane1)
4439: stepName = "profile3.Lines2d.AddBy2Points"
4440: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
4441: stepName = "profile3.Lines2d.AddBy2Points"
4442: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
4443: stepName = "profile3.Lines2d.AddBy2Points"
4444: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
4445: stepName = "profile3.Lines2d.AddBy2Points"
4446: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
4447: stepName = "profile3.Relations2d.AddKeypoint"
4448: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
4449: stepName = "profile3.Relations2d.AddKeypoint"
4450: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
4451: stepName = "profile3.Relations2d.AddKeypoint"
4452: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
4453: stepName = "profile3.Relations2d.AddKeypoint"
4454: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
4455: stepName = "profile3.Relations2d.AddFix"
4456: profile3.Relations2d.AddFix(line4)
4457: stepName = "profile3.Relations2d.AddFix"
4458: profile3.Relations2d.AddFix(line6)
4459: stepName = "profile3.Dimensions.Constraint"
4460: profile3.Dimensions.Constraint = False
4461: stepName = "profile3.Dimensions.AddLength"
4462: dimension8 = profile3.Dimensions.AddLength(line4)
4463: stepName = "profile3.Dimensions.AddLength"
4464: dimension9 = profile3.Dimensions.AddLength(line5)
4465: stepName = "profile3.End"
4466: validation10 = profile3.[End](12)
4467: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
4468: stepName = "profile3.Visible"
4469: profile3.Visible = False
4470: stepName = "helpers.BodyVolume"
4471: volume11 = BodyVolume(doc)
4472: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
4473: array38 = TypedArray("Profile", New Object() {profile3})
4474: model = doc.Models.AddFiniteExtrudedProtrusion(1, array38, PlaneSide(plane1, 2, 2), 0.01)
4475: stepName = "helpers.CheckFeature"
4476: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
4477: stepName = "model.ExtrudedProtrusions.Item"
4478: feature12 = model.ExtrudedProtrusions.Item(1)
4479: stepName = "helpers.FaceAt"
4480: face14 = FaceAt(model, 0.0, 0.0, 0.01, 0, 0, 1)
4481: stepName = "helpers.BodyVolume"
4482: volume15 = BodyVolume(doc)
4483: stepName = "model.Thinwalls.Add"
4484: array39 = TypedArray("Face", New Object() {face14})
4485: thinwall13 = model.Thinwalls.Add(ApiConstant("FeaturePropertyConstants", "igInside"), 0.002, array39)
4486: stepName = "helpers.CheckFeature"
4487: CheckFeature(doc, thinwall13, volume15, "change", "model.Thinwalls.Add", False)
            Case "P07a"
4489: stepName = "helpers.BasePlane"
4490: plane1 = BasePlane(doc, "XY")
4491: stepName = "doc.ProfileSets.Add"
4492: ps2 = doc.ProfileSets.Add()
4493: stepName = "ps2.Profiles.Add"
4494: profile3 = ps2.Profiles.Add(plane1)
4495: stepName = "profile3.Lines2d.AddBy2Points"
4496: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.06, 0.0, 0.0, 0), Coordinate(profile3, 0.06, 0.0, 0.0, 1))
4497: stepName = "profile3.Lines2d.AddBy2Points"
4498: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.06, 0.0, 0.0, 0), Coordinate(profile3, 0.06, 0.0, 0.0, 1), Coordinate(profile3, 0.06, 0.04, 0.0, 0), Coordinate(profile3, 0.06, 0.04, 0.0, 1))
4499: stepName = "profile3.Lines2d.AddBy2Points"
4500: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.06, 0.04, 0.0, 0), Coordinate(profile3, 0.06, 0.04, 0.0, 1), Coordinate(profile3, 0.0, 0.04, 0.0, 0), Coordinate(profile3, 0.0, 0.04, 0.0, 1))
4501: stepName = "profile3.Lines2d.AddBy2Points"
4502: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.04, 0.0, 0), Coordinate(profile3, 0.0, 0.04, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
4503: stepName = "profile3.Relations2d.AddKeypoint"
4504: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
4505: stepName = "profile3.Relations2d.AddKeypoint"
4506: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
4507: stepName = "profile3.Relations2d.AddKeypoint"
4508: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
4509: stepName = "profile3.Relations2d.AddKeypoint"
4510: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
4511: stepName = "profile3.Relations2d.AddFix"
4512: profile3.Relations2d.AddFix(line4)
4513: stepName = "profile3.Relations2d.AddFix"
4514: profile3.Relations2d.AddFix(line6)
4515: stepName = "profile3.Dimensions.Constraint"
4516: profile3.Dimensions.Constraint = False
4517: stepName = "profile3.Dimensions.AddLength"
4518: dimension8 = profile3.Dimensions.AddLength(line4)
4519: stepName = "profile3.Dimensions.AddLength"
4520: dimension9 = profile3.Dimensions.AddLength(line5)
4521: stepName = "profile3.End"
4522: validation10 = profile3.[End](12)
4523: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
4524: stepName = "profile3.Visible"
4525: profile3.Visible = False
4526: stepName = "helpers.BodyVolume"
4527: volume11 = BodyVolume(doc)
4528: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
4529: array40 = TypedArray("Profile", New Object() {profile3})
4530: model = doc.Models.AddFiniteExtrudedProtrusion(1, array40, PlaneSide(plane1, 2, 2), 0.005)
4531: stepName = "helpers.CheckFeature"
4532: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
4533: stepName = "model.ExtrudedProtrusions.Item"
4534: feature12 = model.ExtrudedProtrusions.Item(1)
4535: stepName = "helpers.FaceAt"
4536: face13 = FaceAt(model, 0.005, 0.005, 0.005, 0, 0, 1)
4537: stepName = "doc.RefPlanes.AddParallelByDistance"
4538: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
4539: stepName = "doc.ProfileSets.Add"
4540: ps15 = doc.ProfileSets.Add()
4541: stepName = "ps15.Profiles.Add"
4542: profile16 = ps15.Profiles.Add(plane14)
4543: stepName = "profile16.Holes2d.Add"
4544: point17 = profile16.Holes2d.Add(Coordinate(profile16, 0.005, 0.005, 0.005, 0), Coordinate(profile16, 0.005, 0.005, 0.005, 1))
4545: stepName = "profile16.End"
4546: validation18 = profile16.[End](1)
4547: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
4548: stepName = "profile16.Visible"
4549: profile16.Visible = False
4550: stepName = "doc.HoleDataCollection.Add"
4551: holedata19 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.004, 0.0, 0.0, 0.0, 0.0, 0)
4552: stepName = "helpers.BodyVolume"
4553: volume21 = BodyVolume(doc)
4554: stepName = "model.Holes.AddThroughAll"
4555: hole20 = model.Holes.AddThroughAll(profile16, 1, holedata19)
4556: stepName = "helpers.CheckFeature"
4557: CheckFeature(doc, hole20, volume21, "change", "model.Holes.AddThroughAll", False)
4558: stepName = "helpers.BasePlane"
4559: plane22 = BasePlane(doc, "XY")
4560: stepName = "helpers.BodyVolume"
4561: volume24 = BodyVolume(doc)
4562: stepName = "model.Patterns.AddByRectangular"
4563: array41 = TypedArray("Hole", New Object() {hole20})
4564: pattern23 = model.Patterns.AddByRectangular(1, array41, plane22, 3, 2, 0.01, 0.01, 0, ApiConstant("PatternOffsetTypeConstants", "sePatternFixedOffset"), 0)
4565: stepName = "helpers.CheckFeature"
4566: CheckFeature(doc, pattern23, volume24, "change", "model.Patterns.AddByRectangular", False)
            Case "P07b"
4568: stepName = "helpers.BasePlane"
4569: plane1 = BasePlane(doc, "XY")
4570: stepName = "doc.ProfileSets.Add"
4571: ps2 = doc.ProfileSets.Add()
4572: stepName = "ps2.Profiles.Add"
4573: profile3 = ps2.Profiles.Add(plane1)
4574: stepName = "profile3.Lines2d.AddBy2Points"
4575: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.06, 0.0, 0.0, 0), Coordinate(profile3, 0.06, 0.0, 0.0, 1))
4576: stepName = "profile3.Lines2d.AddBy2Points"
4577: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.06, 0.0, 0.0, 0), Coordinate(profile3, 0.06, 0.0, 0.0, 1), Coordinate(profile3, 0.06, 0.04, 0.0, 0), Coordinate(profile3, 0.06, 0.04, 0.0, 1))
4578: stepName = "profile3.Lines2d.AddBy2Points"
4579: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.06, 0.04, 0.0, 0), Coordinate(profile3, 0.06, 0.04, 0.0, 1), Coordinate(profile3, 0.0, 0.04, 0.0, 0), Coordinate(profile3, 0.0, 0.04, 0.0, 1))
4580: stepName = "profile3.Lines2d.AddBy2Points"
4581: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.04, 0.0, 0), Coordinate(profile3, 0.0, 0.04, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
4582: stepName = "profile3.Relations2d.AddKeypoint"
4583: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
4584: stepName = "profile3.Relations2d.AddKeypoint"
4585: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
4586: stepName = "profile3.Relations2d.AddKeypoint"
4587: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
4588: stepName = "profile3.Relations2d.AddKeypoint"
4589: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
4590: stepName = "profile3.Relations2d.AddFix"
4591: profile3.Relations2d.AddFix(line4)
4592: stepName = "profile3.Relations2d.AddFix"
4593: profile3.Relations2d.AddFix(line6)
4594: stepName = "profile3.Dimensions.Constraint"
4595: profile3.Dimensions.Constraint = False
4596: stepName = "profile3.Dimensions.AddLength"
4597: dimension8 = profile3.Dimensions.AddLength(line4)
4598: stepName = "profile3.Dimensions.AddLength"
4599: dimension9 = profile3.Dimensions.AddLength(line5)
4600: stepName = "profile3.End"
4601: validation10 = profile3.[End](12)
4602: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
4603: stepName = "profile3.Visible"
4604: profile3.Visible = False
4605: stepName = "helpers.BodyVolume"
4606: volume11 = BodyVolume(doc)
4607: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
4608: array42 = TypedArray("Profile", New Object() {profile3})
4609: model = doc.Models.AddFiniteExtrudedProtrusion(1, array42, PlaneSide(plane1, 2, 2), 0.005)
4610: stepName = "helpers.CheckFeature"
4611: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
4612: stepName = "model.ExtrudedProtrusions.Item"
4613: feature12 = model.ExtrudedProtrusions.Item(1)
4614: stepName = "helpers.FaceAt"
4615: face13 = FaceAt(model, 0.005, 0.005, 0.005, 0, 0, 1)
4616: stepName = "doc.RefPlanes.AddParallelByDistance"
4617: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
4618: stepName = "doc.ProfileSets.Add"
4619: ps15 = doc.ProfileSets.Add()
4620: stepName = "ps15.Profiles.Add"
4621: profile16 = ps15.Profiles.Add(plane14)
4622: stepName = "profile16.Holes2d.Add"
4623: point17 = profile16.Holes2d.Add(Coordinate(profile16, 0.005, 0.005, 0.005, 0), Coordinate(profile16, 0.005, 0.005, 0.005, 1))
4624: stepName = "profile16.End"
4625: validation18 = profile16.[End](1)
4626: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
4627: stepName = "profile16.Visible"
4628: profile16.Visible = False
4629: stepName = "doc.HoleDataCollection.Add"
4630: holedata19 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.004, 0.0, 0.0, 0.0, 0.0, 0)
4631: stepName = "helpers.BodyVolume"
4632: volume21 = BodyVolume(doc)
4633: stepName = "model.Holes.AddThroughAll"
4634: hole20 = model.Holes.AddThroughAll(profile16, 1, holedata19)
4635: stepName = "helpers.CheckFeature"
4636: CheckFeature(doc, hole20, volume21, "change", "model.Holes.AddThroughAll", False)
4637: stepName = "helpers.BasePlane"
4638: plane22 = BasePlane(doc, "XY")
4639: stepName = "helpers.BodyVolume"
4640: volume24 = BodyVolume(doc)
4641: stepName = "model.Patterns.AddByRectangular"
4642: array43 = TypedArray("Hole", New Object() {hole20})
4643: pattern23 = model.Patterns.AddByRectangular(1, array43, plane22, 4, 2, 0.01, 0.01, 0, ApiConstant("PatternOffsetTypeConstants", "sePatternFixedOffset"), 0)
4644: stepName = "helpers.CheckFeature"
4645: CheckFeature(doc, pattern23, volume24, "change", "model.Patterns.AddByRectangular", False)
            Case "P08a"
4647: stepName = "helpers.BasePlane"
4648: plane1 = BasePlane(doc, "XY")
4649: stepName = "doc.ProfileSets.Add"
4650: ps2 = doc.ProfileSets.Add()
4651: stepName = "ps2.Profiles.Add"
4652: profile3 = ps2.Profiles.Add(plane1)
4653: stepName = "profile3.Circles2d.AddByCenterRadius"
4654: circle4 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), 0.03)
4655: stepName = "profile3.Relations2d.AddFix"
4656: profile3.Relations2d.AddFix(circle4)
4657: stepName = "profile3.Dimensions.Constraint"
4658: profile3.Dimensions.Constraint = False
4659: stepName = "profile3.Dimensions.AddCircularDiameter"
4660: dimension5 = profile3.Dimensions.AddCircularDiameter(circle4)
4661: stepName = "profile3.End"
4662: validation6 = profile3.[End](12)
4663: If CInt(validation6) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation6))
4664: stepName = "profile3.Visible"
4665: profile3.Visible = False
4666: stepName = "helpers.BodyVolume"
4667: volume7 = BodyVolume(doc)
4668: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
4669: array44 = TypedArray("Profile", New Object() {profile3})
4670: model = doc.Models.AddFiniteExtrudedProtrusion(1, array44, PlaneSide(plane1, 2, 2), 0.005)
4671: stepName = "helpers.CheckFeature"
4672: CheckFeature(doc, model, volume7, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
4673: stepName = "model.ExtrudedProtrusions.Item"
4674: feature8 = model.ExtrudedProtrusions.Item(1)
4675: stepName = "helpers.FaceAt"
4676: face9 = FaceAt(model, 0.02, 0.0, 0.005, 0, 0, 1)
4677: stepName = "doc.RefPlanes.AddParallelByDistance"
4678: plane10 = doc.RefPlanes.AddParallelByDistance(face9, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
4679: stepName = "doc.ProfileSets.Add"
4680: ps11 = doc.ProfileSets.Add()
4681: stepName = "ps11.Profiles.Add"
4682: profile12 = ps11.Profiles.Add(plane10)
4683: stepName = "profile12.Holes2d.Add"
4684: point13 = profile12.Holes2d.Add(Coordinate(profile12, 0.02, 0.0, 0.005, 0), Coordinate(profile12, 0.02, 0.0, 0.005, 1))
4685: stepName = "profile12.End"
4686: validation14 = profile12.[End](1)
4687: If CInt(validation14) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation14))
4688: stepName = "profile12.Visible"
4689: profile12.Visible = False
4690: stepName = "doc.HoleDataCollection.Add"
4691: holedata15 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.006, 0.0, 0.0, 0.0, 0.0, 0)
4692: stepName = "helpers.BodyVolume"
4693: volume17 = BodyVolume(doc)
4694: stepName = "model.Holes.AddThroughAll"
4695: hole16 = model.Holes.AddThroughAll(profile12, 1, holedata15)
4696: stepName = "helpers.CheckFeature"
4697: CheckFeature(doc, hole16, volume17, "change", "model.Holes.AddThroughAll", False)
4698: stepName = "helpers.BasePlane"
4699: plane18 = BasePlane(doc, "XY")
4700: stepName = "helpers.BodyVolume"
4701: volume20 = BodyVolume(doc)
4702: stepName = "model.Patterns.AddByCircular"
4703: array45 = TypedArray("Hole", New Object() {hole16})
4704: array46 = TypedArray("Double", New Object() {0, 0, 0})
4705: pattern19 = model.Patterns.AddByCircular(1, array45, plane18, 6, 1.0471975511965976, array46, ApiConstant("PatternOffsetTypeConstants", "sePatternFixedOffset"), ApiConstant("PatternCurveAnchorSideConstants", "sePatternCurveLeftSide"), False)
4706: stepName = "helpers.CheckFeature"
4707: CheckFeature(doc, pattern19, volume20, "change", "model.Patterns.AddByCircular", False)
            Case "P08b"
4709: stepName = "helpers.BasePlane"
4710: plane1 = BasePlane(doc, "XY")
4711: stepName = "doc.ProfileSets.Add"
4712: ps2 = doc.ProfileSets.Add()
4713: stepName = "ps2.Profiles.Add"
4714: profile3 = ps2.Profiles.Add(plane1)
4715: stepName = "profile3.Circles2d.AddByCenterRadius"
4716: circle4 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), 0.03)
4717: stepName = "profile3.Relations2d.AddFix"
4718: profile3.Relations2d.AddFix(circle4)
4719: stepName = "profile3.Dimensions.Constraint"
4720: profile3.Dimensions.Constraint = False
4721: stepName = "profile3.Dimensions.AddCircularDiameter"
4722: dimension5 = profile3.Dimensions.AddCircularDiameter(circle4)
4723: stepName = "profile3.End"
4724: validation6 = profile3.[End](12)
4725: If CInt(validation6) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation6))
4726: stepName = "profile3.Visible"
4727: profile3.Visible = False
4728: stepName = "helpers.BodyVolume"
4729: volume7 = BodyVolume(doc)
4730: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
4731: array47 = TypedArray("Profile", New Object() {profile3})
4732: model = doc.Models.AddFiniteExtrudedProtrusion(1, array47, PlaneSide(plane1, 2, 2), 0.005)
4733: stepName = "helpers.CheckFeature"
4734: CheckFeature(doc, model, volume7, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
4735: stepName = "model.ExtrudedProtrusions.Item"
4736: feature8 = model.ExtrudedProtrusions.Item(1)
4737: stepName = "helpers.FaceAt"
4738: face9 = FaceAt(model, 0.02, 0.0, 0.005, 0, 0, 1)
4739: stepName = "doc.RefPlanes.AddParallelByDistance"
4740: plane10 = doc.RefPlanes.AddParallelByDistance(face9, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
4741: stepName = "doc.ProfileSets.Add"
4742: ps11 = doc.ProfileSets.Add()
4743: stepName = "ps11.Profiles.Add"
4744: profile12 = ps11.Profiles.Add(plane10)
4745: stepName = "profile12.Holes2d.Add"
4746: point13 = profile12.Holes2d.Add(Coordinate(profile12, 0.02, 0.0, 0.005, 0), Coordinate(profile12, 0.02, 0.0, 0.005, 1))
4747: stepName = "profile12.End"
4748: validation14 = profile12.[End](1)
4749: If CInt(validation14) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation14))
4750: stepName = "profile12.Visible"
4751: profile12.Visible = False
4752: stepName = "doc.HoleDataCollection.Add"
4753: holedata15 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.006, 0.0, 0.0, 0.0, 0.0, 0)
4754: stepName = "helpers.BodyVolume"
4755: volume17 = BodyVolume(doc)
4756: stepName = "model.Holes.AddThroughAll"
4757: hole16 = model.Holes.AddThroughAll(profile12, 1, holedata15)
4758: stepName = "helpers.CheckFeature"
4759: CheckFeature(doc, hole16, volume17, "change", "model.Holes.AddThroughAll", False)
4760: stepName = "helpers.BasePlane"
4761: plane18 = BasePlane(doc, "XY")
4762: stepName = "helpers.BodyVolume"
4763: volume20 = BodyVolume(doc)
4764: stepName = "model.Patterns.AddByCircular"
4765: array48 = TypedArray("Hole", New Object() {hole16})
4766: array49 = TypedArray("Double", New Object() {0, 0, 0})
4767: pattern19 = model.Patterns.AddByCircular(1, array48, plane18, 8, 0.7853981633974483, array49, ApiConstant("PatternOffsetTypeConstants", "sePatternFixedOffset"), ApiConstant("PatternCurveAnchorSideConstants", "sePatternCurveLeftSide"), False)
4768: stepName = "helpers.CheckFeature"
4769: CheckFeature(doc, pattern19, volume20, "change", "model.Patterns.AddByCircular", False)
            Case "P09a"
4771: stepName = "helpers.BasePlane"
4772: plane1 = BasePlane(doc, "XY")
4773: stepName = "doc.ProfileSets.Add"
4774: ps2 = doc.ProfileSets.Add()
4775: stepName = "ps2.Profiles.Add"
4776: profile3 = ps2.Profiles.Add(plane1)
4777: stepName = "profile3.Lines2d.AddBy2Points"
4778: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
4779: stepName = "profile3.Lines2d.AddBy2Points"
4780: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
4781: stepName = "profile3.Lines2d.AddBy2Points"
4782: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
4783: stepName = "profile3.Lines2d.AddBy2Points"
4784: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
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
4808: stepName = "helpers.BodyVolume"
4809: volume11 = BodyVolume(doc)
4810: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
4811: array50 = TypedArray("Profile", New Object() {profile3})
4812: model = doc.Models.AddFiniteExtrudedProtrusion(1, array50, PlaneSide(plane1, 2, 2), 0.01)
4813: stepName = "helpers.CheckFeature"
4814: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
4815: stepName = "model.ExtrudedProtrusions.Item"
4816: feature12 = model.ExtrudedProtrusions.Item(1)
4817: stepName = "helpers.FaceAt"
4818: face13 = FaceAt(model, 0.0, 0.015, 0.005, 0, 1, 0)
4819: stepName = "doc.RefPlanes.AddParallelByDistance"
4820: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
4821: stepName = "doc.ProfileSets.Add"
4822: ps15 = doc.ProfileSets.Add()
4823: stepName = "ps15.Profiles.Add"
4824: profile16 = ps15.Profiles.Add(plane14)
4825: stepName = "profile16.Lines2d.AddBy2Points"
4826: line17 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, -0.0025, 0.015, 0.0025, 0), Coordinate(profile16, -0.0025, 0.015, 0.0025, 1), Coordinate(profile16, 0.0025, 0.015, 0.0025, 0), Coordinate(profile16, 0.0025, 0.015, 0.0025, 1))
4827: stepName = "profile16.Lines2d.AddBy2Points"
4828: line18 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, 0.0025, 0.015, 0.0025, 0), Coordinate(profile16, 0.0025, 0.015, 0.0025, 1), Coordinate(profile16, 0.0025, 0.015, 0.0075, 0), Coordinate(profile16, 0.0025, 0.015, 0.0075, 1))
4829: stepName = "profile16.Lines2d.AddBy2Points"
4830: line19 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, 0.0025, 0.015, 0.0075, 0), Coordinate(profile16, 0.0025, 0.015, 0.0075, 1), Coordinate(profile16, -0.0025, 0.015, 0.0075, 0), Coordinate(profile16, -0.0025, 0.015, 0.0075, 1))
4831: stepName = "profile16.Lines2d.AddBy2Points"
4832: line20 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, -0.0025, 0.015, 0.0075, 0), Coordinate(profile16, -0.0025, 0.015, 0.0075, 1), Coordinate(profile16, -0.0025, 0.015, 0.0025, 0), Coordinate(profile16, -0.0025, 0.015, 0.0025, 1))
4833: stepName = "profile16.Relations2d.AddKeypoint"
4834: profile16.Relations2d.AddKeypoint(line17, 1, line18, 0)
4835: stepName = "profile16.Relations2d.AddKeypoint"
4836: profile16.Relations2d.AddKeypoint(line18, 1, line19, 0)
4837: stepName = "profile16.Relations2d.AddKeypoint"
4838: profile16.Relations2d.AddKeypoint(line19, 1, line20, 0)
4839: stepName = "profile16.Relations2d.AddKeypoint"
4840: profile16.Relations2d.AddKeypoint(line20, 1, line17, 0)
4841: stepName = "profile16.Relations2d.AddFix"
4842: profile16.Relations2d.AddFix(line17)
4843: stepName = "profile16.Relations2d.AddFix"
4844: profile16.Relations2d.AddFix(line19)
4845: stepName = "profile16.Dimensions.Constraint"
4846: profile16.Dimensions.Constraint = False
4847: stepName = "profile16.Dimensions.AddLength"
4848: dimension21 = profile16.Dimensions.AddLength(line17)
4849: stepName = "profile16.Dimensions.AddLength"
4850: dimension22 = profile16.Dimensions.AddLength(line18)
4851: stepName = "profile16.End"
4852: validation23 = profile16.[End](1)
4853: If CInt(validation23) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation23))
4854: stepName = "profile16.Visible"
4855: profile16.Visible = False
4856: stepName = "helpers.BodyVolume"
4857: volume25 = BodyVolume(doc)
4858: stepName = "model.ExtrudedProtrusions.AddFinite"
4859: feature24 = model.ExtrudedProtrusions.AddFinite(profile16, 1, PlaneSide(plane14, 1, 2), 0.005)
4860: stepName = "helpers.CheckFeature"
4861: CheckFeature(doc, feature24, volume25, "add", "model.ExtrudedProtrusions.AddFinite", False)
4862: stepName = "helpers.BasePlane"
4863: plane26 = BasePlane(doc, "XZ")
4864: stepName = "helpers.BodyVolume"
4865: volume28 = BodyVolume(doc)
4866: stepName = "model.MirrorCopies.Add"
4867: array51 = TypedArray("ExtrudedProtrusion", New Object() {feature24})
4868: mirror27 = model.MirrorCopies.Add(plane26, 1, array51)
4869: stepName = "helpers.CheckFeature"
4870: CheckFeature(doc, mirror27, volume28, "add", "model.MirrorCopies.Add", False)
            Case "P09b"
4872: stepName = "helpers.BasePlane"
4873: plane1 = BasePlane(doc, "XY")
4874: stepName = "doc.ProfileSets.Add"
4875: ps2 = doc.ProfileSets.Add()
4876: stepName = "ps2.Profiles.Add"
4877: profile3 = ps2.Profiles.Add(plane1)
4878: stepName = "profile3.Lines2d.AddBy2Points"
4879: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
4880: stepName = "profile3.Lines2d.AddBy2Points"
4881: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
4882: stepName = "profile3.Lines2d.AddBy2Points"
4883: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
4884: stepName = "profile3.Lines2d.AddBy2Points"
4885: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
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
4905: validation10 = profile3.[End](12)
4906: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
4907: stepName = "profile3.Visible"
4908: profile3.Visible = False
4909: stepName = "helpers.BodyVolume"
4910: volume11 = BodyVolume(doc)
4911: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
4912: array52 = TypedArray("Profile", New Object() {profile3})
4913: model = doc.Models.AddFiniteExtrudedProtrusion(1, array52, PlaneSide(plane1, 2, 2), 0.01)
4914: stepName = "helpers.CheckFeature"
4915: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
4916: stepName = "model.ExtrudedProtrusions.Item"
4917: feature12 = model.ExtrudedProtrusions.Item(1)
4918: stepName = "helpers.FaceAt"
4919: face13 = FaceAt(model, 0.0, 0.015, 0.005, 0, 1, 0)
4920: stepName = "doc.RefPlanes.AddParallelByDistance"
4921: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
4922: stepName = "doc.ProfileSets.Add"
4923: ps15 = doc.ProfileSets.Add()
4924: stepName = "ps15.Profiles.Add"
4925: profile16 = ps15.Profiles.Add(plane14)
4926: stepName = "profile16.Lines2d.AddBy2Points"
4927: line17 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, -0.003, 0.015, 0.0025, 0), Coordinate(profile16, -0.003, 0.015, 0.0025, 1), Coordinate(profile16, 0.003, 0.015, 0.0025, 0), Coordinate(profile16, 0.003, 0.015, 0.0025, 1))
4928: stepName = "profile16.Lines2d.AddBy2Points"
4929: line18 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, 0.003, 0.015, 0.0025, 0), Coordinate(profile16, 0.003, 0.015, 0.0025, 1), Coordinate(profile16, 0.003, 0.015, 0.0075, 0), Coordinate(profile16, 0.003, 0.015, 0.0075, 1))
4930: stepName = "profile16.Lines2d.AddBy2Points"
4931: line19 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, 0.003, 0.015, 0.0075, 0), Coordinate(profile16, 0.003, 0.015, 0.0075, 1), Coordinate(profile16, -0.003, 0.015, 0.0075, 0), Coordinate(profile16, -0.003, 0.015, 0.0075, 1))
4932: stepName = "profile16.Lines2d.AddBy2Points"
4933: line20 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, -0.003, 0.015, 0.0075, 0), Coordinate(profile16, -0.003, 0.015, 0.0075, 1), Coordinate(profile16, -0.003, 0.015, 0.0025, 0), Coordinate(profile16, -0.003, 0.015, 0.0025, 1))
4934: stepName = "profile16.Relations2d.AddKeypoint"
4935: profile16.Relations2d.AddKeypoint(line17, 1, line18, 0)
4936: stepName = "profile16.Relations2d.AddKeypoint"
4937: profile16.Relations2d.AddKeypoint(line18, 1, line19, 0)
4938: stepName = "profile16.Relations2d.AddKeypoint"
4939: profile16.Relations2d.AddKeypoint(line19, 1, line20, 0)
4940: stepName = "profile16.Relations2d.AddKeypoint"
4941: profile16.Relations2d.AddKeypoint(line20, 1, line17, 0)
4942: stepName = "profile16.Relations2d.AddFix"
4943: profile16.Relations2d.AddFix(line17)
4944: stepName = "profile16.Relations2d.AddFix"
4945: profile16.Relations2d.AddFix(line19)
4946: stepName = "profile16.Dimensions.Constraint"
4947: profile16.Dimensions.Constraint = False
4948: stepName = "profile16.Dimensions.AddLength"
4949: dimension21 = profile16.Dimensions.AddLength(line17)
4950: stepName = "profile16.Dimensions.AddLength"
4951: dimension22 = profile16.Dimensions.AddLength(line18)
4952: stepName = "profile16.End"
4953: validation23 = profile16.[End](1)
4954: If CInt(validation23) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation23))
4955: stepName = "profile16.Visible"
4956: profile16.Visible = False
4957: stepName = "helpers.BodyVolume"
4958: volume25 = BodyVolume(doc)
4959: stepName = "model.ExtrudedProtrusions.AddFinite"
4960: feature24 = model.ExtrudedProtrusions.AddFinite(profile16, 1, PlaneSide(plane14, 1, 2), 0.005)
4961: stepName = "helpers.CheckFeature"
4962: CheckFeature(doc, feature24, volume25, "add", "model.ExtrudedProtrusions.AddFinite", False)
4963: stepName = "helpers.BasePlane"
4964: plane26 = BasePlane(doc, "XZ")
4965: stepName = "helpers.BodyVolume"
4966: volume28 = BodyVolume(doc)
4967: stepName = "model.MirrorCopies.Add"
4968: array53 = TypedArray("ExtrudedProtrusion", New Object() {feature24})
4969: mirror27 = model.MirrorCopies.Add(plane26, 1, array53)
4970: stepName = "helpers.CheckFeature"
4971: CheckFeature(doc, mirror27, volume28, "add", "model.MirrorCopies.Add", False)
            Case "P10a"
4973: stepName = "helpers.BasePlane"
4974: plane1 = BasePlane(doc, "XY")
4975: stepName = "doc.ProfileSets.Add"
4976: ps2 = doc.ProfileSets.Add()
4977: stepName = "ps2.Profiles.Add"
4978: profile3 = ps2.Profiles.Add(plane1)
4979: stepName = "profile3.Lines2d.AddBy2Points"
4980: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1))
4981: stepName = "profile3.Dimensions.Constraint"
4982: profile3.Dimensions.Constraint = False
4983: stepName = "profile3.Dimensions.AddLength"
4984: dimension5 = profile3.Dimensions.AddLength(line4)
4985: stepName = "profile3.Arcs2d.AddByCenterStartEnd"
4986: arc6 = profile3.Arcs2d.AddByCenterStartEnd(Coordinate(profile3, 0.03, 0.01, 0.0, 0), Coordinate(profile3, 0.03, 0.01, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1), Coordinate(profile3, 0.04, 0.01, 0.0, 0), Coordinate(profile3, 0.04, 0.01, 0.0, 1))
4987: stepName = "profile3.Dimensions.Constraint"
4988: profile3.Dimensions.Constraint = False
4989: stepName = "profile3.Dimensions.AddCircularDiameter"
4990: dimension7 = profile3.Dimensions.AddCircularDiameter(arc6)
4991: stepName = "profile3.Lines2d.AddBy2Points"
4992: line8 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.04, 0.01, 0.0, 0), Coordinate(profile3, 0.04, 0.01, 0.0, 1), Coordinate(profile3, 0.04, 0.03, 0.0, 0), Coordinate(profile3, 0.04, 0.03, 0.0, 1))
4993: stepName = "profile3.Dimensions.Constraint"
4994: profile3.Dimensions.Constraint = False
4995: stepName = "profile3.Dimensions.AddLength"
4996: dimension9 = profile3.Dimensions.AddLength(line8)
4997: stepName = "profile3.Relations2d.AddKeypoint"
4998: profile3.Relations2d.AddKeypoint(line4, 1, arc6, 1)
4999: stepName = "profile3.Relations2d.AddKeypoint"
5000: profile3.Relations2d.AddKeypoint(arc6, 2, line8, 0)
5001: stepName = "profile3.Relations2d.AddFix"
5002: profile3.Relations2d.AddFix(line4)
5003: stepName = "profile3.End"
5004: validation10 = profile3.[End](12)
5005: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
5006: stepName = "profile3.Visible"
5007: profile3.Visible = False
5008: stepName = "helpers.BasePlane"
5009: plane11 = BasePlane(doc, "YZ")
5010: stepName = "doc.ProfileSets.Add"
5011: ps12 = doc.ProfileSets.Add()
5012: stepName = "ps12.Profiles.Add"
5013: profile13 = ps12.Profiles.Add(plane11)
5014: stepName = "profile13.Circles2d.AddByCenterRadius"
5015: circle14 = profile13.Circles2d.AddByCenterRadius(Coordinate(profile13, 0.0, 0.0, 0.0, 0), Coordinate(profile13, 0.0, 0.0, 0.0, 1), 0.002)
5016: stepName = "profile13.Relations2d.AddFix"
5017: profile13.Relations2d.AddFix(circle14)
5018: stepName = "profile13.Dimensions.Constraint"
5019: profile13.Dimensions.Constraint = False
5020: stepName = "profile13.Dimensions.AddCircularDiameter"
5021: dimension15 = profile13.Dimensions.AddCircularDiameter(circle14)
5022: stepName = "profile13.End"
5023: validation16 = profile13.[End](1)
5024: If CInt(validation16) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation16))
5025: stepName = "profile13.Visible"
5026: profile13.Visible = False
5027: stepName = "helpers.BodyVolume"
5028: volume17 = BodyVolume(doc)
5029: stepName = "doc.Models.AddSweptProtrusion"
5030: array54 = TypedArray("Profile", New Object() {profile3})
5031: array55 = TypedArray("Int32", New Object() {ApiConstant("FeaturePropertyConstants", "igProfileBasedCrossSection")})
5032: array56 = TypedArray("Profile", New Object() {profile13})
5033: array57 = TypedArray("Int32", New Object() {ApiConstant("FeaturePropertyConstants", "igProfileBasedCrossSection")})
5034: array58 = TypedArray("Object", New Object() {TypedArray("Double", New Object() {0, 0})})
5035: model = TrySectionShapes(doc.Models, "AddSweptProtrusion", New Object() {1, array54, array55, 1, array56, array57, array58, Nothing, ApiConstant("FeaturePropertyConstants", "igLeft"), ApiConstant("FeaturePropertyConstants", "igNone"), 0, Nothing, ApiConstant("FeaturePropertyConstants", "igNone"), 0, Nothing})
5036: stepName = "helpers.CheckFeature"
5037: CheckFeature(doc, model, volume17, "add", "doc.Models.AddSweptProtrusion", True)
5038: stepName = "model.SweptProtrusions.Item"
5039: feature18 = model.SweptProtrusions.Item(1)
            Case "P10b"
5041: stepName = "helpers.BasePlane"
5042: plane1 = BasePlane(doc, "XY")
5043: stepName = "doc.ProfileSets.Add"
5044: ps2 = doc.ProfileSets.Add()
5045: stepName = "ps2.Profiles.Add"
5046: profile3 = ps2.Profiles.Add(plane1)
5047: stepName = "profile3.Lines2d.AddBy2Points"
5048: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1))
5049: stepName = "profile3.Dimensions.Constraint"
5050: profile3.Dimensions.Constraint = False
5051: stepName = "profile3.Dimensions.AddLength"
5052: dimension5 = profile3.Dimensions.AddLength(line4)
5053: stepName = "profile3.Arcs2d.AddByCenterStartEnd"
5054: arc6 = profile3.Arcs2d.AddByCenterStartEnd(Coordinate(profile3, 0.03, 0.01, 0.0, 0), Coordinate(profile3, 0.03, 0.01, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1), Coordinate(profile3, 0.04, 0.01, 0.0, 0), Coordinate(profile3, 0.04, 0.01, 0.0, 1))
5055: stepName = "profile3.Dimensions.Constraint"
5056: profile3.Dimensions.Constraint = False
5057: stepName = "profile3.Dimensions.AddCircularDiameter"
5058: dimension7 = profile3.Dimensions.AddCircularDiameter(arc6)
5059: stepName = "profile3.Lines2d.AddBy2Points"
5060: line8 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.04, 0.01, 0.0, 0), Coordinate(profile3, 0.04, 0.01, 0.0, 1), Coordinate(profile3, 0.04, 0.03, 0.0, 0), Coordinate(profile3, 0.04, 0.03, 0.0, 1))
5061: stepName = "profile3.Dimensions.Constraint"
5062: profile3.Dimensions.Constraint = False
5063: stepName = "profile3.Dimensions.AddLength"
5064: dimension9 = profile3.Dimensions.AddLength(line8)
5065: stepName = "profile3.Relations2d.AddKeypoint"
5066: profile3.Relations2d.AddKeypoint(line4, 1, arc6, 1)
5067: stepName = "profile3.Relations2d.AddKeypoint"
5068: profile3.Relations2d.AddKeypoint(arc6, 2, line8, 0)
5069: stepName = "profile3.Relations2d.AddFix"
5070: profile3.Relations2d.AddFix(line4)
5071: stepName = "profile3.End"
5072: validation10 = profile3.[End](12)
5073: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
5074: stepName = "profile3.Visible"
5075: profile3.Visible = False
5076: stepName = "helpers.BasePlane"
5077: plane11 = BasePlane(doc, "YZ")
5078: stepName = "doc.ProfileSets.Add"
5079: ps12 = doc.ProfileSets.Add()
5080: stepName = "ps12.Profiles.Add"
5081: profile13 = ps12.Profiles.Add(plane11)
5082: stepName = "profile13.Circles2d.AddByCenterRadius"
5083: circle14 = profile13.Circles2d.AddByCenterRadius(Coordinate(profile13, 0.0, 0.0, 0.0, 0), Coordinate(profile13, 0.0, 0.0, 0.0, 1), 0.0025)
5084: stepName = "profile13.Relations2d.AddFix"
5085: profile13.Relations2d.AddFix(circle14)
5086: stepName = "profile13.Dimensions.Constraint"
5087: profile13.Dimensions.Constraint = False
5088: stepName = "profile13.Dimensions.AddCircularDiameter"
5089: dimension15 = profile13.Dimensions.AddCircularDiameter(circle14)
5090: stepName = "profile13.End"
5091: validation16 = profile13.[End](1)
5092: If CInt(validation16) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation16))
5093: stepName = "profile13.Visible"
5094: profile13.Visible = False
5095: stepName = "helpers.BodyVolume"
5096: volume17 = BodyVolume(doc)
5097: stepName = "doc.Models.AddSweptProtrusion"
5098: array59 = TypedArray("Profile", New Object() {profile3})
5099: array60 = TypedArray("Int32", New Object() {ApiConstant("FeaturePropertyConstants", "igProfileBasedCrossSection")})
5100: array61 = TypedArray("Profile", New Object() {profile13})
5101: array62 = TypedArray("Int32", New Object() {ApiConstant("FeaturePropertyConstants", "igProfileBasedCrossSection")})
5102: array63 = TypedArray("Object", New Object() {TypedArray("Double", New Object() {0, 0})})
5103: model = TrySectionShapes(doc.Models, "AddSweptProtrusion", New Object() {1, array59, array60, 1, array61, array62, array63, Nothing, ApiConstant("FeaturePropertyConstants", "igLeft"), ApiConstant("FeaturePropertyConstants", "igNone"), 0, Nothing, ApiConstant("FeaturePropertyConstants", "igNone"), 0, Nothing})
5104: stepName = "helpers.CheckFeature"
5105: CheckFeature(doc, model, volume17, "add", "doc.Models.AddSweptProtrusion", True)
5106: stepName = "model.SweptProtrusions.Item"
5107: feature18 = model.SweptProtrusions.Item(1)
            Case "P11a"
5109: stepName = "helpers.BasePlane"
5110: plane1 = BasePlane(doc, "XY")
5111: stepName = "doc.ProfileSets.Add"
5112: ps2 = doc.ProfileSets.Add()
5113: stepName = "ps2.Profiles.Add"
5114: profile3 = ps2.Profiles.Add(plane1)
5115: stepName = "profile3.Lines2d.AddBy2Points"
5116: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.01, 0.0, 0), Coordinate(profile3, -0.01, -0.01, 0.0, 1), Coordinate(profile3, 0.01, -0.01, 0.0, 0), Coordinate(profile3, 0.01, -0.01, 0.0, 1))
5117: stepName = "profile3.Lines2d.AddBy2Points"
5118: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.01, 0.0, 0), Coordinate(profile3, 0.01, -0.01, 0.0, 1), Coordinate(profile3, 0.01, 0.01, 0.0, 0), Coordinate(profile3, 0.01, 0.01, 0.0, 1))
5119: stepName = "profile3.Lines2d.AddBy2Points"
5120: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.01, 0.0, 0), Coordinate(profile3, 0.01, 0.01, 0.0, 1), Coordinate(profile3, -0.01, 0.01, 0.0, 0), Coordinate(profile3, -0.01, 0.01, 0.0, 1))
5121: stepName = "profile3.Lines2d.AddBy2Points"
5122: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.01, 0.0, 0), Coordinate(profile3, -0.01, 0.01, 0.0, 1), Coordinate(profile3, -0.01, -0.01, 0.0, 0), Coordinate(profile3, -0.01, -0.01, 0.0, 1))
5123: stepName = "profile3.Relations2d.AddKeypoint"
5124: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
5125: stepName = "profile3.Relations2d.AddKeypoint"
5126: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
5127: stepName = "profile3.Relations2d.AddKeypoint"
5128: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
5129: stepName = "profile3.Relations2d.AddKeypoint"
5130: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
5131: stepName = "profile3.Relations2d.AddFix"
5132: profile3.Relations2d.AddFix(line4)
5133: stepName = "profile3.Relations2d.AddFix"
5134: profile3.Relations2d.AddFix(line6)
5135: stepName = "profile3.Dimensions.Constraint"
5136: profile3.Dimensions.Constraint = False
5137: stepName = "profile3.Dimensions.AddLength"
5138: dimension8 = profile3.Dimensions.AddLength(line4)
5139: stepName = "profile3.Dimensions.AddLength"
5140: dimension9 = profile3.Dimensions.AddLength(line5)
5141: stepName = "profile3.End"
5142: validation10 = profile3.[End](1)
5143: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
5144: stepName = "profile3.Visible"
5145: profile3.Visible = False
5146: stepName = "helpers.BasePlane"
5147: plane11 = BasePlane(doc, "XY")
5148: stepName = "doc.RefPlanes.AddParallelByDistance"
5149: plane12 = doc.RefPlanes.AddParallelByDistance(plane11, 0.03, PlaneSide(plane11, 2, 2))
5150: stepName = "doc.ProfileSets.Add"
5151: ps13 = doc.ProfileSets.Add()
5152: stepName = "ps13.Profiles.Add"
5153: profile14 = ps13.Profiles.Add(plane12)
5154: stepName = "profile14.Circles2d.AddByCenterRadius"
5155: circle15 = profile14.Circles2d.AddByCenterRadius(Coordinate(profile14, 0.0, 0.0, 0.03, 0), Coordinate(profile14, 0.0, 0.0, 0.03, 1), 0.005)
5156: stepName = "profile14.Relations2d.AddFix"
5157: profile14.Relations2d.AddFix(circle15)
5158: stepName = "profile14.Dimensions.Constraint"
5159: profile14.Dimensions.Constraint = False
5160: stepName = "profile14.Dimensions.AddCircularDiameter"
5161: dimension16 = profile14.Dimensions.AddCircularDiameter(circle15)
5162: stepName = "profile14.End"
5163: validation17 = profile14.[End](1)
5164: If CInt(validation17) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation17))
5165: stepName = "profile14.Visible"
5166: profile14.Visible = False
5167: stepName = "helpers.ValidateLoftSections"
5168: array64 = TypedArray("Profile", New Object() {profile3, profile14})
5169: array65 = TypedArray("Object", New Object() {plane1, plane12})
5170: ValidateLoftSections(array64, array65)
5171: stepName = "helpers.BodyVolume"
5172: volume18 = BodyVolume(doc)
5173: stepName = "doc.Models.AddLoftedProtrusion"
5174: array66 = TypedArray("Profile", New Object() {profile3, profile14})
5175: array67 = TypedArray("Int32", New Object() {ApiConstant("FeaturePropertyConstants", "igProfileBasedCrossSection"), ApiConstant("FeaturePropertyConstants", "igProfileBasedCrossSection")})
5176: array68 = TypedArray("Object", New Object() {TypedArray("Double", New Object() {Coordinate(profile3, -0.01, -0.01, 0.0, 0), Coordinate(profile3, -0.01, -0.01, 0.0, 1)}), TypedArray("Double", New Object() {0, 0})})
5177: model = TrySectionShapes(doc.Models, "AddLoftedProtrusion", New Object() {2, array66, array67, array68, Nothing, ApiConstant("FeaturePropertyConstants", "igLeft"), ApiConstant("FeaturePropertyConstants", "igNone"), 0, Nothing, ApiConstant("FeaturePropertyConstants", "igNone"), 0, Nothing, ApiConstant("FeaturePropertyConstants", "igNone"), 0, ApiConstant("FeaturePropertyConstants", "igNone"), 0})
5178: stepName = "helpers.CheckFeature"
5179: CheckFeature(doc, model, volume18, "add", "doc.Models.AddLoftedProtrusion", True)
5180: stepName = "model.LoftedProtrusions.Item"
5181: feature19 = model.LoftedProtrusions.Item(1)
            Case "P11b"
5183: stepName = "helpers.BasePlane"
5184: plane1 = BasePlane(doc, "XY")
5185: stepName = "doc.ProfileSets.Add"
5186: ps2 = doc.ProfileSets.Add()
5187: stepName = "ps2.Profiles.Add"
5188: profile3 = ps2.Profiles.Add(plane1)
5189: stepName = "profile3.Lines2d.AddBy2Points"
5190: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.01, 0.0, 0), Coordinate(profile3, -0.01, -0.01, 0.0, 1), Coordinate(profile3, 0.01, -0.01, 0.0, 0), Coordinate(profile3, 0.01, -0.01, 0.0, 1))
5191: stepName = "profile3.Lines2d.AddBy2Points"
5192: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.01, 0.0, 0), Coordinate(profile3, 0.01, -0.01, 0.0, 1), Coordinate(profile3, 0.01, 0.01, 0.0, 0), Coordinate(profile3, 0.01, 0.01, 0.0, 1))
5193: stepName = "profile3.Lines2d.AddBy2Points"
5194: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.01, 0.0, 0), Coordinate(profile3, 0.01, 0.01, 0.0, 1), Coordinate(profile3, -0.01, 0.01, 0.0, 0), Coordinate(profile3, -0.01, 0.01, 0.0, 1))
5195: stepName = "profile3.Lines2d.AddBy2Points"
5196: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.01, 0.0, 0), Coordinate(profile3, -0.01, 0.01, 0.0, 1), Coordinate(profile3, -0.01, -0.01, 0.0, 0), Coordinate(profile3, -0.01, -0.01, 0.0, 1))
5197: stepName = "profile3.Relations2d.AddKeypoint"
5198: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
5199: stepName = "profile3.Relations2d.AddKeypoint"
5200: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
5201: stepName = "profile3.Relations2d.AddKeypoint"
5202: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
5203: stepName = "profile3.Relations2d.AddKeypoint"
5204: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
5205: stepName = "profile3.Relations2d.AddFix"
5206: profile3.Relations2d.AddFix(line4)
5207: stepName = "profile3.Relations2d.AddFix"
5208: profile3.Relations2d.AddFix(line6)
5209: stepName = "profile3.Dimensions.Constraint"
5210: profile3.Dimensions.Constraint = False
5211: stepName = "profile3.Dimensions.AddLength"
5212: dimension8 = profile3.Dimensions.AddLength(line4)
5213: stepName = "profile3.Dimensions.AddLength"
5214: dimension9 = profile3.Dimensions.AddLength(line5)
5215: stepName = "profile3.End"
5216: validation10 = profile3.[End](1)
5217: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
5218: stepName = "profile3.Visible"
5219: profile3.Visible = False
5220: stepName = "helpers.BasePlane"
5221: plane11 = BasePlane(doc, "XY")
5222: stepName = "doc.RefPlanes.AddParallelByDistance"
5223: plane12 = doc.RefPlanes.AddParallelByDistance(plane11, 0.04, PlaneSide(plane11, 2, 2))
5224: stepName = "doc.ProfileSets.Add"
5225: ps13 = doc.ProfileSets.Add()
5226: stepName = "ps13.Profiles.Add"
5227: profile14 = ps13.Profiles.Add(plane12)
5228: stepName = "profile14.Circles2d.AddByCenterRadius"
5229: circle15 = profile14.Circles2d.AddByCenterRadius(Coordinate(profile14, 0.0, 0.0, 0.04, 0), Coordinate(profile14, 0.0, 0.0, 0.04, 1), 0.005)
5230: stepName = "profile14.Relations2d.AddFix"
5231: profile14.Relations2d.AddFix(circle15)
5232: stepName = "profile14.Dimensions.Constraint"
5233: profile14.Dimensions.Constraint = False
5234: stepName = "profile14.Dimensions.AddCircularDiameter"
5235: dimension16 = profile14.Dimensions.AddCircularDiameter(circle15)
5236: stepName = "profile14.End"
5237: validation17 = profile14.[End](1)
5238: If CInt(validation17) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation17))
5239: stepName = "profile14.Visible"
5240: profile14.Visible = False
5241: stepName = "helpers.ValidateLoftSections"
5242: array69 = TypedArray("Profile", New Object() {profile3, profile14})
5243: array70 = TypedArray("Object", New Object() {plane1, plane12})
5244: ValidateLoftSections(array69, array70)
5245: stepName = "helpers.BodyVolume"
5246: volume18 = BodyVolume(doc)
5247: stepName = "doc.Models.AddLoftedProtrusion"
5248: array71 = TypedArray("Profile", New Object() {profile3, profile14})
5249: array72 = TypedArray("Int32", New Object() {ApiConstant("FeaturePropertyConstants", "igProfileBasedCrossSection"), ApiConstant("FeaturePropertyConstants", "igProfileBasedCrossSection")})
5250: array73 = TypedArray("Object", New Object() {TypedArray("Double", New Object() {Coordinate(profile3, -0.01, -0.01, 0.0, 0), Coordinate(profile3, -0.01, -0.01, 0.0, 1)}), TypedArray("Double", New Object() {0, 0})})
5251: model = TrySectionShapes(doc.Models, "AddLoftedProtrusion", New Object() {2, array71, array72, array73, Nothing, ApiConstant("FeaturePropertyConstants", "igLeft"), ApiConstant("FeaturePropertyConstants", "igNone"), 0, Nothing, ApiConstant("FeaturePropertyConstants", "igNone"), 0, Nothing, ApiConstant("FeaturePropertyConstants", "igNone"), 0, ApiConstant("FeaturePropertyConstants", "igNone"), 0})
5252: stepName = "helpers.CheckFeature"
5253: CheckFeature(doc, model, volume18, "add", "doc.Models.AddLoftedProtrusion", True)
5254: stepName = "model.LoftedProtrusions.Item"
5255: feature19 = model.LoftedProtrusions.Item(1)
            Case "P12a"
5257: stepName = "helpers.ParametricPlate"
5258: model = ParametricPlate(doc, "plate_w", 20, 30, 10, "plate_w/2")
5259: stepName = "helpers.CheckFeature"
5260: CheckFeature(doc, model, 0.0, "add", "parametric plate", True)
            Case "P12b"
5262: stepName = "helpers.ParametricPlate"
5263: model = ParametricPlate(doc, "plate_w", 25, 30, 12.5, "plate_w/2")
5264: stepName = "helpers.CheckFeature"
5265: CheckFeature(doc, model, 0.0, "add", "parametric plate", True)
            Case "P13a"
5267: stepName = "helpers.BasePlane"
5268: plane1 = BasePlane(doc, "XY")
5269: stepName = "doc.RefPlanes.AddParallelByDistance"
5270: plane2 = doc.RefPlanes.AddParallelByDistance(plane1, 0.015, PlaneSide(plane1, 2, 2))
5271: stepName = "doc.ProfileSets.Add"
5272: ps3 = doc.ProfileSets.Add()
5273: stepName = "ps3.Profiles.Add"
5274: profile4 = ps3.Profiles.Add(plane2)
5275: stepName = "profile4.Circles2d.AddByCenterRadius"
5276: circle5 = profile4.Circles2d.AddByCenterRadius(Coordinate(profile4, 0.0, 0.0, 0.015, 0), Coordinate(profile4, 0.0, 0.0, 0.015, 1), 0.005)
5277: stepName = "profile4.Relations2d.AddFix"
5278: profile4.Relations2d.AddFix(circle5)
5279: stepName = "profile4.Dimensions.Constraint"
5280: profile4.Dimensions.Constraint = False
5281: stepName = "profile4.Dimensions.AddCircularDiameter"
5282: dimension6 = profile4.Dimensions.AddCircularDiameter(circle5)
5283: stepName = "profile4.End"
5284: validation7 = profile4.[End](12)
5285: If CInt(validation7) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation7))
5286: stepName = "profile4.Visible"
5287: profile4.Visible = False
5288: stepName = "helpers.BodyVolume"
5289: volume8 = BodyVolume(doc)
5290: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
5291: array74 = TypedArray("Profile", New Object() {profile4})
5292: model = doc.Models.AddFiniteExtrudedProtrusion(1, array74, PlaneSide(plane2, 2, 2), 0.005)
5293: stepName = "helpers.CheckFeature"
5294: CheckFeature(doc, model, volume8, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
5295: stepName = "model.ExtrudedProtrusions.Item"
5296: feature9 = model.ExtrudedProtrusions.Item(1)
            Case "P13b"
5298: stepName = "helpers.BasePlane"
5299: plane1 = BasePlane(doc, "XY")
5300: stepName = "doc.RefPlanes.AddParallelByDistance"
5301: plane2 = doc.RefPlanes.AddParallelByDistance(plane1, 0.02, PlaneSide(plane1, 2, 2))
5302: stepName = "doc.ProfileSets.Add"
5303: ps3 = doc.ProfileSets.Add()
5304: stepName = "ps3.Profiles.Add"
5305: profile4 = ps3.Profiles.Add(plane2)
5306: stepName = "profile4.Circles2d.AddByCenterRadius"
5307: circle5 = profile4.Circles2d.AddByCenterRadius(Coordinate(profile4, 0.0, 0.0, 0.02, 0), Coordinate(profile4, 0.0, 0.0, 0.02, 1), 0.005)
5308: stepName = "profile4.Relations2d.AddFix"
5309: profile4.Relations2d.AddFix(circle5)
5310: stepName = "profile4.Dimensions.Constraint"
5311: profile4.Dimensions.Constraint = False
5312: stepName = "profile4.Dimensions.AddCircularDiameter"
5313: dimension6 = profile4.Dimensions.AddCircularDiameter(circle5)
5314: stepName = "profile4.End"
5315: validation7 = profile4.[End](12)
5316: If CInt(validation7) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation7))
5317: stepName = "profile4.Visible"
5318: profile4.Visible = False
5319: stepName = "helpers.BodyVolume"
5320: volume8 = BodyVolume(doc)
5321: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
5322: array75 = TypedArray("Profile", New Object() {profile4})
5323: model = doc.Models.AddFiniteExtrudedProtrusion(1, array75, PlaneSide(plane2, 2, 2), 0.005)
5324: stepName = "helpers.CheckFeature"
5325: CheckFeature(doc, model, volume8, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
5326: stepName = "model.ExtrudedProtrusions.Item"
5327: feature9 = model.ExtrudedProtrusions.Item(1)
            Case "P14a"
5329: stepName = "helpers.Path3D"
5330: array76 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 0.02, 0.0, 0.0, 0.02, 0.02, 0.01})
5331: path1 = Path3D(doc, array76)
5332: stepName = "helpers.BasePlane"
5333: plane2 = BasePlane(doc, "YZ")
5334: stepName = "doc.ProfileSets.Add"
5335: ps3 = doc.ProfileSets.Add()
5336: stepName = "ps3.Profiles.Add"
5337: profile4 = ps3.Profiles.Add(plane2)
5338: stepName = "profile4.Circles2d.AddByCenterRadius"
5339: circle5 = profile4.Circles2d.AddByCenterRadius(Coordinate(profile4, 0.0, 0.0, 0.0, 0), Coordinate(profile4, 0.0, 0.0, 0.0, 1), 0.0015)
5340: stepName = "profile4.Relations2d.AddFix"
5341: profile4.Relations2d.AddFix(circle5)
5342: stepName = "profile4.Dimensions.Constraint"
5343: profile4.Dimensions.Constraint = False
5344: stepName = "profile4.Dimensions.AddCircularDiameter"
5345: dimension6 = profile4.Dimensions.AddCircularDiameter(circle5)
5346: stepName = "profile4.End"
5347: validation7 = profile4.[End](1)
5348: If CInt(validation7) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation7))
5349: stepName = "profile4.Visible"
5350: profile4.Visible = False
5351: stepName = "helpers.BodyVolume"
5352: volume8 = BodyVolume(doc)
5353: stepName = "helpers.Sweep3D"
5354: model = Sweep3D(doc, path1, profile4)
5355: stepName = "helpers.CheckFeature"
5356: CheckFeature(doc, model, volume8, "add", "doc.Models.AddSweptProtrusion", True)
5357: stepName = "model.SweptProtrusions.Item"
5358: feature9 = model.SweptProtrusions.Item(1)
            Case "P14b"
5360: stepName = "helpers.Path3D"
5361: array77 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 0.02, 0.0, 0.0, 0.02, 0.02, 0.015})
5362: path1 = Path3D(doc, array77)
5363: stepName = "helpers.BasePlane"
5364: plane2 = BasePlane(doc, "YZ")
5365: stepName = "doc.ProfileSets.Add"
5366: ps3 = doc.ProfileSets.Add()
5367: stepName = "ps3.Profiles.Add"
5368: profile4 = ps3.Profiles.Add(plane2)
5369: stepName = "profile4.Circles2d.AddByCenterRadius"
5370: circle5 = profile4.Circles2d.AddByCenterRadius(Coordinate(profile4, 0.0, 0.0, 0.0, 0), Coordinate(profile4, 0.0, 0.0, 0.0, 1), 0.0015)
5371: stepName = "profile4.Relations2d.AddFix"
5372: profile4.Relations2d.AddFix(circle5)
5373: stepName = "profile4.Dimensions.Constraint"
5374: profile4.Dimensions.Constraint = False
5375: stepName = "profile4.Dimensions.AddCircularDiameter"
5376: dimension6 = profile4.Dimensions.AddCircularDiameter(circle5)
5377: stepName = "profile4.End"
5378: validation7 = profile4.[End](1)
5379: If CInt(validation7) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation7))
5380: stepName = "profile4.Visible"
5381: profile4.Visible = False
5382: stepName = "helpers.BodyVolume"
5383: volume8 = BodyVolume(doc)
5384: stepName = "helpers.Sweep3D"
5385: model = Sweep3D(doc, path1, profile4)
5386: stepName = "helpers.CheckFeature"
5387: CheckFeature(doc, model, volume8, "add", "doc.Models.AddSweptProtrusion", True)
5388: stepName = "model.SweptProtrusions.Item"
5389: feature9 = model.SweptProtrusions.Item(1)
            Case "P15a"
5391: stepName = "helpers.BasePlane"
5392: plane1 = BasePlane(doc, "XY")
5393: stepName = "doc.ProfileSets.Add"
5394: ps2 = doc.ProfileSets.Add()
5395: stepName = "ps2.Profiles.Add"
5396: profile3 = ps2.Profiles.Add(plane1)
5397: stepName = "profile3.Lines2d.AddBy2Points"
5398: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
5399: stepName = "profile3.Lines2d.AddBy2Points"
5400: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
5401: stepName = "profile3.Lines2d.AddBy2Points"
5402: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
5403: stepName = "profile3.Lines2d.AddBy2Points"
5404: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
5405: stepName = "profile3.Relations2d.AddKeypoint"
5406: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
5407: stepName = "profile3.Relations2d.AddKeypoint"
5408: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
5409: stepName = "profile3.Relations2d.AddKeypoint"
5410: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
5411: stepName = "profile3.Relations2d.AddKeypoint"
5412: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
5413: stepName = "profile3.Relations2d.AddFix"
5414: profile3.Relations2d.AddFix(line4)
5415: stepName = "profile3.Relations2d.AddFix"
5416: profile3.Relations2d.AddFix(line6)
5417: stepName = "profile3.Dimensions.Constraint"
5418: profile3.Dimensions.Constraint = False
5419: stepName = "profile3.Dimensions.AddLength"
5420: dimension8 = profile3.Dimensions.AddLength(line4)
5421: stepName = "profile3.Dimensions.AddLength"
5422: dimension9 = profile3.Dimensions.AddLength(line5)
5423: stepName = "profile3.End"
5424: validation10 = profile3.[End](12)
5425: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
5426: stepName = "profile3.Visible"
5427: profile3.Visible = False
5428: stepName = "helpers.BodyVolume"
5429: volume11 = BodyVolume(doc)
5430: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
5431: array78 = TypedArray("Profile", New Object() {profile3})
5432: model = doc.Models.AddFiniteExtrudedProtrusion(1, array78, PlaneSide(plane1, 2, 2), 0.01)
5433: stepName = "helpers.CheckFeature"
5434: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
5435: stepName = "model.ExtrudedProtrusions.Item"
5436: feature12 = model.ExtrudedProtrusions.Item(1)
5437: stepName = "helpers.ApplyAppearance"
5438: ApplyAppearance(doc, model, "red", "model")
            Case "P15b"
5440: stepName = "helpers.BasePlane"
5441: plane1 = BasePlane(doc, "XY")
5442: stepName = "doc.ProfileSets.Add"
5443: ps2 = doc.ProfileSets.Add()
5444: stepName = "ps2.Profiles.Add"
5445: profile3 = ps2.Profiles.Add(plane1)
5446: stepName = "profile3.Lines2d.AddBy2Points"
5447: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
5448: stepName = "profile3.Lines2d.AddBy2Points"
5449: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
5450: stepName = "profile3.Lines2d.AddBy2Points"
5451: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
5452: stepName = "profile3.Lines2d.AddBy2Points"
5453: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
5454: stepName = "profile3.Relations2d.AddKeypoint"
5455: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
5456: stepName = "profile3.Relations2d.AddKeypoint"
5457: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
5458: stepName = "profile3.Relations2d.AddKeypoint"
5459: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
5460: stepName = "profile3.Relations2d.AddKeypoint"
5461: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
5462: stepName = "profile3.Relations2d.AddFix"
5463: profile3.Relations2d.AddFix(line4)
5464: stepName = "profile3.Relations2d.AddFix"
5465: profile3.Relations2d.AddFix(line6)
5466: stepName = "profile3.Dimensions.Constraint"
5467: profile3.Dimensions.Constraint = False
5468: stepName = "profile3.Dimensions.AddLength"
5469: dimension8 = profile3.Dimensions.AddLength(line4)
5470: stepName = "profile3.Dimensions.AddLength"
5471: dimension9 = profile3.Dimensions.AddLength(line5)
5472: stepName = "profile3.End"
5473: validation10 = profile3.[End](12)
5474: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
5475: stepName = "profile3.Visible"
5476: profile3.Visible = False
5477: stepName = "helpers.BodyVolume"
5478: volume11 = BodyVolume(doc)
5479: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
5480: array79 = TypedArray("Profile", New Object() {profile3})
5481: model = doc.Models.AddFiniteExtrudedProtrusion(1, array79, PlaneSide(plane1, 2, 2), 0.01)
5482: stepName = "helpers.CheckFeature"
5483: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
5484: stepName = "model.ExtrudedProtrusions.Item"
5485: feature12 = model.ExtrudedProtrusions.Item(1)
5486: stepName = "helpers.ApplyAppearance"
5487: ApplyAppearance(doc, model, "red", "model")
5488: stepName = "helpers.ApplyAppearance"
5489: ApplyAppearance(doc, model, "red", "model")
5490: stepName = "helpers.FaceAt"
5491: face13 = FaceAt(model, 0.0, 0.0, 0.01, 0, 0, 1)
5492: stepName = "helpers.ApplyAppearance"
5493: ApplyAppearance(doc, face13, "blue", "face")
            Case "P16a"
5495: stepName = "helpers.BasePlane"
5496: plane1 = BasePlane(doc, "XY")
5497: stepName = "doc.ProfileSets.Add"
5498: ps2 = doc.ProfileSets.Add()
5499: stepName = "ps2.Profiles.Add"
5500: profile3 = ps2.Profiles.Add(plane1)
5501: stepName = "profile3.Circles2d.AddByCenterRadius"
5502: circle4 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), 0.0025)
5503: stepName = "profile3.Relations2d.AddFix"
5504: profile3.Relations2d.AddFix(circle4)
5505: stepName = "profile3.Dimensions.Constraint"
5506: profile3.Dimensions.Constraint = False
5507: stepName = "profile3.Dimensions.AddCircularDiameter"
5508: dimension5 = profile3.Dimensions.AddCircularDiameter(circle4)
5509: stepName = "profile3.End"
5510: validation6 = profile3.[End](12)
5511: If CInt(validation6) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation6))
5512: stepName = "profile3.Visible"
5513: profile3.Visible = False
5514: stepName = "helpers.BodyVolume"
5515: volume7 = BodyVolume(doc)
5516: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
5517: array80 = TypedArray("Profile", New Object() {profile3})
5518: model = doc.Models.AddFiniteExtrudedProtrusion(1, array80, PlaneSide(plane1, 2, 2), 0.02)
5519: stepName = "helpers.CheckFeature"
5520: CheckFeature(doc, model, volume7, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
5521: stepName = "model.ExtrudedProtrusions.Item"
5522: feature8 = model.ExtrudedProtrusions.Item(1)
            Case "S01a"
5524: stepName = "helpers.BasePlane"
5525: plane1 = BasePlane(doc, "XY")
5526: stepName = "doc.ProfileSets.Add"
5527: ps2 = doc.ProfileSets.Add()
5528: stepName = "ps2.Profiles.Add"
5529: profile3 = ps2.Profiles.Add(plane1)
5530: stepName = "profile3.Lines2d.AddBy2Points"
5531: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
5532: stepName = "profile3.Lines2d.AddBy2Points"
5533: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
5534: stepName = "profile3.Lines2d.AddBy2Points"
5535: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
5536: stepName = "profile3.Lines2d.AddBy2Points"
5537: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
5538: stepName = "profile3.Relations2d.AddKeypoint"
5539: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
5540: stepName = "profile3.Relations2d.AddKeypoint"
5541: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
5542: stepName = "profile3.Relations2d.AddKeypoint"
5543: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
5544: stepName = "profile3.Relations2d.AddKeypoint"
5545: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
5546: stepName = "profile3.Relations2d.AddFix"
5547: profile3.Relations2d.AddFix(line4)
5548: stepName = "profile3.Relations2d.AddFix"
5549: profile3.Relations2d.AddFix(line6)
5550: stepName = "profile3.Dimensions.Constraint"
5551: profile3.Dimensions.Constraint = False
5552: stepName = "profile3.Dimensions.AddLength"
5553: dimension8 = profile3.Dimensions.AddLength(line4)
5554: stepName = "profile3.Dimensions.AddLength"
5555: dimension9 = profile3.Dimensions.AddLength(line5)
5556: stepName = "profile3.End"
5557: validation10 = profile3.[End](12)
5558: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
5559: stepName = "profile3.Visible"
5560: profile3.Visible = False
5561: stepName = "doc.SetGlobalParameter"
5562: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
5563: stepName = "doc.SetGlobalParameter"
5564: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
5565: stepName = "doc.SetGlobalParameter"
5566: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
5567: stepName = "helpers.BodyVolume"
5568: volume11 = BodyVolume(doc)
5569: stepName = "doc.Models.AddBaseTab"
5570: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
5571: stepName = "helpers.CheckFeature"
5572: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
            Case "S01b"
5574: stepName = "helpers.BasePlane"
5575: plane1 = BasePlane(doc, "XY")
5576: stepName = "doc.ProfileSets.Add"
5577: ps2 = doc.ProfileSets.Add()
5578: stepName = "ps2.Profiles.Add"
5579: profile3 = ps2.Profiles.Add(plane1)
5580: stepName = "profile3.Lines2d.AddBy2Points"
5581: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
5582: stepName = "profile3.Lines2d.AddBy2Points"
5583: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
5584: stepName = "profile3.Lines2d.AddBy2Points"
5585: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
5586: stepName = "profile3.Lines2d.AddBy2Points"
5587: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
5588: stepName = "profile3.Relations2d.AddKeypoint"
5589: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
5590: stepName = "profile3.Relations2d.AddKeypoint"
5591: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
5592: stepName = "profile3.Relations2d.AddKeypoint"
5593: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
5594: stepName = "profile3.Relations2d.AddKeypoint"
5595: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
5596: stepName = "profile3.Relations2d.AddFix"
5597: profile3.Relations2d.AddFix(line4)
5598: stepName = "profile3.Relations2d.AddFix"
5599: profile3.Relations2d.AddFix(line6)
5600: stepName = "profile3.Dimensions.Constraint"
5601: profile3.Dimensions.Constraint = False
5602: stepName = "profile3.Dimensions.AddLength"
5603: dimension8 = profile3.Dimensions.AddLength(line4)
5604: stepName = "profile3.Dimensions.AddLength"
5605: dimension9 = profile3.Dimensions.AddLength(line5)
5606: stepName = "profile3.End"
5607: validation10 = profile3.[End](12)
5608: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
5609: stepName = "profile3.Visible"
5610: profile3.Visible = False
5611: stepName = "doc.SetGlobalParameter"
5612: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.0025)
5613: stepName = "doc.SetGlobalParameter"
5614: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
5615: stepName = "doc.SetGlobalParameter"
5616: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
5617: stepName = "helpers.BodyVolume"
5618: volume11 = BodyVolume(doc)
5619: stepName = "doc.Models.AddBaseTab"
5620: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
5621: stepName = "helpers.CheckFeature"
5622: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
            Case "S02a"
5624: stepName = "helpers.BasePlane"
5625: plane1 = BasePlane(doc, "XY")
5626: stepName = "doc.ProfileSets.Add"
5627: ps2 = doc.ProfileSets.Add()
5628: stepName = "ps2.Profiles.Add"
5629: profile3 = ps2.Profiles.Add(plane1)
5630: stepName = "profile3.Lines2d.AddBy2Points"
5631: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
5632: stepName = "profile3.Lines2d.AddBy2Points"
5633: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
5634: stepName = "profile3.Lines2d.AddBy2Points"
5635: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
5636: stepName = "profile3.Lines2d.AddBy2Points"
5637: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
5638: stepName = "profile3.Relations2d.AddKeypoint"
5639: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
5640: stepName = "profile3.Relations2d.AddKeypoint"
5641: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
5642: stepName = "profile3.Relations2d.AddKeypoint"
5643: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
5644: stepName = "profile3.Relations2d.AddKeypoint"
5645: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
5646: stepName = "profile3.Relations2d.AddFix"
5647: profile3.Relations2d.AddFix(line4)
5648: stepName = "profile3.Relations2d.AddFix"
5649: profile3.Relations2d.AddFix(line6)
5650: stepName = "profile3.Dimensions.Constraint"
5651: profile3.Dimensions.Constraint = False
5652: stepName = "profile3.Dimensions.AddLength"
5653: dimension8 = profile3.Dimensions.AddLength(line4)
5654: stepName = "profile3.Dimensions.AddLength"
5655: dimension9 = profile3.Dimensions.AddLength(line5)
5656: stepName = "profile3.End"
5657: validation10 = profile3.[End](12)
5658: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
5659: stepName = "profile3.Visible"
5660: profile3.Visible = False
5661: stepName = "doc.SetGlobalParameter"
5662: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
5663: stepName = "doc.SetGlobalParameter"
5664: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
5665: stepName = "doc.SetGlobalParameter"
5666: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
5667: stepName = "helpers.BodyVolume"
5668: volume11 = BodyVolume(doc)
5669: stepName = "doc.Models.AddBaseTab"
5670: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
5671: stepName = "helpers.CheckFeature"
5672: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
5673: stepName = "helpers.EdgeAt"
5674: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
5675: stepName = "helpers.FlangeDiagnostic"
5676: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
5677: stepName = "helpers.BodyVolume"
5678: volume15 = BodyVolume(doc)
5679: stepName = "model.MultiEdgeFlanges.Add"
5680: array81 = TypedArray("Object", New Object() {edge12})
5681: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array81, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
5682: stepName = "helpers.CheckFeature"
5683: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
            Case "S02b"
5685: stepName = "helpers.BasePlane"
5686: plane1 = BasePlane(doc, "XY")
5687: stepName = "doc.ProfileSets.Add"
5688: ps2 = doc.ProfileSets.Add()
5689: stepName = "ps2.Profiles.Add"
5690: profile3 = ps2.Profiles.Add(plane1)
5691: stepName = "profile3.Lines2d.AddBy2Points"
5692: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
5693: stepName = "profile3.Lines2d.AddBy2Points"
5694: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
5695: stepName = "profile3.Lines2d.AddBy2Points"
5696: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
5697: stepName = "profile3.Lines2d.AddBy2Points"
5698: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
5699: stepName = "profile3.Relations2d.AddKeypoint"
5700: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
5701: stepName = "profile3.Relations2d.AddKeypoint"
5702: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
5703: stepName = "profile3.Relations2d.AddKeypoint"
5704: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
5705: stepName = "profile3.Relations2d.AddKeypoint"
5706: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
5707: stepName = "profile3.Relations2d.AddFix"
5708: profile3.Relations2d.AddFix(line4)
5709: stepName = "profile3.Relations2d.AddFix"
5710: profile3.Relations2d.AddFix(line6)
5711: stepName = "profile3.Dimensions.Constraint"
5712: profile3.Dimensions.Constraint = False
5713: stepName = "profile3.Dimensions.AddLength"
5714: dimension8 = profile3.Dimensions.AddLength(line4)
5715: stepName = "profile3.Dimensions.AddLength"
5716: dimension9 = profile3.Dimensions.AddLength(line5)
5717: stepName = "profile3.End"
5718: validation10 = profile3.[End](12)
5719: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
5720: stepName = "profile3.Visible"
5721: profile3.Visible = False
5722: stepName = "doc.SetGlobalParameter"
5723: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
5724: stepName = "doc.SetGlobalParameter"
5725: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
5726: stepName = "doc.SetGlobalParameter"
5727: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
5728: stepName = "helpers.BodyVolume"
5729: volume11 = BodyVolume(doc)
5730: stepName = "doc.Models.AddBaseTab"
5731: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
5732: stepName = "helpers.CheckFeature"
5733: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
5734: stepName = "helpers.EdgeAt"
5735: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
5736: stepName = "helpers.FlangeDiagnostic"
5737: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.025, 0.001, 0.44, 1.5707963267948966)
5738: stepName = "helpers.BodyVolume"
5739: volume15 = BodyVolume(doc)
5740: stepName = "model.MultiEdgeFlanges.Add"
5741: array82 = TypedArray("Object", New Object() {edge12})
5742: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array82, 2, 0.025, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
5743: stepName = "helpers.CheckFeature"
5744: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
            Case "S02c"
5746: stepName = "helpers.BasePlane"
5747: plane1 = BasePlane(doc, "XY")
5748: stepName = "doc.ProfileSets.Add"
5749: ps2 = doc.ProfileSets.Add()
5750: stepName = "ps2.Profiles.Add"
5751: profile3 = ps2.Profiles.Add(plane1)
5752: stepName = "profile3.Lines2d.AddBy2Points"
5753: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
5754: stepName = "profile3.Lines2d.AddBy2Points"
5755: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
5756: stepName = "profile3.Lines2d.AddBy2Points"
5757: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
5758: stepName = "profile3.Lines2d.AddBy2Points"
5759: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
5760: stepName = "profile3.Relations2d.AddKeypoint"
5761: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
5762: stepName = "profile3.Relations2d.AddKeypoint"
5763: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
5764: stepName = "profile3.Relations2d.AddKeypoint"
5765: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
5766: stepName = "profile3.Relations2d.AddKeypoint"
5767: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
5768: stepName = "profile3.Relations2d.AddFix"
5769: profile3.Relations2d.AddFix(line4)
5770: stepName = "profile3.Relations2d.AddFix"
5771: profile3.Relations2d.AddFix(line6)
5772: stepName = "profile3.Dimensions.Constraint"
5773: profile3.Dimensions.Constraint = False
5774: stepName = "profile3.Dimensions.AddLength"
5775: dimension8 = profile3.Dimensions.AddLength(line4)
5776: stepName = "profile3.Dimensions.AddLength"
5777: dimension9 = profile3.Dimensions.AddLength(line5)
5778: stepName = "profile3.End"
5779: validation10 = profile3.[End](12)
5780: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
5781: stepName = "profile3.Visible"
5782: profile3.Visible = False
5783: stepName = "doc.SetGlobalParameter"
5784: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
5785: stepName = "doc.SetGlobalParameter"
5786: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
5787: stepName = "doc.SetGlobalParameter"
5788: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
5789: stepName = "helpers.BodyVolume"
5790: volume11 = BodyVolume(doc)
5791: stepName = "doc.Models.AddBaseTab"
5792: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
5793: stepName = "helpers.CheckFeature"
5794: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
5795: stepName = "helpers.EdgeAt"
5796: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
5797: stepName = "helpers.FlangeDiagnostic"
5798: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.0471975511965976)
5799: stepName = "helpers.BodyVolume"
5800: volume15 = BodyVolume(doc)
5801: stepName = "model.MultiEdgeFlanges.Add"
5802: array83 = TypedArray("Object", New Object() {edge12})
5803: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array83, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.0471975511965976, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
5804: stepName = "helpers.CheckFeature"
5805: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
            Case "S02d"
5807: stepName = "helpers.BasePlane"
5808: plane1 = BasePlane(doc, "XY")
5809: stepName = "doc.ProfileSets.Add"
5810: ps2 = doc.ProfileSets.Add()
5811: stepName = "ps2.Profiles.Add"
5812: profile3 = ps2.Profiles.Add(plane1)
5813: stepName = "profile3.Lines2d.AddBy2Points"
5814: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
5815: stepName = "profile3.Lines2d.AddBy2Points"
5816: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
5817: stepName = "profile3.Lines2d.AddBy2Points"
5818: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
5819: stepName = "profile3.Lines2d.AddBy2Points"
5820: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
5821: stepName = "profile3.Relations2d.AddKeypoint"
5822: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
5823: stepName = "profile3.Relations2d.AddKeypoint"
5824: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
5825: stepName = "profile3.Relations2d.AddKeypoint"
5826: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
5827: stepName = "profile3.Relations2d.AddKeypoint"
5828: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
5829: stepName = "profile3.Relations2d.AddFix"
5830: profile3.Relations2d.AddFix(line4)
5831: stepName = "profile3.Relations2d.AddFix"
5832: profile3.Relations2d.AddFix(line6)
5833: stepName = "profile3.Dimensions.Constraint"
5834: profile3.Dimensions.Constraint = False
5835: stepName = "profile3.Dimensions.AddLength"
5836: dimension8 = profile3.Dimensions.AddLength(line4)
5837: stepName = "profile3.Dimensions.AddLength"
5838: dimension9 = profile3.Dimensions.AddLength(line5)
5839: stepName = "profile3.End"
5840: validation10 = profile3.[End](12)
5841: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
5842: stepName = "profile3.Visible"
5843: profile3.Visible = False
5844: stepName = "doc.SetGlobalParameter"
5845: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
5846: stepName = "doc.SetGlobalParameter"
5847: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
5848: stepName = "doc.SetGlobalParameter"
5849: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
5850: stepName = "helpers.BodyVolume"
5851: volume11 = BodyVolume(doc)
5852: stepName = "doc.Models.AddBaseTab"
5853: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
5854: stepName = "helpers.CheckFeature"
5855: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
5856: stepName = "helpers.EdgeAt"
5857: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
5858: stepName = "helpers.FlangeDiagnostic"
5859: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
5860: stepName = "helpers.BodyVolume"
5861: volume15 = BodyVolume(doc)
5862: stepName = "model.MultiEdgeFlanges.Add"
5863: array84 = TypedArray("Object", New Object() {edge12})
5864: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array84, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igInsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
5865: stepName = "helpers.CheckFeature"
5866: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
            Case "S02e"
5868: stepName = "helpers.BasePlane"
5869: plane1 = BasePlane(doc, "XY")
5870: stepName = "doc.ProfileSets.Add"
5871: ps2 = doc.ProfileSets.Add()
5872: stepName = "ps2.Profiles.Add"
5873: profile3 = ps2.Profiles.Add(plane1)
5874: stepName = "profile3.Lines2d.AddBy2Points"
5875: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
5876: stepName = "profile3.Lines2d.AddBy2Points"
5877: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
5878: stepName = "profile3.Lines2d.AddBy2Points"
5879: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
5880: stepName = "profile3.Lines2d.AddBy2Points"
5881: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
5882: stepName = "profile3.Relations2d.AddKeypoint"
5883: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
5884: stepName = "profile3.Relations2d.AddKeypoint"
5885: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
5886: stepName = "profile3.Relations2d.AddKeypoint"
5887: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
5888: stepName = "profile3.Relations2d.AddKeypoint"
5889: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
5890: stepName = "profile3.Relations2d.AddFix"
5891: profile3.Relations2d.AddFix(line4)
5892: stepName = "profile3.Relations2d.AddFix"
5893: profile3.Relations2d.AddFix(line6)
5894: stepName = "profile3.Dimensions.Constraint"
5895: profile3.Dimensions.Constraint = False
5896: stepName = "profile3.Dimensions.AddLength"
5897: dimension8 = profile3.Dimensions.AddLength(line4)
5898: stepName = "profile3.Dimensions.AddLength"
5899: dimension9 = profile3.Dimensions.AddLength(line5)
5900: stepName = "profile3.End"
5901: validation10 = profile3.[End](12)
5902: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
5903: stepName = "profile3.Visible"
5904: profile3.Visible = False
5905: stepName = "doc.SetGlobalParameter"
5906: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
5907: stepName = "doc.SetGlobalParameter"
5908: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
5909: stepName = "doc.SetGlobalParameter"
5910: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
5911: stepName = "helpers.BodyVolume"
5912: volume11 = BodyVolume(doc)
5913: stepName = "doc.Models.AddBaseTab"
5914: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
5915: stepName = "helpers.CheckFeature"
5916: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
5917: stepName = "helpers.EdgeAt"
5918: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
5919: stepName = "helpers.FlangeDiagnostic"
5920: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
5921: stepName = "helpers.BodyVolume"
5922: volume15 = BodyVolume(doc)
5923: stepName = "model.MultiEdgeFlanges.Add"
5924: array85 = TypedArray("Object", New Object() {edge12})
5925: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array85, 2, 0.02, ApiConstant("FeaturePropertyConstants", "igOutside"), System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
5926: stepName = "helpers.CheckFeature"
5927: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
            Case "S02f"
5929: stepName = "helpers.BasePlane"
5930: plane1 = BasePlane(doc, "XY")
5931: stepName = "doc.ProfileSets.Add"
5932: ps2 = doc.ProfileSets.Add()
5933: stepName = "ps2.Profiles.Add"
5934: profile3 = ps2.Profiles.Add(plane1)
5935: stepName = "profile3.Lines2d.AddBy2Points"
5936: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
5937: stepName = "profile3.Lines2d.AddBy2Points"
5938: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
5939: stepName = "profile3.Lines2d.AddBy2Points"
5940: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
5941: stepName = "profile3.Lines2d.AddBy2Points"
5942: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
5943: stepName = "profile3.Relations2d.AddKeypoint"
5944: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
5945: stepName = "profile3.Relations2d.AddKeypoint"
5946: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
5947: stepName = "profile3.Relations2d.AddKeypoint"
5948: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
5949: stepName = "profile3.Relations2d.AddKeypoint"
5950: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
5951: stepName = "profile3.Relations2d.AddFix"
5952: profile3.Relations2d.AddFix(line4)
5953: stepName = "profile3.Relations2d.AddFix"
5954: profile3.Relations2d.AddFix(line6)
5955: stepName = "profile3.Dimensions.Constraint"
5956: profile3.Dimensions.Constraint = False
5957: stepName = "profile3.Dimensions.AddLength"
5958: dimension8 = profile3.Dimensions.AddLength(line4)
5959: stepName = "profile3.Dimensions.AddLength"
5960: dimension9 = profile3.Dimensions.AddLength(line5)
5961: stepName = "profile3.End"
5962: validation10 = profile3.[End](12)
5963: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
5964: stepName = "profile3.Visible"
5965: profile3.Visible = False
5966: stepName = "doc.SetGlobalParameter"
5967: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
5968: stepName = "doc.SetGlobalParameter"
5969: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
5970: stepName = "doc.SetGlobalParameter"
5971: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
5972: stepName = "helpers.BodyVolume"
5973: volume11 = BodyVolume(doc)
5974: stepName = "doc.Models.AddBaseTab"
5975: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
5976: stepName = "helpers.CheckFeature"
5977: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
5978: stepName = "helpers.EdgeAt"
5979: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
5980: stepName = "helpers.FlangeExtent"
5981: extent13 = FlangeExtent(edge12, "width")
5982: stepName = "helpers.FlangeWidth1"
5983: width114 = FlangeWidth1(edge12, "width", 0.02, 0.05)
5984: stepName = "helpers.FlangeWidth2"
5985: width215 = FlangeWidth2(edge12, "width", 0.02, 0.05)
5986: stepName = "helpers.FlangeDiagnostic"
5987: diagnostic16 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
5988: stepName = "helpers.BodyVolume"
5989: volume18 = BodyVolume(doc)
5990: stepName = "model.MultiEdgeFlanges.Add"
5991: array86 = TypedArray("Object", New Object() {edge12})
5992: flange17 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array86, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, extent13, width114, width215, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
5993: stepName = "helpers.CheckFeature"
5994: CheckFeature(doc, flange17, volume18, "add", "model.MultiEdgeFlanges.Add", False)
5995: stepName = "helpers.PartialFlange"
5996: PartialFlange(doc, model, 0.02, 0.05, -1.0)
            Case "S02g"
5998: stepName = "helpers.BasePlane"
5999: plane1 = BasePlane(doc, "XY")
6000: stepName = "doc.ProfileSets.Add"
6001: ps2 = doc.ProfileSets.Add()
6002: stepName = "ps2.Profiles.Add"
6003: profile3 = ps2.Profiles.Add(plane1)
6004: stepName = "profile3.Lines2d.AddBy2Points"
6005: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
6006: stepName = "profile3.Lines2d.AddBy2Points"
6007: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
6008: stepName = "profile3.Lines2d.AddBy2Points"
6009: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
6010: stepName = "profile3.Lines2d.AddBy2Points"
6011: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
6012: stepName = "profile3.Relations2d.AddKeypoint"
6013: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
6014: stepName = "profile3.Relations2d.AddKeypoint"
6015: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
6016: stepName = "profile3.Relations2d.AddKeypoint"
6017: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
6018: stepName = "profile3.Relations2d.AddKeypoint"
6019: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
6020: stepName = "profile3.Relations2d.AddFix"
6021: profile3.Relations2d.AddFix(line4)
6022: stepName = "profile3.Relations2d.AddFix"
6023: profile3.Relations2d.AddFix(line6)
6024: stepName = "profile3.Dimensions.Constraint"
6025: profile3.Dimensions.Constraint = False
6026: stepName = "profile3.Dimensions.AddLength"
6027: dimension8 = profile3.Dimensions.AddLength(line4)
6028: stepName = "profile3.Dimensions.AddLength"
6029: dimension9 = profile3.Dimensions.AddLength(line5)
6030: stepName = "profile3.End"
6031: validation10 = profile3.[End](12)
6032: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
6033: stepName = "profile3.Visible"
6034: profile3.Visible = False
6035: stepName = "doc.SetGlobalParameter"
6036: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
6037: stepName = "doc.SetGlobalParameter"
6038: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
6039: stepName = "doc.SetGlobalParameter"
6040: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
6041: stepName = "helpers.BodyVolume"
6042: volume11 = BodyVolume(doc)
6043: stepName = "doc.Models.AddBaseTab"
6044: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
6045: stepName = "helpers.CheckFeature"
6046: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
6047: stepName = "helpers.EdgeAt"
6048: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
6049: stepName = "helpers.FlangeExtent"
6050: extent13 = FlangeExtent(edge12, "offset")
6051: stepName = "helpers.FlangeWidth1"
6052: width114 = FlangeWidth1(edge12, "offset", 0.01, 0.03)
6053: stepName = "helpers.FlangeWidth2"
6054: width215 = FlangeWidth2(edge12, "offset", 0.01, 0.03)
6055: stepName = "helpers.FlangeDiagnostic"
6056: diagnostic16 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
6057: stepName = "helpers.BodyVolume"
6058: volume18 = BodyVolume(doc)
6059: stepName = "model.MultiEdgeFlanges.Add"
6060: array87 = TypedArray("Object", New Object() {edge12})
6061: flange17 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array87, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, extent13, width114, width215, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
6062: stepName = "helpers.CheckFeature"
6063: CheckFeature(doc, flange17, volume18, "add", "model.MultiEdgeFlanges.Add", False)
6064: stepName = "helpers.PartialFlange"
6065: PartialFlange(doc, model, 0.01, -1.0, 0.03)
            Case "S02h"
6067: stepName = "helpers.BasePlane"
6068: plane1 = BasePlane(doc, "XY")
6069: stepName = "doc.ProfileSets.Add"
6070: ps2 = doc.ProfileSets.Add()
6071: stepName = "ps2.Profiles.Add"
6072: profile3 = ps2.Profiles.Add(plane1)
6073: stepName = "profile3.Lines2d.AddBy2Points"
6074: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
6075: stepName = "profile3.Lines2d.AddBy2Points"
6076: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
6077: stepName = "profile3.Lines2d.AddBy2Points"
6078: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
6079: stepName = "profile3.Lines2d.AddBy2Points"
6080: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
6081: stepName = "profile3.Relations2d.AddKeypoint"
6082: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
6083: stepName = "profile3.Relations2d.AddKeypoint"
6084: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
6085: stepName = "profile3.Relations2d.AddKeypoint"
6086: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
6087: stepName = "profile3.Relations2d.AddKeypoint"
6088: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
6089: stepName = "profile3.Relations2d.AddFix"
6090: profile3.Relations2d.AddFix(line4)
6091: stepName = "profile3.Relations2d.AddFix"
6092: profile3.Relations2d.AddFix(line6)
6093: stepName = "profile3.Dimensions.Constraint"
6094: profile3.Dimensions.Constraint = False
6095: stepName = "profile3.Dimensions.AddLength"
6096: dimension8 = profile3.Dimensions.AddLength(line4)
6097: stepName = "profile3.Dimensions.AddLength"
6098: dimension9 = profile3.Dimensions.AddLength(line5)
6099: stepName = "profile3.End"
6100: validation10 = profile3.[End](12)
6101: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
6102: stepName = "profile3.Visible"
6103: profile3.Visible = False
6104: stepName = "doc.SetGlobalParameter"
6105: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
6106: stepName = "doc.SetGlobalParameter"
6107: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
6108: stepName = "doc.SetGlobalParameter"
6109: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
6110: stepName = "helpers.BodyVolume"
6111: volume11 = BodyVolume(doc)
6112: stepName = "doc.Models.AddBaseTab"
6113: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
6114: stepName = "helpers.CheckFeature"
6115: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
6116: stepName = "helpers.EdgeAt"
6117: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
6118: stepName = "helpers.FlangeDiagnostic"
6119: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
6120: stepName = "helpers.BodyVolume"
6121: volume15 = BodyVolume(doc)
6122: stepName = "model.MultiEdgeFlanges.Add"
6123: array88 = TypedArray("Object", New Object() {edge12})
6124: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array88, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
6125: stepName = "helpers.CheckFeature"
6126: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
6127: stepName = "helpers.FlangeRelief"
6128: FlangeRelief(flange14, "default", -1.0, 0.001)
            Case "S03a"
6130: stepName = "helpers.BasePlane"
6131: plane1 = BasePlane(doc, "XY")
6132: stepName = "doc.ProfileSets.Add"
6133: ps2 = doc.ProfileSets.Add()
6134: stepName = "ps2.Profiles.Add"
6135: profile3 = ps2.Profiles.Add(plane1)
6136: stepName = "profile3.Lines2d.AddBy2Points"
6137: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
6138: stepName = "profile3.Lines2d.AddBy2Points"
6139: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
6140: stepName = "profile3.Lines2d.AddBy2Points"
6141: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
6142: stepName = "profile3.Lines2d.AddBy2Points"
6143: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
6144: stepName = "profile3.Relations2d.AddKeypoint"
6145: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
6146: stepName = "profile3.Relations2d.AddKeypoint"
6147: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
6148: stepName = "profile3.Relations2d.AddKeypoint"
6149: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
6150: stepName = "profile3.Relations2d.AddKeypoint"
6151: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
6152: stepName = "profile3.Relations2d.AddFix"
6153: profile3.Relations2d.AddFix(line4)
6154: stepName = "profile3.Relations2d.AddFix"
6155: profile3.Relations2d.AddFix(line6)
6156: stepName = "profile3.Dimensions.Constraint"
6157: profile3.Dimensions.Constraint = False
6158: stepName = "profile3.Dimensions.AddLength"
6159: dimension8 = profile3.Dimensions.AddLength(line4)
6160: stepName = "profile3.Dimensions.AddLength"
6161: dimension9 = profile3.Dimensions.AddLength(line5)
6162: stepName = "profile3.End"
6163: validation10 = profile3.[End](12)
6164: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
6165: stepName = "profile3.Visible"
6166: profile3.Visible = False
6167: stepName = "doc.SetGlobalParameter"
6168: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
6169: stepName = "doc.SetGlobalParameter"
6170: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
6171: stepName = "doc.SetGlobalParameter"
6172: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
6173: stepName = "helpers.BodyVolume"
6174: volume11 = BodyVolume(doc)
6175: stepName = "doc.Models.AddBaseTab"
6176: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
6177: stepName = "helpers.CheckFeature"
6178: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
6179: stepName = "helpers.BodyVolume"
6180: volume12 = BodyVolume(doc)
6181: stepName = "helpers.MultiFlange"
6182: corner13 = MultiFlange(doc, model, "{""edges"":[{""edge"":{""through"":[50,60,2],""dir"":""X""}},{""edge"":{""through"":[100,30,2],""dir"":""Y""}}],""height"":20,""angle"":90,""direction"":""+Z"",""height_datum"":""default"",""bend_position"":""default"",""bend_radius"":1,""corner_relief"":""round"",""corner_relief_size"":4,""corner_gap"":0.5}", 0.002, 0.001, 0.44)
6183: stepName = "helpers.CheckFeature"
6184: CheckFeature(doc, corner13, volume12, "add", "multi-edge flange", False)
            Case "S03b"
6186: stepName = "helpers.BasePlane"
6187: plane1 = BasePlane(doc, "XY")
6188: stepName = "doc.ProfileSets.Add"
6189: ps2 = doc.ProfileSets.Add()
6190: stepName = "ps2.Profiles.Add"
6191: profile3 = ps2.Profiles.Add(plane1)
6192: stepName = "profile3.Lines2d.AddBy2Points"
6193: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
6194: stepName = "profile3.Lines2d.AddBy2Points"
6195: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
6196: stepName = "profile3.Lines2d.AddBy2Points"
6197: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
6198: stepName = "profile3.Lines2d.AddBy2Points"
6199: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
6200: stepName = "profile3.Relations2d.AddKeypoint"
6201: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
6202: stepName = "profile3.Relations2d.AddKeypoint"
6203: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
6204: stepName = "profile3.Relations2d.AddKeypoint"
6205: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
6206: stepName = "profile3.Relations2d.AddKeypoint"
6207: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
6208: stepName = "profile3.Relations2d.AddFix"
6209: profile3.Relations2d.AddFix(line4)
6210: stepName = "profile3.Relations2d.AddFix"
6211: profile3.Relations2d.AddFix(line6)
6212: stepName = "profile3.Dimensions.Constraint"
6213: profile3.Dimensions.Constraint = False
6214: stepName = "profile3.Dimensions.AddLength"
6215: dimension8 = profile3.Dimensions.AddLength(line4)
6216: stepName = "profile3.Dimensions.AddLength"
6217: dimension9 = profile3.Dimensions.AddLength(line5)
6218: stepName = "profile3.End"
6219: validation10 = profile3.[End](12)
6220: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
6221: stepName = "profile3.Visible"
6222: profile3.Visible = False
6223: stepName = "doc.SetGlobalParameter"
6224: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
6225: stepName = "doc.SetGlobalParameter"
6226: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
6227: stepName = "doc.SetGlobalParameter"
6228: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
6229: stepName = "helpers.BodyVolume"
6230: volume11 = BodyVolume(doc)
6231: stepName = "doc.Models.AddBaseTab"
6232: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
6233: stepName = "helpers.CheckFeature"
6234: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
6235: stepName = "helpers.BodyVolume"
6236: volume12 = BodyVolume(doc)
6237: stepName = "helpers.MultiFlange"
6238: corner13 = MultiFlange(doc, model, "{""edges"":[{""edge"":{""through"":[50,60,2],""dir"":""X""}},{""edge"":{""through"":[100,30,2],""dir"":""Y""}}],""height"":20,""angle"":90,""direction"":""+Z"",""height_datum"":""default"",""bend_position"":""default"",""bend_radius"":1,""corner_relief"":""square"",""corner_relief_size"":4,""corner_gap"":0.5}", 0.002, 0.001, 0.44)
6239: stepName = "helpers.CheckFeature"
6240: CheckFeature(doc, corner13, volume12, "add", "multi-edge flange", False)
            Case "S03c"
6242: stepName = "helpers.BasePlane"
6243: plane1 = BasePlane(doc, "XY")
6244: stepName = "doc.ProfileSets.Add"
6245: ps2 = doc.ProfileSets.Add()
6246: stepName = "ps2.Profiles.Add"
6247: profile3 = ps2.Profiles.Add(plane1)
6248: stepName = "profile3.Lines2d.AddBy2Points"
6249: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
6250: stepName = "profile3.Lines2d.AddBy2Points"
6251: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
6252: stepName = "profile3.Lines2d.AddBy2Points"
6253: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
6254: stepName = "profile3.Lines2d.AddBy2Points"
6255: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
6256: stepName = "profile3.Relations2d.AddKeypoint"
6257: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
6258: stepName = "profile3.Relations2d.AddKeypoint"
6259: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
6260: stepName = "profile3.Relations2d.AddKeypoint"
6261: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
6262: stepName = "profile3.Relations2d.AddKeypoint"
6263: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
6264: stepName = "profile3.Relations2d.AddFix"
6265: profile3.Relations2d.AddFix(line4)
6266: stepName = "profile3.Relations2d.AddFix"
6267: profile3.Relations2d.AddFix(line6)
6268: stepName = "profile3.Dimensions.Constraint"
6269: profile3.Dimensions.Constraint = False
6270: stepName = "profile3.Dimensions.AddLength"
6271: dimension8 = profile3.Dimensions.AddLength(line4)
6272: stepName = "profile3.Dimensions.AddLength"
6273: dimension9 = profile3.Dimensions.AddLength(line5)
6274: stepName = "profile3.End"
6275: validation10 = profile3.[End](12)
6276: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
6277: stepName = "profile3.Visible"
6278: profile3.Visible = False
6279: stepName = "doc.SetGlobalParameter"
6280: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
6281: stepName = "doc.SetGlobalParameter"
6282: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
6283: stepName = "doc.SetGlobalParameter"
6284: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
6285: stepName = "helpers.BodyVolume"
6286: volume11 = BodyVolume(doc)
6287: stepName = "doc.Models.AddBaseTab"
6288: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
6289: stepName = "helpers.CheckFeature"
6290: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
6291: stepName = "helpers.BodyVolume"
6292: volume12 = BodyVolume(doc)
6293: stepName = "helpers.MultiFlange"
6294: corner13 = MultiFlange(doc, model, "{""edges"":[{""edge"":{""through"":[50,60,2],""dir"":""X""}},{""edge"":{""through"":[100,30,2],""dir"":""Y""}}],""height"":20,""angle"":90,""direction"":""+Z"",""height_datum"":""default"",""bend_position"":""default"",""bend_radius"":1,""corner_relief"":""tear"",""corner_relief_size"":4,""corner_gap"":0.5}", 0.002, 0.001, 0.44)
6295: stepName = "helpers.CheckFeature"
6296: CheckFeature(doc, corner13, volume12, "add", "multi-edge flange", False)
            Case "S03d"
6298: stepName = "helpers.BasePlane"
6299: plane1 = BasePlane(doc, "XY")
6300: stepName = "doc.ProfileSets.Add"
6301: ps2 = doc.ProfileSets.Add()
6302: stepName = "ps2.Profiles.Add"
6303: profile3 = ps2.Profiles.Add(plane1)
6304: stepName = "profile3.Lines2d.AddBy2Points"
6305: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
6306: stepName = "profile3.Lines2d.AddBy2Points"
6307: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
6308: stepName = "profile3.Lines2d.AddBy2Points"
6309: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
6310: stepName = "profile3.Lines2d.AddBy2Points"
6311: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
6312: stepName = "profile3.Relations2d.AddKeypoint"
6313: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
6314: stepName = "profile3.Relations2d.AddKeypoint"
6315: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
6316: stepName = "profile3.Relations2d.AddKeypoint"
6317: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
6318: stepName = "profile3.Relations2d.AddKeypoint"
6319: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
6320: stepName = "profile3.Relations2d.AddFix"
6321: profile3.Relations2d.AddFix(line4)
6322: stepName = "profile3.Relations2d.AddFix"
6323: profile3.Relations2d.AddFix(line6)
6324: stepName = "profile3.Dimensions.Constraint"
6325: profile3.Dimensions.Constraint = False
6326: stepName = "profile3.Dimensions.AddLength"
6327: dimension8 = profile3.Dimensions.AddLength(line4)
6328: stepName = "profile3.Dimensions.AddLength"
6329: dimension9 = profile3.Dimensions.AddLength(line5)
6330: stepName = "profile3.End"
6331: validation10 = profile3.[End](12)
6332: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
6333: stepName = "profile3.Visible"
6334: profile3.Visible = False
6335: stepName = "doc.SetGlobalParameter"
6336: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
6337: stepName = "doc.SetGlobalParameter"
6338: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
6339: stepName = "doc.SetGlobalParameter"
6340: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
6341: stepName = "helpers.BodyVolume"
6342: volume11 = BodyVolume(doc)
6343: stepName = "doc.Models.AddBaseTab"
6344: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
6345: stepName = "helpers.CheckFeature"
6346: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
6347: stepName = "helpers.BodyVolume"
6348: volume12 = BodyVolume(doc)
6349: stepName = "helpers.MultiFlange"
6350: corner13 = MultiFlange(doc, model, "{""edges"":[{""edge"":{""through"":[50,60,2],""dir"":""X""}},{""edge"":{""through"":[100,30,2],""dir"":""Y""}}],""height"":20,""angle"":90,""direction"":""+Z"",""height_datum"":""default"",""bend_position"":""default"",""bend_radius"":1,""corner_relief"":""round"",""corner_relief_size"":5,""corner_gap"":0.5}", 0.002, 0.001, 0.44)
6351: stepName = "helpers.CheckFeature"
6352: CheckFeature(doc, corner13, volume12, "add", "multi-edge flange", False)
            Case "S03e"
6354: stepName = "helpers.BasePlane"
6355: plane1 = BasePlane(doc, "XY")
6356: stepName = "doc.ProfileSets.Add"
6357: ps2 = doc.ProfileSets.Add()
6358: stepName = "ps2.Profiles.Add"
6359: profile3 = ps2.Profiles.Add(plane1)
6360: stepName = "profile3.Lines2d.AddBy2Points"
6361: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
6362: stepName = "profile3.Lines2d.AddBy2Points"
6363: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
6364: stepName = "profile3.Lines2d.AddBy2Points"
6365: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
6366: stepName = "profile3.Lines2d.AddBy2Points"
6367: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
6368: stepName = "profile3.Relations2d.AddKeypoint"
6369: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
6370: stepName = "profile3.Relations2d.AddKeypoint"
6371: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
6372: stepName = "profile3.Relations2d.AddKeypoint"
6373: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
6374: stepName = "profile3.Relations2d.AddKeypoint"
6375: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
6376: stepName = "profile3.Relations2d.AddFix"
6377: profile3.Relations2d.AddFix(line4)
6378: stepName = "profile3.Relations2d.AddFix"
6379: profile3.Relations2d.AddFix(line6)
6380: stepName = "profile3.Dimensions.Constraint"
6381: profile3.Dimensions.Constraint = False
6382: stepName = "profile3.Dimensions.AddLength"
6383: dimension8 = profile3.Dimensions.AddLength(line4)
6384: stepName = "profile3.Dimensions.AddLength"
6385: dimension9 = profile3.Dimensions.AddLength(line5)
6386: stepName = "profile3.End"
6387: validation10 = profile3.[End](12)
6388: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
6389: stepName = "profile3.Visible"
6390: profile3.Visible = False
6391: stepName = "doc.SetGlobalParameter"
6392: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
6393: stepName = "doc.SetGlobalParameter"
6394: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
6395: stepName = "doc.SetGlobalParameter"
6396: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
6397: stepName = "helpers.BodyVolume"
6398: volume11 = BodyVolume(doc)
6399: stepName = "doc.Models.AddBaseTab"
6400: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
6401: stepName = "helpers.CheckFeature"
6402: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
6403: stepName = "helpers.BodyVolume"
6404: volume12 = BodyVolume(doc)
6405: stepName = "helpers.MultiFlange"
6406: corner13 = MultiFlange(doc, model, "{""edges"":[{""edge"":{""through"":[50,60,2],""dir"":""X""}},{""edge"":{""through"":[100,30,2],""dir"":""Y""}}],""height"":20,""angle"":90,""direction"":""+Z"",""height_datum"":""default"",""bend_position"":""default"",""bend_radius"":1,""corner_relief"":""round"",""corner_relief_size"":4,""corner_gap"":0.8}", 0.002, 0.001, 0.44)
6407: stepName = "helpers.CheckFeature"
6408: CheckFeature(doc, corner13, volume12, "add", "multi-edge flange", False)
            Case "S04a"
6410: stepName = "helpers.BasePlane"
6411: plane1 = BasePlane(doc, "XY")
6412: stepName = "doc.ProfileSets.Add"
6413: ps2 = doc.ProfileSets.Add()
6414: stepName = "ps2.Profiles.Add"
6415: profile3 = ps2.Profiles.Add(plane1)
6416: stepName = "profile3.Lines2d.AddBy2Points"
6417: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
6418: stepName = "profile3.Lines2d.AddBy2Points"
6419: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
6420: stepName = "profile3.Lines2d.AddBy2Points"
6421: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
6422: stepName = "profile3.Lines2d.AddBy2Points"
6423: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
6424: stepName = "profile3.Relations2d.AddKeypoint"
6425: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
6426: stepName = "profile3.Relations2d.AddKeypoint"
6427: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
6428: stepName = "profile3.Relations2d.AddKeypoint"
6429: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
6430: stepName = "profile3.Relations2d.AddKeypoint"
6431: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
6432: stepName = "profile3.Relations2d.AddFix"
6433: profile3.Relations2d.AddFix(line4)
6434: stepName = "profile3.Relations2d.AddFix"
6435: profile3.Relations2d.AddFix(line6)
6436: stepName = "profile3.Dimensions.Constraint"
6437: profile3.Dimensions.Constraint = False
6438: stepName = "profile3.Dimensions.AddLength"
6439: dimension8 = profile3.Dimensions.AddLength(line4)
6440: stepName = "profile3.Dimensions.AddLength"
6441: dimension9 = profile3.Dimensions.AddLength(line5)
6442: stepName = "profile3.End"
6443: validation10 = profile3.[End](12)
6444: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
6445: stepName = "profile3.Visible"
6446: profile3.Visible = False
6447: stepName = "doc.SetGlobalParameter"
6448: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
6449: stepName = "doc.SetGlobalParameter"
6450: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
6451: stepName = "doc.SetGlobalParameter"
6452: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
6453: stepName = "helpers.BodyVolume"
6454: volume11 = BodyVolume(doc)
6455: stepName = "doc.Models.AddBaseTab"
6456: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
6457: stepName = "helpers.CheckFeature"
6458: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
6459: stepName = "helpers.EdgeAt"
6460: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
6461: stepName = "helpers.FlangeDiagnostic"
6462: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
6463: stepName = "helpers.BodyVolume"
6464: volume15 = BodyVolume(doc)
6465: stepName = "model.MultiEdgeFlanges.Add"
6466: array89 = TypedArray("Object", New Object() {edge12})
6467: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array89, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
6468: stepName = "helpers.CheckFeature"
6469: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
6470: stepName = "helpers.BodyVolume"
6471: volume16 = BodyVolume(doc)
6472: stepName = "helpers.MakeHem"
6473: hem17 = MakeHem(doc, model, "single", "-Y", 0.001, 0.008, 0.002, 0.44)
6474: stepName = "helpers.CheckFeature"
6475: CheckFeature(doc, hem17, volume16, "add", "hem", False)
            Case "S04b"
6477: stepName = "helpers.BasePlane"
6478: plane1 = BasePlane(doc, "XY")
6479: stepName = "doc.ProfileSets.Add"
6480: ps2 = doc.ProfileSets.Add()
6481: stepName = "ps2.Profiles.Add"
6482: profile3 = ps2.Profiles.Add(plane1)
6483: stepName = "profile3.Lines2d.AddBy2Points"
6484: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
6485: stepName = "profile3.Lines2d.AddBy2Points"
6486: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
6487: stepName = "profile3.Lines2d.AddBy2Points"
6488: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
6489: stepName = "profile3.Lines2d.AddBy2Points"
6490: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
6491: stepName = "profile3.Relations2d.AddKeypoint"
6492: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
6493: stepName = "profile3.Relations2d.AddKeypoint"
6494: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
6495: stepName = "profile3.Relations2d.AddKeypoint"
6496: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
6497: stepName = "profile3.Relations2d.AddKeypoint"
6498: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
6499: stepName = "profile3.Relations2d.AddFix"
6500: profile3.Relations2d.AddFix(line4)
6501: stepName = "profile3.Relations2d.AddFix"
6502: profile3.Relations2d.AddFix(line6)
6503: stepName = "profile3.Dimensions.Constraint"
6504: profile3.Dimensions.Constraint = False
6505: stepName = "profile3.Dimensions.AddLength"
6506: dimension8 = profile3.Dimensions.AddLength(line4)
6507: stepName = "profile3.Dimensions.AddLength"
6508: dimension9 = profile3.Dimensions.AddLength(line5)
6509: stepName = "profile3.End"
6510: validation10 = profile3.[End](12)
6511: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
6512: stepName = "profile3.Visible"
6513: profile3.Visible = False
6514: stepName = "doc.SetGlobalParameter"
6515: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
6516: stepName = "doc.SetGlobalParameter"
6517: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
6518: stepName = "doc.SetGlobalParameter"
6519: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
6520: stepName = "helpers.BodyVolume"
6521: volume11 = BodyVolume(doc)
6522: stepName = "doc.Models.AddBaseTab"
6523: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
6524: stepName = "helpers.CheckFeature"
6525: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
6526: stepName = "helpers.EdgeAt"
6527: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
6528: stepName = "helpers.FlangeDiagnostic"
6529: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
6530: stepName = "helpers.BodyVolume"
6531: volume15 = BodyVolume(doc)
6532: stepName = "model.MultiEdgeFlanges.Add"
6533: array90 = TypedArray("Object", New Object() {edge12})
6534: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array90, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
6535: stepName = "helpers.CheckFeature"
6536: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
6537: stepName = "helpers.BodyVolume"
6538: volume16 = BodyVolume(doc)
6539: stepName = "helpers.MakeHem"
6540: hem17 = MakeHem(doc, model, "single", "-Y", 0.0015, 0.008, 0.002, 0.44)
6541: stepName = "helpers.CheckFeature"
6542: CheckFeature(doc, hem17, volume16, "add", "hem", False)
            Case "S04c"
6544: stepName = "helpers.BasePlane"
6545: plane1 = BasePlane(doc, "XY")
6546: stepName = "doc.ProfileSets.Add"
6547: ps2 = doc.ProfileSets.Add()
6548: stepName = "ps2.Profiles.Add"
6549: profile3 = ps2.Profiles.Add(plane1)
6550: stepName = "profile3.Lines2d.AddBy2Points"
6551: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
6552: stepName = "profile3.Lines2d.AddBy2Points"
6553: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
6554: stepName = "profile3.Lines2d.AddBy2Points"
6555: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
6556: stepName = "profile3.Lines2d.AddBy2Points"
6557: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
6558: stepName = "profile3.Relations2d.AddKeypoint"
6559: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
6560: stepName = "profile3.Relations2d.AddKeypoint"
6561: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
6562: stepName = "profile3.Relations2d.AddKeypoint"
6563: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
6564: stepName = "profile3.Relations2d.AddKeypoint"
6565: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
6566: stepName = "profile3.Relations2d.AddFix"
6567: profile3.Relations2d.AddFix(line4)
6568: stepName = "profile3.Relations2d.AddFix"
6569: profile3.Relations2d.AddFix(line6)
6570: stepName = "profile3.Dimensions.Constraint"
6571: profile3.Dimensions.Constraint = False
6572: stepName = "profile3.Dimensions.AddLength"
6573: dimension8 = profile3.Dimensions.AddLength(line4)
6574: stepName = "profile3.Dimensions.AddLength"
6575: dimension9 = profile3.Dimensions.AddLength(line5)
6576: stepName = "profile3.End"
6577: validation10 = profile3.[End](12)
6578: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
6579: stepName = "profile3.Visible"
6580: profile3.Visible = False
6581: stepName = "doc.SetGlobalParameter"
6582: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
6583: stepName = "doc.SetGlobalParameter"
6584: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
6585: stepName = "doc.SetGlobalParameter"
6586: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
6587: stepName = "helpers.BodyVolume"
6588: volume11 = BodyVolume(doc)
6589: stepName = "doc.Models.AddBaseTab"
6590: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
6591: stepName = "helpers.CheckFeature"
6592: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
6593: stepName = "helpers.EdgeAt"
6594: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
6595: stepName = "helpers.FlangeDiagnostic"
6596: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
6597: stepName = "helpers.BodyVolume"
6598: volume15 = BodyVolume(doc)
6599: stepName = "model.MultiEdgeFlanges.Add"
6600: array91 = TypedArray("Object", New Object() {edge12})
6601: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array91, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
6602: stepName = "helpers.CheckFeature"
6603: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
6604: stepName = "helpers.BodyVolume"
6605: volume16 = BodyVolume(doc)
6606: stepName = "helpers.MakeHem"
6607: hem17 = MakeHem(doc, model, "double", "-Y", -1.0, -1.0, 0.002, 0.44)
6608: stepName = "helpers.CheckFeature"
6609: CheckFeature(doc, hem17, volume16, "add", "hem", False)
            Case "S04d"
6611: stepName = "helpers.BasePlane"
6612: plane1 = BasePlane(doc, "XY")
6613: stepName = "doc.ProfileSets.Add"
6614: ps2 = doc.ProfileSets.Add()
6615: stepName = "ps2.Profiles.Add"
6616: profile3 = ps2.Profiles.Add(plane1)
6617: stepName = "profile3.Lines2d.AddBy2Points"
6618: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
6619: stepName = "profile3.Lines2d.AddBy2Points"
6620: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
6621: stepName = "profile3.Lines2d.AddBy2Points"
6622: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
6623: stepName = "profile3.Lines2d.AddBy2Points"
6624: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
6625: stepName = "profile3.Relations2d.AddKeypoint"
6626: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
6627: stepName = "profile3.Relations2d.AddKeypoint"
6628: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
6629: stepName = "profile3.Relations2d.AddKeypoint"
6630: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
6631: stepName = "profile3.Relations2d.AddKeypoint"
6632: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
6633: stepName = "profile3.Relations2d.AddFix"
6634: profile3.Relations2d.AddFix(line4)
6635: stepName = "profile3.Relations2d.AddFix"
6636: profile3.Relations2d.AddFix(line6)
6637: stepName = "profile3.Dimensions.Constraint"
6638: profile3.Dimensions.Constraint = False
6639: stepName = "profile3.Dimensions.AddLength"
6640: dimension8 = profile3.Dimensions.AddLength(line4)
6641: stepName = "profile3.Dimensions.AddLength"
6642: dimension9 = profile3.Dimensions.AddLength(line5)
6643: stepName = "profile3.End"
6644: validation10 = profile3.[End](12)
6645: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
6646: stepName = "profile3.Visible"
6647: profile3.Visible = False
6648: stepName = "doc.SetGlobalParameter"
6649: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
6650: stepName = "doc.SetGlobalParameter"
6651: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
6652: stepName = "doc.SetGlobalParameter"
6653: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
6654: stepName = "helpers.BodyVolume"
6655: volume11 = BodyVolume(doc)
6656: stepName = "doc.Models.AddBaseTab"
6657: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
6658: stepName = "helpers.CheckFeature"
6659: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
6660: stepName = "helpers.EdgeAt"
6661: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
6662: stepName = "helpers.FlangeDiagnostic"
6663: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
6664: stepName = "helpers.BodyVolume"
6665: volume15 = BodyVolume(doc)
6666: stepName = "model.MultiEdgeFlanges.Add"
6667: array92 = TypedArray("Object", New Object() {edge12})
6668: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array92, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
6669: stepName = "helpers.CheckFeature"
6670: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
6671: stepName = "helpers.BodyVolume"
6672: volume16 = BodyVolume(doc)
6673: stepName = "helpers.MakeHem"
6674: hem17 = MakeHem(doc, model, "teardrop", "-Y", -1.0, -1.0, 0.002, 0.44)
6675: stepName = "helpers.CheckFeature"
6676: CheckFeature(doc, hem17, volume16, "add", "hem", False)
            Case "S04e"
6678: stepName = "helpers.BasePlane"
6679: plane1 = BasePlane(doc, "XY")
6680: stepName = "doc.ProfileSets.Add"
6681: ps2 = doc.ProfileSets.Add()
6682: stepName = "ps2.Profiles.Add"
6683: profile3 = ps2.Profiles.Add(plane1)
6684: stepName = "profile3.Lines2d.AddBy2Points"
6685: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
6686: stepName = "profile3.Lines2d.AddBy2Points"
6687: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
6688: stepName = "profile3.Lines2d.AddBy2Points"
6689: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
6690: stepName = "profile3.Lines2d.AddBy2Points"
6691: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
6692: stepName = "profile3.Relations2d.AddKeypoint"
6693: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
6694: stepName = "profile3.Relations2d.AddKeypoint"
6695: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
6696: stepName = "profile3.Relations2d.AddKeypoint"
6697: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
6698: stepName = "profile3.Relations2d.AddKeypoint"
6699: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
6700: stepName = "profile3.Relations2d.AddFix"
6701: profile3.Relations2d.AddFix(line4)
6702: stepName = "profile3.Relations2d.AddFix"
6703: profile3.Relations2d.AddFix(line6)
6704: stepName = "profile3.Dimensions.Constraint"
6705: profile3.Dimensions.Constraint = False
6706: stepName = "profile3.Dimensions.AddLength"
6707: dimension8 = profile3.Dimensions.AddLength(line4)
6708: stepName = "profile3.Dimensions.AddLength"
6709: dimension9 = profile3.Dimensions.AddLength(line5)
6710: stepName = "profile3.End"
6711: validation10 = profile3.[End](12)
6712: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
6713: stepName = "profile3.Visible"
6714: profile3.Visible = False
6715: stepName = "doc.SetGlobalParameter"
6716: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
6717: stepName = "doc.SetGlobalParameter"
6718: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
6719: stepName = "doc.SetGlobalParameter"
6720: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
6721: stepName = "helpers.BodyVolume"
6722: volume11 = BodyVolume(doc)
6723: stepName = "doc.Models.AddBaseTab"
6724: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
6725: stepName = "helpers.CheckFeature"
6726: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
6727: stepName = "helpers.EdgeAt"
6728: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
6729: stepName = "helpers.FlangeDiagnostic"
6730: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
6731: stepName = "helpers.BodyVolume"
6732: volume15 = BodyVolume(doc)
6733: stepName = "model.MultiEdgeFlanges.Add"
6734: array93 = TypedArray("Object", New Object() {edge12})
6735: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array93, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
6736: stepName = "helpers.CheckFeature"
6737: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
6738: stepName = "helpers.BodyVolume"
6739: volume16 = BodyVolume(doc)
6740: stepName = "helpers.MakeHem"
6741: hem17 = MakeHem(doc, model, "rolled", "-Y", -1.0, -1.0, 0.002, 0.44)
6742: stepName = "helpers.CheckFeature"
6743: CheckFeature(doc, hem17, volume16, "add", "hem", False)
            Case "S04f"
6745: stepName = "helpers.BasePlane"
6746: plane1 = BasePlane(doc, "XY")
6747: stepName = "doc.ProfileSets.Add"
6748: ps2 = doc.ProfileSets.Add()
6749: stepName = "ps2.Profiles.Add"
6750: profile3 = ps2.Profiles.Add(plane1)
6751: stepName = "profile3.Lines2d.AddBy2Points"
6752: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
6753: stepName = "profile3.Lines2d.AddBy2Points"
6754: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
6755: stepName = "profile3.Lines2d.AddBy2Points"
6756: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
6757: stepName = "profile3.Lines2d.AddBy2Points"
6758: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
6759: stepName = "profile3.Relations2d.AddKeypoint"
6760: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
6761: stepName = "profile3.Relations2d.AddKeypoint"
6762: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
6763: stepName = "profile3.Relations2d.AddKeypoint"
6764: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
6765: stepName = "profile3.Relations2d.AddKeypoint"
6766: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
6767: stepName = "profile3.Relations2d.AddFix"
6768: profile3.Relations2d.AddFix(line4)
6769: stepName = "profile3.Relations2d.AddFix"
6770: profile3.Relations2d.AddFix(line6)
6771: stepName = "profile3.Dimensions.Constraint"
6772: profile3.Dimensions.Constraint = False
6773: stepName = "profile3.Dimensions.AddLength"
6774: dimension8 = profile3.Dimensions.AddLength(line4)
6775: stepName = "profile3.Dimensions.AddLength"
6776: dimension9 = profile3.Dimensions.AddLength(line5)
6777: stepName = "profile3.End"
6778: validation10 = profile3.[End](12)
6779: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
6780: stepName = "profile3.Visible"
6781: profile3.Visible = False
6782: stepName = "doc.SetGlobalParameter"
6783: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
6784: stepName = "doc.SetGlobalParameter"
6785: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
6786: stepName = "doc.SetGlobalParameter"
6787: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
6788: stepName = "helpers.BodyVolume"
6789: volume11 = BodyVolume(doc)
6790: stepName = "doc.Models.AddBaseTab"
6791: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
6792: stepName = "helpers.CheckFeature"
6793: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
6794: stepName = "helpers.EdgeAt"
6795: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
6796: stepName = "helpers.FlangeDiagnostic"
6797: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
6798: stepName = "helpers.BodyVolume"
6799: volume15 = BodyVolume(doc)
6800: stepName = "model.MultiEdgeFlanges.Add"
6801: array94 = TypedArray("Object", New Object() {edge12})
6802: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array94, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
6803: stepName = "helpers.CheckFeature"
6804: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
6805: stepName = "helpers.BodyVolume"
6806: volume16 = BodyVolume(doc)
6807: stepName = "helpers.MakeHem"
6808: hem17 = MakeHem(doc, model, "single", "+Y", 0.001, 0.008, 0.002, 0.44)
6809: stepName = "helpers.CheckFeature"
6810: CheckFeature(doc, hem17, volume16, "add", "hem", False)
            Case "S04g"
6812: stepName = "helpers.BasePlane"
6813: plane1 = BasePlane(doc, "XY")
6814: stepName = "doc.ProfileSets.Add"
6815: ps2 = doc.ProfileSets.Add()
6816: stepName = "ps2.Profiles.Add"
6817: profile3 = ps2.Profiles.Add(plane1)
6818: stepName = "profile3.Lines2d.AddBy2Points"
6819: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
6820: stepName = "profile3.Lines2d.AddBy2Points"
6821: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
6822: stepName = "profile3.Lines2d.AddBy2Points"
6823: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
6824: stepName = "profile3.Lines2d.AddBy2Points"
6825: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
6826: stepName = "profile3.Relations2d.AddKeypoint"
6827: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
6828: stepName = "profile3.Relations2d.AddKeypoint"
6829: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
6830: stepName = "profile3.Relations2d.AddKeypoint"
6831: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
6832: stepName = "profile3.Relations2d.AddKeypoint"
6833: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
6834: stepName = "profile3.Relations2d.AddFix"
6835: profile3.Relations2d.AddFix(line4)
6836: stepName = "profile3.Relations2d.AddFix"
6837: profile3.Relations2d.AddFix(line6)
6838: stepName = "profile3.Dimensions.Constraint"
6839: profile3.Dimensions.Constraint = False
6840: stepName = "profile3.Dimensions.AddLength"
6841: dimension8 = profile3.Dimensions.AddLength(line4)
6842: stepName = "profile3.Dimensions.AddLength"
6843: dimension9 = profile3.Dimensions.AddLength(line5)
6844: stepName = "profile3.End"
6845: validation10 = profile3.[End](12)
6846: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
6847: stepName = "profile3.Visible"
6848: profile3.Visible = False
6849: stepName = "doc.SetGlobalParameter"
6850: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
6851: stepName = "doc.SetGlobalParameter"
6852: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
6853: stepName = "doc.SetGlobalParameter"
6854: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
6855: stepName = "helpers.BodyVolume"
6856: volume11 = BodyVolume(doc)
6857: stepName = "doc.Models.AddBaseTab"
6858: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
6859: stepName = "helpers.CheckFeature"
6860: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
6861: stepName = "helpers.EdgeAt"
6862: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
6863: stepName = "helpers.FlangeDiagnostic"
6864: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
6865: stepName = "helpers.BodyVolume"
6866: volume15 = BodyVolume(doc)
6867: stepName = "model.MultiEdgeFlanges.Add"
6868: array95 = TypedArray("Object", New Object() {edge12})
6869: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array95, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
6870: stepName = "helpers.CheckFeature"
6871: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
6872: stepName = "helpers.BodyVolume"
6873: volume16 = BodyVolume(doc)
6874: stepName = "helpers.MakeHem"
6875: hem17 = MakeHem(doc, model, "single", "-Y", 0.001, 0.012, 0.002, 0.44)
6876: stepName = "helpers.CheckFeature"
6877: CheckFeature(doc, hem17, volume16, "add", "hem", False)
            Case "S05a"
6879: stepName = "helpers.BasePlane"
6880: plane1 = BasePlane(doc, "XY")
6881: stepName = "doc.ProfileSets.Add"
6882: ps2 = doc.ProfileSets.Add()
6883: stepName = "ps2.Profiles.Add"
6884: profile3 = ps2.Profiles.Add(plane1)
6885: stepName = "profile3.Lines2d.AddBy2Points"
6886: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
6887: stepName = "profile3.Lines2d.AddBy2Points"
6888: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
6889: stepName = "profile3.Lines2d.AddBy2Points"
6890: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
6891: stepName = "profile3.Lines2d.AddBy2Points"
6892: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
6893: stepName = "profile3.Relations2d.AddKeypoint"
6894: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
6895: stepName = "profile3.Relations2d.AddKeypoint"
6896: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
6897: stepName = "profile3.Relations2d.AddKeypoint"
6898: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
6899: stepName = "profile3.Relations2d.AddKeypoint"
6900: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
6901: stepName = "profile3.Relations2d.AddFix"
6902: profile3.Relations2d.AddFix(line4)
6903: stepName = "profile3.Relations2d.AddFix"
6904: profile3.Relations2d.AddFix(line6)
6905: stepName = "profile3.Dimensions.Constraint"
6906: profile3.Dimensions.Constraint = False
6907: stepName = "profile3.Dimensions.AddLength"
6908: dimension8 = profile3.Dimensions.AddLength(line4)
6909: stepName = "profile3.Dimensions.AddLength"
6910: dimension9 = profile3.Dimensions.AddLength(line5)
6911: stepName = "profile3.End"
6912: validation10 = profile3.[End](12)
6913: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
6914: stepName = "profile3.Visible"
6915: profile3.Visible = False
6916: stepName = "doc.SetGlobalParameter"
6917: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
6918: stepName = "doc.SetGlobalParameter"
6919: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
6920: stepName = "doc.SetGlobalParameter"
6921: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
6922: stepName = "helpers.BodyVolume"
6923: volume11 = BodyVolume(doc)
6924: stepName = "doc.Models.AddBaseTab"
6925: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
6926: stepName = "helpers.CheckFeature"
6927: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
6928: stepName = "helpers.BodyVolume"
6929: volume12 = BodyVolume(doc)
6930: stepName = "helpers.MultiFlange"
6931: corner13 = MultiFlange(doc, model, "{""edges"":[{""edge"":{""through"":[50,60,2],""dir"":""X""}},{""edge"":{""through"":[100,30,2],""dir"":""Y""}}],""height"":20,""angle"":90,""direction"":""+Z"",""height_datum"":""default"",""bend_position"":""default"",""bend_radius"":1,""corner_relief"":""round"",""corner_relief_size"":4,""corner_gap"":0.5}", 0.002, 0.001, 0.44)
6932: stepName = "helpers.CheckFeature"
6933: CheckFeature(doc, corner13, volume12, "add", "multi-edge flange", False)
6934: stepName = "helpers.MakeFlatPattern"
6935: MakeFlatPattern(doc, model)
            Case "S06a"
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
6986: stepName = "helpers.EdgeAt"
6987: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
6988: stepName = "helpers.FlangeDiagnostic"
6989: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
6990: stepName = "helpers.BodyVolume"
6991: volume15 = BodyVolume(doc)
6992: stepName = "model.MultiEdgeFlanges.Add"
6993: array96 = TypedArray("Object", New Object() {edge12})
6994: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array96, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), ApiConstant("FlangeFeatureConstants", "seFlangeBendReliefRound"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
6995: stepName = "helpers.CheckFeature"
6996: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
6997: stepName = "helpers.FlangeRelief"
6998: FlangeRelief(flange14, "round", 0.003, -1.0)
            Case "S06b"
7000: stepName = "helpers.BasePlane"
7001: plane1 = BasePlane(doc, "XY")
7002: stepName = "doc.ProfileSets.Add"
7003: ps2 = doc.ProfileSets.Add()
7004: stepName = "ps2.Profiles.Add"
7005: profile3 = ps2.Profiles.Add(plane1)
7006: stepName = "profile3.Lines2d.AddBy2Points"
7007: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
7008: stepName = "profile3.Lines2d.AddBy2Points"
7009: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
7010: stepName = "profile3.Lines2d.AddBy2Points"
7011: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
7012: stepName = "profile3.Lines2d.AddBy2Points"
7013: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
7014: stepName = "profile3.Relations2d.AddKeypoint"
7015: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
7016: stepName = "profile3.Relations2d.AddKeypoint"
7017: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
7018: stepName = "profile3.Relations2d.AddKeypoint"
7019: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
7020: stepName = "profile3.Relations2d.AddKeypoint"
7021: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
7022: stepName = "profile3.Relations2d.AddFix"
7023: profile3.Relations2d.AddFix(line4)
7024: stepName = "profile3.Relations2d.AddFix"
7025: profile3.Relations2d.AddFix(line6)
7026: stepName = "profile3.Dimensions.Constraint"
7027: profile3.Dimensions.Constraint = False
7028: stepName = "profile3.Dimensions.AddLength"
7029: dimension8 = profile3.Dimensions.AddLength(line4)
7030: stepName = "profile3.Dimensions.AddLength"
7031: dimension9 = profile3.Dimensions.AddLength(line5)
7032: stepName = "profile3.End"
7033: validation10 = profile3.[End](12)
7034: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
7035: stepName = "profile3.Visible"
7036: profile3.Visible = False
7037: stepName = "doc.SetGlobalParameter"
7038: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
7039: stepName = "doc.SetGlobalParameter"
7040: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
7041: stepName = "doc.SetGlobalParameter"
7042: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
7043: stepName = "helpers.BodyVolume"
7044: volume11 = BodyVolume(doc)
7045: stepName = "doc.Models.AddBaseTab"
7046: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
7047: stepName = "helpers.CheckFeature"
7048: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
7049: stepName = "helpers.EdgeAt"
7050: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
7051: stepName = "helpers.FlangeDiagnostic"
7052: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
7053: stepName = "helpers.BodyVolume"
7054: volume15 = BodyVolume(doc)
7055: stepName = "model.MultiEdgeFlanges.Add"
7056: array97 = TypedArray("Object", New Object() {edge12})
7057: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array97, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
7058: stepName = "helpers.CheckFeature"
7059: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
7060: stepName = "helpers.FlangeRelief"
7061: FlangeRelief(flange14, "straight", 0.003, -1.0)
            Case "S06c"
7063: stepName = "helpers.BasePlane"
7064: plane1 = BasePlane(doc, "XY")
7065: stepName = "doc.ProfileSets.Add"
7066: ps2 = doc.ProfileSets.Add()
7067: stepName = "ps2.Profiles.Add"
7068: profile3 = ps2.Profiles.Add(plane1)
7069: stepName = "profile3.Lines2d.AddBy2Points"
7070: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
7071: stepName = "profile3.Lines2d.AddBy2Points"
7072: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
7073: stepName = "profile3.Lines2d.AddBy2Points"
7074: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
7075: stepName = "profile3.Lines2d.AddBy2Points"
7076: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
7077: stepName = "profile3.Relations2d.AddKeypoint"
7078: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
7079: stepName = "profile3.Relations2d.AddKeypoint"
7080: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
7081: stepName = "profile3.Relations2d.AddKeypoint"
7082: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
7083: stepName = "profile3.Relations2d.AddKeypoint"
7084: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
7085: stepName = "profile3.Relations2d.AddFix"
7086: profile3.Relations2d.AddFix(line4)
7087: stepName = "profile3.Relations2d.AddFix"
7088: profile3.Relations2d.AddFix(line6)
7089: stepName = "profile3.Dimensions.Constraint"
7090: profile3.Dimensions.Constraint = False
7091: stepName = "profile3.Dimensions.AddLength"
7092: dimension8 = profile3.Dimensions.AddLength(line4)
7093: stepName = "profile3.Dimensions.AddLength"
7094: dimension9 = profile3.Dimensions.AddLength(line5)
7095: stepName = "profile3.End"
7096: validation10 = profile3.[End](12)
7097: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
7098: stepName = "profile3.Visible"
7099: profile3.Visible = False
7100: stepName = "doc.SetGlobalParameter"
7101: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
7102: stepName = "doc.SetGlobalParameter"
7103: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
7104: stepName = "doc.SetGlobalParameter"
7105: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
7106: stepName = "helpers.BodyVolume"
7107: volume11 = BodyVolume(doc)
7108: stepName = "doc.Models.AddBaseTab"
7109: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
7110: stepName = "helpers.CheckFeature"
7111: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
7112: stepName = "helpers.EdgeAt"
7113: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
7114: stepName = "helpers.FlangeDiagnostic"
7115: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
7116: stepName = "helpers.BodyVolume"
7117: volume15 = BodyVolume(doc)
7118: stepName = "model.MultiEdgeFlanges.Add"
7119: array98 = TypedArray("Object", New Object() {edge12})
7120: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array98, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
7121: stepName = "helpers.CheckFeature"
7122: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
7123: stepName = "helpers.FlangeRelief"
7124: FlangeRelief(flange14, "default", 0.003, -1.0)
            Case "S06d"
7126: stepName = "helpers.BasePlane"
7127: plane1 = BasePlane(doc, "XY")
7128: stepName = "doc.ProfileSets.Add"
7129: ps2 = doc.ProfileSets.Add()
7130: stepName = "ps2.Profiles.Add"
7131: profile3 = ps2.Profiles.Add(plane1)
7132: stepName = "profile3.Lines2d.AddBy2Points"
7133: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
7134: stepName = "profile3.Lines2d.AddBy2Points"
7135: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
7136: stepName = "profile3.Lines2d.AddBy2Points"
7137: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
7138: stepName = "profile3.Lines2d.AddBy2Points"
7139: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
7140: stepName = "profile3.Relations2d.AddKeypoint"
7141: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
7142: stepName = "profile3.Relations2d.AddKeypoint"
7143: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
7144: stepName = "profile3.Relations2d.AddKeypoint"
7145: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
7146: stepName = "profile3.Relations2d.AddKeypoint"
7147: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
7148: stepName = "profile3.Relations2d.AddFix"
7149: profile3.Relations2d.AddFix(line4)
7150: stepName = "profile3.Relations2d.AddFix"
7151: profile3.Relations2d.AddFix(line6)
7152: stepName = "profile3.Dimensions.Constraint"
7153: profile3.Dimensions.Constraint = False
7154: stepName = "profile3.Dimensions.AddLength"
7155: dimension8 = profile3.Dimensions.AddLength(line4)
7156: stepName = "profile3.Dimensions.AddLength"
7157: dimension9 = profile3.Dimensions.AddLength(line5)
7158: stepName = "profile3.End"
7159: validation10 = profile3.[End](12)
7160: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
7161: stepName = "profile3.Visible"
7162: profile3.Visible = False
7163: stepName = "doc.SetGlobalParameter"
7164: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
7165: stepName = "doc.SetGlobalParameter"
7166: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
7167: stepName = "doc.SetGlobalParameter"
7168: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
7169: stepName = "helpers.BodyVolume"
7170: volume11 = BodyVolume(doc)
7171: stepName = "doc.Models.AddBaseTab"
7172: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
7173: stepName = "helpers.CheckFeature"
7174: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
7175: stepName = "helpers.EdgeAt"
7176: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
7177: stepName = "helpers.FlangeDiagnostic"
7178: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
7179: stepName = "helpers.BodyVolume"
7180: volume15 = BodyVolume(doc)
7181: stepName = "model.MultiEdgeFlanges.Add"
7182: array99 = TypedArray("Object", New Object() {edge12})
7183: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array99, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), ApiConstant("FlangeFeatureConstants", "seFlangeBendReliefRound"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
7184: stepName = "helpers.CheckFeature"
7185: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
7186: stepName = "helpers.FlangeRelief"
7187: FlangeRelief(flange14, "round", -1.0, -1.0)
            Case "S07a"
7189: stepName = "helpers.BasePlane"
7190: plane1 = BasePlane(doc, "XY")
7191: stepName = "doc.ProfileSets.Add"
7192: ps2 = doc.ProfileSets.Add()
7193: stepName = "ps2.Profiles.Add"
7194: profile3 = ps2.Profiles.Add(plane1)
7195: stepName = "profile3.Lines2d.AddBy2Points"
7196: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
7197: stepName = "profile3.Lines2d.AddBy2Points"
7198: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
7199: stepName = "profile3.Lines2d.AddBy2Points"
7200: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
7201: stepName = "profile3.Lines2d.AddBy2Points"
7202: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
7203: stepName = "profile3.Relations2d.AddKeypoint"
7204: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
7205: stepName = "profile3.Relations2d.AddKeypoint"
7206: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
7207: stepName = "profile3.Relations2d.AddKeypoint"
7208: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
7209: stepName = "profile3.Relations2d.AddKeypoint"
7210: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
7211: stepName = "profile3.Relations2d.AddFix"
7212: profile3.Relations2d.AddFix(line4)
7213: stepName = "profile3.Relations2d.AddFix"
7214: profile3.Relations2d.AddFix(line6)
7215: stepName = "profile3.Dimensions.Constraint"
7216: profile3.Dimensions.Constraint = False
7217: stepName = "profile3.Dimensions.AddLength"
7218: dimension8 = profile3.Dimensions.AddLength(line4)
7219: stepName = "profile3.Dimensions.AddLength"
7220: dimension9 = profile3.Dimensions.AddLength(line5)
7221: stepName = "profile3.End"
7222: validation10 = profile3.[End](12)
7223: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
7224: stepName = "profile3.Visible"
7225: profile3.Visible = False
7226: stepName = "doc.SetGlobalParameter"
7227: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
7228: stepName = "doc.SetGlobalParameter"
7229: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
7230: stepName = "doc.SetGlobalParameter"
7231: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
7232: stepName = "helpers.BodyVolume"
7233: volume11 = BodyVolume(doc)
7234: stepName = "doc.Models.AddBaseTab"
7235: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
7236: stepName = "helpers.CheckFeature"
7237: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
7238: stepName = "helpers.EdgeAt"
7239: edge12 = EdgeAt(model, 0.1, 0.06, 0.001, 2)
7240: stepName = "helpers.BodyVolume"
7241: volume14 = BodyVolume(doc)
7242: stepName = "model.Rounds.Add"
7243: array100 = TypedArray("Edge", New Object() {edge12})
7244: array101 = TypedArray("Double", New Object() {0.003})
7245: round13 = model.Rounds.Add(1, array100, array101)
7246: stepName = "helpers.CheckFeature"
7247: CheckFeature(doc, round13, volume14, "change", "model.Rounds.Add", False)
            Case "S07b"
7249: stepName = "helpers.BasePlane"
7250: plane1 = BasePlane(doc, "XY")
7251: stepName = "doc.ProfileSets.Add"
7252: ps2 = doc.ProfileSets.Add()
7253: stepName = "ps2.Profiles.Add"
7254: profile3 = ps2.Profiles.Add(plane1)
7255: stepName = "profile3.Lines2d.AddBy2Points"
7256: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
7257: stepName = "profile3.Lines2d.AddBy2Points"
7258: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
7259: stepName = "profile3.Lines2d.AddBy2Points"
7260: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
7261: stepName = "profile3.Lines2d.AddBy2Points"
7262: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
7263: stepName = "profile3.Relations2d.AddKeypoint"
7264: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
7265: stepName = "profile3.Relations2d.AddKeypoint"
7266: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
7267: stepName = "profile3.Relations2d.AddKeypoint"
7268: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
7269: stepName = "profile3.Relations2d.AddKeypoint"
7270: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
7271: stepName = "profile3.Relations2d.AddFix"
7272: profile3.Relations2d.AddFix(line4)
7273: stepName = "profile3.Relations2d.AddFix"
7274: profile3.Relations2d.AddFix(line6)
7275: stepName = "profile3.Dimensions.Constraint"
7276: profile3.Dimensions.Constraint = False
7277: stepName = "profile3.Dimensions.AddLength"
7278: dimension8 = profile3.Dimensions.AddLength(line4)
7279: stepName = "profile3.Dimensions.AddLength"
7280: dimension9 = profile3.Dimensions.AddLength(line5)
7281: stepName = "profile3.End"
7282: validation10 = profile3.[End](12)
7283: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
7284: stepName = "profile3.Visible"
7285: profile3.Visible = False
7286: stepName = "doc.SetGlobalParameter"
7287: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
7288: stepName = "doc.SetGlobalParameter"
7289: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
7290: stepName = "doc.SetGlobalParameter"
7291: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
7292: stepName = "helpers.BodyVolume"
7293: volume11 = BodyVolume(doc)
7294: stepName = "doc.Models.AddBaseTab"
7295: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
7296: stepName = "helpers.CheckFeature"
7297: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
7298: stepName = "helpers.EdgeAt"
7299: edge12 = EdgeAt(model, 0.1, 0.06, 0.001, 2)
7300: stepName = "helpers.BodyVolume"
7301: volume14 = BodyVolume(doc)
7302: stepName = "model.Rounds.Add"
7303: array102 = TypedArray("Edge", New Object() {edge12})
7304: array103 = TypedArray("Double", New Object() {0.005})
7305: round13 = model.Rounds.Add(1, array102, array103)
7306: stepName = "helpers.CheckFeature"
7307: CheckFeature(doc, round13, volume14, "change", "model.Rounds.Add", False)
            Case "S07c"
7309: stepName = "helpers.BasePlane"
7310: plane1 = BasePlane(doc, "XY")
7311: stepName = "doc.ProfileSets.Add"
7312: ps2 = doc.ProfileSets.Add()
7313: stepName = "ps2.Profiles.Add"
7314: profile3 = ps2.Profiles.Add(plane1)
7315: stepName = "profile3.Lines2d.AddBy2Points"
7316: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
7317: stepName = "profile3.Lines2d.AddBy2Points"
7318: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
7319: stepName = "profile3.Lines2d.AddBy2Points"
7320: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
7321: stepName = "profile3.Lines2d.AddBy2Points"
7322: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
7323: stepName = "profile3.Relations2d.AddKeypoint"
7324: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
7325: stepName = "profile3.Relations2d.AddKeypoint"
7326: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
7327: stepName = "profile3.Relations2d.AddKeypoint"
7328: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
7329: stepName = "profile3.Relations2d.AddKeypoint"
7330: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
7331: stepName = "profile3.Relations2d.AddFix"
7332: profile3.Relations2d.AddFix(line4)
7333: stepName = "profile3.Relations2d.AddFix"
7334: profile3.Relations2d.AddFix(line6)
7335: stepName = "profile3.Dimensions.Constraint"
7336: profile3.Dimensions.Constraint = False
7337: stepName = "profile3.Dimensions.AddLength"
7338: dimension8 = profile3.Dimensions.AddLength(line4)
7339: stepName = "profile3.Dimensions.AddLength"
7340: dimension9 = profile3.Dimensions.AddLength(line5)
7341: stepName = "profile3.End"
7342: validation10 = profile3.[End](12)
7343: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
7344: stepName = "profile3.Visible"
7345: profile3.Visible = False
7346: stepName = "doc.SetGlobalParameter"
7347: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
7348: stepName = "doc.SetGlobalParameter"
7349: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
7350: stepName = "doc.SetGlobalParameter"
7351: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
7352: stepName = "helpers.BodyVolume"
7353: volume11 = BodyVolume(doc)
7354: stepName = "doc.Models.AddBaseTab"
7355: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
7356: stepName = "helpers.CheckFeature"
7357: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
7358: stepName = "helpers.EdgeAt"
7359: edge12 = EdgeAt(model, 0.0, 0.0, 0.001, 2)
7360: stepName = "helpers.EdgeAt"
7361: edge13 = EdgeAt(model, 0.1, 0.0, 0.001, 2)
7362: stepName = "helpers.EdgeAt"
7363: edge14 = EdgeAt(model, 0.1, 0.06, 0.001, 2)
7364: stepName = "helpers.EdgeAt"
7365: edge15 = EdgeAt(model, 0.0, 0.06, 0.001, 2)
7366: stepName = "helpers.BodyVolume"
7367: volume17 = BodyVolume(doc)
7368: stepName = "model.Rounds.Add"
7369: array104 = TypedArray("Edge", New Object() {edge12, edge13, edge14, edge15})
7370: array105 = TypedArray("Double", New Object() {0.003, 0.003, 0.003, 0.003})
7371: round16 = model.Rounds.Add(4, array104, array105)
7372: stepName = "helpers.CheckFeature"
7373: CheckFeature(doc, round16, volume17, "change", "model.Rounds.Add", False)
            Case "S13a"
7375: stepName = "helpers.BasePlane"
7376: plane1 = BasePlane(doc, "XY")
7377: stepName = "doc.ProfileSets.Add"
7378: ps2 = doc.ProfileSets.Add()
7379: stepName = "ps2.Profiles.Add"
7380: profile3 = ps2.Profiles.Add(plane1)
7381: stepName = "profile3.Lines2d.AddBy2Points"
7382: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
7383: stepName = "profile3.Lines2d.AddBy2Points"
7384: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
7385: stepName = "profile3.Lines2d.AddBy2Points"
7386: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
7387: stepName = "profile3.Lines2d.AddBy2Points"
7388: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
7389: stepName = "profile3.Relations2d.AddKeypoint"
7390: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
7391: stepName = "profile3.Relations2d.AddKeypoint"
7392: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
7393: stepName = "profile3.Relations2d.AddKeypoint"
7394: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
7395: stepName = "profile3.Relations2d.AddKeypoint"
7396: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
7397: stepName = "profile3.Relations2d.AddFix"
7398: profile3.Relations2d.AddFix(line4)
7399: stepName = "profile3.Relations2d.AddFix"
7400: profile3.Relations2d.AddFix(line6)
7401: stepName = "profile3.Dimensions.Constraint"
7402: profile3.Dimensions.Constraint = False
7403: stepName = "profile3.Dimensions.AddLength"
7404: dimension8 = profile3.Dimensions.AddLength(line4)
7405: stepName = "profile3.Dimensions.AddLength"
7406: dimension9 = profile3.Dimensions.AddLength(line5)
7407: stepName = "profile3.End"
7408: validation10 = profile3.[End](12)
7409: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
7410: stepName = "profile3.Visible"
7411: profile3.Visible = False
7412: stepName = "doc.SetGlobalParameter"
7413: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
7414: stepName = "doc.SetGlobalParameter"
7415: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
7416: stepName = "doc.SetGlobalParameter"
7417: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
7418: stepName = "helpers.BodyVolume"
7419: volume11 = BodyVolume(doc)
7420: stepName = "doc.Models.AddBaseTab"
7421: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
7422: stepName = "helpers.CheckFeature"
7423: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
7424: stepName = "helpers.FaceAt"
7425: face12 = FaceAt(model, 0.01, 0.01, 0.002, 0, 0, 1)
7426: stepName = "doc.RefPlanes.AddParallelByDistance"
7427: plane13 = doc.RefPlanes.AddParallelByDistance(face12, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
7428: stepName = "doc.ProfileSets.Add"
7429: ps14 = doc.ProfileSets.Add()
7430: stepName = "ps14.Profiles.Add"
7431: profile15 = ps14.Profiles.Add(plane13)
7432: stepName = "profile15.Holes2d.Add"
7433: point16 = profile15.Holes2d.Add(Coordinate(profile15, 0.01, 0.01, 0.002, 0), Coordinate(profile15, 0.01, 0.01, 0.002, 1))
7434: stepName = "profile15.End"
7435: validation17 = profile15.[End](1)
7436: If CInt(validation17) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation17))
7437: stepName = "profile15.Visible"
7438: profile15.Visible = False
7439: stepName = "doc.HoleDataCollection.Add"
7440: holedata18 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.006, 0.0, 0.0, 0.0, 0.0, 0)
7441: stepName = "helpers.BodyVolume"
7442: volume20 = BodyVolume(doc)
7443: stepName = "model.Holes.AddThroughAll"
7444: hole19 = model.Holes.AddThroughAll(profile15, 1, holedata18)
7445: stepName = "helpers.CheckFeature"
7446: CheckFeature(doc, hole19, volume20, "change", "model.Holes.AddThroughAll", False)
            Case "S13b"
7448: stepName = "helpers.BasePlane"
7449: plane1 = BasePlane(doc, "XY")
7450: stepName = "doc.ProfileSets.Add"
7451: ps2 = doc.ProfileSets.Add()
7452: stepName = "ps2.Profiles.Add"
7453: profile3 = ps2.Profiles.Add(plane1)
7454: stepName = "profile3.Lines2d.AddBy2Points"
7455: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
7456: stepName = "profile3.Lines2d.AddBy2Points"
7457: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
7458: stepName = "profile3.Lines2d.AddBy2Points"
7459: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
7460: stepName = "profile3.Lines2d.AddBy2Points"
7461: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
7462: stepName = "profile3.Relations2d.AddKeypoint"
7463: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
7464: stepName = "profile3.Relations2d.AddKeypoint"
7465: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
7466: stepName = "profile3.Relations2d.AddKeypoint"
7467: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
7468: stepName = "profile3.Relations2d.AddKeypoint"
7469: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
7470: stepName = "profile3.Relations2d.AddFix"
7471: profile3.Relations2d.AddFix(line4)
7472: stepName = "profile3.Relations2d.AddFix"
7473: profile3.Relations2d.AddFix(line6)
7474: stepName = "profile3.Dimensions.Constraint"
7475: profile3.Dimensions.Constraint = False
7476: stepName = "profile3.Dimensions.AddLength"
7477: dimension8 = profile3.Dimensions.AddLength(line4)
7478: stepName = "profile3.Dimensions.AddLength"
7479: dimension9 = profile3.Dimensions.AddLength(line5)
7480: stepName = "profile3.End"
7481: validation10 = profile3.[End](12)
7482: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
7483: stepName = "profile3.Visible"
7484: profile3.Visible = False
7485: stepName = "doc.SetGlobalParameter"
7486: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
7487: stepName = "doc.SetGlobalParameter"
7488: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
7489: stepName = "doc.SetGlobalParameter"
7490: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
7491: stepName = "helpers.BodyVolume"
7492: volume11 = BodyVolume(doc)
7493: stepName = "doc.Models.AddBaseTab"
7494: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
7495: stepName = "helpers.CheckFeature"
7496: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
7497: stepName = "helpers.FaceAt"
7498: face12 = FaceAt(model, 0.01, 0.01, 0.002, 0, 0, 1)
7499: stepName = "doc.RefPlanes.AddParallelByDistance"
7500: plane13 = doc.RefPlanes.AddParallelByDistance(face12, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
7501: stepName = "doc.ProfileSets.Add"
7502: ps14 = doc.ProfileSets.Add()
7503: stepName = "ps14.Profiles.Add"
7504: profile15 = ps14.Profiles.Add(plane13)
7505: stepName = "profile15.Holes2d.Add"
7506: point16 = profile15.Holes2d.Add(Coordinate(profile15, 0.01, 0.01, 0.002, 0), Coordinate(profile15, 0.01, 0.01, 0.002, 1))
7507: stepName = "profile15.End"
7508: validation17 = profile15.[End](1)
7509: If CInt(validation17) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation17))
7510: stepName = "profile15.Visible"
7511: profile15.Visible = False
7512: stepName = "doc.HoleDataCollection.Add"
7513: holedata18 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.006, 0.0, 0.0, 0.0, 0.0, 0)
7514: stepName = "helpers.BodyVolume"
7515: volume20 = BodyVolume(doc)
7516: stepName = "model.Holes.AddThroughAll"
7517: hole19 = model.Holes.AddThroughAll(profile15, 1, holedata18)
7518: stepName = "helpers.CheckFeature"
7519: CheckFeature(doc, hole19, volume20, "change", "model.Holes.AddThroughAll", False)
7520: stepName = "helpers.BasePlane"
7521: plane21 = BasePlane(doc, "XY")
7522: stepName = "helpers.BodyVolume"
7523: volume23 = BodyVolume(doc)
7524: stepName = "model.Patterns.AddByRectangular"
7525: array106 = TypedArray("Hole", New Object() {hole19})
7526: pattern22 = model.Patterns.AddByRectangular(1, array106, plane21, 3, 1, 0.015, 0.015, 0, ApiConstant("PatternOffsetTypeConstants", "sePatternFixedOffset"), 0)
7527: stepName = "helpers.CheckFeature"
7528: CheckFeature(doc, pattern22, volume23, "change", "model.Patterns.AddByRectangular", False)
            Case "S13c"
7530: stepName = "helpers.BasePlane"
7531: plane1 = BasePlane(doc, "XY")
7532: stepName = "doc.ProfileSets.Add"
7533: ps2 = doc.ProfileSets.Add()
7534: stepName = "ps2.Profiles.Add"
7535: profile3 = ps2.Profiles.Add(plane1)
7536: stepName = "profile3.Lines2d.AddBy2Points"
7537: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
7538: stepName = "profile3.Lines2d.AddBy2Points"
7539: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
7540: stepName = "profile3.Lines2d.AddBy2Points"
7541: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
7542: stepName = "profile3.Lines2d.AddBy2Points"
7543: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
7544: stepName = "profile3.Relations2d.AddKeypoint"
7545: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
7546: stepName = "profile3.Relations2d.AddKeypoint"
7547: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
7548: stepName = "profile3.Relations2d.AddKeypoint"
7549: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
7550: stepName = "profile3.Relations2d.AddKeypoint"
7551: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
7552: stepName = "profile3.Relations2d.AddFix"
7553: profile3.Relations2d.AddFix(line4)
7554: stepName = "profile3.Relations2d.AddFix"
7555: profile3.Relations2d.AddFix(line6)
7556: stepName = "profile3.Dimensions.Constraint"
7557: profile3.Dimensions.Constraint = False
7558: stepName = "profile3.Dimensions.AddLength"
7559: dimension8 = profile3.Dimensions.AddLength(line4)
7560: stepName = "profile3.Dimensions.AddLength"
7561: dimension9 = profile3.Dimensions.AddLength(line5)
7562: stepName = "profile3.End"
7563: validation10 = profile3.[End](12)
7564: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
7565: stepName = "profile3.Visible"
7566: profile3.Visible = False
7567: stepName = "doc.SetGlobalParameter"
7568: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
7569: stepName = "doc.SetGlobalParameter"
7570: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
7571: stepName = "doc.SetGlobalParameter"
7572: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
7573: stepName = "helpers.BodyVolume"
7574: volume11 = BodyVolume(doc)
7575: stepName = "doc.Models.AddBaseTab"
7576: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
7577: stepName = "helpers.CheckFeature"
7578: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
7579: stepName = "helpers.FaceAt"
7580: face12 = FaceAt(model, 0.01, 0.01, 0.002, 0, 0, 1)
7581: stepName = "doc.RefPlanes.AddParallelByDistance"
7582: plane13 = doc.RefPlanes.AddParallelByDistance(face12, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
7583: stepName = "doc.ProfileSets.Add"
7584: ps14 = doc.ProfileSets.Add()
7585: stepName = "ps14.Profiles.Add"
7586: profile15 = ps14.Profiles.Add(plane13)
7587: stepName = "profile15.Holes2d.Add"
7588: point16 = profile15.Holes2d.Add(Coordinate(profile15, 0.01, 0.01, 0.002, 0), Coordinate(profile15, 0.01, 0.01, 0.002, 1))
7589: stepName = "profile15.End"
7590: validation17 = profile15.[End](1)
7591: If CInt(validation17) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation17))
7592: stepName = "profile15.Visible"
7593: profile15.Visible = False
7594: stepName = "doc.HoleDataCollection.Add"
7595: holedata18 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.006, 0.0, 0.0, 0.0, 0.0, 0)
7596: stepName = "helpers.BodyVolume"
7597: volume20 = BodyVolume(doc)
7598: stepName = "model.Holes.AddThroughAll"
7599: hole19 = model.Holes.AddThroughAll(profile15, 1, holedata18)
7600: stepName = "helpers.CheckFeature"
7601: CheckFeature(doc, hole19, volume20, "change", "model.Holes.AddThroughAll", False)
7602: stepName = "helpers.BasePlane"
7603: plane21 = BasePlane(doc, "XY")
7604: stepName = "helpers.BodyVolume"
7605: volume23 = BodyVolume(doc)
7606: stepName = "model.Patterns.AddByRectangular"
7607: array107 = TypedArray("Hole", New Object() {hole19})
7608: pattern22 = model.Patterns.AddByRectangular(1, array107, plane21, 3, 1, 0.015, 0.015, 0, ApiConstant("PatternOffsetTypeConstants", "sePatternFixedOffset"), 0)
7609: stepName = "helpers.CheckFeature"
7610: CheckFeature(doc, pattern22, volume23, "change", "model.Patterns.AddByRectangular", False)
7611: stepName = "helpers.BasePlane"
7612: plane24 = BasePlane(doc, "YZ")
7613: stepName = "doc.RefPlanes.AddParallelByDistance"
7614: plane25 = doc.RefPlanes.AddParallelByDistance(plane24, 0.05, PlaneSide(plane24, 0, 2))
7615: stepName = "helpers.BasePlane"
7616: plane26 = BasePlane(doc, "YZ")
7617: stepName = "doc.RefPlanes.AddParallelByDistance"
7618: plane27 = doc.RefPlanes.AddParallelByDistance(plane26, 0.05, PlaneSide(plane26, 0, 2))
7619: stepName = "helpers.BodyVolume"
7620: volume29 = BodyVolume(doc)
7621: stepName = "model.MirrorCopies.Add"
7622: array108 = TypedArray("Object", New Object() {hole19, pattern22})
7623: mirror28 = model.MirrorCopies.Add(plane27, 2, array108)
7624: stepName = "helpers.CheckFeature"
7625: CheckFeature(doc, mirror28, volume29, "change", "model.MirrorCopies.Add", False)
            Case "S13d"
7627: stepName = "helpers.BasePlane"
7628: plane1 = BasePlane(doc, "XY")
7629: stepName = "doc.ProfileSets.Add"
7630: ps2 = doc.ProfileSets.Add()
7631: stepName = "ps2.Profiles.Add"
7632: profile3 = ps2.Profiles.Add(plane1)
7633: stepName = "profile3.Lines2d.AddBy2Points"
7634: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
7635: stepName = "profile3.Lines2d.AddBy2Points"
7636: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
7637: stepName = "profile3.Lines2d.AddBy2Points"
7638: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
7639: stepName = "profile3.Lines2d.AddBy2Points"
7640: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
7641: stepName = "profile3.Relations2d.AddKeypoint"
7642: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
7643: stepName = "profile3.Relations2d.AddKeypoint"
7644: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
7645: stepName = "profile3.Relations2d.AddKeypoint"
7646: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
7647: stepName = "profile3.Relations2d.AddKeypoint"
7648: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
7649: stepName = "profile3.Relations2d.AddFix"
7650: profile3.Relations2d.AddFix(line4)
7651: stepName = "profile3.Relations2d.AddFix"
7652: profile3.Relations2d.AddFix(line6)
7653: stepName = "profile3.Dimensions.Constraint"
7654: profile3.Dimensions.Constraint = False
7655: stepName = "profile3.Dimensions.AddLength"
7656: dimension8 = profile3.Dimensions.AddLength(line4)
7657: stepName = "profile3.Dimensions.AddLength"
7658: dimension9 = profile3.Dimensions.AddLength(line5)
7659: stepName = "profile3.End"
7660: validation10 = profile3.[End](12)
7661: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
7662: stepName = "profile3.Visible"
7663: profile3.Visible = False
7664: stepName = "doc.SetGlobalParameter"
7665: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
7666: stepName = "doc.SetGlobalParameter"
7667: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
7668: stepName = "doc.SetGlobalParameter"
7669: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
7670: stepName = "helpers.BodyVolume"
7671: volume11 = BodyVolume(doc)
7672: stepName = "doc.Models.AddBaseTab"
7673: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
7674: stepName = "helpers.CheckFeature"
7675: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
7676: stepName = "helpers.FaceAt"
7677: face12 = FaceAt(model, 0.01, 0.01, 0.002, 0, 0, 1)
7678: stepName = "doc.RefPlanes.AddParallelByDistance"
7679: plane13 = doc.RefPlanes.AddParallelByDistance(face12, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
7680: stepName = "doc.ProfileSets.Add"
7681: ps14 = doc.ProfileSets.Add()
7682: stepName = "ps14.Profiles.Add"
7683: profile15 = ps14.Profiles.Add(plane13)
7684: stepName = "profile15.Holes2d.Add"
7685: point16 = profile15.Holes2d.Add(Coordinate(profile15, 0.01, 0.01, 0.002, 0), Coordinate(profile15, 0.01, 0.01, 0.002, 1))
7686: stepName = "profile15.End"
7687: validation17 = profile15.[End](1)
7688: If CInt(validation17) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation17))
7689: stepName = "profile15.Visible"
7690: profile15.Visible = False
7691: stepName = "doc.HoleDataCollection.Add"
7692: holedata18 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.006, 0.0, 0.0, 0.0, 0.0, 0)
7693: stepName = "helpers.BodyVolume"
7694: volume20 = BodyVolume(doc)
7695: stepName = "model.Holes.AddThroughAll"
7696: hole19 = model.Holes.AddThroughAll(profile15, 1, holedata18)
7697: stepName = "helpers.CheckFeature"
7698: CheckFeature(doc, hole19, volume20, "change", "model.Holes.AddThroughAll", False)
7699: stepName = "helpers.BasePlane"
7700: plane21 = BasePlane(doc, "XY")
7701: stepName = "helpers.BodyVolume"
7702: volume23 = BodyVolume(doc)
7703: stepName = "model.Patterns.AddByRectangular"
7704: array109 = TypedArray("Hole", New Object() {hole19})
7705: pattern22 = model.Patterns.AddByRectangular(1, array109, plane21, 3, 1, 0.015, 0.015, 0, ApiConstant("PatternOffsetTypeConstants", "sePatternFixedOffset"), 0)
7706: stepName = "helpers.CheckFeature"
7707: CheckFeature(doc, pattern22, volume23, "change", "model.Patterns.AddByRectangular", False)
7708: stepName = "helpers.BasePlane"
7709: plane24 = BasePlane(doc, "YZ")
7710: stepName = "doc.RefPlanes.AddParallelByDistance"
7711: plane25 = doc.RefPlanes.AddParallelByDistance(plane24, 0.05, PlaneSide(plane24, 0, 2))
7712: stepName = "helpers.BasePlane"
7713: plane26 = BasePlane(doc, "YZ")
7714: stepName = "doc.RefPlanes.AddParallelByDistance"
7715: plane27 = doc.RefPlanes.AddParallelByDistance(plane26, 0.05, PlaneSide(plane26, 0, 2))
7716: stepName = "helpers.BodyVolume"
7717: volume29 = BodyVolume(doc)
7718: stepName = "model.MirrorCopies.Add"
7719: array110 = TypedArray("Object", New Object() {hole19, pattern22})
7720: mirror28 = model.MirrorCopies.Add(plane27, 2, array110)
7721: stepName = "helpers.CheckFeature"
7722: CheckFeature(doc, mirror28, volume29, "change", "model.MirrorCopies.Add", False)
7723: stepName = "helpers.MakeFlatPattern"
7724: MakeFlatPattern(doc, model)
            Case "A01a"
7726: stepName = "helpers.Dependency"
7727: filename1 = Dependency("P01a")
7728: stepName = "doc.Occurrences.AddByFilename"
7729: occurrence2 = doc.Occurrences.AddByFilename(filename1)
7730: stepName = "helpers.ClearInitialRelations"
7731: ClearInitialRelations(occurrence2)
7732: stepName = "occurrence2.PutTransform"
7733: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
7734: stepName = "doc.Relations3d.AddGround"
7735: ground3 = doc.Relations3d.AddGround(occurrence2)
7736: stepName = "helpers.Dependency"
7737: filename4 = Dependency("P02a")
7738: stepName = "doc.Occurrences.AddByFilename"
7739: occurrence5 = doc.Occurrences.AddByFilename(filename4)
7740: stepName = "helpers.ClearInitialRelations"
7741: ClearInitialRelations(occurrence5)
7742: stepName = "occurrence5.PutTransform"
7743: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
7744: stepName = "helpers.CheckAssembly"
7745: CheckAssembly(doc, 2, 1, 0)
            Case "A01b"
7747: stepName = "helpers.Dependency"
7748: filename1 = Dependency("P01a")
7749: stepName = "doc.Occurrences.AddByFilename"
7750: occurrence2 = doc.Occurrences.AddByFilename(filename1)
7751: stepName = "helpers.ClearInitialRelations"
7752: ClearInitialRelations(occurrence2)
7753: stepName = "occurrence2.PutTransform"
7754: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
7755: stepName = "doc.Relations3d.AddGround"
7756: ground3 = doc.Relations3d.AddGround(occurrence2)
7757: stepName = "helpers.Dependency"
7758: filename4 = Dependency("P02a")
7759: stepName = "doc.Occurrences.AddByFilename"
7760: occurrence5 = doc.Occurrences.AddByFilename(filename4)
7761: stepName = "helpers.ClearInitialRelations"
7762: ClearInitialRelations(occurrence5)
7763: stepName = "occurrence5.PutTransform"
7764: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
7765: stepName = "ground3.Delete"
7766: ground3.Delete()
7767: stepName = "helpers.CheckAssembly"
7768: CheckAssembly(doc, 2, 0, 0)
            Case "A01c"
7770: stepName = "helpers.Dependency"
7771: filename1 = Dependency("P01a")
7772: stepName = "doc.Occurrences.AddByFilename"
7773: occurrence2 = doc.Occurrences.AddByFilename(filename1)
7774: stepName = "helpers.ClearInitialRelations"
7775: ClearInitialRelations(occurrence2)
7776: stepName = "occurrence2.PutTransform"
7777: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
7778: stepName = "doc.Relations3d.AddGround"
7779: ground3 = doc.Relations3d.AddGround(occurrence2)
7780: stepName = "helpers.Dependency"
7781: filename4 = Dependency("P02a")
7782: stepName = "doc.Occurrences.AddByFilename"
7783: occurrence5 = doc.Occurrences.AddByFilename(filename4)
7784: stepName = "helpers.ClearInitialRelations"
7785: ClearInitialRelations(occurrence5)
7786: stepName = "occurrence5.PutTransform"
7787: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
7788: stepName = "doc.Relations3d.AddGround"
7789: ground6 = doc.Relations3d.AddGround(occurrence5)
7790: stepName = "helpers.CheckAssembly"
7791: CheckAssembly(doc, 2, 2, 0)
            Case "A01d"
7793: stepName = "helpers.Dependency"
7794: filename1 = Dependency("P01a")
7795: stepName = "doc.Occurrences.AddByFilename"
7796: occurrence2 = doc.Occurrences.AddByFilename(filename1)
7797: stepName = "helpers.ClearInitialRelations"
7798: ClearInitialRelations(occurrence2)
7799: stepName = "occurrence2.PutTransform"
7800: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
7801: stepName = "doc.Relations3d.AddGround"
7802: ground3 = doc.Relations3d.AddGround(occurrence2)
7803: stepName = "helpers.Dependency"
7804: filename4 = Dependency("P02a")
7805: stepName = "doc.Occurrences.AddByFilename"
7806: occurrence5 = doc.Occurrences.AddByFilename(filename4)
7807: stepName = "helpers.ClearInitialRelations"
7808: ClearInitialRelations(occurrence5)
7809: stepName = "occurrence5.PutTransform"
7810: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
7811: stepName = "occurrence5.Visible"
7812: occurrence5.Visible = False
7813: stepName = "helpers.CheckAssembly"
7814: CheckAssembly(doc, 2, 1, 0)
            Case "A01e"
7816: stepName = "helpers.Dependency"
7817: filename1 = Dependency("P01a")
7818: stepName = "doc.Occurrences.AddByFilename"
7819: occurrence2 = doc.Occurrences.AddByFilename(filename1)
7820: stepName = "helpers.ClearInitialRelations"
7821: ClearInitialRelations(occurrence2)
7822: stepName = "occurrence2.PutTransform"
7823: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
7824: stepName = "doc.Relations3d.AddGround"
7825: ground3 = doc.Relations3d.AddGround(occurrence2)
7826: stepName = "helpers.Dependency"
7827: filename4 = Dependency("P02a")
7828: stepName = "doc.Occurrences.AddByFilename"
7829: occurrence5 = doc.Occurrences.AddByFilename(filename4)
7830: stepName = "helpers.ClearInitialRelations"
7831: ClearInitialRelations(occurrence5)
7832: stepName = "occurrence5.PutTransform"
7833: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
7834: stepName = "helpers.SuppressOccurrence"
7835: SuppressOccurrence(occurrence5, True)
7836: stepName = "helpers.CheckAssembly"
7837: CheckAssembly(doc, 1, 1, 0)
            Case "A02a"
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
7870: array111 = TypedArray("Double", New Object() {0.025, 0.0, 0.0})
7871: array112 = TypedArray("Double", New Object() {0.0, 0.0, 0.01})
7872: relation12 = doc.Relations3d.AddPlanar(reference8, reference11, False, array111, array112)
7873: stepName = "relation12.FixedOffset"
7874: relation12.FixedOffset = True
7875: stepName = "relation12.Offset"
7876: relation12.Offset = 0.0
7877: stepName = "relation12.NormalsAligned"
7878: relation12.NormalsAligned = False
7879: stepName = "helpers.CheckJoint"
7880: CheckJoint(relation12, "planar", 0.0, 0.0, False)
7881: stepName = "helpers.CheckAssembly"
7882: CheckAssembly(doc, 2, 2, 1)
            Case "A02b"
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
7911: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.01, 0, 0, 1)
7912: stepName = "doc.CreateReference"
7913: reference11 = doc.CreateReference(occurrence2, face10)
7914: stepName = "doc.Relations3d.AddPlanar"
7915: array113 = TypedArray("Double", New Object() {0.025, 0.0, 0.0})
7916: array114 = TypedArray("Double", New Object() {0.0, 0.0, 0.01})
7917: relation12 = doc.Relations3d.AddPlanar(reference8, reference11, False, array113, array114)
7918: stepName = "relation12.FixedOffset"
7919: relation12.FixedOffset = True
7920: stepName = "relation12.Offset"
7921: relation12.Offset = 0.005
7922: stepName = "relation12.NormalsAligned"
7923: relation12.NormalsAligned = False
7924: stepName = "helpers.CheckJoint"
7925: CheckJoint(relation12, "planar", 0.005, 0.0, False)
7926: stepName = "helpers.CheckAssembly"
7927: CheckAssembly(doc, 2, 2, 1)
            Case "A03a"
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
7960: array115 = TypedArray("Double", New Object() {0.025, 0.0, 0.0})
7961: array116 = TypedArray("Double", New Object() {0.0, 0.0, 0.0})
7962: relation12 = doc.Relations3d.AddPlanar(reference8, reference11, True, array115, array116)
7963: stepName = "relation12.FixedOffset"
7964: relation12.FixedOffset = True
7965: stepName = "relation12.Offset"
7966: relation12.Offset = 0.0
7967: stepName = "relation12.NormalsAligned"
7968: relation12.NormalsAligned = True
7969: stepName = "helpers.CheckJoint"
7970: CheckJoint(relation12, "planar", 0.0, 0.0, True)
7971: stepName = "helpers.CheckAssembly"
7972: CheckAssembly(doc, 2, 2, 1)
            Case "A03b"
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
7992: stepName = "occurrence5.OccurrenceDocument.Models.Item"
7993: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
7994: stepName = "helpers.FaceAt"
7995: face7 = FaceAt(componentmodel6, 0.025, 0.0, 0.0, 0, 0, -1)
7996: stepName = "doc.CreateReference"
7997: reference8 = doc.CreateReference(occurrence5, face7)
7998: stepName = "occurrence2.OccurrenceDocument.Models.Item"
7999: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
8000: stepName = "helpers.FaceAt"
8001: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.0, 0, 0, -1)
8002: stepName = "doc.CreateReference"
8003: reference11 = doc.CreateReference(occurrence2, face10)
8004: stepName = "doc.Relations3d.AddPlanar"
8005: array117 = TypedArray("Double", New Object() {0.025, 0.0, 0.0})
8006: array118 = TypedArray("Double", New Object() {0.0, 0.0, 0.0})
8007: relation12 = doc.Relations3d.AddPlanar(reference8, reference11, True, array117, array118)
8008: stepName = "relation12.FixedOffset"
8009: relation12.FixedOffset = True
8010: stepName = "relation12.Offset"
8011: relation12.Offset = 0.005
8012: stepName = "relation12.NormalsAligned"
8013: relation12.NormalsAligned = True
8014: stepName = "helpers.CheckJoint"
8015: CheckJoint(relation12, "planar", 0.005, 0.0, True)
8016: stepName = "helpers.CheckAssembly"
8017: CheckAssembly(doc, 2, 2, 1)
            Case "A04a"
8019: stepName = "helpers.Dependency"
8020: filename1 = Dependency("P01a")
8021: stepName = "doc.Occurrences.AddByFilename"
8022: occurrence2 = doc.Occurrences.AddByFilename(filename1)
8023: stepName = "helpers.ClearInitialRelations"
8024: ClearInitialRelations(occurrence2)
8025: stepName = "occurrence2.PutTransform"
8026: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
8027: stepName = "doc.Relations3d.AddGround"
8028: ground3 = doc.Relations3d.AddGround(occurrence2)
8029: stepName = "helpers.Dependency"
8030: filename4 = Dependency("P02a")
8031: stepName = "doc.Occurrences.AddByFilename"
8032: occurrence5 = doc.Occurrences.AddByFilename(filename4)
8033: stepName = "helpers.ClearInitialRelations"
8034: ClearInitialRelations(occurrence5)
8035: stepName = "occurrence5.PutTransform"
8036: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
8037: stepName = "occurrence2.OccurrenceDocument.Models.Item"
8038: componentmodel6 = occurrence2.OccurrenceDocument.Models.Item(1)
8039: stepName = "helpers.FaceAt"
8040: face7 = FaceAt(componentmodel6, 0.0, 0.0, 0.01, 0, 0, 1)
8041: stepName = "doc.CreateReference"
8042: reference8 = doc.CreateReference(occurrence2, face7)
8043: stepName = "occurrence5.OccurrenceDocument.Models.Item"
8044: componentmodel9 = occurrence5.OccurrenceDocument.Models.Item(1)
8045: stepName = "helpers.FaceAt"
8046: face10 = FaceAt(componentmodel9, 0.025, 0.0, 0.04, 0, 0, 1)
8047: stepName = "doc.CreateReference"
8048: reference11 = doc.CreateReference(occurrence5, face10)
8049: stepName = "doc.Relations3d.AddAngular"
8050: relation12 = doc.Relations3d.AddAngular(reference8, reference11, False, False, occurrence2, occurrence5, 0.5235987755982988, True, True, True)
8051: stepName = "helpers.CheckJoint"
8052: CheckJoint(relation12, "angular", 0.0, 0.5235987755982988, False)
8053: stepName = "helpers.CheckAssembly"
8054: CheckAssembly(doc, 2, 2, 1)
            Case "A04b"
8056: stepName = "helpers.Dependency"
8057: filename1 = Dependency("P01a")
8058: stepName = "doc.Occurrences.AddByFilename"
8059: occurrence2 = doc.Occurrences.AddByFilename(filename1)
8060: stepName = "helpers.ClearInitialRelations"
8061: ClearInitialRelations(occurrence2)
8062: stepName = "occurrence2.PutTransform"
8063: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
8064: stepName = "doc.Relations3d.AddGround"
8065: ground3 = doc.Relations3d.AddGround(occurrence2)
8066: stepName = "helpers.Dependency"
8067: filename4 = Dependency("P02a")
8068: stepName = "doc.Occurrences.AddByFilename"
8069: occurrence5 = doc.Occurrences.AddByFilename(filename4)
8070: stepName = "helpers.ClearInitialRelations"
8071: ClearInitialRelations(occurrence5)
8072: stepName = "occurrence5.PutTransform"
8073: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
8074: stepName = "occurrence2.OccurrenceDocument.Models.Item"
8075: componentmodel6 = occurrence2.OccurrenceDocument.Models.Item(1)
8076: stepName = "helpers.FaceAt"
8077: face7 = FaceAt(componentmodel6, 0.0, 0.0, 0.01, 0, 0, 1)
8078: stepName = "doc.CreateReference"
8079: reference8 = doc.CreateReference(occurrence2, face7)
8080: stepName = "occurrence5.OccurrenceDocument.Models.Item"
8081: componentmodel9 = occurrence5.OccurrenceDocument.Models.Item(1)
8082: stepName = "helpers.FaceAt"
8083: face10 = FaceAt(componentmodel9, 0.025, 0.0, 0.04, 0, 0, 1)
8084: stepName = "doc.CreateReference"
8085: reference11 = doc.CreateReference(occurrence5, face10)
8086: stepName = "doc.Relations3d.AddAngular"
8087: relation12 = doc.Relations3d.AddAngular(reference8, reference11, False, False, occurrence2, occurrence5, 0.7853981633974483, True, True, True)
8088: stepName = "helpers.CheckJoint"
8089: CheckJoint(relation12, "angular", 0.0, 0.7853981633974483, False)
8090: stepName = "helpers.CheckAssembly"
8091: CheckAssembly(doc, 2, 2, 1)
            Case "A05a"
8093: stepName = "helpers.Dependency"
8094: filename1 = Dependency("P03a")
8095: stepName = "doc.Occurrences.AddByFilename"
8096: occurrence2 = doc.Occurrences.AddByFilename(filename1)
8097: stepName = "helpers.ClearInitialRelations"
8098: ClearInitialRelations(occurrence2)
8099: stepName = "occurrence2.PutTransform"
8100: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
8101: stepName = "doc.Relations3d.AddGround"
8102: ground3 = doc.Relations3d.AddGround(occurrence2)
8103: stepName = "helpers.Dependency"
8104: filename4 = Dependency("P16a")
8105: stepName = "doc.Occurrences.AddByFilename"
8106: occurrence5 = doc.Occurrences.AddByFilename(filename4)
8107: stepName = "helpers.ClearInitialRelations"
8108: ClearInitialRelations(occurrence5)
8109: stepName = "occurrence5.PutTransform"
8110: occurrence5.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
8111: stepName = "occurrence5.OccurrenceDocument.Models.Item"
8112: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
8113: stepName = "helpers.CurvedEdgeAt"
8114: edge7 = CurvedEdgeAt(componentmodel6, 0.0025, 0.0, 0.0, 0, 1, 0)
8115: stepName = "doc.CreateReference"
8116: reference8 = doc.CreateReference(occurrence5, edge7)
8117: stepName = "occurrence2.OccurrenceDocument.Models.Item"
8118: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
8119: stepName = "helpers.CurvedEdgeAt"
8120: edge10 = CurvedEdgeAt(componentmodel9, 0.0025, 0.0, 0.01, 0, 1, 0)
8121: stepName = "doc.CreateReference"
8122: reference11 = doc.CreateReference(occurrence2, edge10)
8123: stepName = "occurrence5.OccurrenceDocument.Models.Item"
8124: componentmodel12 = occurrence5.OccurrenceDocument.Models.Item(1)
8125: stepName = "helpers.FaceAt"
8126: face13 = FaceAt(componentmodel12, 0.0025, 0.0, 0.0, 1, 0, 0)
8127: stepName = "doc.CreateReference"
8128: reference14 = doc.CreateReference(occurrence5, face13)
8129: stepName = "occurrence2.OccurrenceDocument.Models.Item"
8130: componentmodel15 = occurrence2.OccurrenceDocument.Models.Item(1)
8131: stepName = "helpers.FaceAt"
8132: face16 = FaceAt(componentmodel15, 0.0025, 0.0, 0.01, -1, 0, 0)
8133: stepName = "doc.CreateReference"
8134: reference17 = doc.CreateReference(occurrence2, face16)
8135: stepName = "doc.Relations3d.AddAxial"
8136: axial18 = doc.Relations3d.AddAxial(reference14, reference17, False)
8137: stepName = "occurrence5.OccurrenceDocument.Models.Item"
8138: componentmodel19 = occurrence5.OccurrenceDocument.Models.Item(1)
8139: stepName = "helpers.FaceAt"
8140: face20 = FaceAt(componentmodel19, 0.0025, 0.0, 0.0, 0, 0, -1)
8141: stepName = "doc.CreateReference"
8142: reference21 = doc.CreateReference(occurrence5, face20)
8143: stepName = "occurrence2.OccurrenceDocument.Models.Item"
8144: componentmodel22 = occurrence2.OccurrenceDocument.Models.Item(1)
8145: stepName = "helpers.FaceAt"
8146: face23 = FaceAt(componentmodel22, 0.0025, 0.0, 0.01, 0, 0, 1)
8147: stepName = "doc.CreateReference"
8148: reference24 = doc.CreateReference(occurrence2, face23)
8149: stepName = "doc.Relations3d.AddPlanar"
8150: array119 = TypedArray("Double", New Object() {0.0025, 0.0, 0.0})
8151: array120 = TypedArray("Double", New Object() {0.0025, 0.0, 0.01})
8152: relation25 = doc.Relations3d.AddPlanar(reference21, reference24, False, array119, array120)
8153: stepName = "relation25.FixedOffset"
8154: relation25.FixedOffset = True
8155: stepName = "relation25.Offset"
8156: relation25.Offset = 0.0
8157: stepName = "relation25.NormalsAligned"
8158: relation25.NormalsAligned = False
8159: stepName = "helpers.CheckJoint"
8160: CheckJoint(axial18, "axial", 0.0, 0.0, False)
8161: stepName = "helpers.CheckJoint"
8162: CheckJoint(relation25, "planar", 0.0, 0.0, False)
8163: stepName = "helpers.CheckAssembly"
8164: CheckAssembly(doc, 2, 3, 2)
            Case "A05b"
8166: stepName = "helpers.Dependency"
8167: filename1 = Dependency("P03a")
8168: stepName = "doc.Occurrences.AddByFilename"
8169: occurrence2 = doc.Occurrences.AddByFilename(filename1)
8170: stepName = "helpers.ClearInitialRelations"
8171: ClearInitialRelations(occurrence2)
8172: stepName = "occurrence2.PutTransform"
8173: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
8174: stepName = "doc.Relations3d.AddGround"
8175: ground3 = doc.Relations3d.AddGround(occurrence2)
8176: stepName = "helpers.Dependency"
8177: filename4 = Dependency("P16a")
8178: stepName = "doc.Occurrences.AddByFilename"
8179: occurrence5 = doc.Occurrences.AddByFilename(filename4)
8180: stepName = "helpers.ClearInitialRelations"
8181: ClearInitialRelations(occurrence5)
8182: stepName = "occurrence5.PutTransform"
8183: occurrence5.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
8184: stepName = "occurrence5.OccurrenceDocument.Models.Item"
8185: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
8186: stepName = "helpers.CurvedEdgeAt"
8187: edge7 = CurvedEdgeAt(componentmodel6, 0.0025, 0.0, 0.0, 0, 1, 0)
8188: stepName = "doc.CreateReference"
8189: reference8 = doc.CreateReference(occurrence5, edge7)
8190: stepName = "occurrence2.OccurrenceDocument.Models.Item"
8191: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
8192: stepName = "helpers.CurvedEdgeAt"
8193: edge10 = CurvedEdgeAt(componentmodel9, 0.0025, 0.0, 0.01, 0, 1, 0)
8194: stepName = "doc.CreateReference"
8195: reference11 = doc.CreateReference(occurrence2, edge10)
8196: stepName = "occurrence5.OccurrenceDocument.Models.Item"
8197: componentmodel12 = occurrence5.OccurrenceDocument.Models.Item(1)
8198: stepName = "helpers.FaceAt"
8199: face13 = FaceAt(componentmodel12, 0.0025, 0.0, 0.0, 1, 0, 0)
8200: stepName = "doc.CreateReference"
8201: reference14 = doc.CreateReference(occurrence5, face13)
8202: stepName = "occurrence2.OccurrenceDocument.Models.Item"
8203: componentmodel15 = occurrence2.OccurrenceDocument.Models.Item(1)
8204: stepName = "helpers.FaceAt"
8205: face16 = FaceAt(componentmodel15, 0.0025, 0.0, 0.01, -1, 0, 0)
8206: stepName = "doc.CreateReference"
8207: reference17 = doc.CreateReference(occurrence2, face16)
8208: stepName = "doc.Relations3d.AddAxial"
8209: axial18 = doc.Relations3d.AddAxial(reference14, reference17, False)
8210: stepName = "occurrence5.OccurrenceDocument.Models.Item"
8211: componentmodel19 = occurrence5.OccurrenceDocument.Models.Item(1)
8212: stepName = "helpers.FaceAt"
8213: face20 = FaceAt(componentmodel19, 0.0025, 0.0, 0.0, 0, 0, -1)
8214: stepName = "doc.CreateReference"
8215: reference21 = doc.CreateReference(occurrence5, face20)
8216: stepName = "occurrence2.OccurrenceDocument.Models.Item"
8217: componentmodel22 = occurrence2.OccurrenceDocument.Models.Item(1)
8218: stepName = "helpers.FaceAt"
8219: face23 = FaceAt(componentmodel22, 0.0025, 0.0, 0.01, 0, 0, 1)
8220: stepName = "doc.CreateReference"
8221: reference24 = doc.CreateReference(occurrence2, face23)
8222: stepName = "doc.Relations3d.AddPlanar"
8223: array121 = TypedArray("Double", New Object() {0.0025, 0.0, 0.0})
8224: array122 = TypedArray("Double", New Object() {0.0025, 0.0, 0.01})
8225: relation25 = doc.Relations3d.AddPlanar(reference21, reference24, False, array121, array122)
8226: stepName = "relation25.FixedOffset"
8227: relation25.FixedOffset = True
8228: stepName = "relation25.Offset"
8229: relation25.Offset = 0.002
8230: stepName = "relation25.NormalsAligned"
8231: relation25.NormalsAligned = False
8232: stepName = "helpers.CheckJoint"
8233: CheckJoint(axial18, "axial", 0.0, 0.0, False)
8234: stepName = "helpers.CheckJoint"
8235: CheckJoint(relation25, "planar", 0.002, 0.0, False)
8236: stepName = "helpers.CheckAssembly"
8237: CheckAssembly(doc, 2, 3, 2)
            Case "A06a"
8239: stepName = "helpers.Dependency"
8240: filename1 = Dependency("P01a")
8241: stepName = "doc.Occurrences.AddByFilename"
8242: occurrence2 = doc.Occurrences.AddByFilename(filename1)
8243: stepName = "helpers.ClearInitialRelations"
8244: ClearInitialRelations(occurrence2)
8245: stepName = "occurrence2.PutTransform"
8246: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
8247: stepName = "doc.Relations3d.AddGround"
8248: ground3 = doc.Relations3d.AddGround(occurrence2)
8249: stepName = "helpers.Dependency"
8250: filename4 = Dependency("P16a")
8251: stepName = "doc.Occurrences.AddByFilename"
8252: occurrence5 = doc.Occurrences.AddByFilename(filename4)
8253: stepName = "helpers.ClearInitialRelations"
8254: ClearInitialRelations(occurrence5)
8255: stepName = "occurrence5.PutTransform"
8256: occurrence5.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
8257: stepName = "occurrence5.OccurrenceDocument.Models.Item"
8258: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
8259: stepName = "helpers.FaceAt"
8260: face7 = FaceAt(componentmodel6, 0.0025, 0.0, 0.01, 1, 0, 0)
8261: stepName = "doc.CreateReference"
8262: reference8 = doc.CreateReference(occurrence5, face7)
8263: stepName = "occurrence2.OccurrenceDocument.Models.Item"
8264: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
8265: stepName = "helpers.FaceAt"
8266: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.01, 0, 0, 1)
8267: stepName = "doc.CreateReference"
8268: reference11 = doc.CreateReference(occurrence2, face10)
8269: stepName = "doc.Relations3d.AddTangent"
8270: array123 = TypedArray("Double", New Object() {0.0025, 0.0, 0.01})
8271: array124 = TypedArray("Double", New Object() {0.0, 0.0, 0.01})
8272: relation12 = doc.Relations3d.AddTangent(reference8, reference11, array123, array124, 0.0, True)
8273: stepName = "helpers.CheckJoint"
8274: CheckJoint(relation12, "tangent", 0.0, 0.0, False)
8275: stepName = "helpers.CheckAssembly"
8276: CheckAssembly(doc, 2, 2, 1)
            Case "A06b"
8278: stepName = "helpers.Dependency"
8279: filename1 = Dependency("P01a")
8280: stepName = "doc.Occurrences.AddByFilename"
8281: occurrence2 = doc.Occurrences.AddByFilename(filename1)
8282: stepName = "helpers.ClearInitialRelations"
8283: ClearInitialRelations(occurrence2)
8284: stepName = "occurrence2.PutTransform"
8285: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
8286: stepName = "doc.Relations3d.AddGround"
8287: ground3 = doc.Relations3d.AddGround(occurrence2)
8288: stepName = "helpers.Dependency"
8289: filename4 = Dependency("P16a")
8290: stepName = "doc.Occurrences.AddByFilename"
8291: occurrence5 = doc.Occurrences.AddByFilename(filename4)
8292: stepName = "helpers.ClearInitialRelations"
8293: ClearInitialRelations(occurrence5)
8294: stepName = "occurrence5.PutTransform"
8295: occurrence5.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
8296: stepName = "occurrence5.OccurrenceDocument.Models.Item"
8297: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
8298: stepName = "helpers.FaceAt"
8299: face7 = FaceAt(componentmodel6, 0.0025, 0.0, 0.01, 1, 0, 0)
8300: stepName = "doc.CreateReference"
8301: reference8 = doc.CreateReference(occurrence5, face7)
8302: stepName = "occurrence2.OccurrenceDocument.Models.Item"
8303: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
8304: stepName = "helpers.FaceAt"
8305: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.01, 0, 0, 1)
8306: stepName = "doc.CreateReference"
8307: reference11 = doc.CreateReference(occurrence2, face10)
8308: stepName = "doc.Relations3d.AddTangent"
8309: array125 = TypedArray("Double", New Object() {0.0025, 0.0, 0.01})
8310: array126 = TypedArray("Double", New Object() {0.0, 0.0, 0.01})
8311: relation12 = doc.Relations3d.AddTangent(reference8, reference11, array125, array126, 0.0, False)
8312: stepName = "helpers.CheckJoint"
8313: CheckJoint(relation12, "tangent", 0.0, 0.0, False)
8314: stepName = "helpers.CheckAssembly"
8315: CheckAssembly(doc, 2, 2, 1)
            Case "A07a"
8317: stepName = "helpers.Dependency"
8318: filename1 = Dependency("P01a")
8319: stepName = "doc.Occurrences.AddByFilename"
8320: occurrence2 = doc.Occurrences.AddByFilename(filename1)
8321: stepName = "helpers.ClearInitialRelations"
8322: ClearInitialRelations(occurrence2)
8323: stepName = "occurrence2.PutTransform"
8324: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
8325: stepName = "doc.Relations3d.AddGround"
8326: ground3 = doc.Relations3d.AddGround(occurrence2)
8327: stepName = "helpers.Dependency"
8328: filename4 = Dependency("P02a")
8329: stepName = "doc.Occurrences.AddByFilename"
8330: occurrence5 = doc.Occurrences.AddByFilename(filename4)
8331: stepName = "helpers.ClearInitialRelations"
8332: ClearInitialRelations(occurrence5)
8333: stepName = "occurrence5.PutTransform"
8334: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
8335: stepName = "helpers.PatternOccurrence"
8336: PatternOccurrence(doc, occurrence5, "linear", 3, 0.07, "X")
8337: stepName = "helpers.CheckPlacements"
8338: array127 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 70.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 140.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 210.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0})
8339: CheckPlacements(doc, array127)
8340: stepName = "helpers.CheckDistinctOccurrences"
8341: CheckDistinctOccurrences(doc, 4)
8342: stepName = "helpers.CheckAssembly"
8343: CheckAssembly(doc, -1, 1, 0)
            Case "A07b"
8345: stepName = "helpers.Dependency"
8346: filename1 = Dependency("P01a")
8347: stepName = "doc.Occurrences.AddByFilename"
8348: occurrence2 = doc.Occurrences.AddByFilename(filename1)
8349: stepName = "helpers.ClearInitialRelations"
8350: ClearInitialRelations(occurrence2)
8351: stepName = "occurrence2.PutTransform"
8352: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
8353: stepName = "doc.Relations3d.AddGround"
8354: ground3 = doc.Relations3d.AddGround(occurrence2)
8355: stepName = "helpers.Dependency"
8356: filename4 = Dependency("P02a")
8357: stepName = "doc.Occurrences.AddByFilename"
8358: occurrence5 = doc.Occurrences.AddByFilename(filename4)
8359: stepName = "helpers.ClearInitialRelations"
8360: ClearInitialRelations(occurrence5)
8361: stepName = "occurrence5.PutTransform"
8362: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
8363: stepName = "helpers.PatternOccurrence"
8364: PatternOccurrence(doc, occurrence5, "linear", 4, 0.07, "X")
8365: stepName = "helpers.CheckPlacements"
8366: array128 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 70.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 140.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 210.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 280.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0})
8367: CheckPlacements(doc, array128)
8368: stepName = "helpers.CheckDistinctOccurrences"
8369: CheckDistinctOccurrences(doc, 5)
8370: stepName = "helpers.CheckAssembly"
8371: CheckAssembly(doc, -1, 1, 0)
            Case "A08a"
8373: stepName = "helpers.Dependency"
8374: filename1 = Dependency("P01a")
8375: stepName = "doc.Occurrences.AddByFilename"
8376: occurrence2 = doc.Occurrences.AddByFilename(filename1)
8377: stepName = "helpers.ClearInitialRelations"
8378: ClearInitialRelations(occurrence2)
8379: stepName = "occurrence2.PutTransform"
8380: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
8381: stepName = "doc.Relations3d.AddGround"
8382: ground3 = doc.Relations3d.AddGround(occurrence2)
8383: stepName = "helpers.Dependency"
8384: filename4 = Dependency("P02a")
8385: stepName = "doc.Occurrences.AddByFilename"
8386: occurrence5 = doc.Occurrences.AddByFilename(filename4)
8387: stepName = "helpers.ClearInitialRelations"
8388: ClearInitialRelations(occurrence5)
8389: stepName = "occurrence5.PutTransform"
8390: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
8391: stepName = "helpers.AssemblyState"
8392: array129 = TypedArray("Occurrence", New Object() {occurrence5})
8393: AssemblyState(doc, array129, "second", "master", True)
8394: stepName = "helpers.CheckAssembly"
8395: CheckAssembly(doc, 2, 1, 0)
            Case "A08b"
8397: stepName = "helpers.Dependency"
8398: filename1 = Dependency("P01a")
8399: stepName = "doc.Occurrences.AddByFilename"
8400: occurrence2 = doc.Occurrences.AddByFilename(filename1)
8401: stepName = "helpers.ClearInitialRelations"
8402: ClearInitialRelations(occurrence2)
8403: stepName = "occurrence2.PutTransform"
8404: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
8405: stepName = "doc.Relations3d.AddGround"
8406: ground3 = doc.Relations3d.AddGround(occurrence2)
8407: stepName = "helpers.Dependency"
8408: filename4 = Dependency("P02a")
8409: stepName = "doc.Occurrences.AddByFilename"
8410: occurrence5 = doc.Occurrences.AddByFilename(filename4)
8411: stepName = "helpers.ClearInitialRelations"
8412: ClearInitialRelations(occurrence5)
8413: stepName = "occurrence5.PutTransform"
8414: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
8415: stepName = "helpers.AssemblyState"
8416: array130 = TypedArray("Occurrence", New Object() {occurrence5})
8417: AssemblyState(doc, array130, "second", "second", True)
8418: stepName = "helpers.CheckAssembly"
8419: CheckAssembly(doc, 1, 1, 0)
            Case "A09a"
8421: stepName = "helpers.Dependency"
8422: filename1 = Dependency("P01a")
8423: stepName = "doc.Occurrences.AddByFilename"
8424: occurrence2 = doc.Occurrences.AddByFilename(filename1)
8425: stepName = "helpers.ClearInitialRelations"
8426: ClearInitialRelations(occurrence2)
8427: stepName = "occurrence2.PutTransform"
8428: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
8429: stepName = "doc.Relations3d.AddGround"
8430: ground3 = doc.Relations3d.AddGround(occurrence2)
8431: stepName = "helpers.Dependency"
8432: filename4 = Dependency("P02a")
8433: stepName = "doc.Occurrences.AddByFilename"
8434: occurrence5 = doc.Occurrences.AddByFilename(filename4)
8435: stepName = "helpers.ClearInitialRelations"
8436: ClearInitialRelations(occurrence5)
8437: stepName = "occurrence5.PutTransform"
8438: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
8439: stepName = "helpers.AssemblyState"
8440: array131 = TypedArray("Occurrence", New Object() {occurrence5})
8441: AssemblyState(doc, array131, "View1", "Default", False)
8442: stepName = "helpers.CheckAssembly"
8443: CheckAssembly(doc, 2, 1, 0)
            Case "A09b"
8445: stepName = "helpers.Dependency"
8446: filename1 = Dependency("P01a")
8447: stepName = "doc.Occurrences.AddByFilename"
8448: occurrence2 = doc.Occurrences.AddByFilename(filename1)
8449: stepName = "helpers.ClearInitialRelations"
8450: ClearInitialRelations(occurrence2)
8451: stepName = "occurrence2.PutTransform"
8452: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
8453: stepName = "doc.Relations3d.AddGround"
8454: ground3 = doc.Relations3d.AddGround(occurrence2)
8455: stepName = "helpers.Dependency"
8456: filename4 = Dependency("P02a")
8457: stepName = "doc.Occurrences.AddByFilename"
8458: occurrence5 = doc.Occurrences.AddByFilename(filename4)
8459: stepName = "helpers.ClearInitialRelations"
8460: ClearInitialRelations(occurrence5)
8461: stepName = "occurrence5.PutTransform"
8462: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
8463: stepName = "helpers.AssemblyState"
8464: array132 = TypedArray("Occurrence", New Object() {occurrence5})
8465: AssemblyState(doc, array132, "View1", "View1", False)
8466: stepName = "helpers.CheckAssembly"
8467: CheckAssembly(doc, 2, 1, 0)
            Case "A10a"
8469: stepName = "helpers.Dependency"
8470: filename1 = Dependency("P01a")
8471: stepName = "doc.Occurrences.AddByFilename"
8472: occurrence2 = doc.Occurrences.AddByFilename(filename1)
8473: stepName = "helpers.ClearInitialRelations"
8474: ClearInitialRelations(occurrence2)
8475: stepName = "occurrence2.PutTransform"
8476: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
8477: stepName = "doc.Relations3d.AddGround"
8478: ground3 = doc.Relations3d.AddGround(occurrence2)
8479: stepName = "helpers.Dependency"
8480: filename4 = Dependency("P02a")
8481: stepName = "doc.Occurrences.AddByFilename"
8482: occurrence5 = doc.Occurrences.AddByFilename(filename4)
8483: stepName = "helpers.ClearInitialRelations"
8484: ClearInitialRelations(occurrence5)
8485: stepName = "occurrence5.PutTransform"
8486: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
8487: stepName = "helpers.ApplyAppearance"
8488: ApplyAppearance(doc, occurrence2, "blue", "occurrence")
8489: stepName = "helpers.CheckAssembly"
8490: CheckAssembly(doc, 2, 1, 0)
            Case "A10b"
8492: stepName = "helpers.Dependency"
8493: filename1 = Dependency("P01a")
8494: stepName = "doc.Occurrences.AddByFilename"
8495: occurrence2 = doc.Occurrences.AddByFilename(filename1)
8496: stepName = "helpers.ClearInitialRelations"
8497: ClearInitialRelations(occurrence2)
8498: stepName = "occurrence2.PutTransform"
8499: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
8500: stepName = "doc.Relations3d.AddGround"
8501: ground3 = doc.Relations3d.AddGround(occurrence2)
8502: stepName = "helpers.Dependency"
8503: filename4 = Dependency("P02a")
8504: stepName = "doc.Occurrences.AddByFilename"
8505: occurrence5 = doc.Occurrences.AddByFilename(filename4)
8506: stepName = "helpers.ClearInitialRelations"
8507: ClearInitialRelations(occurrence5)
8508: stepName = "occurrence5.PutTransform"
8509: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
8510: stepName = "helpers.ApplyAppearance"
8511: ApplyAppearance(doc, occurrence2, "green", "occurrence")
8512: stepName = "helpers.CheckAssembly"
8513: CheckAssembly(doc, 2, 1, 0)
            Case "A11a"
8515: stepName = "helpers.Dependency"
8516: filename1 = Dependency("P01a")
8517: stepName = "doc.Occurrences.AddByFilename"
8518: occurrence2 = doc.Occurrences.AddByFilename(filename1)
8519: stepName = "helpers.ClearInitialRelations"
8520: ClearInitialRelations(occurrence2)
8521: stepName = "occurrence2.PutTransform"
8522: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
8523: stepName = "doc.Relations3d.AddGround"
8524: ground3 = doc.Relations3d.AddGround(occurrence2)
8525: stepName = "helpers.Dependency"
8526: filename4 = Dependency("P01a")
8527: stepName = "doc.Occurrences.AddByFilename"
8528: occurrence5 = doc.Occurrences.AddByFilename(filename4)
8529: stepName = "helpers.ClearInitialRelations"
8530: ClearInitialRelations(occurrence5)
8531: stepName = "occurrence5.PutTransform"
8532: occurrence5.PutTransform(0.04, 0.0, 0.0, 0, 0, 1.5707963267948966)
8533: stepName = "helpers.CheckFree"
8534: CheckFree(occurrence5, "block2", "XYZ", "XYZ")
8535: stepName = "helpers.CheckPlacements"
8536: array133 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 40.0, 0.0, 0.0, 0.0, -1.0, 0.0, 1.0, 0.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0})
8537: CheckPlacements(doc, array133)
8538: stepName = "helpers.CheckAssembly"
8539: CheckAssembly(doc, 2, 1, 0)
            Case "A11b"
8541: stepName = "helpers.Dependency"
8542: filename1 = Dependency("P01a")
8543: stepName = "doc.Occurrences.AddByFilename"
8544: occurrence2 = doc.Occurrences.AddByFilename(filename1)
8545: stepName = "helpers.ClearInitialRelations"
8546: ClearInitialRelations(occurrence2)
8547: stepName = "occurrence2.PutTransform"
8548: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
8549: stepName = "doc.Relations3d.AddGround"
8550: ground3 = doc.Relations3d.AddGround(occurrence2)
8551: stepName = "helpers.Dependency"
8552: filename4 = Dependency("P01a")
8553: stepName = "doc.Occurrences.AddByFilename"
8554: occurrence5 = doc.Occurrences.AddByFilename(filename4)
8555: stepName = "helpers.ClearInitialRelations"
8556: ClearInitialRelations(occurrence5)
8557: stepName = "occurrence5.PutTransform"
8558: occurrence5.PutTransform(0.04, 0.0, 0.02, 3.141592653589793, 0, 0)
8559: stepName = "helpers.CheckFree"
8560: CheckFree(occurrence5, "block2", "XYZ", "XYZ")
8561: stepName = "helpers.CheckPlacements"
8562: array134 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 40.0, 0.0, 20.0, 1.0, 0.0, 0.0, 0.0, -1.0, 0.0, 0.0, 0.0, -1.0, 1.0, 1.0})
8563: CheckPlacements(doc, array134)
8564: stepName = "helpers.CheckAssembly"
8565: CheckAssembly(doc, 2, 1, 0)
            Case "A11c"
8567: stepName = "helpers.Dependency"
8568: filename1 = Dependency("P01a")
8569: stepName = "doc.Occurrences.AddByFilename"
8570: occurrence2 = doc.Occurrences.AddByFilename(filename1)
8571: stepName = "helpers.ClearInitialRelations"
8572: ClearInitialRelations(occurrence2)
8573: stepName = "occurrence2.PutTransform"
8574: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
8575: stepName = "doc.Relations3d.AddGround"
8576: ground3 = doc.Relations3d.AddGround(occurrence2)
8577: stepName = "helpers.Dependency"
8578: filename4 = Dependency("P01a")
8579: stepName = "doc.Occurrences.AddByFilename"
8580: occurrence5 = doc.Occurrences.AddByFilename(filename4)
8581: stepName = "helpers.ClearInitialRelations"
8582: ClearInitialRelations(occurrence5)
8583: stepName = "occurrence5.PutTransform"
8584: occurrence5.PutTransform(0.04, 0.0, 0.0, 0, 1.5707963267948966, 0)
8585: stepName = "helpers.CheckFree"
8586: CheckFree(occurrence5, "block2", "XYZ", "XYZ")
8587: stepName = "helpers.CheckPlacements"
8588: array135 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 40.0, 0.0, 0.0, 0.0, 0.0, 1.0, 0.0, 1.0, 0.0, -1.0, 0.0, 0.0, 1.0, 1.0})
8589: CheckPlacements(doc, array135)
8590: stepName = "helpers.CheckAssembly"
8591: CheckAssembly(doc, 2, 1, 0)
            Case "A12a"
8593: stepName = "helpers.SubAssemblyFile"
8594: filename1 = SubAssemblyFile(doc, "A12a/A12-sub", "A12-sub")
8595: stepName = "helpers.Dependency"
8596: filename2 = Dependency("P02a")
8597: stepName = "doc.Occurrences.AddByFilename"
8598: occurrence3 = doc.Occurrences.AddByFilename(filename2)
8599: stepName = "helpers.ClearInitialRelations"
8600: ClearInitialRelations(occurrence3)
8601: stepName = "occurrence3.PutTransform"
8602: occurrence3.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
8603: stepName = "doc.Relations3d.AddGround"
8604: ground4 = doc.Relations3d.AddGround(occurrence3)
8605: stepName = "doc.Occurrences.AddByFilename"
8606: occurrence5 = doc.Occurrences.AddByFilename(filename1)
8607: stepName = "helpers.ClearInitialRelations"
8608: ClearInitialRelations(occurrence5)
8609: stepName = "occurrence5.PutTransform"
8610: occurrence5.PutTransform(0.06, 0.0, 0.0, 0, 0, 0)
8611: stepName = "helpers.CheckFree"
8612: CheckFree(occurrence5, "sub", "XYZ", "XYZ")
8613: stepName = "helpers.CheckPlacements"
8614: array136 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0, 60.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 60.0, 0.0, 10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0})
8615: CheckPlacements(doc, array136)
8616: stepName = "helpers.CheckAssembly"
8617: CheckAssembly(doc, 2, 1, 0)
            Case "A12b"
8619: stepName = "helpers.SubAssemblyFile"
8620: filename1 = SubAssemblyFile(doc, "A12b/A12-sub", "A12-sub")
8621: stepName = "helpers.Dependency"
8622: filename2 = Dependency("P02a")
8623: stepName = "doc.Occurrences.AddByFilename"
8624: occurrence3 = doc.Occurrences.AddByFilename(filename2)
8625: stepName = "helpers.ClearInitialRelations"
8626: ClearInitialRelations(occurrence3)
8627: stepName = "occurrence3.PutTransform"
8628: occurrence3.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
8629: stepName = "doc.Relations3d.AddGround"
8630: ground4 = doc.Relations3d.AddGround(occurrence3)
8631: stepName = "doc.Occurrences.AddByFilename"
8632: occurrence5 = doc.Occurrences.AddByFilename(filename1)
8633: stepName = "helpers.ClearInitialRelations"
8634: ClearInitialRelations(occurrence5)
8635: stepName = "occurrence5.PutTransform"
8636: occurrence5.PutTransform(0.06, 0.0, 0.0, 0, 0, 0)
8637: stepName = "doc.Relations3d.AddGround"
8638: ground6 = doc.Relations3d.AddGround(occurrence5)
8639: stepName = "helpers.CheckPlacements"
8640: array137 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0, 60.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 60.0, 0.0, 10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0})
8641: CheckPlacements(doc, array137)
8642: stepName = "helpers.CheckAssembly"
8643: CheckAssembly(doc, 2, 2, 0)
            Case "A12c"
8645: stepName = "helpers.SubAssemblyFile"
8646: filename1 = SubAssemblyFile(doc, "A12c/A12-sub", "A12-sub")
8647: stepName = "helpers.Dependency"
8648: filename2 = Dependency("P02a")
8649: stepName = "doc.Occurrences.AddByFilename"
8650: occurrence3 = doc.Occurrences.AddByFilename(filename2)
8651: stepName = "helpers.ClearInitialRelations"
8652: ClearInitialRelations(occurrence3)
8653: stepName = "occurrence3.PutTransform"
8654: occurrence3.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
8655: stepName = "doc.Relations3d.AddGround"
8656: ground4 = doc.Relations3d.AddGround(occurrence3)
8657: stepName = "doc.Occurrences.AddByFilename"
8658: occurrence5 = doc.Occurrences.AddByFilename(filename1)
8659: stepName = "helpers.ClearInitialRelations"
8660: ClearInitialRelations(occurrence5)
8661: stepName = "occurrence5.PutTransform"
8662: occurrence5.PutTransform(0.06, 0.0, 0.0, 0, 0, 1.5707963267948966)
8663: stepName = "helpers.CheckFree"
8664: CheckFree(occurrence5, "sub", "XYZ", "XYZ")
8665: stepName = "helpers.CheckPlacements"
8666: array138 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0, 60.0, 0.0, 0.0, 0.0, -1.0, 0.0, 1.0, 0.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 60.0, 0.0, 10.0, 0.0, -1.0, 0.0, 1.0, 0.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0})
8667: CheckPlacements(doc, array138)
8668: stepName = "helpers.CheckAssembly"
8669: CheckAssembly(doc, 2, 1, 0)
            Case "A13a"
8671: stepName = "helpers.SubAssemblyFile"
8672: filename1 = SubAssemblyFile(doc, "A13a/A13-pair", "A13-pair")
8673: stepName = "helpers.SubAssemblyFile"
8674: filename2 = SubAssemblyFile(doc, "A13a/A13-mid", "A13-mid")
8675: stepName = "doc.Occurrences.AddByFilename"
8676: occurrence3 = doc.Occurrences.AddByFilename(filename2)
8677: stepName = "helpers.ClearInitialRelations"
8678: ClearInitialRelations(occurrence3)
8679: stepName = "occurrence3.PutTransform"
8680: occurrence3.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
8681: stepName = "doc.Relations3d.AddGround"
8682: ground4 = doc.Relations3d.AddGround(occurrence3)
8683: stepName = "helpers.CheckPlacements"
8684: array139 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 0.0, 0.0, 10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0})
8685: CheckPlacements(doc, array139)
8686: stepName = "helpers.CheckAssembly"
8687: CheckAssembly(doc, 1, 1, 0)
            Case "A13b"
8689: stepName = "helpers.SubAssemblyFile"
8690: filename1 = SubAssemblyFile(doc, "A13b/A13-pair", "A13-pair")
8691: stepName = "helpers.SubAssemblyFile"
8692: filename2 = SubAssemblyFile(doc, "A13b/A13-mid", "A13-mid")
8693: stepName = "doc.Occurrences.AddByFilename"
8694: occurrence3 = doc.Occurrences.AddByFilename(filename2)
8695: stepName = "helpers.ClearInitialRelations"
8696: ClearInitialRelations(occurrence3)
8697: stepName = "occurrence3.PutTransform"
8698: occurrence3.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
8699: stepName = "doc.Relations3d.AddGround"
8700: ground4 = doc.Relations3d.AddGround(occurrence3)
8701: stepName = "doc.Occurrences.AddByFilename"
8702: occurrence5 = doc.Occurrences.AddByFilename(filename2)
8703: stepName = "helpers.ClearInitialRelations"
8704: ClearInitialRelations(occurrence5)
8705: stepName = "occurrence5.PutTransform"
8706: occurrence5.PutTransform(0.08, 0.0, 0.0, 0, 0, 1.5707963267948966)
8707: stepName = "helpers.CheckFree"
8708: CheckFree(occurrence5, "mid2", "XYZ", "XYZ")
8709: stepName = "helpers.CheckPlacements"
8710: array140 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 0.0, 0.0, 10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0, 80.0, 0.0, 0.0, 0.0, -1.0, 0.0, 1.0, 0.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0, 80.0, 0.0, 0.0, 0.0, -1.0, 0.0, 1.0, 0.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 80.0, 0.0, 10.0, 0.0, -1.0, 0.0, 1.0, 0.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0})
8711: CheckPlacements(doc, array140)
8712: stepName = "helpers.CheckAssembly"
8713: CheckAssembly(doc, 2, 1, 0)
            Case "A14a"
8715: stepName = "helpers.Dependency"
8716: filename1 = Dependency("P01a")
8717: stepName = "doc.Occurrences.AddByFilename"
8718: occurrence2 = doc.Occurrences.AddByFilename(filename1)
8719: stepName = "helpers.ClearInitialRelations"
8720: ClearInitialRelations(occurrence2)
8721: stepName = "occurrence2.PutTransform"
8722: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
8723: stepName = "doc.Relations3d.AddGround"
8724: ground3 = doc.Relations3d.AddGround(occurrence2)
8725: stepName = "helpers.Dependency"
8726: filename4 = Dependency("P01a")
8727: stepName = "doc.Occurrences.AddByFilename"
8728: occurrence5 = doc.Occurrences.AddByFilename(filename4)
8729: stepName = "helpers.ClearInitialRelations"
8730: ClearInitialRelations(occurrence5)
8731: stepName = "occurrence5.PutTransform"
8732: occurrence5.PutTransform(0.0, 0.0, 0.01, 0, 0, 0)
8733: stepName = "occurrence5.OccurrenceDocument.Models.Item"
8734: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
8735: stepName = "helpers.FaceAt"
8736: face7 = FaceAt(componentmodel6, 0.0, 0.0, 0.0, 0, 0, -1)
8737: stepName = "doc.CreateReference"
8738: reference8 = doc.CreateReference(occurrence5, face7)
8739: stepName = "occurrence2.OccurrenceDocument.Models.Item"
8740: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
8741: stepName = "helpers.FaceAt"
8742: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.01, 0, 0, 1)
8743: stepName = "doc.CreateReference"
8744: reference11 = doc.CreateReference(occurrence2, face10)
8745: stepName = "doc.Relations3d.AddPlanar"
8746: array141 = TypedArray("Double", New Object() {0.0, 0.0, 0.0})
8747: array142 = TypedArray("Double", New Object() {0.0, 0.0, 0.01})
8748: relation12 = doc.Relations3d.AddPlanar(reference8, reference11, False, array141, array142)
8749: stepName = "relation12.FixedOffset"
8750: relation12.FixedOffset = True
8751: stepName = "relation12.Offset"
8752: relation12.Offset = 0.0
8753: stepName = "relation12.NormalsAligned"
8754: relation12.NormalsAligned = False
8755: stepName = "occurrence5.OccurrenceDocument.Models.Item"
8756: componentmodel13 = occurrence5.OccurrenceDocument.Models.Item(1)
8757: stepName = "helpers.FaceAt"
8758: face14 = FaceAt(componentmodel13, 0.01, 0.0, 0.005, 1, 0, 0)
8759: stepName = "doc.CreateReference"
8760: reference15 = doc.CreateReference(occurrence5, face14)
8761: stepName = "occurrence2.OccurrenceDocument.Models.Item"
8762: componentmodel16 = occurrence2.OccurrenceDocument.Models.Item(1)
8763: stepName = "helpers.FaceAt"
8764: face17 = FaceAt(componentmodel16, 0.01, 0.0, 0.005, 1, 0, 0)
8765: stepName = "doc.CreateReference"
8766: reference18 = doc.CreateReference(occurrence2, face17)
8767: stepName = "doc.Relations3d.AddPlanar"
8768: array143 = TypedArray("Double", New Object() {0.01, 0.0, 0.005})
8769: array144 = TypedArray("Double", New Object() {0.01, 0.0, 0.005})
8770: relation19 = doc.Relations3d.AddPlanar(reference15, reference18, True, array143, array144)
8771: stepName = "relation19.FixedOffset"
8772: relation19.FixedOffset = True
8773: stepName = "relation19.Offset"
8774: relation19.Offset = 0.0
8775: stepName = "relation19.NormalsAligned"
8776: relation19.NormalsAligned = True
8777: stepName = "occurrence5.OccurrenceDocument.Models.Item"
8778: componentmodel20 = occurrence5.OccurrenceDocument.Models.Item(1)
8779: stepName = "helpers.FaceAt"
8780: face21 = FaceAt(componentmodel20, 0.0, 0.015, 0.005, 0, 1, 0)
8781: stepName = "doc.CreateReference"
8782: reference22 = doc.CreateReference(occurrence5, face21)
8783: stepName = "occurrence2.OccurrenceDocument.Models.Item"
8784: componentmodel23 = occurrence2.OccurrenceDocument.Models.Item(1)
8785: stepName = "helpers.FaceAt"
8786: face24 = FaceAt(componentmodel23, 0.0, 0.015, 0.005, 0, 1, 0)
8787: stepName = "doc.CreateReference"
8788: reference25 = doc.CreateReference(occurrence2, face24)
8789: stepName = "doc.Relations3d.AddPlanar"
8790: array145 = TypedArray("Double", New Object() {0.0, 0.015, 0.005})
8791: array146 = TypedArray("Double", New Object() {0.0, 0.015, 0.005})
8792: relation26 = doc.Relations3d.AddPlanar(reference22, reference25, True, array145, array146)
8793: stepName = "relation26.FixedOffset"
8794: relation26.FixedOffset = True
8795: stepName = "relation26.Offset"
8796: relation26.Offset = 0.0
8797: stepName = "relation26.NormalsAligned"
8798: relation26.NormalsAligned = True
8799: stepName = "helpers.CheckJoint"
8800: CheckJoint(relation12, "planar", 0.0, 0.0, False)
8801: stepName = "helpers.CheckJoint"
8802: CheckJoint(relation19, "planar", 0.0, 0.0, True)
8803: stepName = "helpers.CheckJoint"
8804: CheckJoint(relation26, "planar", 0.0, 0.0, True)
8805: stepName = "helpers.CheckFree"
8806: CheckFree(occurrence5, "block2", "", "")
8807: stepName = "helpers.CheckPlacements"
8808: array147 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 0.0, 0.0, 10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0})
8809: CheckPlacements(doc, array147)
8810: stepName = "helpers.CheckAssembly"
8811: CheckAssembly(doc, 2, 4, 3)
            Case "A14b"
8813: stepName = "helpers.Dependency"
8814: filename1 = Dependency("P01a")
8815: stepName = "doc.Occurrences.AddByFilename"
8816: occurrence2 = doc.Occurrences.AddByFilename(filename1)
8817: stepName = "helpers.ClearInitialRelations"
8818: ClearInitialRelations(occurrence2)
8819: stepName = "occurrence2.PutTransform"
8820: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
8821: stepName = "doc.Relations3d.AddGround"
8822: ground3 = doc.Relations3d.AddGround(occurrence2)
8823: stepName = "helpers.Dependency"
8824: filename4 = Dependency("P01a")
8825: stepName = "doc.Occurrences.AddByFilename"
8826: occurrence5 = doc.Occurrences.AddByFilename(filename4)
8827: stepName = "helpers.ClearInitialRelations"
8828: ClearInitialRelations(occurrence5)
8829: stepName = "occurrence5.PutTransform"
8830: occurrence5.PutTransform(0.005, 0.0, 0.01, 0, 0, 0)
8831: stepName = "occurrence5.OccurrenceDocument.Models.Item"
8832: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
8833: stepName = "helpers.FaceAt"
8834: face7 = FaceAt(componentmodel6, 0.0, 0.0, 0.0, 0, 0, -1)
8835: stepName = "doc.CreateReference"
8836: reference8 = doc.CreateReference(occurrence5, face7)
8837: stepName = "occurrence2.OccurrenceDocument.Models.Item"
8838: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
8839: stepName = "helpers.FaceAt"
8840: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.01, 0, 0, 1)
8841: stepName = "doc.CreateReference"
8842: reference11 = doc.CreateReference(occurrence2, face10)
8843: stepName = "doc.Relations3d.AddPlanar"
8844: array148 = TypedArray("Double", New Object() {0.0, 0.0, 0.0})
8845: array149 = TypedArray("Double", New Object() {0.0, 0.0, 0.01})
8846: relation12 = doc.Relations3d.AddPlanar(reference8, reference11, False, array148, array149)
8847: stepName = "relation12.FixedOffset"
8848: relation12.FixedOffset = True
8849: stepName = "relation12.Offset"
8850: relation12.Offset = 0.0
8851: stepName = "relation12.NormalsAligned"
8852: relation12.NormalsAligned = False
8853: stepName = "occurrence5.OccurrenceDocument.Models.Item"
8854: componentmodel13 = occurrence5.OccurrenceDocument.Models.Item(1)
8855: stepName = "helpers.FaceAt"
8856: face14 = FaceAt(componentmodel13, 0.01, 0.0, 0.005, 1, 0, 0)
8857: stepName = "doc.CreateReference"
8858: reference15 = doc.CreateReference(occurrence5, face14)
8859: stepName = "occurrence2.OccurrenceDocument.Models.Item"
8860: componentmodel16 = occurrence2.OccurrenceDocument.Models.Item(1)
8861: stepName = "helpers.FaceAt"
8862: face17 = FaceAt(componentmodel16, 0.01, 0.0, 0.005, 1, 0, 0)
8863: stepName = "doc.CreateReference"
8864: reference18 = doc.CreateReference(occurrence2, face17)
8865: stepName = "doc.Relations3d.AddPlanar"
8866: array150 = TypedArray("Double", New Object() {0.01, 0.0, 0.005})
8867: array151 = TypedArray("Double", New Object() {0.01, 0.0, 0.005})
8868: relation19 = doc.Relations3d.AddPlanar(reference15, reference18, True, array150, array151)
8869: stepName = "relation19.FixedOffset"
8870: relation19.FixedOffset = True
8871: stepName = "relation19.Offset"
8872: relation19.Offset = -0.005
8873: stepName = "relation19.NormalsAligned"
8874: relation19.NormalsAligned = True
8875: stepName = "occurrence5.OccurrenceDocument.Models.Item"
8876: componentmodel20 = occurrence5.OccurrenceDocument.Models.Item(1)
8877: stepName = "helpers.FaceAt"
8878: face21 = FaceAt(componentmodel20, 0.0, 0.015, 0.005, 0, 1, 0)
8879: stepName = "doc.CreateReference"
8880: reference22 = doc.CreateReference(occurrence5, face21)
8881: stepName = "occurrence2.OccurrenceDocument.Models.Item"
8882: componentmodel23 = occurrence2.OccurrenceDocument.Models.Item(1)
8883: stepName = "helpers.FaceAt"
8884: face24 = FaceAt(componentmodel23, 0.0, 0.015, 0.005, 0, 1, 0)
8885: stepName = "doc.CreateReference"
8886: reference25 = doc.CreateReference(occurrence2, face24)
8887: stepName = "doc.Relations3d.AddPlanar"
8888: array152 = TypedArray("Double", New Object() {0.0, 0.015, 0.005})
8889: array153 = TypedArray("Double", New Object() {0.0, 0.015, 0.005})
8890: relation26 = doc.Relations3d.AddPlanar(reference22, reference25, True, array152, array153)
8891: stepName = "relation26.FixedOffset"
8892: relation26.FixedOffset = True
8893: stepName = "relation26.Offset"
8894: relation26.Offset = 0.0
8895: stepName = "relation26.NormalsAligned"
8896: relation26.NormalsAligned = True
8897: stepName = "helpers.CheckJoint"
8898: CheckJoint(relation12, "planar", 0.0, 0.0, False)
8899: stepName = "helpers.CheckJoint"
8900: CheckJoint(relation19, "planar", -0.005, 0.0, True)
8901: stepName = "helpers.CheckJoint"
8902: CheckJoint(relation26, "planar", 0.0, 0.0, True)
8903: stepName = "helpers.CheckFree"
8904: CheckFree(occurrence5, "block2", "", "")
8905: stepName = "helpers.CheckPlacements"
8906: array154 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 5.0, 0.0, 10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0})
8907: CheckPlacements(doc, array154)
8908: stepName = "helpers.CheckAssembly"
8909: CheckAssembly(doc, 2, 4, 3)
            Case "A14c"
8911: stepName = "helpers.Dependency"
8912: filename1 = Dependency("P01a")
8913: stepName = "doc.Occurrences.AddByFilename"
8914: occurrence2 = doc.Occurrences.AddByFilename(filename1)
8915: stepName = "helpers.ClearInitialRelations"
8916: ClearInitialRelations(occurrence2)
8917: stepName = "occurrence2.PutTransform"
8918: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
8919: stepName = "doc.Relations3d.AddGround"
8920: ground3 = doc.Relations3d.AddGround(occurrence2)
8921: stepName = "helpers.Dependency"
8922: filename4 = Dependency("P01a")
8923: stepName = "doc.Occurrences.AddByFilename"
8924: occurrence5 = doc.Occurrences.AddByFilename(filename4)
8925: stepName = "helpers.ClearInitialRelations"
8926: ClearInitialRelations(occurrence5)
8927: stepName = "occurrence5.PutTransform"
8928: occurrence5.PutTransform(0.0, 0.0, 0.01, 0, 0, 3.141592653589793)
8929: stepName = "occurrence5.OccurrenceDocument.Models.Item"
8930: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
8931: stepName = "helpers.FaceAt"
8932: face7 = FaceAt(componentmodel6, 0.0, 0.0, 0.0, 0, 0, -1)
8933: stepName = "doc.CreateReference"
8934: reference8 = doc.CreateReference(occurrence5, face7)
8935: stepName = "occurrence2.OccurrenceDocument.Models.Item"
8936: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
8937: stepName = "helpers.FaceAt"
8938: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.01, 0, 0, 1)
8939: stepName = "doc.CreateReference"
8940: reference11 = doc.CreateReference(occurrence2, face10)
8941: stepName = "doc.Relations3d.AddPlanar"
8942: array155 = TypedArray("Double", New Object() {0.0, 0.0, 0.0})
8943: array156 = TypedArray("Double", New Object() {0.0, 0.0, 0.01})
8944: relation12 = doc.Relations3d.AddPlanar(reference8, reference11, False, array155, array156)
8945: stepName = "relation12.FixedOffset"
8946: relation12.FixedOffset = True
8947: stepName = "relation12.Offset"
8948: relation12.Offset = 0.0
8949: stepName = "relation12.NormalsAligned"
8950: relation12.NormalsAligned = False
8951: stepName = "occurrence5.OccurrenceDocument.Models.Item"
8952: componentmodel13 = occurrence5.OccurrenceDocument.Models.Item(1)
8953: stepName = "helpers.FaceAt"
8954: face14 = FaceAt(componentmodel13, -0.01, 0.0, 0.005, -1, 0, 0)
8955: stepName = "doc.CreateReference"
8956: reference15 = doc.CreateReference(occurrence5, face14)
8957: stepName = "occurrence2.OccurrenceDocument.Models.Item"
8958: componentmodel16 = occurrence2.OccurrenceDocument.Models.Item(1)
8959: stepName = "helpers.FaceAt"
8960: face17 = FaceAt(componentmodel16, 0.01, 0.0, 0.005, 1, 0, 0)
8961: stepName = "doc.CreateReference"
8962: reference18 = doc.CreateReference(occurrence2, face17)
8963: stepName = "doc.Relations3d.AddPlanar"
8964: array157 = TypedArray("Double", New Object() {-0.01, 0.0, 0.005})
8965: array158 = TypedArray("Double", New Object() {0.01, 0.0, 0.005})
8966: relation19 = doc.Relations3d.AddPlanar(reference15, reference18, True, array157, array158)
8967: stepName = "relation19.FixedOffset"
8968: relation19.FixedOffset = True
8969: stepName = "relation19.Offset"
8970: relation19.Offset = 0.0
8971: stepName = "relation19.NormalsAligned"
8972: relation19.NormalsAligned = True
8973: stepName = "occurrence5.OccurrenceDocument.Models.Item"
8974: componentmodel20 = occurrence5.OccurrenceDocument.Models.Item(1)
8975: stepName = "helpers.FaceAt"
8976: face21 = FaceAt(componentmodel20, 0.0, -0.015, 0.005, 0, -1, 0)
8977: stepName = "doc.CreateReference"
8978: reference22 = doc.CreateReference(occurrence5, face21)
8979: stepName = "occurrence2.OccurrenceDocument.Models.Item"
8980: componentmodel23 = occurrence2.OccurrenceDocument.Models.Item(1)
8981: stepName = "helpers.FaceAt"
8982: face24 = FaceAt(componentmodel23, 0.0, 0.015, 0.005, 0, 1, 0)
8983: stepName = "doc.CreateReference"
8984: reference25 = doc.CreateReference(occurrence2, face24)
8985: stepName = "doc.Relations3d.AddPlanar"
8986: array159 = TypedArray("Double", New Object() {0.0, -0.015, 0.005})
8987: array160 = TypedArray("Double", New Object() {0.0, 0.015, 0.005})
8988: relation26 = doc.Relations3d.AddPlanar(reference22, reference25, True, array159, array160)
8989: stepName = "relation26.FixedOffset"
8990: relation26.FixedOffset = True
8991: stepName = "relation26.Offset"
8992: relation26.Offset = 0.0
8993: stepName = "relation26.NormalsAligned"
8994: relation26.NormalsAligned = True
8995: stepName = "helpers.CheckJoint"
8996: CheckJoint(relation12, "planar", 0.0, 0.0, False)
8997: stepName = "helpers.CheckJoint"
8998: CheckJoint(relation19, "planar", 0.0, 0.0, True)
8999: stepName = "helpers.CheckJoint"
9000: CheckJoint(relation26, "planar", 0.0, 0.0, True)
9001: stepName = "helpers.CheckFree"
9002: CheckFree(occurrence5, "block2", "", "")
9003: stepName = "helpers.CheckPlacements"
9004: array161 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 0.0, 0.0, 10.0, -1.0, 0.0, 0.0, 0.0, -1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0})
9005: CheckPlacements(doc, array161)
9006: stepName = "helpers.CheckAssembly"
9007: CheckAssembly(doc, 2, 4, 3)
            Case "A15a"
9009: stepName = "helpers.Dependency"
9010: filename1 = Dependency("P02a")
9011: stepName = "doc.Occurrences.AddByFilename"
9012: occurrence2 = doc.Occurrences.AddByFilename(filename1)
9013: stepName = "helpers.ClearInitialRelations"
9014: ClearInitialRelations(occurrence2)
9015: stepName = "occurrence2.PutTransform"
9016: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
9017: stepName = "doc.Relations3d.AddGround"
9018: ground3 = doc.Relations3d.AddGround(occurrence2)
9019: stepName = "helpers.Dependency"
9020: filename4 = Dependency("P01a")
9021: stepName = "doc.Occurrences.AddByFilename"
9022: occurrence5 = doc.Occurrences.AddByFilename(filename4)
9023: stepName = "helpers.ClearInitialRelations"
9024: ClearInitialRelations(occurrence5)
9025: stepName = "occurrence5.PutTransform"
9026: occurrence5.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
9027: stepName = "helpers.AxialZ"
9028: axial6 = AxialZ(doc, occurrence5, occurrence2, True)
9029: stepName = "occurrence5.OccurrenceDocument.Models.Item"
9030: componentmodel7 = occurrence5.OccurrenceDocument.Models.Item(1)
9031: stepName = "helpers.FaceAt"
9032: face8 = FaceAt(componentmodel7, 0.0, 0.0, 0.0, 0, 0, -1)
9033: stepName = "doc.CreateReference"
9034: reference9 = doc.CreateReference(occurrence5, face8)
9035: stepName = "occurrence2.OccurrenceDocument.Models.Item"
9036: componentmodel10 = occurrence2.OccurrenceDocument.Models.Item(1)
9037: stepName = "helpers.FaceAt"
9038: face11 = FaceAt(componentmodel10, 0.025, 0.0, 0.0, 0, 0, -1)
9039: stepName = "doc.CreateReference"
9040: reference12 = doc.CreateReference(occurrence2, face11)
9041: stepName = "doc.Relations3d.AddPlanar"
9042: array162 = TypedArray("Double", New Object() {0.0, 0.0, 0.0})
9043: array163 = TypedArray("Double", New Object() {0.025, 0.0, 0.0})
9044: relation13 = doc.Relations3d.AddPlanar(reference9, reference12, True, array162, array163)
9045: stepName = "relation13.FixedOffset"
9046: relation13.FixedOffset = True
9047: stepName = "relation13.Offset"
9048: relation13.Offset = 0.0
9049: stepName = "relation13.NormalsAligned"
9050: relation13.NormalsAligned = True
9051: stepName = "helpers.CardNote"
9052: CardNote("no limit stored: Solid Edge stores no rotation, cone or in-plane limit through its API")
9053: stepName = "occurrence5.PutTransform"
9054: occurrence5.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
9055: stepName = "helpers.CheckJoint"
9056: CheckJoint(axial6, "axialz", 0.0, 0.0, True)
9057: stepName = "helpers.CheckJoint"
9058: CheckJoint(relation13, "planar", 0.0, 0.0, True)
9059: stepName = "helpers.CheckFree"
9060: CheckFree(occurrence5, "block", "Z", "")
9061: stepName = "helpers.CheckPlacements"
9062: array164 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0})
9063: CheckPlacements(doc, array164)
9064: stepName = "helpers.CheckAssembly"
9065: CheckAssembly(doc, 2, 3, 2)
            Case "A15b"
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
9084: occurrence5.PutTransform(0.0, 0.0, 0.0, 0, 0, 0.5235987755982988)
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
9100: array165 = TypedArray("Double", New Object() {0.0, 0.0, 0.0})
9101: array166 = TypedArray("Double", New Object() {0.025, 0.0, 0.0})
9102: relation13 = doc.Relations3d.AddPlanar(reference9, reference12, True, array165, array166)
9103: stepName = "relation13.FixedOffset"
9104: relation13.FixedOffset = True
9105: stepName = "relation13.Offset"
9106: relation13.Offset = 0.0
9107: stepName = "relation13.NormalsAligned"
9108: relation13.NormalsAligned = True
9109: stepName = "helpers.CardNote"
9110: CardNote("no limit stored: Solid Edge stores no rotation, cone or in-plane limit through its API")
9111: stepName = "occurrence5.PutTransform"
9112: occurrence5.PutTransform(0.0, 0.0, 0.0, 0, 0, 0.5235987755982988)
9113: stepName = "helpers.CheckJoint"
9114: CheckJoint(axial6, "axialz", 0.0, 0.0, True)
9115: stepName = "helpers.CheckJoint"
9116: CheckJoint(relation13, "planar", 0.0, 0.0, True)
9117: stepName = "helpers.CheckFree"
9118: CheckFree(occurrence5, "block", "Z", "")
9119: stepName = "helpers.CheckPlacements"
9120: array167 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0, 0.0, 0.0, 0.0, 0.866025, -0.5, 0.0, 0.5, 0.866025, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0})
9121: CheckPlacements(doc, array167)
9122: stepName = "helpers.CheckAssembly"
9123: CheckAssembly(doc, 2, 3, 2)
            Case "A15c"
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
9142: occurrence5.PutTransform(0.0, 0.0, 0.0, 0, 0, 1.5707963267948966)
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
9158: array168 = TypedArray("Double", New Object() {0.0, 0.0, 0.0})
9159: array169 = TypedArray("Double", New Object() {0.025, 0.0, 0.0})
9160: relation13 = doc.Relations3d.AddPlanar(reference9, reference12, True, array168, array169)
9161: stepName = "relation13.FixedOffset"
9162: relation13.FixedOffset = True
9163: stepName = "relation13.Offset"
9164: relation13.Offset = 0.0
9165: stepName = "relation13.NormalsAligned"
9166: relation13.NormalsAligned = True
9167: stepName = "helpers.CardNote"
9168: CardNote("no limit stored: Solid Edge stores no rotation, cone or in-plane limit through its API")
9169: stepName = "occurrence5.PutTransform"
9170: occurrence5.PutTransform(0.0, 0.0, 0.0, 0, 0, 1.5707963267948966)
9171: stepName = "helpers.CheckJoint"
9172: CheckJoint(axial6, "axialz", 0.0, 0.0, True)
9173: stepName = "helpers.CheckJoint"
9174: CheckJoint(relation13, "planar", 0.0, 0.0, True)
9175: stepName = "helpers.CheckFree"
9176: CheckFree(occurrence5, "block", "Z", "")
9177: stepName = "helpers.CheckPlacements"
9178: array170 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0, 0.0, 0.0, 0.0, 0.0, -1.0, 0.0, 1.0, 0.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0})
9179: CheckPlacements(doc, array170)
9180: stepName = "helpers.CheckAssembly"
9181: CheckAssembly(doc, 2, 3, 2)
            Case "A16a"
9183: stepName = "helpers.Dependency"
9184: filename1 = Dependency("P01a")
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
9200: occurrence5.PutTransform(0.0, 0.0, 0.01, 0, 0, 0)
9201: stepName = "occurrence5.OccurrenceDocument.Models.Item"
9202: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
9203: stepName = "helpers.FaceAt"
9204: face7 = FaceAt(componentmodel6, 0.0, 0.0, 0.0, 0, 0, -1)
9205: stepName = "doc.CreateReference"
9206: reference8 = doc.CreateReference(occurrence5, face7)
9207: stepName = "occurrence2.OccurrenceDocument.Models.Item"
9208: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
9209: stepName = "helpers.FaceAt"
9210: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.01, 0, 0, 1)
9211: stepName = "doc.CreateReference"
9212: reference11 = doc.CreateReference(occurrence2, face10)
9213: stepName = "doc.Relations3d.AddPlanar"
9214: array171 = TypedArray("Double", New Object() {0.0, 0.0, 0.0})
9215: array172 = TypedArray("Double", New Object() {0.0, 0.0, 0.01})
9216: relation12 = doc.Relations3d.AddPlanar(reference8, reference11, False, array171, array172)
9217: stepName = "relation12.FixedOffset"
9218: relation12.FixedOffset = True
9219: stepName = "relation12.Offset"
9220: relation12.Offset = 0.0
9221: stepName = "relation12.NormalsAligned"
9222: relation12.NormalsAligned = False
9223: stepName = "helpers.PlaneAlign"
9224: relation13 = PlaneAlign(doc, occurrence5, "XZ", occurrence2, "XZ", True, 0.0, 0.0, 0.0, False)
9225: stepName = "helpers.PlaneAlign"
9226: relation14 = PlaneAlign(doc, occurrence5, "YZ", occurrence2, "YZ", True, 0.0, -0.02, 0.02, True)
9227: stepName = "occurrence5.PutTransform"
9228: occurrence5.PutTransform(0.0, 0.0, 0.01, 0, 0, 0)
9229: stepName = "helpers.CheckJoint"
9230: CheckJoint(relation12, "planar", 0.0, 0.0, False)
9231: stepName = "helpers.CheckJoint"
9232: CheckJoint(relation13, "planar", 0.0, 0.0, True)
9233: stepName = "helpers.CheckJoint"
9234: CheckJoint(relation14, "ranged", -0.02, 0.02, True)
9235: stepName = "helpers.CheckFree"
9236: CheckFree(occurrence5, "block2", "", "X")
9237: stepName = "helpers.CheckPlacements"
9238: array173 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 0.0, 0.0, 10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0})
9239: CheckPlacements(doc, array173)
9240: stepName = "helpers.CheckAssembly"
9241: CheckAssembly(doc, 2, 4, 3)
            Case "A16b"
9243: stepName = "helpers.Dependency"
9244: filename1 = Dependency("P01a")
9245: stepName = "doc.Occurrences.AddByFilename"
9246: occurrence2 = doc.Occurrences.AddByFilename(filename1)
9247: stepName = "helpers.ClearInitialRelations"
9248: ClearInitialRelations(occurrence2)
9249: stepName = "occurrence2.PutTransform"
9250: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
9251: stepName = "doc.Relations3d.AddGround"
9252: ground3 = doc.Relations3d.AddGround(occurrence2)
9253: stepName = "helpers.Dependency"
9254: filename4 = Dependency("P01a")
9255: stepName = "doc.Occurrences.AddByFilename"
9256: occurrence5 = doc.Occurrences.AddByFilename(filename4)
9257: stepName = "helpers.ClearInitialRelations"
9258: ClearInitialRelations(occurrence5)
9259: stepName = "occurrence5.PutTransform"
9260: occurrence5.PutTransform(0.02, 0.0, 0.01, 0, 0, 0)
9261: stepName = "occurrence5.OccurrenceDocument.Models.Item"
9262: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
9263: stepName = "helpers.FaceAt"
9264: face7 = FaceAt(componentmodel6, 0.0, 0.0, 0.0, 0, 0, -1)
9265: stepName = "doc.CreateReference"
9266: reference8 = doc.CreateReference(occurrence5, face7)
9267: stepName = "occurrence2.OccurrenceDocument.Models.Item"
9268: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
9269: stepName = "helpers.FaceAt"
9270: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.01, 0, 0, 1)
9271: stepName = "doc.CreateReference"
9272: reference11 = doc.CreateReference(occurrence2, face10)
9273: stepName = "doc.Relations3d.AddPlanar"
9274: array174 = TypedArray("Double", New Object() {0.0, 0.0, 0.0})
9275: array175 = TypedArray("Double", New Object() {0.0, 0.0, 0.01})
9276: relation12 = doc.Relations3d.AddPlanar(reference8, reference11, False, array174, array175)
9277: stepName = "relation12.FixedOffset"
9278: relation12.FixedOffset = True
9279: stepName = "relation12.Offset"
9280: relation12.Offset = 0.0
9281: stepName = "relation12.NormalsAligned"
9282: relation12.NormalsAligned = False
9283: stepName = "helpers.PlaneAlign"
9284: relation13 = PlaneAlign(doc, occurrence5, "XZ", occurrence2, "XZ", True, 0.0, 0.0, 0.0, False)
9285: stepName = "helpers.PlaneAlign"
9286: relation14 = PlaneAlign(doc, occurrence5, "YZ", occurrence2, "YZ", True, 0.02, -0.02, 0.02, True)
9287: stepName = "occurrence5.PutTransform"
9288: occurrence5.PutTransform(0.02, 0.0, 0.01, 0, 0, 0)
9289: stepName = "helpers.CheckJoint"
9290: CheckJoint(relation12, "planar", 0.0, 0.0, False)
9291: stepName = "helpers.CheckJoint"
9292: CheckJoint(relation13, "planar", 0.0, 0.0, True)
9293: stepName = "helpers.CheckJoint"
9294: CheckJoint(relation14, "ranged", -0.02, 0.02, True)
9295: stepName = "helpers.CheckFree"
9296: CheckFree(occurrence5, "block2", "", "X")
9297: stepName = "helpers.CheckPlacements"
9298: array176 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 20.0, 0.0, 10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0})
9299: CheckPlacements(doc, array176)
9300: stepName = "helpers.CheckAssembly"
9301: CheckAssembly(doc, 2, 4, 3)
            Case "A16c"
9303: stepName = "helpers.Dependency"
9304: filename1 = Dependency("P01a")
9305: stepName = "doc.Occurrences.AddByFilename"
9306: occurrence2 = doc.Occurrences.AddByFilename(filename1)
9307: stepName = "helpers.ClearInitialRelations"
9308: ClearInitialRelations(occurrence2)
9309: stepName = "occurrence2.PutTransform"
9310: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
9311: stepName = "doc.Relations3d.AddGround"
9312: ground3 = doc.Relations3d.AddGround(occurrence2)
9313: stepName = "helpers.Dependency"
9314: filename4 = Dependency("P01a")
9315: stepName = "doc.Occurrences.AddByFilename"
9316: occurrence5 = doc.Occurrences.AddByFilename(filename4)
9317: stepName = "helpers.ClearInitialRelations"
9318: ClearInitialRelations(occurrence5)
9319: stepName = "occurrence5.PutTransform"
9320: occurrence5.PutTransform(0.04, 0.0, 0.01, 0, 0, 0)
9321: stepName = "occurrence5.OccurrenceDocument.Models.Item"
9322: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
9323: stepName = "helpers.FaceAt"
9324: face7 = FaceAt(componentmodel6, 0.0, 0.0, 0.0, 0, 0, -1)
9325: stepName = "doc.CreateReference"
9326: reference8 = doc.CreateReference(occurrence5, face7)
9327: stepName = "occurrence2.OccurrenceDocument.Models.Item"
9328: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
9329: stepName = "helpers.FaceAt"
9330: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.01, 0, 0, 1)
9331: stepName = "doc.CreateReference"
9332: reference11 = doc.CreateReference(occurrence2, face10)
9333: stepName = "doc.Relations3d.AddPlanar"
9334: array177 = TypedArray("Double", New Object() {0.0, 0.0, 0.0})
9335: array178 = TypedArray("Double", New Object() {0.0, 0.0, 0.01})
9336: relation12 = doc.Relations3d.AddPlanar(reference8, reference11, False, array177, array178)
9337: stepName = "relation12.FixedOffset"
9338: relation12.FixedOffset = True
9339: stepName = "relation12.Offset"
9340: relation12.Offset = 0.0
9341: stepName = "relation12.NormalsAligned"
9342: relation12.NormalsAligned = False
9343: stepName = "helpers.PlaneAlign"
9344: relation13 = PlaneAlign(doc, occurrence5, "XZ", occurrence2, "XZ", True, 0.0, 0.0, 0.0, False)
9345: stepName = "helpers.PlaneAlign"
9346: relation14 = PlaneAlign(doc, occurrence5, "YZ", occurrence2, "YZ", True, 0.04, -0.04, 0.0, True)
9347: stepName = "occurrence5.PutTransform"
9348: occurrence5.PutTransform(0.04, 0.0, 0.01, 0, 0, 0)
9349: stepName = "helpers.CheckJoint"
9350: CheckJoint(relation12, "planar", 0.0, 0.0, False)
9351: stepName = "helpers.CheckJoint"
9352: CheckJoint(relation13, "planar", 0.0, 0.0, True)
9353: stepName = "helpers.CheckJoint"
9354: CheckJoint(relation14, "ranged", -0.04, 0.0, True)
9355: stepName = "helpers.CheckFree"
9356: CheckFree(occurrence5, "block2", "", "X")
9357: stepName = "helpers.CheckPlacements"
9358: array179 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 40.0, 0.0, 10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0})
9359: CheckPlacements(doc, array179)
9360: stepName = "helpers.CheckAssembly"
9361: CheckAssembly(doc, 2, 4, 3)
            Case "A17a"
9363: stepName = "helpers.Dependency"
9364: filename1 = Dependency("P02a")
9365: stepName = "doc.Occurrences.AddByFilename"
9366: occurrence2 = doc.Occurrences.AddByFilename(filename1)
9367: stepName = "helpers.ClearInitialRelations"
9368: ClearInitialRelations(occurrence2)
9369: stepName = "occurrence2.PutTransform"
9370: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
9371: stepName = "doc.Relations3d.AddGround"
9372: ground3 = doc.Relations3d.AddGround(occurrence2)
9373: stepName = "helpers.Dependency"
9374: filename4 = Dependency("P01a")
9375: stepName = "doc.Occurrences.AddByFilename"
9376: occurrence5 = doc.Occurrences.AddByFilename(filename4)
9377: stepName = "helpers.ClearInitialRelations"
9378: ClearInitialRelations(occurrence5)
9379: stepName = "occurrence5.PutTransform"
9380: occurrence5.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
9381: stepName = "helpers.AxialZ"
9382: axial6 = AxialZ(doc, occurrence5, occurrence2, True)
9383: stepName = "helpers.PlaneAlign"
9384: relation7 = PlaneAlign(doc, occurrence5, "XY", occurrence2, "XY", True, 0.0, -0.04, 0.0, True)
9385: stepName = "occurrence5.PutTransform"
9386: occurrence5.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
9387: stepName = "helpers.CheckJoint"
9388: CheckJoint(axial6, "axialz", 0.0, 0.0, True)
9389: stepName = "helpers.CheckJoint"
9390: CheckJoint(relation7, "ranged", -0.04, 0.0, True)
9391: stepName = "helpers.CheckFree"
9392: CheckFree(occurrence5, "block", "Z", "Z")
9393: stepName = "helpers.CheckPlacements"
9394: array180 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0})
9395: CheckPlacements(doc, array180)
9396: stepName = "helpers.CheckAssembly"
9397: CheckAssembly(doc, 2, 3, 2)
            Case "A17b"
9399: stepName = "helpers.Dependency"
9400: filename1 = Dependency("P02a")
9401: stepName = "doc.Occurrences.AddByFilename"
9402: occurrence2 = doc.Occurrences.AddByFilename(filename1)
9403: stepName = "helpers.ClearInitialRelations"
9404: ClearInitialRelations(occurrence2)
9405: stepName = "occurrence2.PutTransform"
9406: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
9407: stepName = "doc.Relations3d.AddGround"
9408: ground3 = doc.Relations3d.AddGround(occurrence2)
9409: stepName = "helpers.Dependency"
9410: filename4 = Dependency("P01a")
9411: stepName = "doc.Occurrences.AddByFilename"
9412: occurrence5 = doc.Occurrences.AddByFilename(filename4)
9413: stepName = "helpers.ClearInitialRelations"
9414: ClearInitialRelations(occurrence5)
9415: stepName = "occurrence5.PutTransform"
9416: occurrence5.PutTransform(0.0, 0.0, 0.035, 0, 0, 0.7853981633974483)
9417: stepName = "helpers.AxialZ"
9418: axial6 = AxialZ(doc, occurrence5, occurrence2, True)
9419: stepName = "helpers.PlaneAlign"
9420: relation7 = PlaneAlign(doc, occurrence5, "XY", occurrence2, "XY", True, 0.035, -0.04, 0.0, True)
9421: stepName = "occurrence5.PutTransform"
9422: occurrence5.PutTransform(0.0, 0.0, 0.035, 0, 0, 0.7853981633974483)
9423: stepName = "helpers.CheckJoint"
9424: CheckJoint(axial6, "axialz", 0.0, 0.0, True)
9425: stepName = "helpers.CheckJoint"
9426: CheckJoint(relation7, "ranged", -0.04, 0.0, True)
9427: stepName = "helpers.CheckFree"
9428: CheckFree(occurrence5, "block", "Z", "Z")
9429: stepName = "helpers.CheckPlacements"
9430: array181 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0, 0.0, 0.0, 35.0, 0.707107, -0.707107, 0.0, 0.707107, 0.707107, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0})
9431: CheckPlacements(doc, array181)
9432: stepName = "helpers.CheckAssembly"
9433: CheckAssembly(doc, 2, 3, 2)
            Case "A18a"
9435: stepName = "helpers.Dependency"
9436: filename1 = Dependency("P01a")
9437: stepName = "doc.Occurrences.AddByFilename"
9438: occurrence2 = doc.Occurrences.AddByFilename(filename1)
9439: stepName = "helpers.ClearInitialRelations"
9440: ClearInitialRelations(occurrence2)
9441: stepName = "occurrence2.PutTransform"
9442: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
9443: stepName = "doc.Relations3d.AddGround"
9444: ground3 = doc.Relations3d.AddGround(occurrence2)
9445: stepName = "helpers.Dependency"
9446: filename4 = Dependency("P01a")
9447: stepName = "doc.Occurrences.AddByFilename"
9448: occurrence5 = doc.Occurrences.AddByFilename(filename4)
9449: stepName = "helpers.ClearInitialRelations"
9450: ClearInitialRelations(occurrence5)
9451: stepName = "occurrence5.PutTransform"
9452: occurrence5.PutTransform(0.0, 0.0, 0.01, 0, 0, 0)
9453: stepName = "occurrence5.OccurrenceDocument.Models.Item"
9454: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
9455: stepName = "helpers.FaceAt"
9456: face7 = FaceAt(componentmodel6, 0.0, 0.0, 0.0, 0, 0, -1)
9457: stepName = "doc.CreateReference"
9458: reference8 = doc.CreateReference(occurrence5, face7)
9459: stepName = "occurrence2.OccurrenceDocument.Models.Item"
9460: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
9461: stepName = "helpers.FaceAt"
9462: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.01, 0, 0, 1)
9463: stepName = "doc.CreateReference"
9464: reference11 = doc.CreateReference(occurrence2, face10)
9465: stepName = "doc.Relations3d.AddPlanar"
9466: array182 = TypedArray("Double", New Object() {0.0, 0.0, 0.0})
9467: array183 = TypedArray("Double", New Object() {0.0, 0.0, 0.01})
9468: relation12 = doc.Relations3d.AddPlanar(reference8, reference11, False, array182, array183)
9469: stepName = "relation12.FixedOffset"
9470: relation12.FixedOffset = True
9471: stepName = "relation12.Offset"
9472: relation12.Offset = 0.0
9473: stepName = "relation12.NormalsAligned"
9474: relation12.NormalsAligned = False
9475: stepName = "helpers.CardNote"
9476: CardNote("no limit stored: Solid Edge stores no rotation, cone or in-plane limit through its API")
9477: stepName = "occurrence5.PutTransform"
9478: occurrence5.PutTransform(0.0, 0.0, 0.01, 0, 0, 0)
9479: stepName = "helpers.CheckJoint"
9480: CheckJoint(relation12, "planar", 0.0, 0.0, False)
9481: stepName = "helpers.CheckFree"
9482: CheckFree(occurrence5, "block2", "Z", "XY")
9483: stepName = "helpers.CheckPlacements"
9484: array184 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 0.0, 0.0, 10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0})
9485: CheckPlacements(doc, array184)
9486: stepName = "helpers.CheckAssembly"
9487: CheckAssembly(doc, 2, 2, 1)
            Case "A18b"
9489: stepName = "helpers.Dependency"
9490: filename1 = Dependency("P01a")
9491: stepName = "doc.Occurrences.AddByFilename"
9492: occurrence2 = doc.Occurrences.AddByFilename(filename1)
9493: stepName = "helpers.ClearInitialRelations"
9494: ClearInitialRelations(occurrence2)
9495: stepName = "occurrence2.PutTransform"
9496: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
9497: stepName = "doc.Relations3d.AddGround"
9498: ground3 = doc.Relations3d.AddGround(occurrence2)
9499: stepName = "helpers.Dependency"
9500: filename4 = Dependency("P01a")
9501: stepName = "doc.Occurrences.AddByFilename"
9502: occurrence5 = doc.Occurrences.AddByFilename(filename4)
9503: stepName = "helpers.ClearInitialRelations"
9504: ClearInitialRelations(occurrence5)
9505: stepName = "occurrence5.PutTransform"
9506: occurrence5.PutTransform(0.015, 0.005, 0.01, 0, 0, 0.5235987755982988)
9507: stepName = "occurrence5.OccurrenceDocument.Models.Item"
9508: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
9509: stepName = "helpers.FaceAt"
9510: face7 = FaceAt(componentmodel6, 0.0, 0.0, 0.0, 0, 0, -1)
9511: stepName = "doc.CreateReference"
9512: reference8 = doc.CreateReference(occurrence5, face7)
9513: stepName = "occurrence2.OccurrenceDocument.Models.Item"
9514: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
9515: stepName = "helpers.FaceAt"
9516: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.01, 0, 0, 1)
9517: stepName = "doc.CreateReference"
9518: reference11 = doc.CreateReference(occurrence2, face10)
9519: stepName = "doc.Relations3d.AddPlanar"
9520: array185 = TypedArray("Double", New Object() {0.0, 0.0, 0.0})
9521: array186 = TypedArray("Double", New Object() {0.0, 0.0, 0.01})
9522: relation12 = doc.Relations3d.AddPlanar(reference8, reference11, False, array185, array186)
9523: stepName = "relation12.FixedOffset"
9524: relation12.FixedOffset = True
9525: stepName = "relation12.Offset"
9526: relation12.Offset = 0.0
9527: stepName = "relation12.NormalsAligned"
9528: relation12.NormalsAligned = False
9529: stepName = "helpers.CardNote"
9530: CardNote("no limit stored: Solid Edge stores no rotation, cone or in-plane limit through its API")
9531: stepName = "occurrence5.PutTransform"
9532: occurrence5.PutTransform(0.015, 0.005, 0.01, 0, 0, 0.5235987755982988)
9533: stepName = "helpers.CheckJoint"
9534: CheckJoint(relation12, "planar", 0.0, 0.0, False)
9535: stepName = "helpers.CheckFree"
9536: CheckFree(occurrence5, "block2", "Z", "XY")
9537: stepName = "helpers.CheckPlacements"
9538: array187 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 15.0, 5.0, 10.0, 0.866025, -0.5, 0.0, 0.5, 0.866025, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0})
9539: CheckPlacements(doc, array187)
9540: stepName = "helpers.CheckAssembly"
9541: CheckAssembly(doc, 2, 2, 1)
            Case "A18c"
9543: stepName = "helpers.Dependency"
9544: filename1 = Dependency("P01a")
9545: stepName = "doc.Occurrences.AddByFilename"
9546: occurrence2 = doc.Occurrences.AddByFilename(filename1)
9547: stepName = "helpers.ClearInitialRelations"
9548: ClearInitialRelations(occurrence2)
9549: stepName = "occurrence2.PutTransform"
9550: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
9551: stepName = "doc.Relations3d.AddGround"
9552: ground3 = doc.Relations3d.AddGround(occurrence2)
9553: stepName = "helpers.Dependency"
9554: filename4 = Dependency("P01a")
9555: stepName = "doc.Occurrences.AddByFilename"
9556: occurrence5 = doc.Occurrences.AddByFilename(filename4)
9557: stepName = "helpers.ClearInitialRelations"
9558: ClearInitialRelations(occurrence5)
9559: stepName = "occurrence5.PutTransform"
9560: occurrence5.PutTransform(0.02, -0.02, 0.01, 0, 0, 1.5707963267948966)
9561: stepName = "occurrence5.OccurrenceDocument.Models.Item"
9562: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
9563: stepName = "helpers.FaceAt"
9564: face7 = FaceAt(componentmodel6, 0.0, 0.0, 0.0, 0, 0, -1)
9565: stepName = "doc.CreateReference"
9566: reference8 = doc.CreateReference(occurrence5, face7)
9567: stepName = "occurrence2.OccurrenceDocument.Models.Item"
9568: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
9569: stepName = "helpers.FaceAt"
9570: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.01, 0, 0, 1)
9571: stepName = "doc.CreateReference"
9572: reference11 = doc.CreateReference(occurrence2, face10)
9573: stepName = "doc.Relations3d.AddPlanar"
9574: array188 = TypedArray("Double", New Object() {0.0, 0.0, 0.0})
9575: array189 = TypedArray("Double", New Object() {0.0, 0.0, 0.01})
9576: relation12 = doc.Relations3d.AddPlanar(reference8, reference11, False, array188, array189)
9577: stepName = "relation12.FixedOffset"
9578: relation12.FixedOffset = True
9579: stepName = "relation12.Offset"
9580: relation12.Offset = 0.0
9581: stepName = "relation12.NormalsAligned"
9582: relation12.NormalsAligned = False
9583: stepName = "helpers.CardNote"
9584: CardNote("no limit stored: Solid Edge stores no rotation, cone or in-plane limit through its API")
9585: stepName = "occurrence5.PutTransform"
9586: occurrence5.PutTransform(0.02, -0.02, 0.01, 0, 0, 1.5707963267948966)
9587: stepName = "helpers.CheckJoint"
9588: CheckJoint(relation12, "planar", 0.0, 0.0, False)
9589: stepName = "helpers.CheckFree"
9590: CheckFree(occurrence5, "block2", "Z", "XY")
9591: stepName = "helpers.CheckPlacements"
9592: array190 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 20.0, -20.0, 10.0, 0.0, -1.0, 0.0, 1.0, 0.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0})
9593: CheckPlacements(doc, array190)
9594: stepName = "helpers.CheckAssembly"
9595: CheckAssembly(doc, 2, 2, 1)
            Case "A19a"
9597: stepName = "helpers.Dependency"
9598: filename1 = Dependency("P01a")
9599: stepName = "doc.Occurrences.AddByFilename"
9600: occurrence2 = doc.Occurrences.AddByFilename(filename1)
9601: stepName = "helpers.ClearInitialRelations"
9602: ClearInitialRelations(occurrence2)
9603: stepName = "occurrence2.PutTransform"
9604: occurrence2.PutTransform(0.0, 0.0, -0.01, 0, 0, 0)
9605: stepName = "doc.Relations3d.AddGround"
9606: ground3 = doc.Relations3d.AddGround(occurrence2)
9607: stepName = "helpers.Dependency"
9608: filename4 = Dependency("P16a")
9609: stepName = "doc.Occurrences.AddByFilename"
9610: occurrence5 = doc.Occurrences.AddByFilename(filename4)
9611: stepName = "helpers.ClearInitialRelations"
9612: ClearInitialRelations(occurrence5)
9613: stepName = "occurrence5.PutTransform"
9614: occurrence5.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
9615: stepName = "helpers.BallJoint"
9616: BallJoint(doc, occurrence5, occurrence2, 0.0025, 0.0, 0.0, 0.0, 0.0, 0.01)
9617: stepName = "occurrence5.PutTransform"
9618: occurrence5.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
9619: stepName = "helpers.CheckFree"
9620: CheckFree(occurrence5, "pin", "XYZ", "")
9621: stepName = "helpers.CheckPlacements"
9622: array191 = TypedArray("Double", New Object() {0.0, 0.0, -10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0})
9623: CheckPlacements(doc, array191)
9624: stepName = "helpers.CheckAssembly"
9625: CheckAssembly(doc, 2, 4, 3)
            Case "A19b"
9627: stepName = "helpers.Dependency"
9628: filename1 = Dependency("P01a")
9629: stepName = "doc.Occurrences.AddByFilename"
9630: occurrence2 = doc.Occurrences.AddByFilename(filename1)
9631: stepName = "helpers.ClearInitialRelations"
9632: ClearInitialRelations(occurrence2)
9633: stepName = "occurrence2.PutTransform"
9634: occurrence2.PutTransform(0.0, 0.0, -0.01, 0, 0, 0)
9635: stepName = "doc.Relations3d.AddGround"
9636: ground3 = doc.Relations3d.AddGround(occurrence2)
9637: stepName = "helpers.Dependency"
9638: filename4 = Dependency("P16a")
9639: stepName = "doc.Occurrences.AddByFilename"
9640: occurrence5 = doc.Occurrences.AddByFilename(filename4)
9641: stepName = "helpers.ClearInitialRelations"
9642: ClearInitialRelations(occurrence5)
9643: stepName = "occurrence5.PutTransform"
9644: occurrence5.PutTransform(0.0, 0.0, 0.0, 0.5235987755982988, 0, 0)
9645: stepName = "helpers.BallJoint"
9646: BallJoint(doc, occurrence5, occurrence2, 0.0025, 0.0, 0.0, 0.0, 0.0, 0.01)
9647: stepName = "occurrence5.PutTransform"
9648: occurrence5.PutTransform(0.0, 0.0, 0.0, 0.5235987755982988, 0, 0)
9649: stepName = "helpers.CheckFree"
9650: CheckFree(occurrence5, "pin", "XYZ", "")
9651: stepName = "helpers.CheckPlacements"
9652: array192 = TypedArray("Double", New Object() {0.0, 0.0, -10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 0.866025, -0.5, 0.0, 0.5, 0.866025, 1.0, 0.0})
9653: CheckPlacements(doc, array192)
9654: stepName = "helpers.CheckAssembly"
9655: CheckAssembly(doc, 2, 4, 3)
            Case "A19c"
9657: stepName = "helpers.Dependency"
9658: filename1 = Dependency("P01a")
9659: stepName = "doc.Occurrences.AddByFilename"
9660: occurrence2 = doc.Occurrences.AddByFilename(filename1)
9661: stepName = "helpers.ClearInitialRelations"
9662: ClearInitialRelations(occurrence2)
9663: stepName = "occurrence2.PutTransform"
9664: occurrence2.PutTransform(0.0, 0.0, -0.01, 0, 0, 0)
9665: stepName = "doc.Relations3d.AddGround"
9666: ground3 = doc.Relations3d.AddGround(occurrence2)
9667: stepName = "helpers.Dependency"
9668: filename4 = Dependency("P16a")
9669: stepName = "doc.Occurrences.AddByFilename"
9670: occurrence5 = doc.Occurrences.AddByFilename(filename4)
9671: stepName = "helpers.ClearInitialRelations"
9672: ClearInitialRelations(occurrence5)
9673: stepName = "occurrence5.PutTransform"
9674: occurrence5.PutTransform(0.0, 0.0, 0.0, 0, 0.7853981633974483, 0)
9675: stepName = "helpers.BallJoint"
9676: BallJoint(doc, occurrence5, occurrence2, 0.0025, 0.0, 0.0, 0.0, 0.0, 0.01)
9677: stepName = "helpers.CardNote"
9678: CardNote("no limit stored: Solid Edge stores no rotation, cone or in-plane limit through its API")
9679: stepName = "occurrence5.PutTransform"
9680: occurrence5.PutTransform(0.0, 0.0, 0.0, 0, 0.7853981633974483, 0)
9681: stepName = "helpers.CheckFree"
9682: CheckFree(occurrence5, "pin", "XYZ", "")
9683: stepName = "helpers.CheckPlacements"
9684: array193 = TypedArray("Double", New Object() {0.0, 0.0, -10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 0.0, 0.0, 0.0, 0.707107, 0.0, 0.707107, 0.0, 1.0, 0.0, -0.707107, 0.0, 0.707107, 1.0, 0.0})
9685: CheckPlacements(doc, array193)
9686: stepName = "helpers.CheckAssembly"
9687: CheckAssembly(doc, 2, 4, 3)
            Case "A20a"
9689: stepName = "helpers.Dependency"
9690: filename1 = Dependency("P04a")
9691: stepName = "doc.Occurrences.AddByFilename"
9692: occurrence2 = doc.Occurrences.AddByFilename(filename1)
9693: stepName = "helpers.ClearInitialRelations"
9694: ClearInitialRelations(occurrence2)
9695: stepName = "occurrence2.PutTransform"
9696: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
9697: stepName = "doc.Relations3d.AddGround"
9698: ground3 = doc.Relations3d.AddGround(occurrence2)
9699: stepName = "helpers.MirrorOccurrence"
9700: occurrence4 = MirrorOccurrence(doc, occurrence2, "X", 0.02)
9701: stepName = "helpers.CheckPlacements"
9702: array194 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 40.0, 0.0, 0.0, -1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0})
9703: CheckPlacements(doc, array194)
9704: stepName = "helpers.CheckProbes"
9705: array195 = TypedArray("Double", New Object() {9.9, 14.9, 5.0, 0.0, 30.1, 14.9, 5.0, 0.0, 49.9, 14.9, 5.0, 1.0})
9706: CheckProbes(doc, array195)
9707: stepName = "helpers.CheckAssembly"
9708: CheckAssembly(doc, 2, 1, 0)
            Case "A20b"
9710: stepName = "helpers.Dependency"
9711: filename1 = Dependency("P04a")
9712: stepName = "doc.Occurrences.AddByFilename"
9713: occurrence2 = doc.Occurrences.AddByFilename(filename1)
9714: stepName = "helpers.ClearInitialRelations"
9715: ClearInitialRelations(occurrence2)
9716: stepName = "occurrence2.PutTransform"
9717: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
9718: stepName = "doc.Relations3d.AddGround"
9719: ground3 = doc.Relations3d.AddGround(occurrence2)
9720: stepName = "helpers.MirrorOccurrence"
9721: occurrence4 = MirrorOccurrence(doc, occurrence2, "Y", 0.04)
9722: stepName = "helpers.CheckPlacements"
9723: array196 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 80.0, 0.0, 1.0, 0.0, 0.0, 0.0, -1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0})
9724: CheckPlacements(doc, array196)
9725: stepName = "helpers.CheckProbes"
9726: array197 = TypedArray("Double", New Object() {9.9, 14.9, 5.0, 0.0, 9.9, 65.1, 5.0, 0.0, 9.9, 94.9, 5.0, 1.0})
9727: CheckProbes(doc, array197)
9728: stepName = "helpers.CheckAssembly"
9729: CheckAssembly(doc, 2, 1, 0)
            Case "A20c"
9731: stepName = "helpers.Dependency"
9732: filename1 = Dependency("P04a")
9733: stepName = "doc.Occurrences.AddByFilename"
9734: occurrence2 = doc.Occurrences.AddByFilename(filename1)
9735: stepName = "helpers.ClearInitialRelations"
9736: ClearInitialRelations(occurrence2)
9737: stepName = "occurrence2.PutTransform"
9738: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
9739: stepName = "doc.Relations3d.AddGround"
9740: ground3 = doc.Relations3d.AddGround(occurrence2)
9741: stepName = "helpers.MirroredPartFile"
9742: filename4 = MirroredPartFile(doc, "P04a", "P04a-mirrored", "YZ")
9743: stepName = "doc.Occurrences.AddByFilename"
9744: occurrence5 = doc.Occurrences.AddByFilename(filename4)
9745: stepName = "helpers.ClearInitialRelations"
9746: ClearInitialRelations(occurrence5)
9747: stepName = "occurrence5.PutTransform"
9748: occurrence5.PutTransform(0.04, 0.0, 0.0, 0, 0, 0)
9749: stepName = "helpers.CheckPlacements"
9750: array198 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 40.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0})
9751: CheckPlacements(doc, array198)
9752: stepName = "helpers.CheckProbes"
9753: array199 = TypedArray("Double", New Object() {9.9, 14.9, 5.0, 0.0, 30.1, 14.9, 5.0, 0.0, 49.9, 14.9, 5.0, 1.0})
9754: CheckProbes(doc, array199)
9755: stepName = "helpers.CheckAssembly"
9756: CheckAssembly(doc, 2, 1, 0)
            Case "A21a"
9758: stepName = "helpers.SubAssemblyFile"
9759: filename1 = SubAssemblyFile(doc, "A21a/A21-pair", "A21-pair")
9760: stepName = "doc.Occurrences.AddByFilename"
9761: occurrence2 = doc.Occurrences.AddByFilename(filename1)
9762: stepName = "helpers.ClearInitialRelations"
9763: ClearInitialRelations(occurrence2)
9764: stepName = "occurrence2.PutTransform"
9765: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
9766: stepName = "doc.Relations3d.AddGround"
9767: ground3 = doc.Relations3d.AddGround(occurrence2)
9768: stepName = "helpers.PatternOccurrence"
9769: PatternOccurrence(doc, occurrence2, "linear", 3, 0.04, "X")
9770: stepName = "helpers.CheckPlacements"
9771: array200 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 0.0, 0.0, 10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0, 40.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 40.0, 0.0, 10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0, 80.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 80.0, 0.0, 10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0})
9772: CheckPlacements(doc, array200)
9773: stepName = "helpers.CheckDistinctOccurrences"
9774: CheckDistinctOccurrences(doc, 3)
9775: stepName = "helpers.CheckAssembly"
9776: CheckAssembly(doc, -1, 1, 0)
            Case "A21b"
9778: stepName = "helpers.SubAssemblyFile"
9779: filename1 = SubAssemblyFile(doc, "A21b/A21-pair", "A21-pair")
9780: stepName = "doc.Occurrences.AddByFilename"
9781: occurrence2 = doc.Occurrences.AddByFilename(filename1)
9782: stepName = "helpers.ClearInitialRelations"
9783: ClearInitialRelations(occurrence2)
9784: stepName = "occurrence2.PutTransform"
9785: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
9786: stepName = "doc.Relations3d.AddGround"
9787: ground3 = doc.Relations3d.AddGround(occurrence2)
9788: stepName = "helpers.PatternOccurrence"
9789: PatternOccurrence(doc, occurrence2, "linear", 2, 0.025, "X")
9790: stepName = "helpers.CheckPlacements"
9791: array201 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 0.0, 0.0, 10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0, 25.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 25.0, 0.0, 10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0})
9792: CheckPlacements(doc, array201)
9793: stepName = "helpers.CheckDistinctOccurrences"
9794: CheckDistinctOccurrences(doc, 2)
9795: stepName = "helpers.CheckAssembly"
9796: CheckAssembly(doc, -1, 1, 0)
            Case "A21c"
9798: stepName = "helpers.SubAssemblyFile"
9799: filename1 = SubAssemblyFile(doc, "A21c/A21-pair", "A21-pair")
9800: stepName = "doc.Occurrences.AddByFilename"
9801: occurrence2 = doc.Occurrences.AddByFilename(filename1)
9802: stepName = "helpers.ClearInitialRelations"
9803: ClearInitialRelations(occurrence2)
9804: stepName = "occurrence2.PutTransform"
9805: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
9806: stepName = "doc.Relations3d.AddGround"
9807: ground3 = doc.Relations3d.AddGround(occurrence2)
9808: stepName = "helpers.PatternOccurrence"
9809: PatternOccurrence(doc, occurrence2, "linear", 3, 0.04, "Y")
9810: stepName = "helpers.CheckPlacements"
9811: array202 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 0.0, 0.0, 10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0, 0.0, 40.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 0.0, 40.0, 10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0, 0.0, 80.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 0.0, 80.0, 10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0})
9812: CheckPlacements(doc, array202)
9813: stepName = "helpers.CheckDistinctOccurrences"
9814: CheckDistinctOccurrences(doc, 3)
9815: stepName = "helpers.CheckAssembly"
9816: CheckAssembly(doc, -1, 1, 0)
            Case "A22a"
9818: stepName = "helpers.SubAssemblyFile"
9819: filename1 = SubAssemblyFile(doc, "A22a/A21-pair", "A21-pair")
9820: stepName = "doc.Occurrences.AddByFilename"
9821: occurrence2 = doc.Occurrences.AddByFilename(filename1)
9822: stepName = "helpers.ClearInitialRelations"
9823: ClearInitialRelations(occurrence2)
9824: stepName = "occurrence2.PutTransform"
9825: occurrence2.PutTransform(0.04, 0.0, 0.0, 0, 0, 0)
9826: stepName = "doc.Relations3d.AddGround"
9827: ground3 = doc.Relations3d.AddGround(occurrence2)
9828: stepName = "helpers.PatternOccurrence"
9829: PatternOccurrence(doc, occurrence2, "circular", 3, 2.0943951023931953, "Z")
9830: stepName = "helpers.CheckPlacements"
9831: array203 = TypedArray("Double", New Object() {40.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 40.0, 0.0, 10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0, -20.0, 34.641016, 0.0, -0.5, -0.866025, 0.0, 0.866025, -0.5, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, -20.0, 34.641016, 10.0, -0.5, -0.866025, 0.0, 0.866025, -0.5, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0, -20.0, -34.641016, 0.0, -0.5, 0.866025, 0.0, -0.866025, -0.5, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, -20.0, -34.641016, 10.0, -0.5, 0.866025, 0.0, -0.866025, -0.5, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0})
9832: CheckPlacements(doc, array203)
9833: stepName = "helpers.CheckDistinctOccurrences"
9834: CheckDistinctOccurrences(doc, 3)
9835: stepName = "helpers.CheckAssembly"
9836: CheckAssembly(doc, -1, 1, 0)
            Case "A22b"
9838: stepName = "helpers.SubAssemblyFile"
9839: filename1 = SubAssemblyFile(doc, "A22b/A21-pair", "A21-pair")
9840: stepName = "doc.Occurrences.AddByFilename"
9841: occurrence2 = doc.Occurrences.AddByFilename(filename1)
9842: stepName = "helpers.ClearInitialRelations"
9843: ClearInitialRelations(occurrence2)
9844: stepName = "occurrence2.PutTransform"
9845: occurrence2.PutTransform(0.04, 0.0, 0.0, 0, 0, 0)
9846: stepName = "doc.Relations3d.AddGround"
9847: ground3 = doc.Relations3d.AddGround(occurrence2)
9848: stepName = "helpers.PatternOccurrence"
9849: PatternOccurrence(doc, occurrence2, "circular", 2, 3.141592653589793, "Z")
9850: stepName = "helpers.CheckPlacements"
9851: array204 = TypedArray("Double", New Object() {40.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 40.0, 0.0, 10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0, -40.0, 0.0, 0.0, -1.0, 0.0, 0.0, 0.0, -1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, -40.0, 0.0, 10.0, -1.0, 0.0, 0.0, 0.0, -1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0})
9852: CheckPlacements(doc, array204)
9853: stepName = "helpers.CheckDistinctOccurrences"
9854: CheckDistinctOccurrences(doc, 2)
9855: stepName = "helpers.CheckAssembly"
9856: CheckAssembly(doc, -1, 1, 0)
            Case "A23a"
9858: stepName = "helpers.Dependency"
9859: filename1 = Dependency("P01a")
9860: stepName = "doc.Occurrences.AddByFilename"
9861: occurrence2 = doc.Occurrences.AddByFilename(filename1)
9862: stepName = "helpers.ClearInitialRelations"
9863: ClearInitialRelations(occurrence2)
9864: stepName = "occurrence2.PutTransform"
9865: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
9866: stepName = "doc.Relations3d.AddGround"
9867: ground3 = doc.Relations3d.AddGround(occurrence2)
9868: stepName = "helpers.Dependency"
9869: filename4 = Dependency("P16a")
9870: stepName = "doc.Occurrences.AddByFilename"
9871: occurrence5 = doc.Occurrences.AddByFilename(filename4)
9872: stepName = "helpers.ClearInitialRelations"
9873: ClearInitialRelations(occurrence5)
9874: stepName = "occurrence5.PutTransform"
9875: occurrence5.PutTransform(0.04, 0.0, 0.0, 0, 0, 0)
9876: stepName = "helpers.CardNote"
9877: CardNote("every part is already its own file link: placed from P01a.par and P16a.par")
9878: stepName = "helpers.CheckFree"
9879: CheckFree(occurrence5, "pin", "XYZ", "XYZ")
9880: stepName = "helpers.CheckPlacements"
9881: array205 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 40.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0})
9882: CheckPlacements(doc, array205)
9883: stepName = "helpers.CheckAssembly"
9884: CheckAssembly(doc, 2, 1, 0)
            Case "A23c"
9886: stepName = "helpers.Dependency"
9887: filename2 = Dependency("P01a")
9888: stepName = "helpers.CopyPartFile"
9889: filename1 = CopyPartFile(filename2, "A23c-P01a")
9890: stepName = "doc.Occurrences.AddByFilename"
9891: occurrence3 = doc.Occurrences.AddByFilename(filename1)
9892: stepName = "helpers.ClearInitialRelations"
9893: ClearInitialRelations(occurrence3)
9894: stepName = "occurrence3.PutTransform"
9895: occurrence3.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
9896: stepName = "doc.Relations3d.AddGround"
9897: ground4 = doc.Relations3d.AddGround(occurrence3)
9898: stepName = "helpers.Dependency"
9899: filename5 = Dependency("P16a")
9900: stepName = "doc.Occurrences.AddByFilename"
9901: occurrence6 = doc.Occurrences.AddByFilename(filename5)
9902: stepName = "helpers.ClearInitialRelations"
9903: ClearInitialRelations(occurrence6)
9904: stepName = "occurrence6.PutTransform"
9905: occurrence6.PutTransform(0.04, 0.0, 0.0, 0, 0, 0)
9906: stepName = "helpers.EditPartHeight"
9907: EditPartHeight(doc, occurrence3, 0.012)
9908: stepName = "helpers.CardNote"
9909: CardNote("every part is already its own file link: placed from A23c-P01a.par and P16a.par")
9910: stepName = "helpers.CheckFree"
9911: CheckFree(occurrence6, "pin", "XYZ", "XYZ")
9912: stepName = "helpers.CheckPlacements"
9913: array206 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 40.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0})
9914: CheckPlacements(doc, array206)
9915: stepName = "helpers.CheckProbes"
9916: array207 = TypedArray("Double", New Object() {0.0, 0.0, 11.0, 1.0, 0.0, 0.0, 13.0, 0.0})
9917: CheckProbes(doc, array207)
9918: stepName = "helpers.CheckAssembly"
9919: CheckAssembly(doc, 2, 1, 0)
            Case "A24a"
9921: stepName = "helpers.SubAssemblyFile"
9922: filename1 = SubAssemblyFile(doc, "A24a/A24-pair", "A24-pair")
9923: stepName = "doc.Occurrences.AddByFilename"
9924: occurrence2 = doc.Occurrences.AddByFilename(filename1)
9925: stepName = "helpers.ClearInitialRelations"
9926: ClearInitialRelations(occurrence2)
9927: stepName = "occurrence2.PutTransform"
9928: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
9929: stepName = "doc.Relations3d.AddGround"
9930: ground3 = doc.Relations3d.AddGround(occurrence2)
9931: stepName = "doc.Occurrences.AddByFilename"
9932: occurrence4 = doc.Occurrences.AddByFilename(filename1)
9933: stepName = "helpers.ClearInitialRelations"
9934: ClearInitialRelations(occurrence4)
9935: stepName = "occurrence4.PutTransform"
9936: occurrence4.PutTransform(0.05, 0.0, 0.0, 0, 0, 0)
9937: stepName = "doc.Relations3d.AddGround"
9938: ground5 = doc.Relations3d.AddGround(occurrence4)
9939: stepName = "helpers.SetFlexible"
9940: SetFlexible(doc, occurrence4)
9941: stepName = "helpers.MoveSubOccurrence"
9942: MoveSubOccurrence(occurrence4, 2, 0.006, 0.0, 0.0)
9943: stepName = "helpers.CardNote"
9944: CardNote("flexible subassembly: Solid Edge does not solve its relations for a part moved through the API, so the free moves are checked and the locked ones are not (the rigid copy refuses every move)")
9945: stepName = "helpers.CheckFreeInSub"
9946: CheckFreeInSub(occurrence2, 2, "pair1/pin", "", "", False)
9947: stepName = "helpers.CheckFreeInSub"
9948: CheckFreeInSub(occurrence4, 2, "pair2/pin", "Z", "XY", True)
9949: stepName = "helpers.CheckPlacements"
9950: array208 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 0.0, 0.0, 10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0, 50.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 56.0, 0.0, 10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0})
9951: CheckPlacements(doc, array208)
9952: stepName = "helpers.CheckAssembly"
9953: CheckAssembly(doc, 2, 2, 0)
            Case "A24b"
9955: stepName = "helpers.SubAssemblyFile"
9956: filename1 = SubAssemblyFile(doc, "A24b/A24-pair", "A24-pair")
9957: stepName = "doc.Occurrences.AddByFilename"
9958: occurrence2 = doc.Occurrences.AddByFilename(filename1)
9959: stepName = "helpers.ClearInitialRelations"
9960: ClearInitialRelations(occurrence2)
9961: stepName = "occurrence2.PutTransform"
9962: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
9963: stepName = "doc.Relations3d.AddGround"
9964: ground3 = doc.Relations3d.AddGround(occurrence2)
9965: stepName = "doc.Occurrences.AddByFilename"
9966: occurrence4 = doc.Occurrences.AddByFilename(filename1)
9967: stepName = "helpers.ClearInitialRelations"
9968: ClearInitialRelations(occurrence4)
9969: stepName = "occurrence4.PutTransform"
9970: occurrence4.PutTransform(0.05, 0.0, 0.0, 0, 0, 0)
9971: stepName = "doc.Relations3d.AddGround"
9972: ground5 = doc.Relations3d.AddGround(occurrence4)
9973: stepName = "helpers.SetFlexible"
9974: SetFlexible(doc, occurrence2)
9975: stepName = "helpers.MoveSubOccurrence"
9976: MoveSubOccurrence(occurrence2, 2, -0.006, 0.0, 0.0)
9977: stepName = "helpers.SetFlexible"
9978: SetFlexible(doc, occurrence4)
9979: stepName = "helpers.MoveSubOccurrence"
9980: MoveSubOccurrence(occurrence4, 2, 0.006, 0.0, 0.0)
9981: stepName = "helpers.CardNote"
9982: CardNote("flexible subassembly: Solid Edge does not solve its relations for a part moved through the API, so the free moves are checked and the locked ones are not (the rigid copy refuses every move)")
9983: stepName = "helpers.CheckFreeInSub"
9984: CheckFreeInSub(occurrence2, 2, "pair1/pin", "Z", "XY", True)
9985: stepName = "helpers.CheckFreeInSub"
9986: CheckFreeInSub(occurrence4, 2, "pair2/pin", "Z", "XY", True)
9987: stepName = "helpers.CheckPlacements"
9988: array209 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, -6.0, 0.0, 10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0, 50.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 56.0, 0.0, 10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0})
9989: CheckPlacements(doc, array209)
9990: stepName = "helpers.CheckAssembly"
9991: CheckAssembly(doc, 2, 2, 0)
            Case "A25a"
9993: stepName = "helpers.Dependency"
9994: filename1 = Dependency("P01a")
9995: stepName = "doc.Occurrences.AddByFilename"
9996: occurrence2 = doc.Occurrences.AddByFilename(filename1)
9997: stepName = "helpers.ClearInitialRelations"
9998: ClearInitialRelations(occurrence2)
9999: stepName = "occurrence2.PutTransform"
10000: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
10001: stepName = "doc.Relations3d.AddGround"
10002: ground3 = doc.Relations3d.AddGround(occurrence2)
10003: stepName = "helpers.Dependency"
10004: filename4 = Dependency("P16a")
10005: stepName = "doc.Occurrences.AddByFilename"
10006: occurrence5 = doc.Occurrences.AddByFilename(filename4)
10007: stepName = "helpers.ClearInitialRelations"
10008: ClearInitialRelations(occurrence5)
10009: stepName = "occurrence5.PutTransform"
10010: occurrence5.PutTransform(0.0, 0.0, 0.01, 0, 0, 0)
10011: stepName = "occurrence5.OccurrenceDocument.Models.Item"
10012: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
10013: stepName = "helpers.FaceAt"
10014: face7 = FaceAt(componentmodel6, 0.0, 0.0, 0.0, 0, 0, -1)
10015: stepName = "doc.CreateReference"
10016: reference8 = doc.CreateReference(occurrence5, face7)
10017: stepName = "occurrence2.OccurrenceDocument.Models.Item"
10018: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
10019: stepName = "helpers.FaceAt"
10020: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.01, 0, 0, 1)
10021: stepName = "doc.CreateReference"
10022: reference11 = doc.CreateReference(occurrence2, face10)
10023: stepName = "doc.Relations3d.AddPlanar"
10024: array210 = TypedArray("Double", New Object() {0.0, 0.0, 0.0})
10025: array211 = TypedArray("Double", New Object() {0.0, 0.0, 0.01})
10026: relation12 = doc.Relations3d.AddPlanar(reference8, reference11, False, array210, array211)
10027: stepName = "relation12.FixedOffset"
10028: relation12.FixedOffset = True
10029: stepName = "relation12.Offset"
10030: relation12.Offset = 0.0
10031: stepName = "relation12.NormalsAligned"
10032: relation12.NormalsAligned = False
10033: stepName = "helpers.Dependency"
10034: filename13 = Dependency("P02a")
10035: stepName = "doc.Occurrences.AddByFilename"
10036: occurrence14 = doc.Occurrences.AddByFilename(filename13)
10037: stepName = "helpers.ClearInitialRelations"
10038: ClearInitialRelations(occurrence14)
10039: stepName = "occurrence14.PutTransform"
10040: occurrence14.PutTransform(0.06, 0.0, 0.0, 0, 0, 0)
10041: stepName = "doc.Relations3d.AddGround"
10042: ground15 = doc.Relations3d.AddGround(occurrence14)
10043: stepName = "helpers.CheckJoint"
10044: CheckJoint(relation12, "planar", 0.0, 0.0, False)
10045: stepName = "helpers.CheckFree"
10046: CheckFree(occurrence5, "pin", "Z", "XY")
10047: stepName = "helpers.CheckPlacements"
10048: array212 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 0.0, 0.0, 10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0, 60.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0})
10049: CheckPlacements(doc, array212)
10050: stepName = "helpers.CheckAssembly"
10051: CheckAssembly(doc, 3, 3, 1)
            Case "A25b"
10053: stepName = "helpers.Dependency"
10054: filename1 = Dependency("P01a")
10055: stepName = "doc.Occurrences.AddByFilename"
10056: occurrence2 = doc.Occurrences.AddByFilename(filename1)
10057: stepName = "helpers.ClearInitialRelations"
10058: ClearInitialRelations(occurrence2)
10059: stepName = "occurrence2.PutTransform"
10060: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
10061: stepName = "doc.Relations3d.AddGround"
10062: ground3 = doc.Relations3d.AddGround(occurrence2)
10063: stepName = "helpers.Dependency"
10064: filename4 = Dependency("P16a")
10065: stepName = "doc.Occurrences.AddByFilename"
10066: occurrence5 = doc.Occurrences.AddByFilename(filename4)
10067: stepName = "helpers.ClearInitialRelations"
10068: ClearInitialRelations(occurrence5)
10069: stepName = "occurrence5.PutTransform"
10070: occurrence5.PutTransform(0.0, 0.0, 0.01, 0, 0, 0)
10071: stepName = "occurrence5.OccurrenceDocument.Models.Item"
10072: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
10073: stepName = "helpers.FaceAt"
10074: face7 = FaceAt(componentmodel6, 0.0, 0.0, 0.0, 0, 0, -1)
10075: stepName = "doc.CreateReference"
10076: reference8 = doc.CreateReference(occurrence5, face7)
10077: stepName = "occurrence2.OccurrenceDocument.Models.Item"
10078: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
10079: stepName = "helpers.FaceAt"
10080: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.01, 0, 0, 1)
10081: stepName = "doc.CreateReference"
10082: reference11 = doc.CreateReference(occurrence2, face10)
10083: stepName = "doc.Relations3d.AddPlanar"
10084: array213 = TypedArray("Double", New Object() {0.0, 0.0, 0.0})
10085: array214 = TypedArray("Double", New Object() {0.0, 0.0, 0.01})
10086: relation12 = doc.Relations3d.AddPlanar(reference8, reference11, False, array213, array214)
10087: stepName = "relation12.FixedOffset"
10088: relation12.FixedOffset = True
10089: stepName = "relation12.Offset"
10090: relation12.Offset = 0.0
10091: stepName = "relation12.NormalsAligned"
10092: relation12.NormalsAligned = False
10093: stepName = "helpers.Dependency"
10094: filename13 = Dependency("P02a")
10095: stepName = "doc.Occurrences.AddByFilename"
10096: occurrence14 = doc.Occurrences.AddByFilename(filename13)
10097: stepName = "helpers.ClearInitialRelations"
10098: ClearInitialRelations(occurrence14)
10099: stepName = "occurrence14.PutTransform"
10100: occurrence14.PutTransform(0.06, 0.0, 0.0, 0, 0, 0)
10101: stepName = "doc.Relations3d.AddGround"
10102: ground15 = doc.Relations3d.AddGround(occurrence14)
10103: stepName = "helpers.SuppressOccurrence"
10104: SuppressOccurrence(occurrence5, True)
10105: stepName = "helpers.CheckPlacements"
10106: array215 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 60.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0})
10107: CheckPlacements(doc, array215)
10108: stepName = "helpers.CheckAssembly"
10109: CheckAssembly(doc, 2, 3, 0)
            Case "A25c"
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
10142: array216 = TypedArray("Double", New Object() {0.0, 0.0, 0.0})
10143: array217 = TypedArray("Double", New Object() {0.0, 0.0, 0.01})
10144: relation12 = doc.Relations3d.AddPlanar(reference8, reference11, False, array216, array217)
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
10162: SuppressOccurrence(occurrence14, True)
10163: stepName = "helpers.CheckJoint"
10164: CheckJoint(relation12, "planar", 0.0, 0.0, False)
10165: stepName = "helpers.CheckFree"
10166: CheckFree(occurrence5, "pin", "Z", "XY")
10167: stepName = "helpers.CheckPlacements"
10168: array218 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 0.0, 0.0, 10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0})
10169: CheckPlacements(doc, array218)
10170: stepName = "helpers.CheckAssembly"
10171: CheckAssembly(doc, 2, 3, 1)
            Case "A25d"
10173: stepName = "helpers.Dependency"
10174: filename1 = Dependency("P01a")
10175: stepName = "doc.Occurrences.AddByFilename"
10176: occurrence2 = doc.Occurrences.AddByFilename(filename1)
10177: stepName = "helpers.ClearInitialRelations"
10178: ClearInitialRelations(occurrence2)
10179: stepName = "occurrence2.PutTransform"
10180: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
10181: stepName = "doc.Relations3d.AddGround"
10182: ground3 = doc.Relations3d.AddGround(occurrence2)
10183: stepName = "helpers.Dependency"
10184: filename4 = Dependency("P16a")
10185: stepName = "doc.Occurrences.AddByFilename"
10186: occurrence5 = doc.Occurrences.AddByFilename(filename4)
10187: stepName = "helpers.ClearInitialRelations"
10188: ClearInitialRelations(occurrence5)
10189: stepName = "occurrence5.PutTransform"
10190: occurrence5.PutTransform(0.0, 0.0, 0.01, 0, 0, 0)
10191: stepName = "occurrence5.OccurrenceDocument.Models.Item"
10192: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
10193: stepName = "helpers.FaceAt"
10194: face7 = FaceAt(componentmodel6, 0.0, 0.0, 0.0, 0, 0, -1)
10195: stepName = "doc.CreateReference"
10196: reference8 = doc.CreateReference(occurrence5, face7)
10197: stepName = "occurrence2.OccurrenceDocument.Models.Item"
10198: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
10199: stepName = "helpers.FaceAt"
10200: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.01, 0, 0, 1)
10201: stepName = "doc.CreateReference"
10202: reference11 = doc.CreateReference(occurrence2, face10)
10203: stepName = "doc.Relations3d.AddPlanar"
10204: array219 = TypedArray("Double", New Object() {0.0, 0.0, 0.0})
10205: array220 = TypedArray("Double", New Object() {0.0, 0.0, 0.01})
10206: relation12 = doc.Relations3d.AddPlanar(reference8, reference11, False, array219, array220)
10207: stepName = "relation12.FixedOffset"
10208: relation12.FixedOffset = True
10209: stepName = "relation12.Offset"
10210: relation12.Offset = 0.0
10211: stepName = "relation12.NormalsAligned"
10212: relation12.NormalsAligned = False
10213: stepName = "helpers.Dependency"
10214: filename13 = Dependency("P02a")
10215: stepName = "doc.Occurrences.AddByFilename"
10216: occurrence14 = doc.Occurrences.AddByFilename(filename13)
10217: stepName = "helpers.ClearInitialRelations"
10218: ClearInitialRelations(occurrence14)
10219: stepName = "occurrence14.PutTransform"
10220: occurrence14.PutTransform(0.06, 0.0, 0.0, 0, 0, 0)
10221: stepName = "doc.Relations3d.AddGround"
10222: ground15 = doc.Relations3d.AddGround(occurrence14)
10223: stepName = "helpers.SuppressRelation"
10224: SuppressRelation(relation12)
10225: stepName = "helpers.CheckFree"
10226: CheckFree(occurrence5, "pin", "XYZ", "XYZ")
10227: stepName = "helpers.CheckPlacements"
10228: array221 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 0.0, 0.0, 10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0, 60.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0})
10229: CheckPlacements(doc, array221)
10230: stepName = "helpers.CheckAssembly"
10231: CheckAssembly(doc, 3, 3, 0)
            Case "A26a"
10233: stepName = "helpers.FamilyPartFile"
10234: filename1 = FamilyPartFile(doc, "A26-block", 0.02, 0.03, 0.01, 0.002)
10235: stepName = "helpers.PlaceFamilyMember"
10236: occurrence2 = PlaceFamilyMember(doc, filename1, "Tall")
10237: stepName = "helpers.ClearInitialRelations"
10238: ClearInitialRelations(occurrence2)
10239: stepName = "occurrence2.PutTransform"
10240: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
10241: stepName = "doc.Relations3d.AddGround"
10242: ground3 = doc.Relations3d.AddGround(occurrence2)
10243: stepName = "helpers.Dependency"
10244: filename4 = Dependency("P16a")
10245: stepName = "doc.Occurrences.AddByFilename"
10246: occurrence5 = doc.Occurrences.AddByFilename(filename4)
10247: stepName = "helpers.ClearInitialRelations"
10248: ClearInitialRelations(occurrence5)
10249: stepName = "occurrence5.PutTransform"
10250: occurrence5.PutTransform(0.0, 0.0, 0.012, 0, 0, 0)
10251: stepName = "occurrence5.OccurrenceDocument.Models.Item"
10252: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
10253: stepName = "helpers.FaceAt"
10254: face7 = FaceAt(componentmodel6, 0.0, 0.0, 0.0, 0, 0, -1)
10255: stepName = "doc.CreateReference"
10256: reference8 = doc.CreateReference(occurrence5, face7)
10257: stepName = "occurrence2.OccurrenceDocument.Models.Item"
10258: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
10259: stepName = "helpers.FaceAt"
10260: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.012, 0, 0, 1)
10261: stepName = "doc.CreateReference"
10262: reference11 = doc.CreateReference(occurrence2, face10)
10263: stepName = "doc.Relations3d.AddPlanar"
10264: array222 = TypedArray("Double", New Object() {0.0, 0.0, 0.0})
10265: array223 = TypedArray("Double", New Object() {0.0, 0.0, 0.012})
10266: relation12 = doc.Relations3d.AddPlanar(reference8, reference11, False, array222, array223)
10267: stepName = "relation12.FixedOffset"
10268: relation12.FixedOffset = True
10269: stepName = "relation12.Offset"
10270: relation12.Offset = 0.0
10271: stepName = "relation12.NormalsAligned"
10272: relation12.NormalsAligned = False
10273: stepName = "helpers.CheckJoint"
10274: CheckJoint(relation12, "planar", 0.0, 0.0, False)
10275: stepName = "helpers.CheckFree"
10276: CheckFree(occurrence5, "pin", "Z", "XY")
10277: stepName = "helpers.CheckPlacements"
10278: array224 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 0.0, 0.0, 12.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0})
10279: CheckPlacements(doc, array224)
10280: stepName = "helpers.CheckAssembly"
10281: CheckAssembly(doc, 2, 2, 1)
            Case "A26b"
10283: stepName = "helpers.FamilyPartFile"
10284: filename1 = FamilyPartFile(doc, "A26-block", 0.02, 0.03, 0.01, 0.002)
10285: stepName = "helpers.PlaceFamilyMember"
10286: occurrence2 = PlaceFamilyMember(doc, filename1, "Default")
10287: stepName = "helpers.ClearInitialRelations"
10288: ClearInitialRelations(occurrence2)
10289: stepName = "occurrence2.PutTransform"
10290: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
10291: stepName = "doc.Relations3d.AddGround"
10292: ground3 = doc.Relations3d.AddGround(occurrence2)
10293: stepName = "helpers.Dependency"
10294: filename4 = Dependency("P16a")
10295: stepName = "doc.Occurrences.AddByFilename"
10296: occurrence5 = doc.Occurrences.AddByFilename(filename4)
10297: stepName = "helpers.ClearInitialRelations"
10298: ClearInitialRelations(occurrence5)
10299: stepName = "occurrence5.PutTransform"
10300: occurrence5.PutTransform(0.0, 0.0, 0.01, 0, 0, 0)
10301: stepName = "occurrence5.OccurrenceDocument.Models.Item"
10302: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
10303: stepName = "helpers.FaceAt"
10304: face7 = FaceAt(componentmodel6, 0.0, 0.0, 0.0, 0, 0, -1)
10305: stepName = "doc.CreateReference"
10306: reference8 = doc.CreateReference(occurrence5, face7)
10307: stepName = "occurrence2.OccurrenceDocument.Models.Item"
10308: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
10309: stepName = "helpers.FaceAt"
10310: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.01, 0, 0, 1)
10311: stepName = "doc.CreateReference"
10312: reference11 = doc.CreateReference(occurrence2, face10)
10313: stepName = "doc.Relations3d.AddPlanar"
10314: array225 = TypedArray("Double", New Object() {0.0, 0.0, 0.0})
10315: array226 = TypedArray("Double", New Object() {0.0, 0.0, 0.01})
10316: relation12 = doc.Relations3d.AddPlanar(reference8, reference11, False, array225, array226)
10317: stepName = "relation12.FixedOffset"
10318: relation12.FixedOffset = True
10319: stepName = "relation12.Offset"
10320: relation12.Offset = 0.0
10321: stepName = "relation12.NormalsAligned"
10322: relation12.NormalsAligned = False
10323: stepName = "helpers.CheckJoint"
10324: CheckJoint(relation12, "planar", 0.0, 0.0, False)
10325: stepName = "helpers.CheckFree"
10326: CheckFree(occurrence5, "pin", "Z", "XY")
10327: stepName = "helpers.CheckPlacements"
10328: array227 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 0.0, 0.0, 10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0})
10329: CheckPlacements(doc, array227)
10330: stepName = "helpers.CheckAssembly"
10331: CheckAssembly(doc, 2, 2, 1)
            Case "S08a"
10333: stepName = "helpers.BasePlane"
10334: plane1 = BasePlane(doc, "XZ")
10335: stepName = "doc.ProfileSets.Add"
10336: ps2 = doc.ProfileSets.Add()
10337: stepName = "ps2.Profiles.Add"
10338: profile3 = ps2.Profiles.Add(plane1)
10339: stepName = "profile3.Lines2d.AddBy2Points"
10340: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.05, 0.0, 0.0, 0), Coordinate(profile3, 0.05, 0.0, 0.0, 1))
10341: stepName = "profile3.Dimensions.Constraint"
10342: profile3.Dimensions.Constraint = False
10343: stepName = "profile3.Dimensions.AddLength"
10344: dimension5 = profile3.Dimensions.AddLength(line4)
10345: stepName = "profile3.Lines2d.AddBy2Points"
10346: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.05, 0.0, 0.0, 0), Coordinate(profile3, 0.05, 0.0, 0.0, 1), Coordinate(profile3, 0.05, 0.0, 0.03, 0), Coordinate(profile3, 0.05, 0.0, 0.03, 1))
10347: stepName = "profile3.Dimensions.Constraint"
10348: profile3.Dimensions.Constraint = False
10349: stepName = "profile3.Dimensions.AddLength"
10350: dimension7 = profile3.Dimensions.AddLength(line6)
10351: stepName = "profile3.Relations2d.AddKeypoint"
10352: profile3.Relations2d.AddKeypoint(line4, 1, line6, 0)
10353: stepName = "profile3.Relations2d.AddFix"
10354: profile3.Relations2d.AddFix(line4)
10355: stepName = "profile3.End"
10356: validation8 = profile3.[End](12)
10357: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
10358: stepName = "profile3.Visible"
10359: profile3.Visible = False
10360: stepName = "doc.SetGlobalParameter"
10361: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
10362: stepName = "doc.SetGlobalParameter"
10363: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
10364: stepName = "doc.SetGlobalParameter"
10365: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
10366: stepName = "helpers.BodyVolume"
10367: volume9 = BodyVolume(doc)
10368: stepName = "doc.Models.AddBaseContourFlange"
10369: model = InvokeTyped(doc.Models, "Models", "AddBaseContourFlange", New Object() {profile3, ApiConstant("FeaturePropertyConstants", "igLeft"), ApiConstant("FeaturePropertyConstants", "igFinite"), ApiConstant("FeaturePropertyConstants", "igLeft"), 0.04, 0.001, 0.44, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
10370: stepName = "helpers.CheckFeature"
10371: CheckFeature(doc, model, volume9, "add", "doc.Models.AddBaseContourFlange", True)
10372: stepName = "doc.Models.Item"
10373: model = doc.Models.Item(1)
10374: stepName = "helpers.CheckContourBase"
10375: CheckContourBase(doc, model, 0.05, 0.03, 0.04, 0.002, 0.001)
            Case "S08b"
10377: stepName = "helpers.BasePlane"
10378: plane1 = BasePlane(doc, "XZ")
10379: stepName = "doc.ProfileSets.Add"
10380: ps2 = doc.ProfileSets.Add()
10381: stepName = "ps2.Profiles.Add"
10382: profile3 = ps2.Profiles.Add(plane1)
10383: stepName = "profile3.Lines2d.AddBy2Points"
10384: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.05, 0.0, 0.0, 0), Coordinate(profile3, 0.05, 0.0, 0.0, 1))
10385: stepName = "profile3.Dimensions.Constraint"
10386: profile3.Dimensions.Constraint = False
10387: stepName = "profile3.Dimensions.AddLength"
10388: dimension5 = profile3.Dimensions.AddLength(line4)
10389: stepName = "profile3.Lines2d.AddBy2Points"
10390: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.05, 0.0, 0.0, 0), Coordinate(profile3, 0.05, 0.0, 0.0, 1), Coordinate(profile3, 0.05, 0.0, 0.03, 0), Coordinate(profile3, 0.05, 0.0, 0.03, 1))
10391: stepName = "profile3.Dimensions.Constraint"
10392: profile3.Dimensions.Constraint = False
10393: stepName = "profile3.Dimensions.AddLength"
10394: dimension7 = profile3.Dimensions.AddLength(line6)
10395: stepName = "profile3.Relations2d.AddKeypoint"
10396: profile3.Relations2d.AddKeypoint(line4, 1, line6, 0)
10397: stepName = "profile3.Relations2d.AddFix"
10398: profile3.Relations2d.AddFix(line4)
10399: stepName = "profile3.End"
10400: validation8 = profile3.[End](12)
10401: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
10402: stepName = "profile3.Visible"
10403: profile3.Visible = False
10404: stepName = "doc.SetGlobalParameter"
10405: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
10406: stepName = "doc.SetGlobalParameter"
10407: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
10408: stepName = "doc.SetGlobalParameter"
10409: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
10410: stepName = "helpers.BodyVolume"
10411: volume9 = BodyVolume(doc)
10412: stepName = "doc.Models.AddBaseContourFlange"
10413: model = InvokeTyped(doc.Models, "Models", "AddBaseContourFlange", New Object() {profile3, ApiConstant("FeaturePropertyConstants", "igLeft"), ApiConstant("FeaturePropertyConstants", "igFinite"), ApiConstant("FeaturePropertyConstants", "igLeft"), 0.05, 0.001, 0.44, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
10414: stepName = "helpers.CheckFeature"
10415: CheckFeature(doc, model, volume9, "add", "doc.Models.AddBaseContourFlange", True)
10416: stepName = "doc.Models.Item"
10417: model = doc.Models.Item(1)
10418: stepName = "helpers.CheckContourBase"
10419: CheckContourBase(doc, model, 0.05, 0.03, 0.05, 0.002, 0.001)
            Case "S11a"
10421: stepName = "helpers.BasePlane"
10422: plane1 = BasePlane(doc, "XY")
10423: stepName = "doc.ProfileSets.Add"
10424: ps2 = doc.ProfileSets.Add()
10425: stepName = "ps2.Profiles.Add"
10426: profile3 = ps2.Profiles.Add(plane1)
10427: stepName = "profile3.Lines2d.AddBy2Points"
10428: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
10429: stepName = "profile3.Lines2d.AddBy2Points"
10430: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
10431: stepName = "profile3.Lines2d.AddBy2Points"
10432: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
10433: stepName = "profile3.Lines2d.AddBy2Points"
10434: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
10435: stepName = "profile3.Relations2d.AddKeypoint"
10436: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
10437: stepName = "profile3.Relations2d.AddKeypoint"
10438: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
10439: stepName = "profile3.Relations2d.AddKeypoint"
10440: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
10441: stepName = "profile3.Relations2d.AddKeypoint"
10442: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
10443: stepName = "profile3.Relations2d.AddFix"
10444: profile3.Relations2d.AddFix(line4)
10445: stepName = "profile3.Relations2d.AddFix"
10446: profile3.Relations2d.AddFix(line6)
10447: stepName = "profile3.Dimensions.Constraint"
10448: profile3.Dimensions.Constraint = False
10449: stepName = "profile3.Dimensions.AddLength"
10450: dimension8 = profile3.Dimensions.AddLength(line4)
10451: stepName = "profile3.Dimensions.AddLength"
10452: dimension9 = profile3.Dimensions.AddLength(line5)
10453: stepName = "profile3.End"
10454: validation10 = profile3.[End](12)
10455: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
10456: stepName = "profile3.Visible"
10457: profile3.Visible = False
10458: stepName = "doc.SetGlobalParameter"
10459: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
10460: stepName = "doc.SetGlobalParameter"
10461: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
10462: stepName = "doc.SetGlobalParameter"
10463: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
10464: stepName = "helpers.BodyVolume"
10465: volume11 = BodyVolume(doc)
10466: stepName = "doc.Models.AddBaseTab"
10467: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
10468: stepName = "helpers.CheckFeature"
10469: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
10470: stepName = "helpers.EdgeAt"
10471: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
10472: stepName = "helpers.FlangeDiagnostic"
10473: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
10474: stepName = "helpers.BodyVolume"
10475: volume15 = BodyVolume(doc)
10476: stepName = "model.MultiEdgeFlanges.Add"
10477: array228 = TypedArray("Object", New Object() {edge12})
10478: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array228, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
10479: stepName = "helpers.CheckFeature"
10480: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
10481: stepName = "helpers.FaceAt"
10482: face17 = FaceAt(model, 0.05, 0.03, 0.002, 0, 0, 1)
10483: stepName = "helpers.BendFace"
10484: bend18 = BendFace(model)
10485: stepName = "helpers.BodyVolume"
10486: volume19 = BodyVolume(doc)
10487: stepName = "model.Unbends.Add"
10488: unbend16 = InvokeTyped(model.Unbends, "Unbends", "Add", New Object() {face17, bend18})
10489: stepName = "helpers.CheckFeature"
10490: CheckFeature(doc, unbend16, volume19, "change", "model.Unbends.Add", False)
            Case "S11b"
10492: stepName = "helpers.BasePlane"
10493: plane1 = BasePlane(doc, "XY")
10494: stepName = "doc.ProfileSets.Add"
10495: ps2 = doc.ProfileSets.Add()
10496: stepName = "ps2.Profiles.Add"
10497: profile3 = ps2.Profiles.Add(plane1)
10498: stepName = "profile3.Lines2d.AddBy2Points"
10499: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
10500: stepName = "profile3.Lines2d.AddBy2Points"
10501: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
10502: stepName = "profile3.Lines2d.AddBy2Points"
10503: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
10504: stepName = "profile3.Lines2d.AddBy2Points"
10505: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
10506: stepName = "profile3.Relations2d.AddKeypoint"
10507: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
10508: stepName = "profile3.Relations2d.AddKeypoint"
10509: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
10510: stepName = "profile3.Relations2d.AddKeypoint"
10511: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
10512: stepName = "profile3.Relations2d.AddKeypoint"
10513: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
10514: stepName = "profile3.Relations2d.AddFix"
10515: profile3.Relations2d.AddFix(line4)
10516: stepName = "profile3.Relations2d.AddFix"
10517: profile3.Relations2d.AddFix(line6)
10518: stepName = "profile3.Dimensions.Constraint"
10519: profile3.Dimensions.Constraint = False
10520: stepName = "profile3.Dimensions.AddLength"
10521: dimension8 = profile3.Dimensions.AddLength(line4)
10522: stepName = "profile3.Dimensions.AddLength"
10523: dimension9 = profile3.Dimensions.AddLength(line5)
10524: stepName = "profile3.End"
10525: validation10 = profile3.[End](12)
10526: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
10527: stepName = "profile3.Visible"
10528: profile3.Visible = False
10529: stepName = "doc.SetGlobalParameter"
10530: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
10531: stepName = "doc.SetGlobalParameter"
10532: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
10533: stepName = "doc.SetGlobalParameter"
10534: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
10535: stepName = "helpers.BodyVolume"
10536: volume11 = BodyVolume(doc)
10537: stepName = "doc.Models.AddBaseTab"
10538: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
10539: stepName = "helpers.CheckFeature"
10540: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
10541: stepName = "helpers.EdgeAt"
10542: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
10543: stepName = "helpers.FlangeDiagnostic"
10544: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
10545: stepName = "helpers.BodyVolume"
10546: volume15 = BodyVolume(doc)
10547: stepName = "model.MultiEdgeFlanges.Add"
10548: array229 = TypedArray("Object", New Object() {edge12})
10549: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array229, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
10550: stepName = "helpers.CheckFeature"
10551: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
10552: stepName = "helpers.FaceAt"
10553: face17 = FaceAt(model, 0.05, 0.03, 0.002, 0, 0, 1)
10554: stepName = "helpers.BendFace"
10555: bend18 = BendFace(model)
10556: stepName = "helpers.BodyVolume"
10557: volume19 = BodyVolume(doc)
10558: stepName = "model.Unbends.Add"
10559: unbend16 = InvokeTyped(model.Unbends, "Unbends", "Add", New Object() {face17, bend18})
10560: stepName = "helpers.CheckFeature"
10561: CheckFeature(doc, unbend16, volume19, "change", "model.Unbends.Add", False)
10562: stepName = "helpers.FlatBendFace"
10563: bend21 = FlatBendFace(model, 0.002)
10564: stepName = "helpers.BodyVolume"
10565: volume22 = BodyVolume(doc)
10566: stepName = "model.Rebends.Add"
10567: rebend20 = InvokeTyped(model.Rebends, "Rebends", "Add", New Object() {bend21})
10568: stepName = "helpers.CheckFeature"
10569: CheckFeature(doc, rebend20, volume22, "change", "model.Rebends.Add", False)
            Case "S12a"
10571: stepName = "helpers.BasePlane"
10572: plane1 = BasePlane(doc, "XY")
10573: stepName = "doc.ProfileSets.Add"
10574: ps2 = doc.ProfileSets.Add()
10575: stepName = "ps2.Profiles.Add"
10576: profile3 = ps2.Profiles.Add(plane1)
10577: stepName = "profile3.Lines2d.AddBy2Points"
10578: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
10579: stepName = "profile3.Lines2d.AddBy2Points"
10580: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
10581: stepName = "profile3.Lines2d.AddBy2Points"
10582: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
10583: stepName = "profile3.Lines2d.AddBy2Points"
10584: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
10585: stepName = "profile3.Relations2d.AddKeypoint"
10586: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
10587: stepName = "profile3.Relations2d.AddKeypoint"
10588: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
10589: stepName = "profile3.Relations2d.AddKeypoint"
10590: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
10591: stepName = "profile3.Relations2d.AddKeypoint"
10592: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
10593: stepName = "profile3.Relations2d.AddFix"
10594: profile3.Relations2d.AddFix(line4)
10595: stepName = "profile3.Relations2d.AddFix"
10596: profile3.Relations2d.AddFix(line6)
10597: stepName = "profile3.Dimensions.Constraint"
10598: profile3.Dimensions.Constraint = False
10599: stepName = "profile3.Dimensions.AddLength"
10600: dimension8 = profile3.Dimensions.AddLength(line4)
10601: stepName = "profile3.Dimensions.AddLength"
10602: dimension9 = profile3.Dimensions.AddLength(line5)
10603: stepName = "profile3.End"
10604: validation10 = profile3.[End](12)
10605: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
10606: stepName = "profile3.Visible"
10607: profile3.Visible = False
10608: stepName = "doc.SetGlobalParameter"
10609: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
10610: stepName = "doc.SetGlobalParameter"
10611: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
10612: stepName = "doc.SetGlobalParameter"
10613: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
10614: stepName = "helpers.BodyVolume"
10615: volume11 = BodyVolume(doc)
10616: stepName = "doc.Models.AddBaseTab"
10617: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
10618: stepName = "helpers.CheckFeature"
10619: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
10620: stepName = "helpers.EdgeAt"
10621: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
10622: stepName = "helpers.FlangeDiagnostic"
10623: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
10624: stepName = "helpers.BodyVolume"
10625: volume15 = BodyVolume(doc)
10626: stepName = "model.MultiEdgeFlanges.Add"
10627: array230 = TypedArray("Object", New Object() {edge12})
10628: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array230, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
10629: stepName = "helpers.CheckFeature"
10630: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
10631: stepName = "helpers.FaceAt"
10632: face17 = FaceAt(model, 0.05, 0.03, 0.002, 0, 0, 1)
10633: stepName = "helpers.BendFace"
10634: bend18 = BendFace(model)
10635: stepName = "helpers.BodyVolume"
10636: volume19 = BodyVolume(doc)
10637: stepName = "model.Unbends.Add"
10638: unbend16 = InvokeTyped(model.Unbends, "Unbends", "Add", New Object() {face17, bend18})
10639: stepName = "helpers.CheckFeature"
10640: CheckFeature(doc, unbend16, volume19, "change", "model.Unbends.Add", False)
10641: stepName = "helpers.FaceAt"
10642: face20 = FaceAt(model, 0.05, 0.055, 0.002, 0, 0, 1)
10643: stepName = "doc.RefPlanes.AddParallelByDistance"
10644: plane21 = doc.RefPlanes.AddParallelByDistance(face20, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
10645: stepName = "doc.ProfileSets.Add"
10646: ps22 = doc.ProfileSets.Add()
10647: stepName = "ps22.Profiles.Add"
10648: profile23 = ps22.Profiles.Add(plane21)
10649: stepName = "profile23.Lines2d.AddBy2Points"
10650: line24 = profile23.Lines2d.AddBy2Points(Coordinate(profile23, 0.04, 0.05, 0.002, 0), Coordinate(profile23, 0.04, 0.05, 0.002, 1), Coordinate(profile23, 0.06, 0.05, 0.002, 0), Coordinate(profile23, 0.06, 0.05, 0.002, 1))
10651: stepName = "profile23.Lines2d.AddBy2Points"
10652: line25 = profile23.Lines2d.AddBy2Points(Coordinate(profile23, 0.06, 0.05, 0.002, 0), Coordinate(profile23, 0.06, 0.05, 0.002, 1), Coordinate(profile23, 0.06, 0.066, 0.002, 0), Coordinate(profile23, 0.06, 0.066, 0.002, 1))
10653: stepName = "profile23.Lines2d.AddBy2Points"
10654: line26 = profile23.Lines2d.AddBy2Points(Coordinate(profile23, 0.06, 0.066, 0.002, 0), Coordinate(profile23, 0.06, 0.066, 0.002, 1), Coordinate(profile23, 0.04, 0.066, 0.002, 0), Coordinate(profile23, 0.04, 0.066, 0.002, 1))
10655: stepName = "profile23.Lines2d.AddBy2Points"
10656: line27 = profile23.Lines2d.AddBy2Points(Coordinate(profile23, 0.04, 0.066, 0.002, 0), Coordinate(profile23, 0.04, 0.066, 0.002, 1), Coordinate(profile23, 0.04, 0.05, 0.002, 0), Coordinate(profile23, 0.04, 0.05, 0.002, 1))
10657: stepName = "profile23.Relations2d.AddKeypoint"
10658: profile23.Relations2d.AddKeypoint(line24, 1, line25, 0)
10659: stepName = "profile23.Relations2d.AddKeypoint"
10660: profile23.Relations2d.AddKeypoint(line25, 1, line26, 0)
10661: stepName = "profile23.Relations2d.AddKeypoint"
10662: profile23.Relations2d.AddKeypoint(line26, 1, line27, 0)
10663: stepName = "profile23.Relations2d.AddKeypoint"
10664: profile23.Relations2d.AddKeypoint(line27, 1, line24, 0)
10665: stepName = "profile23.Relations2d.AddFix"
10666: profile23.Relations2d.AddFix(line24)
10667: stepName = "profile23.Relations2d.AddFix"
10668: profile23.Relations2d.AddFix(line26)
10669: stepName = "profile23.Dimensions.Constraint"
10670: profile23.Dimensions.Constraint = False
10671: stepName = "profile23.Dimensions.AddLength"
10672: dimension28 = profile23.Dimensions.AddLength(line24)
10673: stepName = "profile23.Dimensions.AddLength"
10674: dimension29 = profile23.Dimensions.AddLength(line25)
10675: stepName = "profile23.End"
10676: validation30 = profile23.[End](12)
10677: If CInt(validation30) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation30))
10678: stepName = "profile23.Visible"
10679: profile23.Visible = False
10680: stepName = "helpers.BodyVolume"
10681: volume32 = BodyVolume(doc)
10682: stepName = "model.ExtrudedCutouts.AddThroughAll"
10683: feature31 = model.ExtrudedCutouts.AddThroughAll(profile23, 1, PlaneSide(plane21, 2, 1))
10684: stepName = "helpers.CheckFeature"
10685: CheckFeature(doc, feature31, volume32, "change", "model.ExtrudedCutouts.AddThroughAll", False)
10686: stepName = "helpers.FlatBendFace"
10687: bend34 = FlatBendFace(model, 0.002)
10688: stepName = "helpers.BodyVolume"
10689: volume35 = BodyVolume(doc)
10690: stepName = "model.Rebends.Add"
10691: rebend33 = InvokeTyped(model.Rebends, "Rebends", "Add", New Object() {bend34})
10692: stepName = "helpers.CheckFeature"
10693: CheckFeature(doc, rebend33, volume35, "change", "model.Rebends.Add", False)
            Case "S14a"
10695: stepName = "helpers.BasePlane"
10696: plane1 = BasePlane(doc, "XY")
10697: stepName = "doc.ProfileSets.Add"
10698: ps2 = doc.ProfileSets.Add()
10699: stepName = "ps2.Profiles.Add"
10700: profile3 = ps2.Profiles.Add(plane1)
10701: stepName = "profile3.Lines2d.AddBy2Points"
10702: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
10703: stepName = "profile3.Lines2d.AddBy2Points"
10704: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
10705: stepName = "profile3.Lines2d.AddBy2Points"
10706: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
10707: stepName = "profile3.Lines2d.AddBy2Points"
10708: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
10709: stepName = "profile3.Relations2d.AddKeypoint"
10710: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
10711: stepName = "profile3.Relations2d.AddKeypoint"
10712: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
10713: stepName = "profile3.Relations2d.AddKeypoint"
10714: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
10715: stepName = "profile3.Relations2d.AddKeypoint"
10716: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
10717: stepName = "profile3.Relations2d.AddFix"
10718: profile3.Relations2d.AddFix(line4)
10719: stepName = "profile3.Relations2d.AddFix"
10720: profile3.Relations2d.AddFix(line6)
10721: stepName = "profile3.Dimensions.Constraint"
10722: profile3.Dimensions.Constraint = False
10723: stepName = "profile3.Dimensions.AddLength"
10724: dimension8 = profile3.Dimensions.AddLength(line4)
10725: stepName = "profile3.Dimensions.AddLength"
10726: dimension9 = profile3.Dimensions.AddLength(line5)
10727: stepName = "profile3.End"
10728: validation10 = profile3.[End](12)
10729: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
10730: stepName = "profile3.Visible"
10731: profile3.Visible = False
10732: stepName = "doc.SetGlobalParameter"
10733: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
10734: stepName = "doc.SetGlobalParameter"
10735: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
10736: stepName = "doc.SetGlobalParameter"
10737: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
10738: stepName = "helpers.BodyVolume"
10739: volume11 = BodyVolume(doc)
10740: stepName = "doc.Models.AddBaseTab"
10741: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
10742: stepName = "helpers.CheckFeature"
10743: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
10744: stepName = "helpers.EdgeAt"
10745: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
10746: stepName = "helpers.FlangeDiagnostic"
10747: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
10748: stepName = "helpers.BodyVolume"
10749: volume15 = BodyVolume(doc)
10750: stepName = "model.MultiEdgeFlanges.Add"
10751: array231 = TypedArray("Object", New Object() {edge12})
10752: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array231, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
10753: stepName = "helpers.CheckFeature"
10754: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
10755: stepName = "helpers.BasePlane"
10756: plane16 = BasePlane(doc, "XZ")
10757: stepName = "doc.RefPlanes.AddParallelByDistance"
10758: plane17 = doc.RefPlanes.AddParallelByDistance(plane16, 0.03, PlaneSide(plane16, 1, 2))
10759: stepName = "helpers.BasePlane"
10760: plane18 = BasePlane(doc, "XZ")
10761: stepName = "doc.RefPlanes.AddParallelByDistance"
10762: plane19 = doc.RefPlanes.AddParallelByDistance(plane18, 0.03, PlaneSide(plane18, 1, 2))
10763: stepName = "helpers.BodyVolume"
10764: volume21 = BodyVolume(doc)
10765: stepName = "model.MirrorCopies.Add"
10766: array232 = TypedArray("MultiEdgeFlange", New Object() {flange14})
10767: mirror20 = model.MirrorCopies.Add(plane19, 1, array232)
10768: stepName = "helpers.CheckFeature"
10769: CheckFeature(doc, mirror20, volume21, "change", "model.MirrorCopies.Add", False)
            Case "S15a"
10771: stepName = "helpers.BasePlane"
10772: plane1 = BasePlane(doc, "XY")
10773: stepName = "doc.ProfileSets.Add"
10774: ps2 = doc.ProfileSets.Add()
10775: stepName = "ps2.Profiles.Add"
10776: profile3 = ps2.Profiles.Add(plane1)
10777: stepName = "profile3.Lines2d.AddBy2Points"
10778: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
10779: stepName = "profile3.Lines2d.AddBy2Points"
10780: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
10781: stepName = "profile3.Lines2d.AddBy2Points"
10782: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
10783: stepName = "profile3.Lines2d.AddBy2Points"
10784: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
10785: stepName = "profile3.Relations2d.AddKeypoint"
10786: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
10787: stepName = "profile3.Relations2d.AddKeypoint"
10788: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
10789: stepName = "profile3.Relations2d.AddKeypoint"
10790: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
10791: stepName = "profile3.Relations2d.AddKeypoint"
10792: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
10793: stepName = "profile3.Relations2d.AddFix"
10794: profile3.Relations2d.AddFix(line4)
10795: stepName = "profile3.Relations2d.AddFix"
10796: profile3.Relations2d.AddFix(line6)
10797: stepName = "profile3.Dimensions.Constraint"
10798: profile3.Dimensions.Constraint = False
10799: stepName = "profile3.Dimensions.AddLength"
10800: dimension8 = profile3.Dimensions.AddLength(line4)
10801: stepName = "profile3.Dimensions.AddLength"
10802: dimension9 = profile3.Dimensions.AddLength(line5)
10803: stepName = "profile3.End"
10804: validation10 = profile3.[End](12)
10805: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
10806: stepName = "profile3.Visible"
10807: profile3.Visible = False
10808: stepName = "doc.SetGlobalParameter"
10809: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
10810: stepName = "doc.SetGlobalParameter"
10811: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
10812: stepName = "doc.SetGlobalParameter"
10813: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
10814: stepName = "helpers.BodyVolume"
10815: volume11 = BodyVolume(doc)
10816: stepName = "doc.Models.AddBaseTab"
10817: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
10818: stepName = "helpers.CheckFeature"
10819: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
10820: stepName = "helpers.EdgeAt"
10821: edge12 = EdgeAt(model, 0.1, 0.06, 0.001, 2)
10822: stepName = "helpers.EdgeAt"
10823: edge13 = EdgeAt(model, 0.0, 0.06, 0.001, 2)
10824: stepName = "helpers.BodyVolume"
10825: volume15 = BodyVolume(doc)
10826: stepName = "model.Rounds.Add"
10827: array233 = TypedArray("Edge", New Object() {edge12, edge13})
10828: array234 = TypedArray("Double", New Object() {0.003, 0.003})
10829: round14 = model.Rounds.Add(2, array233, array234)
10830: stepName = "helpers.CheckFeature"
10831: CheckFeature(doc, round14, volume15, "change", "model.Rounds.Add", False)
            Case "S15b"
10833: stepName = "helpers.BasePlane"
10834: plane1 = BasePlane(doc, "XY")
10835: stepName = "doc.ProfileSets.Add"
10836: ps2 = doc.ProfileSets.Add()
10837: stepName = "ps2.Profiles.Add"
10838: profile3 = ps2.Profiles.Add(plane1)
10839: stepName = "profile3.Lines2d.AddBy2Points"
10840: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
10841: stepName = "profile3.Lines2d.AddBy2Points"
10842: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
10843: stepName = "profile3.Lines2d.AddBy2Points"
10844: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
10845: stepName = "profile3.Lines2d.AddBy2Points"
10846: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
10847: stepName = "profile3.Relations2d.AddKeypoint"
10848: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
10849: stepName = "profile3.Relations2d.AddKeypoint"
10850: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
10851: stepName = "profile3.Relations2d.AddKeypoint"
10852: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
10853: stepName = "profile3.Relations2d.AddKeypoint"
10854: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
10855: stepName = "profile3.Relations2d.AddFix"
10856: profile3.Relations2d.AddFix(line4)
10857: stepName = "profile3.Relations2d.AddFix"
10858: profile3.Relations2d.AddFix(line6)
10859: stepName = "profile3.Dimensions.Constraint"
10860: profile3.Dimensions.Constraint = False
10861: stepName = "profile3.Dimensions.AddLength"
10862: dimension8 = profile3.Dimensions.AddLength(line4)
10863: stepName = "profile3.Dimensions.AddLength"
10864: dimension9 = profile3.Dimensions.AddLength(line5)
10865: stepName = "profile3.End"
10866: validation10 = profile3.[End](12)
10867: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
10868: stepName = "profile3.Visible"
10869: profile3.Visible = False
10870: stepName = "doc.SetGlobalParameter"
10871: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
10872: stepName = "doc.SetGlobalParameter"
10873: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
10874: stepName = "doc.SetGlobalParameter"
10875: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
10876: stepName = "helpers.BodyVolume"
10877: volume11 = BodyVolume(doc)
10878: stepName = "doc.Models.AddBaseTab"
10879: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
10880: stepName = "helpers.CheckFeature"
10881: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
10882: stepName = "helpers.EdgeAt"
10883: edge12 = EdgeAt(model, 0.1, 0.06, 0.001, 2)
10884: stepName = "helpers.EdgeAt"
10885: edge13 = EdgeAt(model, 0.0, 0.06, 0.001, 2)
10886: stepName = "helpers.BodyVolume"
10887: volume15 = BodyVolume(doc)
10888: stepName = "model.Rounds.Add"
10889: array235 = TypedArray("Edge", New Object() {edge12, edge13})
10890: array236 = TypedArray("Double", New Object() {0.003, 0.003})
10891: round14 = model.Rounds.Add(2, array235, array236)
10892: stepName = "helpers.CheckFeature"
10893: CheckFeature(doc, round14, volume15, "change", "model.Rounds.Add", False)
10894: stepName = "helpers.FaceAt"
10895: face16 = FaceAt(model, 0.05, 0.03, 0.002, 0, 0, 1)
10896: stepName = "doc.RefPlanes.AddParallelByDistance"
10897: plane17 = doc.RefPlanes.AddParallelByDistance(face16, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
10898: stepName = "doc.ProfileSets.Add"
10899: ps18 = doc.ProfileSets.Add()
10900: stepName = "ps18.Profiles.Add"
10901: profile19 = ps18.Profiles.Add(plane17)
10902: stepName = "profile19.Lines2d.AddBy2Points"
10903: line20 = profile19.Lines2d.AddBy2Points(Coordinate(profile19, -0.005, 0.05, 0.002, 0), Coordinate(profile19, -0.005, 0.05, 0.002, 1), Coordinate(profile19, 0.01, 0.05, 0.002, 0), Coordinate(profile19, 0.01, 0.05, 0.002, 1))
10904: stepName = "profile19.Lines2d.AddBy2Points"
10905: line21 = profile19.Lines2d.AddBy2Points(Coordinate(profile19, 0.01, 0.05, 0.002, 0), Coordinate(profile19, 0.01, 0.05, 0.002, 1), Coordinate(profile19, 0.01, 0.065, 0.002, 0), Coordinate(profile19, 0.01, 0.065, 0.002, 1))
10906: stepName = "profile19.Lines2d.AddBy2Points"
10907: line22 = profile19.Lines2d.AddBy2Points(Coordinate(profile19, 0.01, 0.065, 0.002, 0), Coordinate(profile19, 0.01, 0.065, 0.002, 1), Coordinate(profile19, -0.005, 0.065, 0.002, 0), Coordinate(profile19, -0.005, 0.065, 0.002, 1))
10908: stepName = "profile19.Lines2d.AddBy2Points"
10909: line23 = profile19.Lines2d.AddBy2Points(Coordinate(profile19, -0.005, 0.065, 0.002, 0), Coordinate(profile19, -0.005, 0.065, 0.002, 1), Coordinate(profile19, -0.005, 0.05, 0.002, 0), Coordinate(profile19, -0.005, 0.05, 0.002, 1))
10910: stepName = "profile19.Relations2d.AddKeypoint"
10911: profile19.Relations2d.AddKeypoint(line20, 1, line21, 0)
10912: stepName = "profile19.Relations2d.AddKeypoint"
10913: profile19.Relations2d.AddKeypoint(line21, 1, line22, 0)
10914: stepName = "profile19.Relations2d.AddKeypoint"
10915: profile19.Relations2d.AddKeypoint(line22, 1, line23, 0)
10916: stepName = "profile19.Relations2d.AddKeypoint"
10917: profile19.Relations2d.AddKeypoint(line23, 1, line20, 0)
10918: stepName = "profile19.Relations2d.AddFix"
10919: profile19.Relations2d.AddFix(line20)
10920: stepName = "profile19.Relations2d.AddFix"
10921: profile19.Relations2d.AddFix(line22)
10922: stepName = "profile19.Dimensions.Constraint"
10923: profile19.Dimensions.Constraint = False
10924: stepName = "profile19.Dimensions.AddLength"
10925: dimension24 = profile19.Dimensions.AddLength(line20)
10926: stepName = "profile19.Dimensions.AddLength"
10927: dimension25 = profile19.Dimensions.AddLength(line21)
10928: stepName = "profile19.End"
10929: validation26 = profile19.[End](12)
10930: If CInt(validation26) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation26))
10931: stepName = "profile19.Visible"
10932: profile19.Visible = False
10933: stepName = "helpers.BodyVolume"
10934: volume28 = BodyVolume(doc)
10935: stepName = "model.ExtrudedCutouts.AddThroughAll"
10936: feature27 = model.ExtrudedCutouts.AddThroughAll(profile19, 1, PlaneSide(plane17, 2, 1))
10937: stepName = "helpers.CheckFeature"
10938: CheckFeature(doc, feature27, volume28, "change", "model.ExtrudedCutouts.AddThroughAll", False)
            Case "X01a"
10940: stepName = "helpers.BasePlane"
10941: plane1 = BasePlane(doc, "XY")
10942: stepName = "doc.ProfileSets.Add"
10943: ps2 = doc.ProfileSets.Add()
10944: stepName = "ps2.Profiles.Add"
10945: profile3 = ps2.Profiles.Add(plane1)
10946: stepName = "profile3.Lines2d.AddBy2Points"
10947: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1))
10948: stepName = "profile3.Lines2d.AddBy2Points"
10949: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1), Coordinate(profile3, 0.02, 0.01, 0.0, 0), Coordinate(profile3, 0.02, 0.01, 0.0, 1))
10950: stepName = "profile3.Lines2d.AddBy2Points"
10951: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.01, 0.0, 0), Coordinate(profile3, 0.02, 0.01, 0.0, 1), Coordinate(profile3, 0.0, 0.01, 0.0, 0), Coordinate(profile3, 0.0, 0.01, 0.0, 1))
10952: stepName = "profile3.Lines2d.AddBy2Points"
10953: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.01, 0.0, 0), Coordinate(profile3, 0.0, 0.01, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
10954: stepName = "profile3.Relations2d.AddKeypoint"
10955: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
10956: stepName = "profile3.Relations2d.AddKeypoint"
10957: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
10958: stepName = "profile3.Relations2d.AddKeypoint"
10959: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
10960: stepName = "profile3.Relations2d.AddKeypoint"
10961: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
10962: stepName = "profile3.Relations2d.AddFix"
10963: profile3.Relations2d.AddFix(line4)
10964: stepName = "profile3.Relations2d.AddFix"
10965: profile3.Relations2d.AddFix(line6)
10966: stepName = "profile3.Dimensions.Constraint"
10967: profile3.Dimensions.Constraint = False
10968: stepName = "profile3.Dimensions.AddLength"
10969: dimension8 = profile3.Dimensions.AddLength(line4)
10970: stepName = "profile3.Dimensions.AddLength"
10971: dimension9 = profile3.Dimensions.AddLength(line5)
10972: stepName = "profile3.Lines2d.AddBy2Points"
10973: line10 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1), Coordinate(profile3, 0.05, 0.0, 0.0, 0), Coordinate(profile3, 0.05, 0.0, 0.0, 1))
10974: stepName = "profile3.Lines2d.AddBy2Points"
10975: line11 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.05, 0.0, 0.0, 0), Coordinate(profile3, 0.05, 0.0, 0.0, 1), Coordinate(profile3, 0.05, 0.01, 0.0, 0), Coordinate(profile3, 0.05, 0.01, 0.0, 1))
10976: stepName = "profile3.Lines2d.AddBy2Points"
10977: line12 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.05, 0.01, 0.0, 0), Coordinate(profile3, 0.05, 0.01, 0.0, 1), Coordinate(profile3, 0.03, 0.01, 0.0, 0), Coordinate(profile3, 0.03, 0.01, 0.0, 1))
10978: stepName = "profile3.Lines2d.AddBy2Points"
10979: line13 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.01, 0.0, 0), Coordinate(profile3, 0.03, 0.01, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1))
10980: stepName = "profile3.Relations2d.AddKeypoint"
10981: profile3.Relations2d.AddKeypoint(line10, 1, line11, 0)
10982: stepName = "profile3.Relations2d.AddKeypoint"
10983: profile3.Relations2d.AddKeypoint(line11, 1, line12, 0)
10984: stepName = "profile3.Relations2d.AddKeypoint"
10985: profile3.Relations2d.AddKeypoint(line12, 1, line13, 0)
10986: stepName = "profile3.Relations2d.AddKeypoint"
10987: profile3.Relations2d.AddKeypoint(line13, 1, line10, 0)
10988: stepName = "profile3.Relations2d.AddFix"
10989: profile3.Relations2d.AddFix(line10)
10990: stepName = "profile3.Relations2d.AddFix"
10991: profile3.Relations2d.AddFix(line12)
10992: stepName = "profile3.Dimensions.Constraint"
10993: profile3.Dimensions.Constraint = False
10994: stepName = "profile3.Dimensions.AddLength"
10995: dimension14 = profile3.Dimensions.AddLength(line10)
10996: stepName = "profile3.Dimensions.AddLength"
10997: dimension15 = profile3.Dimensions.AddLength(line11)
10998: stepName = "profile3.End"
10999: validation16 = profile3.[End](1)
11000: If CInt(validation16) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation16))
11001: stepName = "profile3.Visible"
11002: profile3.Visible = False
11003: stepName = "helpers.BodyVolume"
11004: volume17 = BodyVolume(doc)
11005: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
11006: array237 = TypedArray("Profile", New Object() {profile3})
11007: model = doc.Models.AddFiniteExtrudedProtrusion(1, array237, PlaneSide(plane1, 2, 2), 0.005)
11008: stepName = "helpers.CheckFeature"
11009: CheckFeature(doc, model, volume17, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
11010: stepName = "model.ExtrudedProtrusions.Item"
11011: feature18 = model.ExtrudedProtrusions.Item(1)
            Case "X01b"
11013: stepName = "helpers.BasePlane"
11014: plane1 = BasePlane(doc, "XY")
11015: stepName = "doc.ProfileSets.Add"
11016: ps2 = doc.ProfileSets.Add()
11017: stepName = "ps2.Profiles.Add"
11018: profile3 = ps2.Profiles.Add(plane1)
11019: stepName = "profile3.Lines2d.AddBy2Points"
11020: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1))
11021: stepName = "profile3.Lines2d.AddBy2Points"
11022: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1), Coordinate(profile3, 0.02, 0.01, 0.0, 0), Coordinate(profile3, 0.02, 0.01, 0.0, 1))
11023: stepName = "profile3.Lines2d.AddBy2Points"
11024: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.01, 0.0, 0), Coordinate(profile3, 0.02, 0.01, 0.0, 1), Coordinate(profile3, 0.0, 0.01, 0.0, 0), Coordinate(profile3, 0.0, 0.01, 0.0, 1))
11025: stepName = "profile3.Lines2d.AddBy2Points"
11026: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.01, 0.0, 0), Coordinate(profile3, 0.0, 0.01, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
11027: stepName = "profile3.Relations2d.AddKeypoint"
11028: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
11029: stepName = "profile3.Relations2d.AddKeypoint"
11030: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
11031: stepName = "profile3.Relations2d.AddKeypoint"
11032: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
11033: stepName = "profile3.Relations2d.AddKeypoint"
11034: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
11035: stepName = "profile3.Relations2d.AddFix"
11036: profile3.Relations2d.AddFix(line4)
11037: stepName = "profile3.Relations2d.AddFix"
11038: profile3.Relations2d.AddFix(line6)
11039: stepName = "profile3.Dimensions.Constraint"
11040: profile3.Dimensions.Constraint = False
11041: stepName = "profile3.Dimensions.AddLength"
11042: dimension8 = profile3.Dimensions.AddLength(line4)
11043: stepName = "profile3.Dimensions.AddLength"
11044: dimension9 = profile3.Dimensions.AddLength(line5)
11045: stepName = "profile3.Lines2d.AddBy2Points"
11046: line10 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1), Coordinate(profile3, 0.05, 0.0, 0.0, 0), Coordinate(profile3, 0.05, 0.0, 0.0, 1))
11047: stepName = "profile3.Lines2d.AddBy2Points"
11048: line11 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.05, 0.0, 0.0, 0), Coordinate(profile3, 0.05, 0.0, 0.0, 1), Coordinate(profile3, 0.05, 0.01, 0.0, 0), Coordinate(profile3, 0.05, 0.01, 0.0, 1))
11049: stepName = "profile3.Lines2d.AddBy2Points"
11050: line12 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.05, 0.01, 0.0, 0), Coordinate(profile3, 0.05, 0.01, 0.0, 1), Coordinate(profile3, 0.03, 0.01, 0.0, 0), Coordinate(profile3, 0.03, 0.01, 0.0, 1))
11051: stepName = "profile3.Lines2d.AddBy2Points"
11052: line13 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.01, 0.0, 0), Coordinate(profile3, 0.03, 0.01, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1))
11053: stepName = "profile3.Relations2d.AddKeypoint"
11054: profile3.Relations2d.AddKeypoint(line10, 1, line11, 0)
11055: stepName = "profile3.Relations2d.AddKeypoint"
11056: profile3.Relations2d.AddKeypoint(line11, 1, line12, 0)
11057: stepName = "profile3.Relations2d.AddKeypoint"
11058: profile3.Relations2d.AddKeypoint(line12, 1, line13, 0)
11059: stepName = "profile3.Relations2d.AddKeypoint"
11060: profile3.Relations2d.AddKeypoint(line13, 1, line10, 0)
11061: stepName = "profile3.Relations2d.AddFix"
11062: profile3.Relations2d.AddFix(line10)
11063: stepName = "profile3.Relations2d.AddFix"
11064: profile3.Relations2d.AddFix(line12)
11065: stepName = "profile3.Dimensions.Constraint"
11066: profile3.Dimensions.Constraint = False
11067: stepName = "profile3.Dimensions.AddLength"
11068: dimension14 = profile3.Dimensions.AddLength(line10)
11069: stepName = "profile3.Dimensions.AddLength"
11070: dimension15 = profile3.Dimensions.AddLength(line11)
11071: stepName = "profile3.End"
11072: validation16 = profile3.[End](1)
11073: If CInt(validation16) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation16))
11074: stepName = "profile3.Visible"
11075: profile3.Visible = False
11076: stepName = "helpers.BodyVolume"
11077: volume17 = BodyVolume(doc)
11078: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
11079: array238 = TypedArray("Profile", New Object() {profile3})
11080: model = doc.Models.AddFiniteExtrudedProtrusion(1, array238, PlaneSide(plane1, 2, 2), 0.005)
11081: stepName = "helpers.CheckFeature"
11082: CheckFeature(doc, model, volume17, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
11083: stepName = "model.ExtrudedProtrusions.Item"
11084: feature18 = model.ExtrudedProtrusions.Item(1)
            Case "X01c"
11086: stepName = "helpers.BasePlane"
11087: plane1 = BasePlane(doc, "XY")
11088: stepName = "doc.ProfileSets.Add"
11089: ps2 = doc.ProfileSets.Add()
11090: stepName = "ps2.Profiles.Add"
11091: profile3 = ps2.Profiles.Add(plane1)
11092: stepName = "profile3.Lines2d.AddBy2Points"
11093: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1), Coordinate(profile3, 0.05, 0.0, 0.0, 0), Coordinate(profile3, 0.05, 0.0, 0.0, 1))
11094: stepName = "profile3.Lines2d.AddBy2Points"
11095: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.05, 0.0, 0.0, 0), Coordinate(profile3, 0.05, 0.0, 0.0, 1), Coordinate(profile3, 0.05, 0.01, 0.0, 0), Coordinate(profile3, 0.05, 0.01, 0.0, 1))
11096: stepName = "profile3.Lines2d.AddBy2Points"
11097: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.05, 0.01, 0.0, 0), Coordinate(profile3, 0.05, 0.01, 0.0, 1), Coordinate(profile3, 0.03, 0.01, 0.0, 0), Coordinate(profile3, 0.03, 0.01, 0.0, 1))
11098: stepName = "profile3.Lines2d.AddBy2Points"
11099: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.01, 0.0, 0), Coordinate(profile3, 0.03, 0.01, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1))
11100: stepName = "profile3.Relations2d.AddKeypoint"
11101: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
11102: stepName = "profile3.Relations2d.AddKeypoint"
11103: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
11104: stepName = "profile3.Relations2d.AddKeypoint"
11105: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
11106: stepName = "profile3.Relations2d.AddKeypoint"
11107: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
11108: stepName = "profile3.Relations2d.AddFix"
11109: profile3.Relations2d.AddFix(line4)
11110: stepName = "profile3.Relations2d.AddFix"
11111: profile3.Relations2d.AddFix(line6)
11112: stepName = "profile3.End"
11113: validation8 = profile3.[End](1)
11114: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
11115: stepName = "profile3.Visible"
11116: profile3.Visible = False
11117: stepName = "helpers.BodyVolume"
11118: volume9 = BodyVolume(doc)
11119: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
11120: array239 = TypedArray("Profile", New Object() {profile3})
11121: model = doc.Models.AddFiniteExtrudedProtrusion(1, array239, PlaneSide(plane1, 2, 2), 0.005)
11122: stepName = "helpers.CheckFeature"
11123: CheckFeature(doc, model, volume9, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
11124: stepName = "model.ExtrudedProtrusions.Item"
11125: feature10 = model.ExtrudedProtrusions.Item(1)
            Case "X02a"
11127: stepName = "helpers.BasePlane"
11128: plane1 = BasePlane(doc, "XY")
11129: stepName = "doc.ProfileSets.Add"
11130: ps2 = doc.ProfileSets.Add()
11131: stepName = "ps2.Profiles.Add"
11132: profile3 = ps2.Profiles.Add(plane1)
11133: stepName = "profile3.Lines2d.AddBy2Points"
11134: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.02, -0.015, 0.0, 0), Coordinate(profile3, -0.02, -0.015, 0.0, 1), Coordinate(profile3, 0.02, -0.015, 0.0, 0), Coordinate(profile3, 0.02, -0.015, 0.0, 1))
11135: stepName = "profile3.Lines2d.AddBy2Points"
11136: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, -0.015, 0.0, 0), Coordinate(profile3, 0.02, -0.015, 0.0, 1), Coordinate(profile3, 0.02, 0.015, 0.0, 0), Coordinate(profile3, 0.02, 0.015, 0.0, 1))
11137: stepName = "profile3.Lines2d.AddBy2Points"
11138: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.015, 0.0, 0), Coordinate(profile3, 0.02, 0.015, 0.0, 1), Coordinate(profile3, -0.02, 0.015, 0.0, 0), Coordinate(profile3, -0.02, 0.015, 0.0, 1))
11139: stepName = "profile3.Lines2d.AddBy2Points"
11140: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.02, 0.015, 0.0, 0), Coordinate(profile3, -0.02, 0.015, 0.0, 1), Coordinate(profile3, -0.02, -0.015, 0.0, 0), Coordinate(profile3, -0.02, -0.015, 0.0, 1))
11141: stepName = "profile3.Relations2d.AddKeypoint"
11142: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
11143: stepName = "profile3.Relations2d.AddKeypoint"
11144: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
11145: stepName = "profile3.Relations2d.AddKeypoint"
11146: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
11147: stepName = "profile3.Relations2d.AddKeypoint"
11148: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
11149: stepName = "profile3.Relations2d.AddFix"
11150: profile3.Relations2d.AddFix(line4)
11151: stepName = "profile3.Relations2d.AddFix"
11152: profile3.Relations2d.AddFix(line6)
11153: stepName = "profile3.Dimensions.Constraint"
11154: profile3.Dimensions.Constraint = False
11155: stepName = "profile3.Dimensions.AddLength"
11156: dimension8 = profile3.Dimensions.AddLength(line4)
11157: stepName = "profile3.Dimensions.AddLength"
11158: dimension9 = profile3.Dimensions.AddLength(line5)
11159: stepName = "profile3.Circles2d.AddByCenterRadius"
11160: circle10 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), 0.005)
11161: stepName = "profile3.Relations2d.AddFix"
11162: profile3.Relations2d.AddFix(circle10)
11163: stepName = "profile3.Dimensions.Constraint"
11164: profile3.Dimensions.Constraint = False
11165: stepName = "profile3.Dimensions.AddCircularDiameter"
11166: dimension11 = profile3.Dimensions.AddCircularDiameter(circle10)
11167: stepName = "profile3.End"
11168: validation12 = profile3.[End](8193)
11169: If CInt(validation12) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation12))
11170: stepName = "profile3.Visible"
11171: profile3.Visible = False
11172: stepName = "helpers.BodyVolume"
11173: volume13 = BodyVolume(doc)
11174: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
11175: array240 = TypedArray("Profile", New Object() {profile3})
11176: model = doc.Models.AddFiniteExtrudedProtrusion(1, array240, PlaneSide(plane1, 2, 2), 0.005)
11177: stepName = "helpers.CheckFeature"
11178: CheckFeature(doc, model, volume13, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
11179: stepName = "model.ExtrudedProtrusions.Item"
11180: feature14 = model.ExtrudedProtrusions.Item(1)
            Case "X02b"
11182: stepName = "helpers.BasePlane"
11183: plane1 = BasePlane(doc, "XY")
11184: stepName = "doc.ProfileSets.Add"
11185: ps2 = doc.ProfileSets.Add()
11186: stepName = "ps2.Profiles.Add"
11187: profile3 = ps2.Profiles.Add(plane1)
11188: stepName = "profile3.Circles2d.AddByCenterRadius"
11189: circle4 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), 0.005)
11190: stepName = "profile3.Relations2d.AddFix"
11191: profile3.Relations2d.AddFix(circle4)
11192: stepName = "profile3.End"
11193: validation5 = profile3.[End](1)
11194: If CInt(validation5) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation5))
11195: stepName = "profile3.Visible"
11196: profile3.Visible = False
11197: stepName = "helpers.BodyVolume"
11198: volume6 = BodyVolume(doc)
11199: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
11200: array241 = TypedArray("Profile", New Object() {profile3})
11201: model = doc.Models.AddFiniteExtrudedProtrusion(1, array241, PlaneSide(plane1, 2, 2), 0.005)
11202: stepName = "helpers.CheckFeature"
11203: CheckFeature(doc, model, volume6, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
11204: stepName = "model.ExtrudedProtrusions.Item"
11205: feature7 = model.ExtrudedProtrusions.Item(1)
            Case "X02c"
11207: stepName = "helpers.BasePlane"
11208: plane1 = BasePlane(doc, "XY")
11209: stepName = "doc.ProfileSets.Add"
11210: ps2 = doc.ProfileSets.Add()
11211: stepName = "ps2.Profiles.Add"
11212: profile3 = ps2.Profiles.Add(plane1)
11213: stepName = "profile3.Lines2d.AddBy2Points"
11214: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.02, -0.015, 0.0, 0), Coordinate(profile3, -0.02, -0.015, 0.0, 1), Coordinate(profile3, 0.02, -0.015, 0.0, 0), Coordinate(profile3, 0.02, -0.015, 0.0, 1))
11215: stepName = "profile3.Lines2d.AddBy2Points"
11216: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, -0.015, 0.0, 0), Coordinate(profile3, 0.02, -0.015, 0.0, 1), Coordinate(profile3, 0.02, 0.015, 0.0, 0), Coordinate(profile3, 0.02, 0.015, 0.0, 1))
11217: stepName = "profile3.Lines2d.AddBy2Points"
11218: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.015, 0.0, 0), Coordinate(profile3, 0.02, 0.015, 0.0, 1), Coordinate(profile3, -0.02, 0.015, 0.0, 0), Coordinate(profile3, -0.02, 0.015, 0.0, 1))
11219: stepName = "profile3.Lines2d.AddBy2Points"
11220: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.02, 0.015, 0.0, 0), Coordinate(profile3, -0.02, 0.015, 0.0, 1), Coordinate(profile3, -0.02, -0.015, 0.0, 0), Coordinate(profile3, -0.02, -0.015, 0.0, 1))
11221: stepName = "profile3.Relations2d.AddKeypoint"
11222: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
11223: stepName = "profile3.Relations2d.AddKeypoint"
11224: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
11225: stepName = "profile3.Relations2d.AddKeypoint"
11226: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
11227: stepName = "profile3.Relations2d.AddKeypoint"
11228: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
11229: stepName = "profile3.Relations2d.AddFix"
11230: profile3.Relations2d.AddFix(line4)
11231: stepName = "profile3.Relations2d.AddFix"
11232: profile3.Relations2d.AddFix(line6)
11233: stepName = "profile3.End"
11234: validation8 = profile3.[End](1)
11235: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
11236: stepName = "profile3.Visible"
11237: profile3.Visible = False
11238: stepName = "helpers.BodyVolume"
11239: volume9 = BodyVolume(doc)
11240: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
11241: array242 = TypedArray("Profile", New Object() {profile3})
11242: model = doc.Models.AddFiniteExtrudedProtrusion(1, array242, PlaneSide(plane1, 2, 2), 0.005)
11243: stepName = "helpers.CheckFeature"
11244: CheckFeature(doc, model, volume9, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
11245: stepName = "model.ExtrudedProtrusions.Item"
11246: feature10 = model.ExtrudedProtrusions.Item(1)
            Case "X03a"
11248: stepName = "helpers.BasePlane"
11249: plane1 = BasePlane(doc, "XY")
11250: stepName = "doc.ProfileSets.Add"
11251: ps2 = doc.ProfileSets.Add()
11252: stepName = "ps2.Profiles.Add"
11253: profile3 = ps2.Profiles.Add(plane1)
11254: stepName = "profile3.Lines2d.AddBy2Points"
11255: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.01, 0.0, 0), Coordinate(profile3, 0.02, 0.01, 0.0, 1), Coordinate(profile3, 0.03, 0.01, 0.0, 0), Coordinate(profile3, 0.03, 0.01, 0.0, 1))
11256: stepName = "profile3.Lines2d.AddBy2Points"
11257: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.01, 0.0, 0), Coordinate(profile3, 0.03, 0.01, 0.0, 1), Coordinate(profile3, 0.03, 0.02, 0.0, 0), Coordinate(profile3, 0.03, 0.02, 0.0, 1))
11258: stepName = "profile3.Lines2d.AddBy2Points"
11259: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.02, 0.0, 0), Coordinate(profile3, 0.03, 0.02, 0.0, 1), Coordinate(profile3, 0.02, 0.02, 0.0, 0), Coordinate(profile3, 0.02, 0.02, 0.0, 1))
11260: stepName = "profile3.Lines2d.AddBy2Points"
11261: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.02, 0.0, 0), Coordinate(profile3, 0.02, 0.02, 0.0, 1), Coordinate(profile3, 0.02, 0.01, 0.0, 0), Coordinate(profile3, 0.02, 0.01, 0.0, 1))
11262: stepName = "profile3.Relations2d.AddKeypoint"
11263: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
11264: stepName = "profile3.Relations2d.AddKeypoint"
11265: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
11266: stepName = "profile3.Relations2d.AddKeypoint"
11267: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
11268: stepName = "profile3.Relations2d.AddKeypoint"
11269: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
11270: stepName = "profile3.Relations2d.AddFix"
11271: profile3.Relations2d.AddFix(line4)
11272: stepName = "profile3.Relations2d.AddFix"
11273: profile3.Relations2d.AddFix(line6)
11274: stepName = "profile3.End"
11275: validation8 = profile3.[End](1)
11276: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
11277: stepName = "profile3.Visible"
11278: profile3.Visible = False
11279: stepName = "helpers.BodyVolume"
11280: volume9 = BodyVolume(doc)
11281: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
11282: array243 = TypedArray("Profile", New Object() {profile3})
11283: model = doc.Models.AddFiniteExtrudedProtrusion(1, array243, PlaneSide(plane1, 2, 2), 0.005)
11284: stepName = "helpers.CheckFeature"
11285: CheckFeature(doc, model, volume9, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
11286: stepName = "model.ExtrudedProtrusions.Item"
11287: feature10 = model.ExtrudedProtrusions.Item(1)
            Case "X03b"
11289: stepName = "helpers.BasePlane"
11290: plane1 = BasePlane(doc, "XY")
11291: stepName = "doc.ProfileSets.Add"
11292: ps2 = doc.ProfileSets.Add()
11293: stepName = "ps2.Profiles.Add"
11294: profile3 = ps2.Profiles.Add(plane1)
11295: stepName = "profile3.Lines2d.AddBy2Points"
11296: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.02, 0.0, 0), Coordinate(profile3, 0.0, 0.02, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
11297: stepName = "profile3.Lines2d.AddBy2Points"
11298: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1))
11299: stepName = "profile3.Lines2d.AddBy2Points"
11300: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.02, 0.0, 0), Coordinate(profile3, 0.03, 0.02, 0.0, 1))
11301: stepName = "profile3.Lines2d.AddBy2Points"
11302: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.02, 0.0, 0), Coordinate(profile3, 0.03, 0.02, 0.0, 1), Coordinate(profile3, 0.0, 0.02, 0.0, 0), Coordinate(profile3, 0.0, 0.02, 0.0, 1))
11303: stepName = "profile3.Relations2d.AddKeypoint"
11304: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
11305: stepName = "profile3.Relations2d.AddKeypoint"
11306: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
11307: stepName = "profile3.Relations2d.AddKeypoint"
11308: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
11309: stepName = "profile3.Relations2d.AddKeypoint"
11310: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
11311: stepName = "profile3.Relations2d.AddFix"
11312: profile3.Relations2d.AddFix(line4)
11313: stepName = "profile3.Relations2d.AddFix"
11314: profile3.Relations2d.AddFix(line6)
11315: stepName = "profile3.End"
11316: validation8 = profile3.[End](1)
11317: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
11318: stepName = "profile3.Visible"
11319: profile3.Visible = False
11320: stepName = "helpers.BodyVolume"
11321: volume9 = BodyVolume(doc)
11322: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
11323: array244 = TypedArray("Profile", New Object() {profile3})
11324: model = doc.Models.AddFiniteExtrudedProtrusion(1, array244, PlaneSide(plane1, 2, 2), 0.005)
11325: stepName = "helpers.CheckFeature"
11326: CheckFeature(doc, model, volume9, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
11327: stepName = "model.ExtrudedProtrusions.Item"
11328: feature10 = model.ExtrudedProtrusions.Item(1)
            Case "X03c"
11330: stepName = "helpers.BasePlane"
11331: plane1 = BasePlane(doc, "XY")
11332: stepName = "doc.ProfileSets.Add"
11333: ps2 = doc.ProfileSets.Add()
11334: stepName = "ps2.Profiles.Add"
11335: profile3 = ps2.Profiles.Add(plane1)
11336: stepName = "profile3.Lines2d.AddBy2Points"
11337: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.02, 0.0, 0), Coordinate(profile3, 0.02, 0.02, 0.0, 1), Coordinate(profile3, 0.0, 0.02, 0.0, 0), Coordinate(profile3, 0.0, 0.02, 0.0, 1))
11338: stepName = "profile3.Lines2d.AddBy2Points"
11339: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.02, 0.0, 0), Coordinate(profile3, 0.0, 0.02, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
11340: stepName = "profile3.Lines2d.AddBy2Points"
11341: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1))
11342: stepName = "profile3.Lines2d.AddBy2Points"
11343: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.01, 0.0, 0), Coordinate(profile3, 0.03, 0.01, 0.0, 1))
11344: stepName = "profile3.Lines2d.AddBy2Points"
11345: line8 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.01, 0.0, 0), Coordinate(profile3, 0.03, 0.01, 0.0, 1), Coordinate(profile3, 0.05, 0.01, 0.0, 0), Coordinate(profile3, 0.05, 0.01, 0.0, 1))
11346: stepName = "profile3.Lines2d.AddBy2Points"
11347: line9 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.05, 0.01, 0.0, 0), Coordinate(profile3, 0.05, 0.01, 0.0, 1), Coordinate(profile3, 0.05, 0.03, 0.0, 0), Coordinate(profile3, 0.05, 0.03, 0.0, 1))
11348: stepName = "profile3.Lines2d.AddBy2Points"
11349: line10 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.05, 0.03, 0.0, 0), Coordinate(profile3, 0.05, 0.03, 0.0, 1), Coordinate(profile3, 0.02, 0.03, 0.0, 0), Coordinate(profile3, 0.02, 0.03, 0.0, 1))
11350: stepName = "profile3.Lines2d.AddBy2Points"
11351: line11 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.03, 0.0, 0), Coordinate(profile3, 0.02, 0.03, 0.0, 1), Coordinate(profile3, 0.02, 0.02, 0.0, 0), Coordinate(profile3, 0.02, 0.02, 0.0, 1))
11352: stepName = "profile3.Relations2d.AddKeypoint"
11353: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
11354: stepName = "profile3.Relations2d.AddKeypoint"
11355: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
11356: stepName = "profile3.Relations2d.AddKeypoint"
11357: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
11358: stepName = "profile3.Relations2d.AddKeypoint"
11359: profile3.Relations2d.AddKeypoint(line7, 1, line8, 0)
11360: stepName = "profile3.Relations2d.AddKeypoint"
11361: profile3.Relations2d.AddKeypoint(line8, 1, line9, 0)
11362: stepName = "profile3.Relations2d.AddKeypoint"
11363: profile3.Relations2d.AddKeypoint(line9, 1, line10, 0)
11364: stepName = "profile3.Relations2d.AddKeypoint"
11365: profile3.Relations2d.AddKeypoint(line10, 1, line11, 0)
11366: stepName = "profile3.Relations2d.AddKeypoint"
11367: profile3.Relations2d.AddKeypoint(line11, 1, line4, 0)
11368: stepName = "profile3.Relations2d.AddFix"
11369: profile3.Relations2d.AddFix(line4)
11370: stepName = "profile3.Relations2d.AddFix"
11371: profile3.Relations2d.AddFix(line6)
11372: stepName = "profile3.Relations2d.AddFix"
11373: profile3.Relations2d.AddFix(line8)
11374: stepName = "profile3.Relations2d.AddFix"
11375: profile3.Relations2d.AddFix(line10)
11376: stepName = "profile3.End"
11377: validation12 = profile3.[End](1)
11378: If CInt(validation12) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation12))
11379: stepName = "profile3.Visible"
11380: profile3.Visible = False
11381: stepName = "helpers.BodyVolume"
11382: volume13 = BodyVolume(doc)
11383: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
11384: array245 = TypedArray("Profile", New Object() {profile3})
11385: model = doc.Models.AddFiniteExtrudedProtrusion(1, array245, PlaneSide(plane1, 2, 2), 0.005)
11386: stepName = "helpers.CheckFeature"
11387: CheckFeature(doc, model, volume13, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
11388: stepName = "model.ExtrudedProtrusions.Item"
11389: feature14 = model.ExtrudedProtrusions.Item(1)
            Case "X04a"
11391: stepName = "helpers.BasePlane"
11392: plane1 = BasePlane(doc, "XY")
11393: stepName = "doc.ProfileSets.Add"
11394: ps2 = doc.ProfileSets.Add()
11395: stepName = "ps2.Profiles.Add"
11396: profile3 = ps2.Profiles.Add(plane1)
11397: stepName = "profile3.Lines2d.AddBy2Points"
11398: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
11399: stepName = "profile3.Lines2d.AddBy2Points"
11400: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
11401: stepName = "profile3.Lines2d.AddBy2Points"
11402: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
11403: stepName = "profile3.Lines2d.AddBy2Points"
11404: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
11405: stepName = "profile3.Relations2d.AddKeypoint"
11406: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
11407: stepName = "profile3.Relations2d.AddKeypoint"
11408: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
11409: stepName = "profile3.Relations2d.AddKeypoint"
11410: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
11411: stepName = "profile3.Relations2d.AddKeypoint"
11412: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
11413: stepName = "profile3.Relations2d.AddFix"
11414: profile3.Relations2d.AddFix(line4)
11415: stepName = "profile3.Relations2d.AddFix"
11416: profile3.Relations2d.AddFix(line6)
11417: stepName = "profile3.Dimensions.Constraint"
11418: profile3.Dimensions.Constraint = False
11419: stepName = "profile3.Dimensions.AddLength"
11420: dimension8 = profile3.Dimensions.AddLength(line4)
11421: stepName = "profile3.Dimensions.AddLength"
11422: dimension9 = profile3.Dimensions.AddLength(line5)
11423: stepName = "profile3.End"
11424: validation10 = profile3.[End](12)
11425: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
11426: stepName = "profile3.Visible"
11427: profile3.Visible = False
11428: stepName = "helpers.BodyVolume"
11429: volume11 = BodyVolume(doc)
11430: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
11431: array246 = TypedArray("Profile", New Object() {profile3})
11432: model = doc.Models.AddFiniteExtrudedProtrusion(1, array246, PlaneSide(plane1, 2, 2), 0.01)
11433: stepName = "helpers.CheckFeature"
11434: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
11435: stepName = "model.ExtrudedProtrusions.Item"
11436: feature12 = model.ExtrudedProtrusions.Item(1)
11437: stepName = "helpers.FaceAt"
11438: face13 = FaceAt(model, 0.0, 0.0, 0.01, 0, 0, 1)
11439: stepName = "doc.RefPlanes.AddParallelByDistance"
11440: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
11441: stepName = "doc.ProfileSets.Add"
11442: ps15 = doc.ProfileSets.Add()
11443: stepName = "ps15.Profiles.Add"
11444: profile16 = ps15.Profiles.Add(plane14)
11445: stepName = "profile16.Lines2d.AddBy2Points"
11446: line17 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, -0.005, 0.015, 0.01, 0), Coordinate(profile16, -0.005, 0.015, 0.01, 1), Coordinate(profile16, -0.005, 0.005, 0.01, 0), Coordinate(profile16, -0.005, 0.005, 0.01, 1))
11447: stepName = "profile16.Dimensions.Constraint"
11448: profile16.Dimensions.Constraint = False
11449: stepName = "profile16.Dimensions.AddLength"
11450: dimension18 = profile16.Dimensions.AddLength(line17)
11451: stepName = "profile16.Lines2d.AddBy2Points"
11452: line19 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, -0.005, 0.005, 0.01, 0), Coordinate(profile16, -0.005, 0.005, 0.01, 1), Coordinate(profile16, 0.005, 0.005, 0.01, 0), Coordinate(profile16, 0.005, 0.005, 0.01, 1))
11453: stepName = "profile16.Dimensions.Constraint"
11454: profile16.Dimensions.Constraint = False
11455: stepName = "profile16.Dimensions.AddLength"
11456: dimension20 = profile16.Dimensions.AddLength(line19)
11457: stepName = "profile16.Lines2d.AddBy2Points"
11458: line21 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, 0.005, 0.005, 0.01, 0), Coordinate(profile16, 0.005, 0.005, 0.01, 1), Coordinate(profile16, 0.005, 0.015, 0.01, 0), Coordinate(profile16, 0.005, 0.015, 0.01, 1))
11459: stepName = "profile16.Dimensions.Constraint"
11460: profile16.Dimensions.Constraint = False
11461: stepName = "profile16.Dimensions.AddLength"
11462: dimension22 = profile16.Dimensions.AddLength(line21)
11463: stepName = "profile16.Relations2d.AddKeypoint"
11464: profile16.Relations2d.AddKeypoint(line17, 1, line19, 0)
11465: stepName = "profile16.Relations2d.AddKeypoint"
11466: profile16.Relations2d.AddKeypoint(line19, 1, line21, 0)
11467: stepName = "profile16.Relations2d.AddFix"
11468: profile16.Relations2d.AddFix(line17)
11469: stepName = "helpers.EdgeAt"
11470: edge23 = EdgeAt(model, 0.0, 0.015, 0.01, 0)
11471: stepName = "profile16.ProjectEdge"
11472: profile16.ProjectEdge(edge23)
11473: stepName = "profile16.End"
11474: validation24 = profile16.[End](1)
11475: stepName = "profile16.Visible"
11476: profile16.Visible = False
11477: stepName = "helpers.BodyVolume"
11478: volume26 = BodyVolume(doc)
11479: stepName = "model.ExtrudedProtrusions.AddFinite"
11480: feature25 = model.ExtrudedProtrusions.AddFinite(profile16, 1, PlaneSide(plane14, 2, 2), 0.005)
11481: stepName = "helpers.CheckFeature"
11482: CheckFeature(doc, feature25, volume26, "add", "model.ExtrudedProtrusions.AddFinite", False)
            Case "X04b"
11484: stepName = "helpers.BasePlane"
11485: plane1 = BasePlane(doc, "XY")
11486: stepName = "doc.ProfileSets.Add"
11487: ps2 = doc.ProfileSets.Add()
11488: stepName = "ps2.Profiles.Add"
11489: profile3 = ps2.Profiles.Add(plane1)
11490: stepName = "profile3.Lines2d.AddBy2Points"
11491: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
11492: stepName = "profile3.Lines2d.AddBy2Points"
11493: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
11494: stepName = "profile3.Lines2d.AddBy2Points"
11495: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
11496: stepName = "profile3.Lines2d.AddBy2Points"
11497: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
11498: stepName = "profile3.Relations2d.AddKeypoint"
11499: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
11500: stepName = "profile3.Relations2d.AddKeypoint"
11501: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
11502: stepName = "profile3.Relations2d.AddKeypoint"
11503: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
11504: stepName = "profile3.Relations2d.AddKeypoint"
11505: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
11506: stepName = "profile3.Relations2d.AddFix"
11507: profile3.Relations2d.AddFix(line4)
11508: stepName = "profile3.Relations2d.AddFix"
11509: profile3.Relations2d.AddFix(line6)
11510: stepName = "profile3.Dimensions.Constraint"
11511: profile3.Dimensions.Constraint = False
11512: stepName = "profile3.Dimensions.AddLength"
11513: dimension8 = profile3.Dimensions.AddLength(line4)
11514: stepName = "profile3.Dimensions.AddLength"
11515: dimension9 = profile3.Dimensions.AddLength(line5)
11516: stepName = "profile3.End"
11517: validation10 = profile3.[End](12)
11518: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
11519: stepName = "profile3.Visible"
11520: profile3.Visible = False
11521: stepName = "helpers.BodyVolume"
11522: volume11 = BodyVolume(doc)
11523: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
11524: array247 = TypedArray("Profile", New Object() {profile3})
11525: model = doc.Models.AddFiniteExtrudedProtrusion(1, array247, PlaneSide(plane1, 2, 2), 0.01)
11526: stepName = "helpers.CheckFeature"
11527: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
11528: stepName = "model.ExtrudedProtrusions.Item"
11529: feature12 = model.ExtrudedProtrusions.Item(1)
11530: stepName = "helpers.FaceAt"
11531: face13 = FaceAt(model, 0.0, 0.0, 0.01, 0, 0, 1)
11532: stepName = "doc.RefPlanes.AddParallelByDistance"
11533: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
11534: stepName = "doc.ProfileSets.Add"
11535: ps15 = doc.ProfileSets.Add()
11536: stepName = "ps15.Profiles.Add"
11537: profile16 = ps15.Profiles.Add(plane14)
11538: stepName = "profile16.Lines2d.AddBy2Points"
11539: line17 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, -0.005, 0.015, 0.01, 0), Coordinate(profile16, -0.005, 0.015, 0.01, 1), Coordinate(profile16, -0.005, 0.005, 0.01, 0), Coordinate(profile16, -0.005, 0.005, 0.01, 1))
11540: stepName = "profile16.Dimensions.Constraint"
11541: profile16.Dimensions.Constraint = False
11542: stepName = "profile16.Dimensions.AddLength"
11543: dimension18 = profile16.Dimensions.AddLength(line17)
11544: stepName = "profile16.Lines2d.AddBy2Points"
11545: line19 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, -0.005, 0.005, 0.01, 0), Coordinate(profile16, -0.005, 0.005, 0.01, 1), Coordinate(profile16, 0.005, 0.005, 0.01, 0), Coordinate(profile16, 0.005, 0.005, 0.01, 1))
11546: stepName = "profile16.Dimensions.Constraint"
11547: profile16.Dimensions.Constraint = False
11548: stepName = "profile16.Dimensions.AddLength"
11549: dimension20 = profile16.Dimensions.AddLength(line19)
11550: stepName = "profile16.Lines2d.AddBy2Points"
11551: line21 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, 0.005, 0.005, 0.01, 0), Coordinate(profile16, 0.005, 0.005, 0.01, 1), Coordinate(profile16, 0.005, 0.015, 0.01, 0), Coordinate(profile16, 0.005, 0.015, 0.01, 1))
11552: stepName = "profile16.Dimensions.Constraint"
11553: profile16.Dimensions.Constraint = False
11554: stepName = "profile16.Dimensions.AddLength"
11555: dimension22 = profile16.Dimensions.AddLength(line21)
11556: stepName = "profile16.Relations2d.AddKeypoint"
11557: profile16.Relations2d.AddKeypoint(line17, 1, line19, 0)
11558: stepName = "profile16.Relations2d.AddKeypoint"
11559: profile16.Relations2d.AddKeypoint(line19, 1, line21, 0)
11560: stepName = "profile16.Relations2d.AddFix"
11561: profile16.Relations2d.AddFix(line17)
11562: stepName = "helpers.EdgeAt"
11563: edge23 = EdgeAt(model, 0.0, 0.015, 0.01, 0)
11564: stepName = "profile16.ProjectEdge"
11565: profile16.ProjectEdge(edge23)
11566: stepName = "profile16.End"
11567: validation24 = profile16.[End](1)
11568: stepName = "profile16.Visible"
11569: profile16.Visible = False
11570: stepName = "helpers.BodyVolume"
11571: volume26 = BodyVolume(doc)
11572: stepName = "model.ExtrudedCutouts.AddFinite"
11573: feature25 = model.ExtrudedCutouts.AddFinite(profile16, 1, PlaneSide(plane14, 2, 1), 0.003)
11574: stepName = "helpers.CheckFeature"
11575: CheckFeature(doc, feature25, volume26, "change", "model.ExtrudedCutouts.AddFinite", False)
            Case "X05a"
11577: stepName = "helpers.BasePlane"
11578: plane1 = BasePlane(doc, "XY")
11579: stepName = "doc.ProfileSets.Add"
11580: ps2 = doc.ProfileSets.Add()
11581: stepName = "ps2.Profiles.Add"
11582: profile3 = ps2.Profiles.Add(plane1)
11583: stepName = "profile3.Lines2d.AddBy2Points"
11584: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1))
11585: stepName = "profile3.Lines2d.AddBy2Points"
11586: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1), Coordinate(profile3, 0.02, 0.02, 0.0, 0), Coordinate(profile3, 0.02, 0.02, 0.0, 1))
11587: stepName = "profile3.Lines2d.AddBy2Points"
11588: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.02, 0.0, 0), Coordinate(profile3, 0.02, 0.02, 0.0, 1), Coordinate(profile3, 0.0, 0.02, 0.0, 0), Coordinate(profile3, 0.0, 0.02, 0.0, 1))
11589: stepName = "profile3.Lines2d.AddBy2Points"
11590: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.02, 0.0, 0), Coordinate(profile3, 0.0, 0.02, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
11591: stepName = "profile3.Relations2d.AddKeypoint"
11592: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
11593: stepName = "profile3.Relations2d.AddKeypoint"
11594: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
11595: stepName = "profile3.Relations2d.AddKeypoint"
11596: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
11597: stepName = "profile3.Relations2d.AddKeypoint"
11598: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
11599: stepName = "profile3.Relations2d.AddFix"
11600: profile3.Relations2d.AddFix(line4)
11601: stepName = "profile3.Relations2d.AddFix"
11602: profile3.Relations2d.AddFix(line6)
11603: stepName = "profile3.End"
11604: validation8 = profile3.[End](1)
11605: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
11606: stepName = "profile3.Visible"
11607: profile3.Visible = False
11608: stepName = "helpers.BodyVolume"
11609: volume9 = BodyVolume(doc)
11610: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
11611: array248 = TypedArray("Profile", New Object() {profile3})
11612: model = doc.Models.AddFiniteExtrudedProtrusion(1, array248, PlaneSide(plane1, 2, 2), 0.005)
11613: stepName = "helpers.CheckFeature"
11614: CheckFeature(doc, model, volume9, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
11615: stepName = "model.ExtrudedProtrusions.Item"
11616: feature10 = model.ExtrudedProtrusions.Item(1)
11617: stepName = "helpers.BasePlane"
11618: plane11 = BasePlane(doc, "XY")
11619: stepName = "doc.ProfileSets.Add"
11620: ps12 = doc.ProfileSets.Add()
11621: stepName = "ps12.Profiles.Add"
11622: profile13 = ps12.Profiles.Add(plane11)
11623: stepName = "profile13.Lines2d.AddBy2Points"
11624: line14 = profile13.Lines2d.AddBy2Points(Coordinate(profile13, 0.03, 0.0, 0.0, 0), Coordinate(profile13, 0.03, 0.0, 0.0, 1), Coordinate(profile13, 0.05, 0.0, 0.0, 0), Coordinate(profile13, 0.05, 0.0, 0.0, 1))
11625: stepName = "profile13.Lines2d.AddBy2Points"
11626: line15 = profile13.Lines2d.AddBy2Points(Coordinate(profile13, 0.05, 0.0, 0.0, 0), Coordinate(profile13, 0.05, 0.0, 0.0, 1), Coordinate(profile13, 0.05, 0.02, 0.0, 0), Coordinate(profile13, 0.05, 0.02, 0.0, 1))
11627: stepName = "profile13.Lines2d.AddBy2Points"
11628: line16 = profile13.Lines2d.AddBy2Points(Coordinate(profile13, 0.05, 0.02, 0.0, 0), Coordinate(profile13, 0.05, 0.02, 0.0, 1), Coordinate(profile13, 0.03, 0.02, 0.0, 0), Coordinate(profile13, 0.03, 0.02, 0.0, 1))
11629: stepName = "profile13.Lines2d.AddBy2Points"
11630: line17 = profile13.Lines2d.AddBy2Points(Coordinate(profile13, 0.03, 0.02, 0.0, 0), Coordinate(profile13, 0.03, 0.02, 0.0, 1), Coordinate(profile13, 0.03, 0.0, 0.0, 0), Coordinate(profile13, 0.03, 0.0, 0.0, 1))
11631: stepName = "profile13.Relations2d.AddKeypoint"
11632: profile13.Relations2d.AddKeypoint(line14, 1, line15, 0)
11633: stepName = "profile13.Relations2d.AddKeypoint"
11634: profile13.Relations2d.AddKeypoint(line15, 1, line16, 0)
11635: stepName = "profile13.Relations2d.AddKeypoint"
11636: profile13.Relations2d.AddKeypoint(line16, 1, line17, 0)
11637: stepName = "profile13.Relations2d.AddKeypoint"
11638: profile13.Relations2d.AddKeypoint(line17, 1, line14, 0)
11639: stepName = "profile13.Relations2d.AddFix"
11640: profile13.Relations2d.AddFix(line14)
11641: stepName = "profile13.Relations2d.AddFix"
11642: profile13.Relations2d.AddFix(line16)
11643: stepName = "profile13.End"
11644: validation18 = profile13.[End](1)
11645: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
11646: stepName = "profile13.Visible"
11647: profile13.Visible = False
11648: stepName = "helpers.BodyVolume"
11649: volume20 = BodyVolume(doc)
11650: stepName = "model.ExtrudedProtrusions.AddFinite"
11651: feature19 = model.ExtrudedProtrusions.AddFinite(profile13, 1, PlaneSide(plane11, 2, 2), 0.01)
11652: stepName = "helpers.CheckFeature"
11653: CheckFeature(doc, feature19, volume20, "add", "model.ExtrudedProtrusions.AddFinite", False)
            Case "X05b"
11655: stepName = "helpers.BasePlane"
11656: plane1 = BasePlane(doc, "XY")
11657: stepName = "doc.ProfileSets.Add"
11658: ps2 = doc.ProfileSets.Add()
11659: stepName = "ps2.Profiles.Add"
11660: profile3 = ps2.Profiles.Add(plane1)
11661: stepName = "profile3.Lines2d.AddBy2Points"
11662: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1))
11663: stepName = "profile3.Lines2d.AddBy2Points"
11664: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1), Coordinate(profile3, 0.02, 0.02, 0.0, 0), Coordinate(profile3, 0.02, 0.02, 0.0, 1))
11665: stepName = "profile3.Lines2d.AddBy2Points"
11666: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.02, 0.0, 0), Coordinate(profile3, 0.02, 0.02, 0.0, 1), Coordinate(profile3, 0.0, 0.02, 0.0, 0), Coordinate(profile3, 0.0, 0.02, 0.0, 1))
11667: stepName = "profile3.Lines2d.AddBy2Points"
11668: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.02, 0.0, 0), Coordinate(profile3, 0.0, 0.02, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
11669: stepName = "profile3.Relations2d.AddKeypoint"
11670: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
11671: stepName = "profile3.Relations2d.AddKeypoint"
11672: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
11673: stepName = "profile3.Relations2d.AddKeypoint"
11674: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
11675: stepName = "profile3.Relations2d.AddKeypoint"
11676: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
11677: stepName = "profile3.Relations2d.AddFix"
11678: profile3.Relations2d.AddFix(line4)
11679: stepName = "profile3.Relations2d.AddFix"
11680: profile3.Relations2d.AddFix(line6)
11681: stepName = "profile3.End"
11682: validation8 = profile3.[End](1)
11683: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
11684: stepName = "profile3.Visible"
11685: profile3.Visible = False
11686: stepName = "helpers.BodyVolume"
11687: volume9 = BodyVolume(doc)
11688: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
11689: array249 = TypedArray("Profile", New Object() {profile3})
11690: model = doc.Models.AddFiniteExtrudedProtrusion(1, array249, PlaneSide(plane1, 2, 2), 0.005)
11691: stepName = "helpers.CheckFeature"
11692: CheckFeature(doc, model, volume9, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
11693: stepName = "model.ExtrudedProtrusions.Item"
11694: feature10 = model.ExtrudedProtrusions.Item(1)
11695: stepName = "helpers.BasePlane"
11696: plane11 = BasePlane(doc, "XY")
11697: stepName = "doc.ProfileSets.Add"
11698: ps12 = doc.ProfileSets.Add()
11699: stepName = "ps12.Profiles.Add"
11700: profile13 = ps12.Profiles.Add(plane11)
11701: stepName = "profile13.Lines2d.AddBy2Points"
11702: line14 = profile13.Lines2d.AddBy2Points(Coordinate(profile13, 0.03, 0.0, 0.0, 0), Coordinate(profile13, 0.03, 0.0, 0.0, 1), Coordinate(profile13, 0.05, 0.0, 0.0, 0), Coordinate(profile13, 0.05, 0.0, 0.0, 1))
11703: stepName = "profile13.Lines2d.AddBy2Points"
11704: line15 = profile13.Lines2d.AddBy2Points(Coordinate(profile13, 0.05, 0.0, 0.0, 0), Coordinate(profile13, 0.05, 0.0, 0.0, 1), Coordinate(profile13, 0.05, 0.02, 0.0, 0), Coordinate(profile13, 0.05, 0.02, 0.0, 1))
11705: stepName = "profile13.Lines2d.AddBy2Points"
11706: line16 = profile13.Lines2d.AddBy2Points(Coordinate(profile13, 0.05, 0.02, 0.0, 0), Coordinate(profile13, 0.05, 0.02, 0.0, 1), Coordinate(profile13, 0.03, 0.02, 0.0, 0), Coordinate(profile13, 0.03, 0.02, 0.0, 1))
11707: stepName = "profile13.Lines2d.AddBy2Points"
11708: line17 = profile13.Lines2d.AddBy2Points(Coordinate(profile13, 0.03, 0.02, 0.0, 0), Coordinate(profile13, 0.03, 0.02, 0.0, 1), Coordinate(profile13, 0.03, 0.0, 0.0, 0), Coordinate(profile13, 0.03, 0.0, 0.0, 1))
11709: stepName = "profile13.Relations2d.AddKeypoint"
11710: profile13.Relations2d.AddKeypoint(line14, 1, line15, 0)
11711: stepName = "profile13.Relations2d.AddKeypoint"
11712: profile13.Relations2d.AddKeypoint(line15, 1, line16, 0)
11713: stepName = "profile13.Relations2d.AddKeypoint"
11714: profile13.Relations2d.AddKeypoint(line16, 1, line17, 0)
11715: stepName = "profile13.Relations2d.AddKeypoint"
11716: profile13.Relations2d.AddKeypoint(line17, 1, line14, 0)
11717: stepName = "profile13.Relations2d.AddFix"
11718: profile13.Relations2d.AddFix(line14)
11719: stepName = "profile13.Relations2d.AddFix"
11720: profile13.Relations2d.AddFix(line16)
11721: stepName = "profile13.End"
11722: validation18 = profile13.[End](1)
11723: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
11724: stepName = "profile13.Visible"
11725: profile13.Visible = False
11726: stepName = "helpers.BodyVolume"
11727: volume20 = BodyVolume(doc)
11728: stepName = "model.ExtrudedProtrusions.AddFinite"
11729: feature19 = model.ExtrudedProtrusions.AddFinite(profile13, 1, PlaneSide(plane11, 2, 2), 0.015)
11730: stepName = "helpers.CheckFeature"
11731: CheckFeature(doc, feature19, volume20, "add", "model.ExtrudedProtrusions.AddFinite", False)
            Case "X06a"
11733: stepName = "helpers.BasePlane"
11734: plane1 = BasePlane(doc, "XY")
11735: stepName = "doc.ProfileSets.Add"
11736: ps2 = doc.ProfileSets.Add()
11737: stepName = "ps2.Profiles.Add"
11738: profile3 = ps2.Profiles.Add(plane1)
11739: stepName = "profile3.Lines2d.AddBy2Points"
11740: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.0, 0.0, 0), Coordinate(profile3, -0.01, 0.0, 0.0, 1), Coordinate(profile3, 0.01, 0.0, 0.0, 0), Coordinate(profile3, 0.01, 0.0, 0.0, 1))
11741: stepName = "profile3.Dimensions.Constraint"
11742: profile3.Dimensions.Constraint = False
11743: stepName = "profile3.Dimensions.AddLength"
11744: dimension5 = profile3.Dimensions.AddLength(line4)
11745: stepName = "profile3.Arcs2d.AddByCenterStartEnd"
11746: arc6 = profile3.Arcs2d.AddByCenterStartEnd(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.01, 0.0, 0.0, 0), Coordinate(profile3, 0.01, 0.0, 0.0, 1), Coordinate(profile3, -0.01, 0.0, 0.0, 0), Coordinate(profile3, -0.01, 0.0, 0.0, 1))
11747: stepName = "profile3.Dimensions.Constraint"
11748: profile3.Dimensions.Constraint = False
11749: stepName = "profile3.Dimensions.AddCircularDiameter"
11750: dimension7 = profile3.Dimensions.AddCircularDiameter(arc6)
11751: stepName = "profile3.Relations2d.AddKeypoint"
11752: profile3.Relations2d.AddKeypoint(line4, 1, arc6, 1)
11753: stepName = "profile3.Relations2d.AddFix"
11754: profile3.Relations2d.AddFix(line4)
11755: stepName = "profile3.End"
11756: validation8 = profile3.[End](12)
11757: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
11758: stepName = "profile3.Visible"
11759: profile3.Visible = False
11760: stepName = "helpers.BodyVolume"
11761: volume9 = BodyVolume(doc)
11762: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
11763: array250 = TypedArray("Profile", New Object() {profile3})
11764: model = doc.Models.AddFiniteExtrudedProtrusion(1, array250, PlaneSide(plane1, 2, 2), 0.005)
11765: stepName = "helpers.CheckFeature"
11766: CheckFeature(doc, model, volume9, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
11767: stepName = "model.ExtrudedProtrusions.Item"
11768: feature10 = model.ExtrudedProtrusions.Item(1)
            Case "X06b"
11770: stepName = "helpers.BasePlane"
11771: plane1 = BasePlane(doc, "XY")
11772: stepName = "doc.ProfileSets.Add"
11773: ps2 = doc.ProfileSets.Add()
11774: stepName = "ps2.Profiles.Add"
11775: profile3 = ps2.Profiles.Add(plane1)
11776: stepName = "profile3.Lines2d.AddBy2Points"
11777: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.0, 0.0, 0), Coordinate(profile3, -0.01, 0.0, 0.0, 1), Coordinate(profile3, 0.01, 0.0, 0.0, 0), Coordinate(profile3, 0.01, 0.0, 0.0, 1))
11778: stepName = "profile3.Dimensions.Constraint"
11779: profile3.Dimensions.Constraint = False
11780: stepName = "profile3.Dimensions.AddLength"
11781: dimension5 = profile3.Dimensions.AddLength(line4)
11782: stepName = "profile3.Arcs2d.AddByCenterStartEnd"
11783: arc6 = profile3.Arcs2d.AddByCenterStartEnd(Coordinate(profile3, -0.0, -0.0, 0.0, 0), Coordinate(profile3, -0.0, -0.0, 0.0, 1), Coordinate(profile3, 0.01, 0.0, 0.0, 0), Coordinate(profile3, 0.01, 0.0, 0.0, 1), Coordinate(profile3, -0.01, 0.0, 0.0, 0), Coordinate(profile3, -0.01, 0.0, 0.0, 1))
11784: stepName = "profile3.Dimensions.Constraint"
11785: profile3.Dimensions.Constraint = False
11786: stepName = "profile3.Dimensions.AddCircularDiameter"
11787: dimension7 = profile3.Dimensions.AddCircularDiameter(arc6)
11788: stepName = "profile3.Relations2d.AddKeypoint"
11789: profile3.Relations2d.AddKeypoint(line4, 1, arc6, 1)
11790: stepName = "profile3.Relations2d.AddFix"
11791: profile3.Relations2d.AddFix(line4)
11792: stepName = "profile3.End"
11793: validation8 = profile3.[End](12)
11794: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
11795: stepName = "profile3.Visible"
11796: profile3.Visible = False
11797: stepName = "helpers.BodyVolume"
11798: volume9 = BodyVolume(doc)
11799: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
11800: array251 = TypedArray("Profile", New Object() {profile3})
11801: model = doc.Models.AddFiniteExtrudedProtrusion(1, array251, PlaneSide(plane1, 2, 2), 0.005)
11802: stepName = "helpers.CheckFeature"
11803: CheckFeature(doc, model, volume9, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
11804: stepName = "model.ExtrudedProtrusions.Item"
11805: feature10 = model.ExtrudedProtrusions.Item(1)
            Case "X06c"
11807: stepName = "helpers.BasePlane"
11808: plane1 = BasePlane(doc, "XY")
11809: stepName = "doc.ProfileSets.Add"
11810: ps2 = doc.ProfileSets.Add()
11811: stepName = "ps2.Profiles.Add"
11812: profile3 = ps2.Profiles.Add(plane1)
11813: stepName = "profile3.Lines2d.AddBy2Points"
11814: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.005, 0.0, 0), Coordinate(profile3, -0.01, -0.005, 0.0, 1), Coordinate(profile3, 0.01, -0.005, 0.0, 0), Coordinate(profile3, 0.01, -0.005, 0.0, 1))
11815: stepName = "profile3.Dimensions.Constraint"
11816: profile3.Dimensions.Constraint = False
11817: stepName = "profile3.Dimensions.AddLength"
11818: dimension5 = profile3.Dimensions.AddLength(line4)
11819: stepName = "profile3.Arcs2d.AddByCenterStartEnd"
11820: arc6 = profile3.Arcs2d.AddByCenterStartEnd(Coordinate(profile3, 0.01, 0.0, 0.0, 0), Coordinate(profile3, 0.01, 0.0, 0.0, 1), Coordinate(profile3, 0.01, -0.005, 0.0, 0), Coordinate(profile3, 0.01, -0.005, 0.0, 1), Coordinate(profile3, 0.01, 0.005, 0.0, 0), Coordinate(profile3, 0.01, 0.005, 0.0, 1))
11821: stepName = "profile3.Dimensions.Constraint"
11822: profile3.Dimensions.Constraint = False
11823: stepName = "profile3.Dimensions.AddCircularDiameter"
11824: dimension7 = profile3.Dimensions.AddCircularDiameter(arc6)
11825: stepName = "profile3.Lines2d.AddBy2Points"
11826: line8 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.005, 0.0, 0), Coordinate(profile3, 0.01, 0.005, 0.0, 1), Coordinate(profile3, -0.01, 0.005, 0.0, 0), Coordinate(profile3, -0.01, 0.005, 0.0, 1))
11827: stepName = "profile3.Dimensions.Constraint"
11828: profile3.Dimensions.Constraint = False
11829: stepName = "profile3.Dimensions.AddLength"
11830: dimension9 = profile3.Dimensions.AddLength(line8)
11831: stepName = "profile3.Arcs2d.AddByCenterStartEnd"
11832: arc10 = profile3.Arcs2d.AddByCenterStartEnd(Coordinate(profile3, -0.01, 0.0, 0.0, 0), Coordinate(profile3, -0.01, 0.0, 0.0, 1), Coordinate(profile3, -0.01, 0.005, 0.0, 0), Coordinate(profile3, -0.01, 0.005, 0.0, 1), Coordinate(profile3, -0.01, -0.005, 0.0, 0), Coordinate(profile3, -0.01, -0.005, 0.0, 1))
11833: stepName = "profile3.Dimensions.Constraint"
11834: profile3.Dimensions.Constraint = False
11835: stepName = "profile3.Dimensions.AddCircularDiameter"
11836: dimension11 = profile3.Dimensions.AddCircularDiameter(arc10)
11837: stepName = "profile3.Relations2d.AddKeypoint"
11838: profile3.Relations2d.AddKeypoint(line4, 1, arc6, 1)
11839: stepName = "profile3.Relations2d.AddKeypoint"
11840: profile3.Relations2d.AddKeypoint(arc6, 2, line8, 0)
11841: stepName = "profile3.Relations2d.AddKeypoint"
11842: profile3.Relations2d.AddKeypoint(line8, 1, arc10, 1)
11843: stepName = "profile3.Relations2d.AddFix"
11844: profile3.Relations2d.AddFix(line4)
11845: stepName = "profile3.End"
11846: validation12 = profile3.[End](12)
11847: If CInt(validation12) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation12))
11848: stepName = "profile3.Visible"
11849: profile3.Visible = False
11850: stepName = "helpers.BodyVolume"
11851: volume13 = BodyVolume(doc)
11852: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
11853: array252 = TypedArray("Profile", New Object() {profile3})
11854: model = doc.Models.AddFiniteExtrudedProtrusion(1, array252, PlaneSide(plane1, 2, 2), 0.005)
11855: stepName = "helpers.CheckFeature"
11856: CheckFeature(doc, model, volume13, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
11857: stepName = "model.ExtrudedProtrusions.Item"
11858: feature14 = model.ExtrudedProtrusions.Item(1)
            Case "X07a"
11860: stepName = "helpers.BasePlane"
11861: plane1 = BasePlane(doc, "XY")
11862: stepName = "doc.ProfileSets.Add"
11863: ps2 = doc.ProfileSets.Add()
11864: stepName = "ps2.Profiles.Add"
11865: profile3 = ps2.Profiles.Add(plane1)
11866: stepName = "profile3.Lines2d.AddBy2Points"
11867: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
11868: stepName = "profile3.Lines2d.AddBy2Points"
11869: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
11870: stepName = "profile3.Lines2d.AddBy2Points"
11871: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
11872: stepName = "profile3.Lines2d.AddBy2Points"
11873: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
11874: stepName = "profile3.Relations2d.AddKeypoint"
11875: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
11876: stepName = "profile3.Relations2d.AddKeypoint"
11877: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
11878: stepName = "profile3.Relations2d.AddKeypoint"
11879: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
11880: stepName = "profile3.Relations2d.AddKeypoint"
11881: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
11882: stepName = "profile3.Relations2d.AddFix"
11883: profile3.Relations2d.AddFix(line4)
11884: stepName = "profile3.Relations2d.AddFix"
11885: profile3.Relations2d.AddFix(line6)
11886: stepName = "profile3.Dimensions.Constraint"
11887: profile3.Dimensions.Constraint = False
11888: stepName = "profile3.Dimensions.AddLength"
11889: dimension8 = profile3.Dimensions.AddLength(line4)
11890: stepName = "profile3.Dimensions.AddLength"
11891: dimension9 = profile3.Dimensions.AddLength(line5)
11892: stepName = "profile3.Lines2d.AddBy2Points"
11893: line10 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
11894: stepName = "profile3.ToggleConstruction"
11895: profile3.ToggleConstruction(line10)
11896: stepName = "profile3.Relations2d.AddFix"
11897: profile3.Relations2d.AddFix(line10)
11898: stepName = "profile3.Lines2d.AddBy2Points"
11899: line11 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
11900: stepName = "profile3.ToggleConstruction"
11901: profile3.ToggleConstruction(line11)
11902: stepName = "profile3.Relations2d.AddFix"
11903: profile3.Relations2d.AddFix(line11)
11904: stepName = "profile3.End"
11905: validation12 = profile3.[End](1)
11906: If CInt(validation12) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation12))
11907: stepName = "profile3.Visible"
11908: profile3.Visible = False
11909: stepName = "helpers.BodyVolume"
11910: volume13 = BodyVolume(doc)
11911: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
11912: array253 = TypedArray("Profile", New Object() {profile3})
11913: model = doc.Models.AddFiniteExtrudedProtrusion(1, array253, PlaneSide(plane1, 2, 2), 0.01)
11914: stepName = "helpers.CheckFeature"
11915: CheckFeature(doc, model, volume13, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
11916: stepName = "model.ExtrudedProtrusions.Item"
11917: feature14 = model.ExtrudedProtrusions.Item(1)
            Case "X07b"
11919: stepName = "helpers.BasePlane"
11920: plane1 = BasePlane(doc, "XY")
11921: stepName = "doc.ProfileSets.Add"
11922: ps2 = doc.ProfileSets.Add()
11923: stepName = "ps2.Profiles.Add"
11924: profile3 = ps2.Profiles.Add(plane1)
11925: stepName = "profile3.Lines2d.AddBy2Points"
11926: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
11927: stepName = "profile3.Lines2d.AddBy2Points"
11928: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
11929: stepName = "profile3.Lines2d.AddBy2Points"
11930: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
11931: stepName = "profile3.Lines2d.AddBy2Points"
11932: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
11933: stepName = "profile3.Relations2d.AddKeypoint"
11934: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
11935: stepName = "profile3.Relations2d.AddKeypoint"
11936: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
11937: stepName = "profile3.Relations2d.AddKeypoint"
11938: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
11939: stepName = "profile3.Relations2d.AddKeypoint"
11940: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
11941: stepName = "profile3.Relations2d.AddFix"
11942: profile3.Relations2d.AddFix(line4)
11943: stepName = "profile3.Relations2d.AddFix"
11944: profile3.Relations2d.AddFix(line6)
11945: stepName = "profile3.End"
11946: validation8 = profile3.[End](1)
11947: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
11948: stepName = "profile3.Visible"
11949: profile3.Visible = False
11950: stepName = "helpers.BodyVolume"
11951: volume9 = BodyVolume(doc)
11952: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
11953: array254 = TypedArray("Profile", New Object() {profile3})
11954: model = doc.Models.AddFiniteExtrudedProtrusion(1, array254, PlaneSide(plane1, 2, 2), 0.01)
11955: stepName = "helpers.CheckFeature"
11956: CheckFeature(doc, model, volume9, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
11957: stepName = "model.ExtrudedProtrusions.Item"
11958: feature10 = model.ExtrudedProtrusions.Item(1)
            Case "X08a"
11960: stepName = "helpers.BasePlane"
11961: plane1 = BasePlane(doc, "XY")
11962: stepName = "doc.ProfileSets.Add"
11963: ps2 = doc.ProfileSets.Add()
11964: stepName = "ps2.Profiles.Add"
11965: profile3 = ps2.Profiles.Add(plane1)
11966: stepName = "profile3.Lines2d.AddBy2Points"
11967: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
11968: stepName = "profile3.Dimensions.Constraint"
11969: profile3.Dimensions.Constraint = False
11970: stepName = "profile3.Dimensions.AddLength"
11971: dimension5 = profile3.Dimensions.AddLength(line4)
11972: stepName = "profile3.Lines2d.AddBy2Points"
11973: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.012, 0.0, 0), Coordinate(profile3, 0.01, 0.012, 0.0, 1))
11974: stepName = "profile3.Dimensions.Constraint"
11975: profile3.Dimensions.Constraint = False
11976: stepName = "profile3.Dimensions.AddLength"
11977: dimension7 = profile3.Dimensions.AddLength(line6)
11978: stepName = "profile3.Arcs2d.AddByCenterStartEnd"
11979: arc8 = profile3.Arcs2d.AddByCenterStartEnd(Coordinate(profile3, 0.007, 0.012, 0.0, 0), Coordinate(profile3, 0.007, 0.012, 0.0, 1), Coordinate(profile3, 0.01, 0.012, 0.0, 0), Coordinate(profile3, 0.01, 0.012, 0.0, 1), Coordinate(profile3, 0.007, 0.015, 0.0, 0), Coordinate(profile3, 0.007, 0.015, 0.0, 1))
11980: stepName = "profile3.Dimensions.Constraint"
11981: profile3.Dimensions.Constraint = False
11982: stepName = "profile3.Dimensions.AddCircularDiameter"
11983: dimension9 = profile3.Dimensions.AddCircularDiameter(arc8)
11984: stepName = "profile3.Lines2d.AddBy2Points"
11985: line10 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.007, 0.015, 0.0, 0), Coordinate(profile3, 0.007, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
11986: stepName = "profile3.Dimensions.Constraint"
11987: profile3.Dimensions.Constraint = False
11988: stepName = "profile3.Dimensions.AddLength"
11989: dimension11 = profile3.Dimensions.AddLength(line10)
11990: stepName = "profile3.Lines2d.AddBy2Points"
11991: line12 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
11992: stepName = "profile3.Dimensions.Constraint"
11993: profile3.Dimensions.Constraint = False
11994: stepName = "profile3.Dimensions.AddLength"
11995: dimension13 = profile3.Dimensions.AddLength(line12)
11996: stepName = "profile3.Relations2d.AddKeypoint"
11997: profile3.Relations2d.AddKeypoint(line4, 1, line6, 0)
11998: stepName = "profile3.Relations2d.AddKeypoint"
11999: profile3.Relations2d.AddKeypoint(line6, 1, arc8, 1)
12000: stepName = "profile3.Relations2d.AddKeypoint"
12001: profile3.Relations2d.AddKeypoint(arc8, 2, line10, 0)
12002: stepName = "profile3.Relations2d.AddKeypoint"
12003: profile3.Relations2d.AddKeypoint(line10, 1, line12, 0)
12004: stepName = "profile3.Relations2d.AddFix"
12005: profile3.Relations2d.AddFix(line4)
12006: stepName = "profile3.End"
12007: validation14 = profile3.[End](12)
12008: If CInt(validation14) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation14))
12009: stepName = "profile3.Visible"
12010: profile3.Visible = False
12011: stepName = "helpers.BodyVolume"
12012: volume15 = BodyVolume(doc)
12013: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
12014: array255 = TypedArray("Profile", New Object() {profile3})
12015: model = doc.Models.AddFiniteExtrudedProtrusion(1, array255, PlaneSide(plane1, 2, 2), 0.01)
12016: stepName = "helpers.CheckFeature"
12017: CheckFeature(doc, model, volume15, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
12018: stepName = "model.ExtrudedProtrusions.Item"
12019: feature16 = model.ExtrudedProtrusions.Item(1)
            Case "X08b"
12021: stepName = "helpers.BasePlane"
12022: plane1 = BasePlane(doc, "XY")
12023: stepName = "doc.ProfileSets.Add"
12024: ps2 = doc.ProfileSets.Add()
12025: stepName = "ps2.Profiles.Add"
12026: profile3 = ps2.Profiles.Add(plane1)
12027: stepName = "profile3.Lines2d.AddBy2Points"
12028: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
12029: stepName = "profile3.Dimensions.Constraint"
12030: profile3.Dimensions.Constraint = False
12031: stepName = "profile3.Dimensions.AddLength"
12032: dimension5 = profile3.Dimensions.AddLength(line4)
12033: stepName = "profile3.Lines2d.AddBy2Points"
12034: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.01, 0.0, 0), Coordinate(profile3, 0.01, 0.01, 0.0, 1))
12035: stepName = "profile3.Dimensions.Constraint"
12036: profile3.Dimensions.Constraint = False
12037: stepName = "profile3.Dimensions.AddLength"
12038: dimension7 = profile3.Dimensions.AddLength(line6)
12039: stepName = "profile3.Arcs2d.AddByCenterStartEnd"
12040: arc8 = profile3.Arcs2d.AddByCenterStartEnd(Coordinate(profile3, 0.005, 0.01, 0.0, 0), Coordinate(profile3, 0.005, 0.01, 0.0, 1), Coordinate(profile3, 0.01, 0.01, 0.0, 0), Coordinate(profile3, 0.01, 0.01, 0.0, 1), Coordinate(profile3, 0.005, 0.015, 0.0, 0), Coordinate(profile3, 0.005, 0.015, 0.0, 1))
12041: stepName = "profile3.Dimensions.Constraint"
12042: profile3.Dimensions.Constraint = False
12043: stepName = "profile3.Dimensions.AddCircularDiameter"
12044: dimension9 = profile3.Dimensions.AddCircularDiameter(arc8)
12045: stepName = "profile3.Lines2d.AddBy2Points"
12046: line10 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.005, 0.015, 0.0, 0), Coordinate(profile3, 0.005, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
12047: stepName = "profile3.Dimensions.Constraint"
12048: profile3.Dimensions.Constraint = False
12049: stepName = "profile3.Dimensions.AddLength"
12050: dimension11 = profile3.Dimensions.AddLength(line10)
12051: stepName = "profile3.Lines2d.AddBy2Points"
12052: line12 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
12053: stepName = "profile3.Dimensions.Constraint"
12054: profile3.Dimensions.Constraint = False
12055: stepName = "profile3.Dimensions.AddLength"
12056: dimension13 = profile3.Dimensions.AddLength(line12)
12057: stepName = "profile3.Relations2d.AddKeypoint"
12058: profile3.Relations2d.AddKeypoint(line4, 1, line6, 0)
12059: stepName = "profile3.Relations2d.AddKeypoint"
12060: profile3.Relations2d.AddKeypoint(line6, 1, arc8, 1)
12061: stepName = "profile3.Relations2d.AddKeypoint"
12062: profile3.Relations2d.AddKeypoint(arc8, 2, line10, 0)
12063: stepName = "profile3.Relations2d.AddKeypoint"
12064: profile3.Relations2d.AddKeypoint(line10, 1, line12, 0)
12065: stepName = "profile3.Relations2d.AddFix"
12066: profile3.Relations2d.AddFix(line4)
12067: stepName = "profile3.End"
12068: validation14 = profile3.[End](12)
12069: If CInt(validation14) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation14))
12070: stepName = "profile3.Visible"
12071: profile3.Visible = False
12072: stepName = "helpers.BodyVolume"
12073: volume15 = BodyVolume(doc)
12074: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
12075: array256 = TypedArray("Profile", New Object() {profile3})
12076: model = doc.Models.AddFiniteExtrudedProtrusion(1, array256, PlaneSide(plane1, 2, 2), 0.01)
12077: stepName = "helpers.CheckFeature"
12078: CheckFeature(doc, model, volume15, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
12079: stepName = "model.ExtrudedProtrusions.Item"
12080: feature16 = model.ExtrudedProtrusions.Item(1)
            Case "X09a"
12082: stepName = "helpers.BasePlane"
12083: plane1 = BasePlane(doc, "XY")
12084: stepName = "doc.ProfileSets.Add"
12085: ps2 = doc.ProfileSets.Add()
12086: stepName = "ps2.Profiles.Add"
12087: profile3 = ps2.Profiles.Add(plane1)
12088: stepName = "profile3.BSplineCurves2d.AddByPointsWithCloseOption"
12089: array257 = TypedArray("Double", New Object() {Coordinate(profile3, -0.02, 0.0, 0.0, 0), Coordinate(profile3, -0.02, 0.0, 0.0, 1), Coordinate(profile3, 0.0, -0.01, 0.0, 0), Coordinate(profile3, 0.0, -0.01, 0.0, 1), Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1), Coordinate(profile3, 0.0, 0.01, 0.0, 0), Coordinate(profile3, 0.0, 0.01, 0.0, 1)})
12090: spline4 = profile3.BSplineCurves2d.AddByPointsWithCloseOption(4, 4, array257, True)
12091: stepName = "profile3.End"
12092: validation5 = profile3.[End](12)
12093: If CInt(validation5) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation5))
12094: stepName = "profile3.Visible"
12095: profile3.Visible = False
12096: stepName = "helpers.BodyVolume"
12097: volume6 = BodyVolume(doc)
12098: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
12099: array258 = TypedArray("Profile", New Object() {profile3})
12100: model = doc.Models.AddFiniteExtrudedProtrusion(1, array258, PlaneSide(plane1, 2, 2), 0.005)
12101: stepName = "helpers.CheckFeature"
12102: CheckFeature(doc, model, volume6, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
12103: stepName = "model.ExtrudedProtrusions.Item"
12104: feature7 = model.ExtrudedProtrusions.Item(1)
            Case "X10a"
12106: stepName = "helpers.BasePlane"
12107: plane1 = BasePlane(doc, "XY")
12108: stepName = "doc.ProfileSets.Add"
12109: ps2 = doc.ProfileSets.Add()
12110: stepName = "ps2.Profiles.Add"
12111: profile3 = ps2.Profiles.Add(plane1)
12112: stepName = "profile3.Circles2d.AddByCenterRadius"
12113: circle4 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.01, 0.0, 0.0, 0), Coordinate(profile3, 0.01, 0.0, 0.0, 1), 0.001)
12114: stepName = "profile3.Relations2d.AddFix"
12115: profile3.Relations2d.AddFix(circle4)
12116: stepName = "profile3.Dimensions.Constraint"
12117: profile3.Dimensions.Constraint = False
12118: stepName = "profile3.Dimensions.AddCircularDiameter"
12119: dimension5 = profile3.Dimensions.AddCircularDiameter(circle4)
12120: stepName = "profile3.Lines2d.AddBy2Points"
12121: axisline6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.0, 0.1, 0.0, 0), Coordinate(profile3, 0.0, 0.1, 0.0, 1))
12122: stepName = "profile3.SetAxisOfRevolution"
12123: axis7 = profile3.SetAxisOfRevolution(axisline6)
12124: stepName = "profile3.End"
12125: validation8 = profile3.[End](12)
12126: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
12127: stepName = "profile3.Visible"
12128: profile3.Visible = False
12129: stepName = "helpers.BodyVolume"
12130: volume9 = BodyVolume(doc)
12131: stepName = "doc.Models.AddFiniteBaseHelix"
12132: array259 = TypedArray("Profile", New Object() {profile3})
12133: model = doc.Models.AddFiniteBaseHelix(axis7, ApiConstant("FeaturePropertyConstants", "igStart"), 1, array259, ApiConstant("FeaturePropertyConstants", "igLeft"), 0.02, 0.005, 4, ApiConstant("FeaturePropertyConstants", "igRight"))
12134: stepName = "helpers.CheckFeature"
12135: CheckFeature(doc, model, volume9, "add", "doc.Models.AddFiniteBaseHelix", True)
            Case "X10b"
12137: stepName = "helpers.BasePlane"
12138: plane1 = BasePlane(doc, "XY")
12139: stepName = "doc.ProfileSets.Add"
12140: ps2 = doc.ProfileSets.Add()
12141: stepName = "ps2.Profiles.Add"
12142: profile3 = ps2.Profiles.Add(plane1)
12143: stepName = "profile3.Circles2d.AddByCenterRadius"
12144: circle4 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.01, 0.0, 0.0, 0), Coordinate(profile3, 0.01, 0.0, 0.0, 1), 0.001)
12145: stepName = "profile3.Relations2d.AddFix"
12146: profile3.Relations2d.AddFix(circle4)
12147: stepName = "profile3.Dimensions.Constraint"
12148: profile3.Dimensions.Constraint = False
12149: stepName = "profile3.Dimensions.AddCircularDiameter"
12150: dimension5 = profile3.Dimensions.AddCircularDiameter(circle4)
12151: stepName = "profile3.Lines2d.AddBy2Points"
12152: axisline6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.0, 0.1, 0.0, 0), Coordinate(profile3, 0.0, 0.1, 0.0, 1))
12153: stepName = "profile3.SetAxisOfRevolution"
12154: axis7 = profile3.SetAxisOfRevolution(axisline6)
12155: stepName = "profile3.End"
12156: validation8 = profile3.[End](12)
12157: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
12158: stepName = "profile3.Visible"
12159: profile3.Visible = False
12160: stepName = "helpers.BodyVolume"
12161: volume9 = BodyVolume(doc)
12162: stepName = "doc.Models.AddFiniteBaseHelix"
12163: array260 = TypedArray("Profile", New Object() {profile3})
12164: model = doc.Models.AddFiniteBaseHelix(axis7, ApiConstant("FeaturePropertyConstants", "igEnd"), 1, array260, ApiConstant("FeaturePropertyConstants", "igLeft"), 0.02, 0.005, 4, ApiConstant("FeaturePropertyConstants", "igRight"))
12165: stepName = "helpers.CheckFeature"
12166: CheckFeature(doc, model, volume9, "add", "doc.Models.AddFiniteBaseHelix", True)
            Case "X10c"
12168: stepName = "helpers.BasePlane"
12169: plane1 = BasePlane(doc, "XY")
12170: stepName = "doc.ProfileSets.Add"
12171: ps2 = doc.ProfileSets.Add()
12172: stepName = "ps2.Profiles.Add"
12173: profile3 = ps2.Profiles.Add(plane1)
12174: stepName = "profile3.Circles2d.AddByCenterRadius"
12175: circle4 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.01, 0.0, 0.0, 0), Coordinate(profile3, 0.01, 0.0, 0.0, 1), 0.001)
12176: stepName = "profile3.Relations2d.AddFix"
12177: profile3.Relations2d.AddFix(circle4)
12178: stepName = "profile3.Dimensions.Constraint"
12179: profile3.Dimensions.Constraint = False
12180: stepName = "profile3.Dimensions.AddCircularDiameter"
12181: dimension5 = profile3.Dimensions.AddCircularDiameter(circle4)
12182: stepName = "profile3.Lines2d.AddBy2Points"
12183: axisline6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.0, 0.1, 0.0, 0), Coordinate(profile3, 0.0, 0.1, 0.0, 1))
12184: stepName = "profile3.SetAxisOfRevolution"
12185: axis7 = profile3.SetAxisOfRevolution(axisline6)
12186: stepName = "profile3.End"
12187: validation8 = profile3.[End](12)
12188: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
12189: stepName = "profile3.Visible"
12190: profile3.Visible = False
12191: stepName = "helpers.BodyVolume"
12192: volume9 = BodyVolume(doc)
12193: stepName = "doc.Models.AddFiniteBaseHelix"
12194: array261 = TypedArray("Profile", New Object() {profile3})
12195: model = doc.Models.AddFiniteBaseHelix(axis7, ApiConstant("FeaturePropertyConstants", "igStart"), 1, array261, ApiConstant("FeaturePropertyConstants", "igLeft"), 0.02, 0.005, 4, ApiConstant("FeaturePropertyConstants", "igLeft"))
12196: stepName = "helpers.CheckFeature"
12197: CheckFeature(doc, model, volume9, "add", "doc.Models.AddFiniteBaseHelix", True)
            Case "X10d"
12199: stepName = "helpers.BasePlane"
12200: plane1 = BasePlane(doc, "XY")
12201: stepName = "doc.ProfileSets.Add"
12202: ps2 = doc.ProfileSets.Add()
12203: stepName = "ps2.Profiles.Add"
12204: profile3 = ps2.Profiles.Add(plane1)
12205: stepName = "profile3.Circles2d.AddByCenterRadius"
12206: circle4 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.01, 0.0, 0.0, 0), Coordinate(profile3, 0.01, 0.0, 0.0, 1), 0.001)
12207: stepName = "profile3.Relations2d.AddFix"
12208: profile3.Relations2d.AddFix(circle4)
12209: stepName = "profile3.Dimensions.Constraint"
12210: profile3.Dimensions.Constraint = False
12211: stepName = "profile3.Dimensions.AddCircularDiameter"
12212: dimension5 = profile3.Dimensions.AddCircularDiameter(circle4)
12213: stepName = "profile3.Lines2d.AddBy2Points"
12214: axisline6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.0, 0.1, 0.0, 0), Coordinate(profile3, 0.0, 0.1, 0.0, 1))
12215: stepName = "profile3.SetAxisOfRevolution"
12216: axis7 = profile3.SetAxisOfRevolution(axisline6)
12217: stepName = "profile3.End"
12218: validation8 = profile3.[End](12)
12219: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
12220: stepName = "profile3.Visible"
12221: profile3.Visible = False
12222: stepName = "helpers.BodyVolume"
12223: volume9 = BodyVolume(doc)
12224: stepName = "doc.Models.AddFiniteBaseHelix"
12225: array262 = TypedArray("Profile", New Object() {profile3})
12226: model = doc.Models.AddFiniteBaseHelix(axis7, ApiConstant("FeaturePropertyConstants", "igStart"), 1, array262, ApiConstant("FeaturePropertyConstants", "igLeft"), 0.02, 0.005, 4, ApiConstant("FeaturePropertyConstants", "igRight"))
12227: stepName = "helpers.CheckFeature"
12228: CheckFeature(doc, model, volume9, "add", "doc.Models.AddFiniteBaseHelix", True)
            Case "X10e"
12230: stepName = "helpers.BasePlane"
12231: plane1 = BasePlane(doc, "XY")
12232: stepName = "doc.ProfileSets.Add"
12233: ps2 = doc.ProfileSets.Add()
12234: stepName = "ps2.Profiles.Add"
12235: profile3 = ps2.Profiles.Add(plane1)
12236: stepName = "profile3.Circles2d.AddByCenterRadius"
12237: circle4 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.01, 0.0, 0.0, 0), Coordinate(profile3, 0.01, 0.0, 0.0, 1), 0.001)
12238: stepName = "profile3.Relations2d.AddFix"
12239: profile3.Relations2d.AddFix(circle4)
12240: stepName = "profile3.Dimensions.Constraint"
12241: profile3.Dimensions.Constraint = False
12242: stepName = "profile3.Dimensions.AddCircularDiameter"
12243: dimension5 = profile3.Dimensions.AddCircularDiameter(circle4)
12244: stepName = "profile3.Lines2d.AddBy2Points"
12245: axisline6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.0, 0.1, 0.0, 0), Coordinate(profile3, 0.0, 0.1, 0.0, 1))
12246: stepName = "profile3.SetAxisOfRevolution"
12247: axis7 = profile3.SetAxisOfRevolution(axisline6)
12248: stepName = "profile3.End"
12249: validation8 = profile3.[End](12)
12250: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
12251: stepName = "profile3.Visible"
12252: profile3.Visible = False
12253: stepName = "helpers.BodyVolume"
12254: volume9 = BodyVolume(doc)
12255: stepName = "doc.Models.AddFiniteBaseHelix"
12256: array263 = TypedArray("Profile", New Object() {profile3})
12257: model = doc.Models.AddFiniteBaseHelix(axis7, ApiConstant("FeaturePropertyConstants", "igStart"), 1, array263, ApiConstant("FeaturePropertyConstants", "igLeft"), 0.02, 0.005, 4.0, ApiConstant("FeaturePropertyConstants", "igRight"))
12258: stepName = "helpers.CheckFeature"
12259: CheckFeature(doc, model, volume9, "add", "doc.Models.AddFiniteBaseHelix", True)
            Case "X10f"
12261: stepName = "helpers.BasePlane"
12262: plane1 = BasePlane(doc, "XY")
12263: stepName = "doc.ProfileSets.Add"
12264: ps2 = doc.ProfileSets.Add()
12265: stepName = "ps2.Profiles.Add"
12266: profile3 = ps2.Profiles.Add(plane1)
12267: stepName = "profile3.Circles2d.AddByCenterRadius"
12268: circle4 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.01, 0.0, 0.0, 0), Coordinate(profile3, 0.01, 0.0, 0.0, 1), 0.001)
12269: stepName = "profile3.Relations2d.AddFix"
12270: profile3.Relations2d.AddFix(circle4)
12271: stepName = "profile3.Dimensions.Constraint"
12272: profile3.Dimensions.Constraint = False
12273: stepName = "profile3.Dimensions.AddCircularDiameter"
12274: dimension5 = profile3.Dimensions.AddCircularDiameter(circle4)
12275: stepName = "profile3.End"
12276: validation6 = profile3.[End](12)
12277: If CInt(validation6) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation6))
12278: stepName = "profile3.Visible"
12279: profile3.Visible = False
12280: stepName = "helpers.BodyVolume"
12281: volume7 = BodyVolume(doc)
12282: stepName = "helpers.SpiralCoil"
12283: model = SpiralCoil(doc, profile3, "Y", 0.01, 0.0, 0.0, 0.005, 4.0, True)
12284: stepName = "helpers.CheckFeature"
12285: CheckFeature(doc, model, volume7, "add", "doc.Constructions.HelicalCurves.AddSpiralCurve", True)
            Case "X10g"
12287: stepName = "helpers.BasePlane"
12288: plane1 = BasePlane(doc, "XY")
12289: stepName = "doc.ProfileSets.Add"
12290: ps2 = doc.ProfileSets.Add()
12291: stepName = "ps2.Profiles.Add"
12292: profile3 = ps2.Profiles.Add(plane1)
12293: stepName = "profile3.Circles2d.AddByCenterRadius"
12294: circle4 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.008, -0.006, 0.0, 0), Coordinate(profile3, 0.008, -0.006, 0.0, 1), 0.001)
12295: stepName = "profile3.Relations2d.AddFix"
12296: profile3.Relations2d.AddFix(circle4)
12297: stepName = "profile3.Dimensions.Constraint"
12298: profile3.Dimensions.Constraint = False
12299: stepName = "profile3.Dimensions.AddCircularDiameter"
12300: dimension5 = profile3.Dimensions.AddCircularDiameter(circle4)
12301: stepName = "profile3.Lines2d.AddBy2Points"
12302: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.04, 0.0, 0), Coordinate(profile3, 0.03, 0.04, 0.0, 1))
12303: stepName = "profile3.ToggleConstruction"
12304: profile3.ToggleConstruction(line6)
12305: stepName = "profile3.Relations2d.AddFix"
12306: profile3.Relations2d.AddFix(line6)
12307: stepName = "profile3.SetAxisOfRevolution"
12308: axis7 = profile3.SetAxisOfRevolution(line6)
12309: stepName = "profile3.End"
12310: validation8 = profile3.[End](1)
12311: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
12312: stepName = "profile3.Visible"
12313: profile3.Visible = False
12314: stepName = "helpers.BodyVolume"
12315: volume9 = BodyVolume(doc)
12316: stepName = "doc.Models.AddFiniteBaseHelix"
12317: array264 = TypedArray("Profile", New Object() {profile3})
12318: model = doc.Models.AddFiniteBaseHelix(axis7, ApiConstant("FeaturePropertyConstants", "igStart"), 1, array264, ApiConstant("FeaturePropertyConstants", "igLeft"), 0.02, 0.005, 4, ApiConstant("FeaturePropertyConstants", "igRight"))
12319: stepName = "helpers.CheckFeature"
12320: CheckFeature(doc, model, volume9, "add", "doc.Models.AddFiniteBaseHelix", True)
            Case "X11a"
12322: stepName = "helpers.BasePlane"
12323: plane1 = BasePlane(doc, "XY")
12324: stepName = "doc.ProfileSets.Add"
12325: ps2 = doc.ProfileSets.Add()
12326: stepName = "ps2.Profiles.Add"
12327: profile3 = ps2.Profiles.Add(plane1)
12328: stepName = "profile3.Lines2d.AddBy2Points"
12329: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.0, 0.0, 0), Coordinate(profile3, -0.01, 0.0, 0.0, 1), Coordinate(profile3, 0.01, 0.0, 0.0, 0), Coordinate(profile3, 0.01, 0.0, 0.0, 1))
12330: stepName = "profile3.Dimensions.Constraint"
12331: profile3.Dimensions.Constraint = False
12332: stepName = "profile3.Dimensions.AddLength"
12333: dimension5 = profile3.Dimensions.AddLength(line4)
12334: stepName = "profile3.Arcs2d.AddByCenterStartEnd"
12335: arc6 = profile3.Arcs2d.AddByCenterStartEnd(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.01, 0.0, 0.0, 0), Coordinate(profile3, 0.01, 0.0, 0.0, 1), Coordinate(profile3, -0.01, 0.0, 0.0, 0), Coordinate(profile3, -0.01, 0.0, 0.0, 1))
12336: stepName = "profile3.Dimensions.Constraint"
12337: profile3.Dimensions.Constraint = False
12338: stepName = "profile3.Dimensions.AddCircularDiameter"
12339: dimension7 = profile3.Dimensions.AddCircularDiameter(arc6)
12340: stepName = "profile3.Relations2d.AddKeypoint"
12341: profile3.Relations2d.AddKeypoint(line4, 1, arc6, 1)
12342: stepName = "profile3.Relations2d.AddFix"
12343: profile3.Relations2d.AddFix(line4)
12344: stepName = "profile3.End"
12345: validation8 = profile3.[End](12)
12346: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
12347: stepName = "profile3.Visible"
12348: profile3.Visible = False
12349: stepName = "helpers.BodyVolume"
12350: volume9 = BodyVolume(doc)
12351: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
12352: array265 = TypedArray("Profile", New Object() {profile3})
12353: model = doc.Models.AddFiniteExtrudedProtrusion(1, array265, PlaneSide(plane1, 2, 2), 0.03)
12354: stepName = "helpers.CheckFeature"
12355: CheckFeature(doc, model, volume9, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
12356: stepName = "model.ExtrudedProtrusions.Item"
12357: feature10 = model.ExtrudedProtrusions.Item(1)
12358: stepName = "helpers.BasePlane"
12359: plane11 = BasePlane(doc, "XZ")
12360: stepName = "doc.RefPlanes.AddParallelByDistance"
12361: plane12 = doc.RefPlanes.AddParallelByDistance(plane11, 0.03, PlaneSide(plane11, 1, 2))
12362: stepName = "doc.ProfileSets.Add"
12363: ps13 = doc.ProfileSets.Add()
12364: stepName = "ps13.Profiles.Add"
12365: profile14 = ps13.Profiles.Add(plane12)
12366: stepName = "profile14.Lines2d.AddBy2Points"
12367: line15 = profile14.Lines2d.AddBy2Points(Coordinate(profile14, -0.003, 0.03, 0.012, 0), Coordinate(profile14, -0.003, 0.03, 0.012, 1), Coordinate(profile14, 0.003, 0.03, 0.012, 0), Coordinate(profile14, 0.003, 0.03, 0.012, 1))
12368: stepName = "profile14.Lines2d.AddBy2Points"
12369: line16 = profile14.Lines2d.AddBy2Points(Coordinate(profile14, 0.003, 0.03, 0.012, 0), Coordinate(profile14, 0.003, 0.03, 0.012, 1), Coordinate(profile14, 0.003, 0.03, 0.018, 0), Coordinate(profile14, 0.003, 0.03, 0.018, 1))
12370: stepName = "profile14.Lines2d.AddBy2Points"
12371: line17 = profile14.Lines2d.AddBy2Points(Coordinate(profile14, 0.003, 0.03, 0.018, 0), Coordinate(profile14, 0.003, 0.03, 0.018, 1), Coordinate(profile14, -0.003, 0.03, 0.018, 0), Coordinate(profile14, -0.003, 0.03, 0.018, 1))
12372: stepName = "profile14.Lines2d.AddBy2Points"
12373: line18 = profile14.Lines2d.AddBy2Points(Coordinate(profile14, -0.003, 0.03, 0.018, 0), Coordinate(profile14, -0.003, 0.03, 0.018, 1), Coordinate(profile14, -0.003, 0.03, 0.012, 0), Coordinate(profile14, -0.003, 0.03, 0.012, 1))
12374: stepName = "profile14.Relations2d.AddKeypoint"
12375: profile14.Relations2d.AddKeypoint(line15, 1, line16, 0)
12376: stepName = "profile14.Relations2d.AddKeypoint"
12377: profile14.Relations2d.AddKeypoint(line16, 1, line17, 0)
12378: stepName = "profile14.Relations2d.AddKeypoint"
12379: profile14.Relations2d.AddKeypoint(line17, 1, line18, 0)
12380: stepName = "profile14.Relations2d.AddKeypoint"
12381: profile14.Relations2d.AddKeypoint(line18, 1, line15, 0)
12382: stepName = "profile14.Relations2d.AddFix"
12383: profile14.Relations2d.AddFix(line15)
12384: stepName = "profile14.Relations2d.AddFix"
12385: profile14.Relations2d.AddFix(line17)
12386: stepName = "profile14.Dimensions.Constraint"
12387: profile14.Dimensions.Constraint = False
12388: stepName = "profile14.Dimensions.AddLength"
12389: dimension19 = profile14.Dimensions.AddLength(line15)
12390: stepName = "profile14.Dimensions.AddLength"
12391: dimension20 = profile14.Dimensions.AddLength(line16)
12392: stepName = "profile14.End"
12393: validation21 = profile14.[End](12)
12394: If CInt(validation21) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation21))
12395: stepName = "profile14.Visible"
12396: profile14.Visible = False
12397: stepName = "helpers.FaceAt"
12398: face23 = FaceAt(model, 0.0, 0.01, 0.015, 0, 1, 0)
12399: stepName = "helpers.FromToFace"
12400: feature22 = FromToFace(model, "ExtrudedProtrusions", profile14, plane12, face23, PlaneSide(plane12, 1, 1))
            Case "X11b"
12402: stepName = "helpers.BasePlane"
12403: plane1 = BasePlane(doc, "XY")
12404: stepName = "doc.ProfileSets.Add"
12405: ps2 = doc.ProfileSets.Add()
12406: stepName = "ps2.Profiles.Add"
12407: profile3 = ps2.Profiles.Add(plane1)
12408: stepName = "profile3.Lines2d.AddBy2Points"
12409: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.0, 0.0, 0), Coordinate(profile3, -0.01, 0.0, 0.0, 1), Coordinate(profile3, 0.01, 0.0, 0.0, 0), Coordinate(profile3, 0.01, 0.0, 0.0, 1))
12410: stepName = "profile3.Dimensions.Constraint"
12411: profile3.Dimensions.Constraint = False
12412: stepName = "profile3.Dimensions.AddLength"
12413: dimension5 = profile3.Dimensions.AddLength(line4)
12414: stepName = "profile3.Arcs2d.AddByCenterStartEnd"
12415: arc6 = profile3.Arcs2d.AddByCenterStartEnd(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.01, 0.0, 0.0, 0), Coordinate(profile3, 0.01, 0.0, 0.0, 1), Coordinate(profile3, -0.01, 0.0, 0.0, 0), Coordinate(profile3, -0.01, 0.0, 0.0, 1))
12416: stepName = "profile3.Dimensions.Constraint"
12417: profile3.Dimensions.Constraint = False
12418: stepName = "profile3.Dimensions.AddCircularDiameter"
12419: dimension7 = profile3.Dimensions.AddCircularDiameter(arc6)
12420: stepName = "profile3.Relations2d.AddKeypoint"
12421: profile3.Relations2d.AddKeypoint(line4, 1, arc6, 1)
12422: stepName = "profile3.Relations2d.AddFix"
12423: profile3.Relations2d.AddFix(line4)
12424: stepName = "profile3.End"
12425: validation8 = profile3.[End](12)
12426: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
12427: stepName = "profile3.Visible"
12428: profile3.Visible = False
12429: stepName = "helpers.BodyVolume"
12430: volume9 = BodyVolume(doc)
12431: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
12432: array266 = TypedArray("Profile", New Object() {profile3})
12433: model = doc.Models.AddFiniteExtrudedProtrusion(1, array266, PlaneSide(plane1, 2, 2), 0.03)
12434: stepName = "helpers.CheckFeature"
12435: CheckFeature(doc, model, volume9, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
12436: stepName = "model.ExtrudedProtrusions.Item"
12437: feature10 = model.ExtrudedProtrusions.Item(1)
12438: stepName = "helpers.BasePlane"
12439: plane11 = BasePlane(doc, "XZ")
12440: stepName = "doc.RefPlanes.AddParallelByDistance"
12441: plane12 = doc.RefPlanes.AddParallelByDistance(plane11, 0.03, PlaneSide(plane11, 1, 2))
12442: stepName = "doc.ProfileSets.Add"
12443: ps13 = doc.ProfileSets.Add()
12444: stepName = "ps13.Profiles.Add"
12445: profile14 = ps13.Profiles.Add(plane12)
12446: stepName = "profile14.Lines2d.AddBy2Points"
12447: line15 = profile14.Lines2d.AddBy2Points(Coordinate(profile14, -0.003, 0.03, 0.012, 0), Coordinate(profile14, -0.003, 0.03, 0.012, 1), Coordinate(profile14, 0.003, 0.03, 0.012, 0), Coordinate(profile14, 0.003, 0.03, 0.012, 1))
12448: stepName = "profile14.Lines2d.AddBy2Points"
12449: line16 = profile14.Lines2d.AddBy2Points(Coordinate(profile14, 0.003, 0.03, 0.012, 0), Coordinate(profile14, 0.003, 0.03, 0.012, 1), Coordinate(profile14, 0.003, 0.03, 0.018, 0), Coordinate(profile14, 0.003, 0.03, 0.018, 1))
12450: stepName = "profile14.Lines2d.AddBy2Points"
12451: line17 = profile14.Lines2d.AddBy2Points(Coordinate(profile14, 0.003, 0.03, 0.018, 0), Coordinate(profile14, 0.003, 0.03, 0.018, 1), Coordinate(profile14, -0.003, 0.03, 0.018, 0), Coordinate(profile14, -0.003, 0.03, 0.018, 1))
12452: stepName = "profile14.Lines2d.AddBy2Points"
12453: line18 = profile14.Lines2d.AddBy2Points(Coordinate(profile14, -0.003, 0.03, 0.018, 0), Coordinate(profile14, -0.003, 0.03, 0.018, 1), Coordinate(profile14, -0.003, 0.03, 0.012, 0), Coordinate(profile14, -0.003, 0.03, 0.012, 1))
12454: stepName = "profile14.Relations2d.AddKeypoint"
12455: profile14.Relations2d.AddKeypoint(line15, 1, line16, 0)
12456: stepName = "profile14.Relations2d.AddKeypoint"
12457: profile14.Relations2d.AddKeypoint(line16, 1, line17, 0)
12458: stepName = "profile14.Relations2d.AddKeypoint"
12459: profile14.Relations2d.AddKeypoint(line17, 1, line18, 0)
12460: stepName = "profile14.Relations2d.AddKeypoint"
12461: profile14.Relations2d.AddKeypoint(line18, 1, line15, 0)
12462: stepName = "profile14.Relations2d.AddFix"
12463: profile14.Relations2d.AddFix(line15)
12464: stepName = "profile14.Relations2d.AddFix"
12465: profile14.Relations2d.AddFix(line17)
12466: stepName = "profile14.Dimensions.Constraint"
12467: profile14.Dimensions.Constraint = False
12468: stepName = "profile14.Dimensions.AddLength"
12469: dimension19 = profile14.Dimensions.AddLength(line15)
12470: stepName = "profile14.Dimensions.AddLength"
12471: dimension20 = profile14.Dimensions.AddLength(line16)
12472: stepName = "profile14.End"
12473: validation21 = profile14.[End](12)
12474: If CInt(validation21) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation21))
12475: stepName = "profile14.Visible"
12476: profile14.Visible = False
12477: stepName = "helpers.FaceAt"
12478: face23 = FaceAt(model, 0.0, 0.0, 0.015, 0, -1, 0)
12479: stepName = "helpers.FromToFace"
12480: feature22 = FromToFace(model, "ExtrudedProtrusions", profile14, plane12, face23, PlaneSide(plane12, 1, 1))
            Case "X12a"
12482: stepName = "helpers.BasePlane"
12483: plane1 = BasePlane(doc, "XY")
12484: stepName = "doc.ProfileSets.Add"
12485: ps2 = doc.ProfileSets.Add()
12486: stepName = "ps2.Profiles.Add"
12487: profile3 = ps2.Profiles.Add(plane1)
12488: stepName = "profile3.Lines2d.AddBy2Points"
12489: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.03, -0.02, 0.0, 0), Coordinate(profile3, -0.03, -0.02, 0.0, 1), Coordinate(profile3, 0.03, -0.02, 0.0, 0), Coordinate(profile3, 0.03, -0.02, 0.0, 1))
12490: stepName = "profile3.Lines2d.AddBy2Points"
12491: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, -0.02, 0.0, 0), Coordinate(profile3, 0.03, -0.02, 0.0, 1), Coordinate(profile3, 0.03, 0.02, 0.0, 0), Coordinate(profile3, 0.03, 0.02, 0.0, 1))
12492: stepName = "profile3.Lines2d.AddBy2Points"
12493: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.02, 0.0, 0), Coordinate(profile3, 0.03, 0.02, 0.0, 1), Coordinate(profile3, -0.03, 0.02, 0.0, 0), Coordinate(profile3, -0.03, 0.02, 0.0, 1))
12494: stepName = "profile3.Lines2d.AddBy2Points"
12495: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.03, 0.02, 0.0, 0), Coordinate(profile3, -0.03, 0.02, 0.0, 1), Coordinate(profile3, -0.03, -0.02, 0.0, 0), Coordinate(profile3, -0.03, -0.02, 0.0, 1))
12496: stepName = "profile3.Relations2d.AddKeypoint"
12497: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
12498: stepName = "profile3.Relations2d.AddKeypoint"
12499: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
12500: stepName = "profile3.Relations2d.AddKeypoint"
12501: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
12502: stepName = "profile3.Relations2d.AddKeypoint"
12503: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
12504: stepName = "profile3.Relations2d.AddFix"
12505: profile3.Relations2d.AddFix(line4)
12506: stepName = "profile3.Relations2d.AddFix"
12507: profile3.Relations2d.AddFix(line6)
12508: stepName = "profile3.Dimensions.Constraint"
12509: profile3.Dimensions.Constraint = False
12510: stepName = "profile3.Dimensions.AddLength"
12511: dimension8 = profile3.Dimensions.AddLength(line4)
12512: stepName = "profile3.Dimensions.AddLength"
12513: dimension9 = profile3.Dimensions.AddLength(line5)
12514: stepName = "profile3.End"
12515: validation10 = profile3.[End](12)
12516: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
12517: stepName = "profile3.Visible"
12518: profile3.Visible = False
12519: stepName = "helpers.BodyVolume"
12520: volume11 = BodyVolume(doc)
12521: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
12522: array267 = TypedArray("Profile", New Object() {profile3})
12523: model = doc.Models.AddFiniteExtrudedProtrusion(1, array267, PlaneSide(plane1, 2, 2), 0.005)
12524: stepName = "helpers.CheckFeature"
12525: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
12526: stepName = "model.ExtrudedProtrusions.Item"
12527: feature12 = model.ExtrudedProtrusions.Item(1)
12528: stepName = "helpers.FaceAt"
12529: face13 = FaceAt(model, 0.0, 0.0, 0.005, 0, 0, 1)
12530: stepName = "doc.RefPlanes.AddParallelByDistance"
12531: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
12532: stepName = "doc.ProfileSets.Add"
12533: ps15 = doc.ProfileSets.Add()
12534: stepName = "ps15.Profiles.Add"
12535: profile16 = ps15.Profiles.Add(plane14)
12536: stepName = "profile16.Holes2d.Add"
12537: point17 = profile16.Holes2d.Add(Coordinate(profile16, 0.0, 0.0, 0.005, 0), Coordinate(profile16, 0.0, 0.0, 0.005, 1))
12538: stepName = "profile16.End"
12539: validation18 = profile16.[End](1)
12540: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
12541: stepName = "profile16.Visible"
12542: profile16.Visible = False
12543: stepName = "doc.HoleDataCollection.Add"
12544: holedata19 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.004, 0.0, 0.0, 0.0, 0.0, 0)
12545: stepName = "helpers.BodyVolume"
12546: volume21 = BodyVolume(doc)
12547: stepName = "model.Holes.AddThroughAll"
12548: hole20 = model.Holes.AddThroughAll(profile16, 1, holedata19)
12549: stepName = "helpers.CheckFeature"
12550: CheckFeature(doc, hole20, volume21, "change", "model.Holes.AddThroughAll", False)
12551: stepName = "helpers.BasePlane"
12552: plane22 = BasePlane(doc, "XY")
12553: stepName = "helpers.BodyVolume"
12554: volume24 = BodyVolume(doc)
12555: stepName = "model.Patterns.AddByRectangular"
12556: array268 = TypedArray("Hole", New Object() {hole20})
12557: pattern23 = model.Patterns.AddByRectangular(1, array268, plane22, 3, 2, 0.01, 0.01, 0, ApiConstant("PatternOffsetTypeConstants", "sePatternFixedOffset"), 0)
12558: stepName = "helpers.CheckFeature"
12559: CheckFeature(doc, pattern23, volume24, "change", "model.Patterns.AddByRectangular", False)
            Case "X12b"
12561: stepName = "helpers.BasePlane"
12562: plane1 = BasePlane(doc, "XY")
12563: stepName = "doc.ProfileSets.Add"
12564: ps2 = doc.ProfileSets.Add()
12565: stepName = "ps2.Profiles.Add"
12566: profile3 = ps2.Profiles.Add(plane1)
12567: stepName = "profile3.Lines2d.AddBy2Points"
12568: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.03, -0.02, 0.0, 0), Coordinate(profile3, -0.03, -0.02, 0.0, 1), Coordinate(profile3, 0.03, -0.02, 0.0, 0), Coordinate(profile3, 0.03, -0.02, 0.0, 1))
12569: stepName = "profile3.Lines2d.AddBy2Points"
12570: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, -0.02, 0.0, 0), Coordinate(profile3, 0.03, -0.02, 0.0, 1), Coordinate(profile3, 0.03, 0.02, 0.0, 0), Coordinate(profile3, 0.03, 0.02, 0.0, 1))
12571: stepName = "profile3.Lines2d.AddBy2Points"
12572: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.02, 0.0, 0), Coordinate(profile3, 0.03, 0.02, 0.0, 1), Coordinate(profile3, -0.03, 0.02, 0.0, 0), Coordinate(profile3, -0.03, 0.02, 0.0, 1))
12573: stepName = "profile3.Lines2d.AddBy2Points"
12574: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.03, 0.02, 0.0, 0), Coordinate(profile3, -0.03, 0.02, 0.0, 1), Coordinate(profile3, -0.03, -0.02, 0.0, 0), Coordinate(profile3, -0.03, -0.02, 0.0, 1))
12575: stepName = "profile3.Relations2d.AddKeypoint"
12576: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
12577: stepName = "profile3.Relations2d.AddKeypoint"
12578: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
12579: stepName = "profile3.Relations2d.AddKeypoint"
12580: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
12581: stepName = "profile3.Relations2d.AddKeypoint"
12582: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
12583: stepName = "profile3.Relations2d.AddFix"
12584: profile3.Relations2d.AddFix(line4)
12585: stepName = "profile3.Relations2d.AddFix"
12586: profile3.Relations2d.AddFix(line6)
12587: stepName = "profile3.Dimensions.Constraint"
12588: profile3.Dimensions.Constraint = False
12589: stepName = "profile3.Dimensions.AddLength"
12590: dimension8 = profile3.Dimensions.AddLength(line4)
12591: stepName = "profile3.Dimensions.AddLength"
12592: dimension9 = profile3.Dimensions.AddLength(line5)
12593: stepName = "profile3.End"
12594: validation10 = profile3.[End](12)
12595: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
12596: stepName = "profile3.Visible"
12597: profile3.Visible = False
12598: stepName = "helpers.BodyVolume"
12599: volume11 = BodyVolume(doc)
12600: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
12601: array269 = TypedArray("Profile", New Object() {profile3})
12602: model = doc.Models.AddFiniteExtrudedProtrusion(1, array269, PlaneSide(plane1, 2, 2), 0.005)
12603: stepName = "helpers.CheckFeature"
12604: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
12605: stepName = "model.ExtrudedProtrusions.Item"
12606: feature12 = model.ExtrudedProtrusions.Item(1)
12607: stepName = "helpers.FaceAt"
12608: face13 = FaceAt(model, 0.0, 0.0, 0.005, 0, 0, 1)
12609: stepName = "doc.RefPlanes.AddParallelByDistance"
12610: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
12611: stepName = "doc.ProfileSets.Add"
12612: ps15 = doc.ProfileSets.Add()
12613: stepName = "ps15.Profiles.Add"
12614: profile16 = ps15.Profiles.Add(plane14)
12615: stepName = "profile16.Holes2d.Add"
12616: point17 = profile16.Holes2d.Add(Coordinate(profile16, 0.0, 0.0, 0.005, 0), Coordinate(profile16, 0.0, 0.0, 0.005, 1))
12617: stepName = "profile16.End"
12618: validation18 = profile16.[End](1)
12619: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
12620: stepName = "profile16.Visible"
12621: profile16.Visible = False
12622: stepName = "doc.HoleDataCollection.Add"
12623: holedata19 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.004, 0.0, 0.0, 0.0, 0.0, 0)
12624: stepName = "helpers.BodyVolume"
12625: volume21 = BodyVolume(doc)
12626: stepName = "model.Holes.AddThroughAll"
12627: hole20 = model.Holes.AddThroughAll(profile16, 1, holedata19)
12628: stepName = "helpers.CheckFeature"
12629: CheckFeature(doc, hole20, volume21, "change", "model.Holes.AddThroughAll", False)
12630: stepName = "helpers.BasePlane"
12631: plane22 = BasePlane(doc, "XY")
12632: stepName = "helpers.BodyVolume"
12633: volume24 = BodyVolume(doc)
12634: stepName = "model.Patterns.AddByRectangular"
12635: array270 = TypedArray("Hole", New Object() {hole20})
12636: pattern23 = model.Patterns.AddByRectangular(1, array270, plane22, 3, 2, 0.01, 0.01, 0, ApiConstant("PatternOffsetTypeConstants", "sePatternFixedOffset"), 5)
12637: stepName = "helpers.CheckFeature"
12638: CheckFeature(doc, pattern23, volume24, "change", "model.Patterns.AddByRectangular", False)
12639: stepName = "helpers.CheckHolePattern"
12640: CheckHolePattern(model, 0.004, -0.02, 0.0, 0.0, 0.01)
            Case "X12c"
12642: stepName = "helpers.BasePlane"
12643: plane1 = BasePlane(doc, "XY")
12644: stepName = "doc.ProfileSets.Add"
12645: ps2 = doc.ProfileSets.Add()
12646: stepName = "ps2.Profiles.Add"
12647: profile3 = ps2.Profiles.Add(plane1)
12648: stepName = "profile3.Lines2d.AddBy2Points"
12649: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.03, -0.02, 0.0, 0), Coordinate(profile3, -0.03, -0.02, 0.0, 1), Coordinate(profile3, 0.03, -0.02, 0.0, 0), Coordinate(profile3, 0.03, -0.02, 0.0, 1))
12650: stepName = "profile3.Lines2d.AddBy2Points"
12651: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, -0.02, 0.0, 0), Coordinate(profile3, 0.03, -0.02, 0.0, 1), Coordinate(profile3, 0.03, 0.02, 0.0, 0), Coordinate(profile3, 0.03, 0.02, 0.0, 1))
12652: stepName = "profile3.Lines2d.AddBy2Points"
12653: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.02, 0.0, 0), Coordinate(profile3, 0.03, 0.02, 0.0, 1), Coordinate(profile3, -0.03, 0.02, 0.0, 0), Coordinate(profile3, -0.03, 0.02, 0.0, 1))
12654: stepName = "profile3.Lines2d.AddBy2Points"
12655: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.03, 0.02, 0.0, 0), Coordinate(profile3, -0.03, 0.02, 0.0, 1), Coordinate(profile3, -0.03, -0.02, 0.0, 0), Coordinate(profile3, -0.03, -0.02, 0.0, 1))
12656: stepName = "profile3.Relations2d.AddKeypoint"
12657: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
12658: stepName = "profile3.Relations2d.AddKeypoint"
12659: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
12660: stepName = "profile3.Relations2d.AddKeypoint"
12661: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
12662: stepName = "profile3.Relations2d.AddKeypoint"
12663: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
12664: stepName = "profile3.Relations2d.AddFix"
12665: profile3.Relations2d.AddFix(line4)
12666: stepName = "profile3.Relations2d.AddFix"
12667: profile3.Relations2d.AddFix(line6)
12668: stepName = "profile3.Dimensions.Constraint"
12669: profile3.Dimensions.Constraint = False
12670: stepName = "profile3.Dimensions.AddLength"
12671: dimension8 = profile3.Dimensions.AddLength(line4)
12672: stepName = "profile3.Dimensions.AddLength"
12673: dimension9 = profile3.Dimensions.AddLength(line5)
12674: stepName = "profile3.End"
12675: validation10 = profile3.[End](12)
12676: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
12677: stepName = "profile3.Visible"
12678: profile3.Visible = False
12679: stepName = "helpers.BodyVolume"
12680: volume11 = BodyVolume(doc)
12681: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
12682: array271 = TypedArray("Profile", New Object() {profile3})
12683: model = doc.Models.AddFiniteExtrudedProtrusion(1, array271, PlaneSide(plane1, 2, 2), 0.005)
12684: stepName = "helpers.CheckFeature"
12685: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
12686: stepName = "model.ExtrudedProtrusions.Item"
12687: feature12 = model.ExtrudedProtrusions.Item(1)
12688: stepName = "helpers.FaceAt"
12689: face13 = FaceAt(model, 0.0, 0.0, 0.005, 0, 0, 1)
12690: stepName = "doc.RefPlanes.AddParallelByDistance"
12691: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
12692: stepName = "doc.ProfileSets.Add"
12693: ps15 = doc.ProfileSets.Add()
12694: stepName = "ps15.Profiles.Add"
12695: profile16 = ps15.Profiles.Add(plane14)
12696: stepName = "profile16.Holes2d.Add"
12697: point17 = profile16.Holes2d.Add(Coordinate(profile16, 0.0, 0.0, 0.005, 0), Coordinate(profile16, 0.0, 0.0, 0.005, 1))
12698: stepName = "profile16.End"
12699: validation18 = profile16.[End](1)
12700: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
12701: stepName = "profile16.Visible"
12702: profile16.Visible = False
12703: stepName = "doc.HoleDataCollection.Add"
12704: holedata19 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.004, 0.0, 0.0, 0.0, 0.0, 0)
12705: stepName = "helpers.BodyVolume"
12706: volume21 = BodyVolume(doc)
12707: stepName = "model.Holes.AddThroughAll"
12708: hole20 = model.Holes.AddThroughAll(profile16, 1, holedata19)
12709: stepName = "helpers.CheckFeature"
12710: CheckFeature(doc, hole20, volume21, "change", "model.Holes.AddThroughAll", False)
12711: stepName = "helpers.BasePlane"
12712: plane22 = BasePlane(doc, "XY")
12713: stepName = "helpers.BodyVolume"
12714: volume24 = BodyVolume(doc)
12715: stepName = "model.Patterns.AddByRectangular"
12716: array272 = TypedArray("Hole", New Object() {hole20})
12717: pattern23 = model.Patterns.AddByRectangular(1, array272, plane22, 3, 2, 0.01, 0.01, 0, ApiConstant("PatternOffsetTypeConstants", "sePatternFixedOffset"), 2)
12718: stepName = "helpers.CheckFeature"
12719: CheckFeature(doc, pattern23, volume24, "change", "model.Patterns.AddByRectangular", False)
12720: stepName = "helpers.CheckHolePattern"
12721: CheckHolePattern(model, 0.004, 0.0, 0.02, -0.01, 0.0)
            Case "X13a"
12723: stepName = "helpers.BasePlane"
12724: plane1 = BasePlane(doc, "XZ")
12725: stepName = "doc.ProfileSets.Add"
12726: ps2 = doc.ProfileSets.Add()
12727: stepName = "ps2.Profiles.Add"
12728: profile3 = ps2.Profiles.Add(plane1)
12729: stepName = "profile3.Lines2d.AddBy2Points"
12730: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1))
12731: stepName = "profile3.Lines2d.AddBy2Points"
12732: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.04, 0), Coordinate(profile3, 0.03, 0.0, 0.04, 1))
12733: stepName = "profile3.Lines2d.AddBy2Points"
12734: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.0, 0.04, 0), Coordinate(profile3, 0.03, 0.0, 0.04, 1), Coordinate(profile3, 0.02, 0.0, 0.04, 0), Coordinate(profile3, 0.02, 0.0, 0.04, 1))
12735: stepName = "profile3.Lines2d.AddBy2Points"
12736: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.0, 0.04, 0), Coordinate(profile3, 0.02, 0.0, 0.04, 1), Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1))
12737: stepName = "profile3.Relations2d.AddKeypoint"
12738: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
12739: stepName = "profile3.Relations2d.AddKeypoint"
12740: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
12741: stepName = "profile3.Relations2d.AddKeypoint"
12742: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
12743: stepName = "profile3.Relations2d.AddKeypoint"
12744: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
12745: stepName = "profile3.Relations2d.AddFix"
12746: profile3.Relations2d.AddFix(line4)
12747: stepName = "profile3.Relations2d.AddFix"
12748: profile3.Relations2d.AddFix(line6)
12749: stepName = "profile3.Dimensions.Constraint"
12750: profile3.Dimensions.Constraint = False
12751: stepName = "profile3.Dimensions.AddLength"
12752: dimension8 = profile3.Dimensions.AddLength(line4)
12753: stepName = "profile3.Dimensions.AddLength"
12754: dimension9 = profile3.Dimensions.AddLength(line5)
12755: stepName = "profile3.End"
12756: validation10 = profile3.[End](12)
12757: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
12758: stepName = "profile3.Visible"
12759: profile3.Visible = False
12760: stepName = "profile3.Lines2d.AddBy2Points"
12761: axisline11 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.1, 0), Coordinate(profile3, 0.0, 0.0, 0.1, 1))
12762: stepName = "profile3.SetAxisOfRevolution"
12763: axis12 = profile3.SetAxisOfRevolution(axisline11)
12764: stepName = "helpers.BodyVolume"
12765: volume13 = BodyVolume(doc)
12766: stepName = "doc.Models.AddFiniteRevolvedProtrusion"
12767: array273 = TypedArray("Profile", New Object() {profile3})
12768: model = doc.Models.AddFiniteRevolvedProtrusion(1, array273, axis12, 2, 4.71238898038469)
12769: stepName = "helpers.CheckFeature"
12770: CheckFeature(doc, model, volume13, "add", "doc.Models.AddFiniteRevolvedProtrusion", True)
12771: stepName = "model.RevolvedProtrusions.Item"
12772: feature14 = model.RevolvedProtrusions.Item(1)
            Case "X13b"
12774: stepName = "helpers.BasePlane"
12775: plane1 = BasePlane(doc, "XZ")
12776: stepName = "doc.ProfileSets.Add"
12777: ps2 = doc.ProfileSets.Add()
12778: stepName = "ps2.Profiles.Add"
12779: profile3 = ps2.Profiles.Add(plane1)
12780: stepName = "profile3.Lines2d.AddBy2Points"
12781: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1))
12782: stepName = "profile3.Lines2d.AddBy2Points"
12783: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.04, 0), Coordinate(profile3, 0.03, 0.0, 0.04, 1))
12784: stepName = "profile3.Lines2d.AddBy2Points"
12785: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.0, 0.04, 0), Coordinate(profile3, 0.03, 0.0, 0.04, 1), Coordinate(profile3, 0.02, 0.0, 0.04, 0), Coordinate(profile3, 0.02, 0.0, 0.04, 1))
12786: stepName = "profile3.Lines2d.AddBy2Points"
12787: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.0, 0.04, 0), Coordinate(profile3, 0.02, 0.0, 0.04, 1), Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1))
12788: stepName = "profile3.Relations2d.AddKeypoint"
12789: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
12790: stepName = "profile3.Relations2d.AddKeypoint"
12791: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
12792: stepName = "profile3.Relations2d.AddKeypoint"
12793: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
12794: stepName = "profile3.Relations2d.AddKeypoint"
12795: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
12796: stepName = "profile3.Relations2d.AddFix"
12797: profile3.Relations2d.AddFix(line4)
12798: stepName = "profile3.Relations2d.AddFix"
12799: profile3.Relations2d.AddFix(line6)
12800: stepName = "profile3.Dimensions.Constraint"
12801: profile3.Dimensions.Constraint = False
12802: stepName = "profile3.Dimensions.AddLength"
12803: dimension8 = profile3.Dimensions.AddLength(line4)
12804: stepName = "profile3.Dimensions.AddLength"
12805: dimension9 = profile3.Dimensions.AddLength(line5)
12806: stepName = "profile3.End"
12807: validation10 = profile3.[End](12)
12808: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
12809: stepName = "profile3.Visible"
12810: profile3.Visible = False
12811: stepName = "profile3.Lines2d.AddBy2Points"
12812: axisline11 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.1, 0), Coordinate(profile3, 0.0, 0.0, 0.1, 1))
12813: stepName = "profile3.SetAxisOfRevolution"
12814: axis12 = profile3.SetAxisOfRevolution(axisline11)
12815: stepName = "helpers.BodyVolume"
12816: volume13 = BodyVolume(doc)
12817: stepName = "doc.Models.AddFiniteRevolvedProtrusion"
12818: array274 = TypedArray("Profile", New Object() {profile3})
12819: model = doc.Models.AddFiniteRevolvedProtrusion(1, array274, axis12, 1, 4.71238898038469)
12820: stepName = "helpers.CheckFeature"
12821: CheckFeature(doc, model, volume13, "add", "doc.Models.AddFiniteRevolvedProtrusion", True)
12822: stepName = "model.RevolvedProtrusions.Item"
12823: feature14 = model.RevolvedProtrusions.Item(1)
            Case "X14a"
12825: stepName = "helpers.BasePlane"
12826: plane1 = BasePlane(doc, "XY")
12827: stepName = "doc.ProfileSets.Add"
12828: ps2 = doc.ProfileSets.Add()
12829: stepName = "ps2.Profiles.Add"
12830: profile3 = ps2.Profiles.Add(plane1)
12831: stepName = "profile3.Lines2d.AddBy2Points"
12832: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
12833: stepName = "profile3.Lines2d.AddBy2Points"
12834: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
12835: stepName = "profile3.Lines2d.AddBy2Points"
12836: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
12837: stepName = "profile3.Lines2d.AddBy2Points"
12838: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
12839: stepName = "profile3.Relations2d.AddKeypoint"
12840: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
12841: stepName = "profile3.Relations2d.AddKeypoint"
12842: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
12843: stepName = "profile3.Relations2d.AddKeypoint"
12844: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
12845: stepName = "profile3.Relations2d.AddKeypoint"
12846: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
12847: stepName = "profile3.Relations2d.AddFix"
12848: profile3.Relations2d.AddFix(line4)
12849: stepName = "profile3.Relations2d.AddFix"
12850: profile3.Relations2d.AddFix(line6)
12851: stepName = "profile3.Dimensions.Constraint"
12852: profile3.Dimensions.Constraint = False
12853: stepName = "profile3.Dimensions.AddLength"
12854: dimension8 = profile3.Dimensions.AddLength(line4)
12855: stepName = "profile3.Dimensions.AddLength"
12856: dimension9 = profile3.Dimensions.AddLength(line5)
12857: stepName = "profile3.End"
12858: validation10 = profile3.[End](12)
12859: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
12860: stepName = "profile3.Visible"
12861: profile3.Visible = False
12862: stepName = "helpers.BodyVolume"
12863: volume11 = BodyVolume(doc)
12864: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
12865: array275 = TypedArray("Profile", New Object() {profile3})
12866: model = doc.Models.AddFiniteExtrudedProtrusion(1, array275, PlaneSide(plane1, 2, 2), 0.01)
12867: stepName = "helpers.CheckFeature"
12868: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
12869: stepName = "model.ExtrudedProtrusions.Item"
12870: feature12 = model.ExtrudedProtrusions.Item(1)
12871: stepName = "helpers.FaceAt"
12872: face13 = FaceAt(model, 0.0, 0.015, 0.005, 0, 1, 0)
12873: stepName = "doc.RefPlanes.AddParallelByDistance"
12874: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
12875: stepName = "doc.ProfileSets.Add"
12876: ps15 = doc.ProfileSets.Add()
12877: stepName = "ps15.Profiles.Add"
12878: profile16 = ps15.Profiles.Add(plane14)
12879: stepName = "profile16.Lines2d.AddBy2Points"
12880: line17 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, -0.0025, 0.015, 0.0025, 0), Coordinate(profile16, -0.0025, 0.015, 0.0025, 1), Coordinate(profile16, 0.0025, 0.015, 0.0025, 0), Coordinate(profile16, 0.0025, 0.015, 0.0025, 1))
12881: stepName = "profile16.Lines2d.AddBy2Points"
12882: line18 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, 0.0025, 0.015, 0.0025, 0), Coordinate(profile16, 0.0025, 0.015, 0.0025, 1), Coordinate(profile16, 0.0025, 0.015, 0.0075, 0), Coordinate(profile16, 0.0025, 0.015, 0.0075, 1))
12883: stepName = "profile16.Lines2d.AddBy2Points"
12884: line19 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, 0.0025, 0.015, 0.0075, 0), Coordinate(profile16, 0.0025, 0.015, 0.0075, 1), Coordinate(profile16, -0.0025, 0.015, 0.0075, 0), Coordinate(profile16, -0.0025, 0.015, 0.0075, 1))
12885: stepName = "profile16.Lines2d.AddBy2Points"
12886: line20 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, -0.0025, 0.015, 0.0075, 0), Coordinate(profile16, -0.0025, 0.015, 0.0075, 1), Coordinate(profile16, -0.0025, 0.015, 0.0025, 0), Coordinate(profile16, -0.0025, 0.015, 0.0025, 1))
12887: stepName = "profile16.Relations2d.AddKeypoint"
12888: profile16.Relations2d.AddKeypoint(line17, 1, line18, 0)
12889: stepName = "profile16.Relations2d.AddKeypoint"
12890: profile16.Relations2d.AddKeypoint(line18, 1, line19, 0)
12891: stepName = "profile16.Relations2d.AddKeypoint"
12892: profile16.Relations2d.AddKeypoint(line19, 1, line20, 0)
12893: stepName = "profile16.Relations2d.AddKeypoint"
12894: profile16.Relations2d.AddKeypoint(line20, 1, line17, 0)
12895: stepName = "profile16.Relations2d.AddFix"
12896: profile16.Relations2d.AddFix(line17)
12897: stepName = "profile16.Relations2d.AddFix"
12898: profile16.Relations2d.AddFix(line19)
12899: stepName = "profile16.Dimensions.Constraint"
12900: profile16.Dimensions.Constraint = False
12901: stepName = "profile16.Dimensions.AddLength"
12902: dimension21 = profile16.Dimensions.AddLength(line17)
12903: stepName = "profile16.Dimensions.AddLength"
12904: dimension22 = profile16.Dimensions.AddLength(line18)
12905: stepName = "profile16.End"
12906: validation23 = profile16.[End](1)
12907: If CInt(validation23) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation23))
12908: stepName = "profile16.Visible"
12909: profile16.Visible = False
12910: stepName = "helpers.BodyVolume"
12911: volume25 = BodyVolume(doc)
12912: stepName = "model.ExtrudedProtrusions.AddFinite"
12913: feature24 = model.ExtrudedProtrusions.AddFinite(profile16, 1, PlaneSide(plane14, 1, 2), 0.005)
12914: stepName = "helpers.CheckFeature"
12915: CheckFeature(doc, feature24, volume25, "add", "model.ExtrudedProtrusions.AddFinite", False)
12916: stepName = "helpers.EdgeAt"
12917: edge26 = EdgeAt(model, -0.0025, 0.0175, 0.0025, 1)
12918: stepName = "helpers.EdgeAt"
12919: edge27 = EdgeAt(model, -0.0025, 0.0175, 0.0075, 1)
12920: stepName = "helpers.EdgeAt"
12921: edge28 = EdgeAt(model, 0.0025, 0.0175, 0.0025, 1)
12922: stepName = "helpers.EdgeAt"
12923: edge29 = EdgeAt(model, 0.0025, 0.0175, 0.0075, 1)
12924: stepName = "helpers.BodyVolume"
12925: volume31 = BodyVolume(doc)
12926: stepName = "model.Rounds.Add"
12927: array276 = TypedArray("Edge", New Object() {edge26, edge27, edge28, edge29})
12928: array277 = TypedArray("Double", New Object() {0.001, 0.001, 0.001, 0.001})
12929: round30 = model.Rounds.Add(4, array276, array277)
12930: stepName = "helpers.CheckFeature"
12931: CheckFeature(doc, round30, volume31, "change", "model.Rounds.Add", False)
12932: stepName = "helpers.BasePlane"
12933: plane32 = BasePlane(doc, "XZ")
12934: stepName = "helpers.BodyVolume"
12935: volume34 = BodyVolume(doc)
12936: stepName = "model.MirrorCopies.Add"
12937: array278 = TypedArray("Object", New Object() {feature24, round30})
12938: mirror33 = model.MirrorCopies.Add(plane32, 2, array278)
12939: stepName = "helpers.CheckFeature"
12940: CheckFeature(doc, mirror33, volume34, "change", "model.MirrorCopies.Add", False)
            Case "X14b"
12942: stepName = "helpers.BasePlane"
12943: plane1 = BasePlane(doc, "XY")
12944: stepName = "doc.ProfileSets.Add"
12945: ps2 = doc.ProfileSets.Add()
12946: stepName = "ps2.Profiles.Add"
12947: profile3 = ps2.Profiles.Add(plane1)
12948: stepName = "profile3.Lines2d.AddBy2Points"
12949: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
12950: stepName = "profile3.Lines2d.AddBy2Points"
12951: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
12952: stepName = "profile3.Lines2d.AddBy2Points"
12953: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
12954: stepName = "profile3.Lines2d.AddBy2Points"
12955: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
12956: stepName = "profile3.Relations2d.AddKeypoint"
12957: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
12958: stepName = "profile3.Relations2d.AddKeypoint"
12959: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
12960: stepName = "profile3.Relations2d.AddKeypoint"
12961: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
12962: stepName = "profile3.Relations2d.AddKeypoint"
12963: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
12964: stepName = "profile3.Relations2d.AddFix"
12965: profile3.Relations2d.AddFix(line4)
12966: stepName = "profile3.Relations2d.AddFix"
12967: profile3.Relations2d.AddFix(line6)
12968: stepName = "profile3.Dimensions.Constraint"
12969: profile3.Dimensions.Constraint = False
12970: stepName = "profile3.Dimensions.AddLength"
12971: dimension8 = profile3.Dimensions.AddLength(line4)
12972: stepName = "profile3.Dimensions.AddLength"
12973: dimension9 = profile3.Dimensions.AddLength(line5)
12974: stepName = "profile3.End"
12975: validation10 = profile3.[End](12)
12976: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
12977: stepName = "profile3.Visible"
12978: profile3.Visible = False
12979: stepName = "helpers.BodyVolume"
12980: volume11 = BodyVolume(doc)
12981: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
12982: array279 = TypedArray("Profile", New Object() {profile3})
12983: model = doc.Models.AddFiniteExtrudedProtrusion(1, array279, PlaneSide(plane1, 2, 2), 0.01)
12984: stepName = "helpers.CheckFeature"
12985: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
12986: stepName = "model.ExtrudedProtrusions.Item"
12987: feature12 = model.ExtrudedProtrusions.Item(1)
12988: stepName = "helpers.FaceAt"
12989: face13 = FaceAt(model, 0.0, 0.015, 0.005, 0, 1, 0)
12990: stepName = "doc.RefPlanes.AddParallelByDistance"
12991: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
12992: stepName = "doc.ProfileSets.Add"
12993: ps15 = doc.ProfileSets.Add()
12994: stepName = "ps15.Profiles.Add"
12995: profile16 = ps15.Profiles.Add(plane14)
12996: stepName = "profile16.Lines2d.AddBy2Points"
12997: line17 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, -0.0025, 0.015, 0.0025, 0), Coordinate(profile16, -0.0025, 0.015, 0.0025, 1), Coordinate(profile16, 0.0025, 0.015, 0.0025, 0), Coordinate(profile16, 0.0025, 0.015, 0.0025, 1))
12998: stepName = "profile16.Lines2d.AddBy2Points"
12999: line18 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, 0.0025, 0.015, 0.0025, 0), Coordinate(profile16, 0.0025, 0.015, 0.0025, 1), Coordinate(profile16, 0.0025, 0.015, 0.0075, 0), Coordinate(profile16, 0.0025, 0.015, 0.0075, 1))
13000: stepName = "profile16.Lines2d.AddBy2Points"
13001: line19 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, 0.0025, 0.015, 0.0075, 0), Coordinate(profile16, 0.0025, 0.015, 0.0075, 1), Coordinate(profile16, -0.0025, 0.015, 0.0075, 0), Coordinate(profile16, -0.0025, 0.015, 0.0075, 1))
13002: stepName = "profile16.Lines2d.AddBy2Points"
13003: line20 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, -0.0025, 0.015, 0.0075, 0), Coordinate(profile16, -0.0025, 0.015, 0.0075, 1), Coordinate(profile16, -0.0025, 0.015, 0.0025, 0), Coordinate(profile16, -0.0025, 0.015, 0.0025, 1))
13004: stepName = "profile16.Relations2d.AddKeypoint"
13005: profile16.Relations2d.AddKeypoint(line17, 1, line18, 0)
13006: stepName = "profile16.Relations2d.AddKeypoint"
13007: profile16.Relations2d.AddKeypoint(line18, 1, line19, 0)
13008: stepName = "profile16.Relations2d.AddKeypoint"
13009: profile16.Relations2d.AddKeypoint(line19, 1, line20, 0)
13010: stepName = "profile16.Relations2d.AddKeypoint"
13011: profile16.Relations2d.AddKeypoint(line20, 1, line17, 0)
13012: stepName = "profile16.Relations2d.AddFix"
13013: profile16.Relations2d.AddFix(line17)
13014: stepName = "profile16.Relations2d.AddFix"
13015: profile16.Relations2d.AddFix(line19)
13016: stepName = "profile16.Dimensions.Constraint"
13017: profile16.Dimensions.Constraint = False
13018: stepName = "profile16.Dimensions.AddLength"
13019: dimension21 = profile16.Dimensions.AddLength(line17)
13020: stepName = "profile16.Dimensions.AddLength"
13021: dimension22 = profile16.Dimensions.AddLength(line18)
13022: stepName = "profile16.End"
13023: validation23 = profile16.[End](1)
13024: If CInt(validation23) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation23))
13025: stepName = "profile16.Visible"
13026: profile16.Visible = False
13027: stepName = "helpers.BodyVolume"
13028: volume25 = BodyVolume(doc)
13029: stepName = "model.ExtrudedProtrusions.AddFinite"
13030: feature24 = model.ExtrudedProtrusions.AddFinite(profile16, 1, PlaneSide(plane14, 1, 2), 0.005)
13031: stepName = "helpers.CheckFeature"
13032: CheckFeature(doc, feature24, volume25, "add", "model.ExtrudedProtrusions.AddFinite", False)
13033: stepName = "helpers.EdgeAt"
13034: edge26 = EdgeAt(model, -0.0025, 0.0175, 0.0025, 1)
13035: stepName = "helpers.EdgeAt"
13036: edge27 = EdgeAt(model, -0.0025, 0.0175, 0.0075, 1)
13037: stepName = "helpers.EdgeAt"
13038: edge28 = EdgeAt(model, 0.0025, 0.0175, 0.0025, 1)
13039: stepName = "helpers.EdgeAt"
13040: edge29 = EdgeAt(model, 0.0025, 0.0175, 0.0075, 1)
13041: stepName = "helpers.BodyVolume"
13042: volume31 = BodyVolume(doc)
13043: stepName = "model.Rounds.Add"
13044: array280 = TypedArray("Edge", New Object() {edge26, edge27, edge28, edge29})
13045: array281 = TypedArray("Double", New Object() {0.001, 0.001, 0.001, 0.001})
13046: round30 = model.Rounds.Add(4, array280, array281)
13047: stepName = "helpers.CheckFeature"
13048: CheckFeature(doc, round30, volume31, "change", "model.Rounds.Add", False)
13049: stepName = "helpers.BasePlane"
13050: plane32 = BasePlane(doc, "XZ")
13051: stepName = "helpers.BodyVolume"
13052: volume34 = BodyVolume(doc)
13053: stepName = "model.MirrorCopies.Add"
13054: array282 = TypedArray("ExtrudedProtrusion", New Object() {feature24})
13055: mirror33 = model.MirrorCopies.Add(plane32, 1, array282)
13056: stepName = "helpers.CheckFeature"
13057: CheckFeature(doc, mirror33, volume34, "add", "model.MirrorCopies.Add", False)
            Case "X15a"
13059: stepName = "helpers.BasePlane"
13060: plane1 = BasePlane(doc, "XY")
13061: stepName = "doc.ProfileSets.Add"
13062: ps2 = doc.ProfileSets.Add()
13063: stepName = "ps2.Profiles.Add"
13064: profile3 = ps2.Profiles.Add(plane1)
13065: stepName = "profile3.Lines2d.AddBy2Points"
13066: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
13067: stepName = "profile3.Lines2d.AddBy2Points"
13068: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
13069: stepName = "profile3.Lines2d.AddBy2Points"
13070: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
13071: stepName = "profile3.Lines2d.AddBy2Points"
13072: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
13073: stepName = "profile3.Relations2d.AddKeypoint"
13074: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
13075: stepName = "profile3.Relations2d.AddKeypoint"
13076: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
13077: stepName = "profile3.Relations2d.AddKeypoint"
13078: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
13079: stepName = "profile3.Relations2d.AddKeypoint"
13080: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
13081: stepName = "profile3.Relations2d.AddFix"
13082: profile3.Relations2d.AddFix(line4)
13083: stepName = "profile3.Relations2d.AddFix"
13084: profile3.Relations2d.AddFix(line6)
13085: stepName = "profile3.Dimensions.Constraint"
13086: profile3.Dimensions.Constraint = False
13087: stepName = "profile3.Dimensions.AddLength"
13088: dimension8 = profile3.Dimensions.AddLength(line4)
13089: stepName = "profile3.Dimensions.AddLength"
13090: dimension9 = profile3.Dimensions.AddLength(line5)
13091: stepName = "profile3.End"
13092: validation10 = profile3.[End](12)
13093: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
13094: stepName = "profile3.Visible"
13095: profile3.Visible = False
13096: stepName = "helpers.BodyVolume"
13097: volume11 = BodyVolume(doc)
13098: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
13099: array283 = TypedArray("Profile", New Object() {profile3})
13100: model = doc.Models.AddFiniteExtrudedProtrusion(1, array283, PlaneSide(plane1, 2, 2), 0.01)
13101: stepName = "helpers.CheckFeature"
13102: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
13103: stepName = "model.ExtrudedProtrusions.Item"
13104: feature12 = model.ExtrudedProtrusions.Item(1)
13105: stepName = "helpers.EdgeAt"
13106: edge13 = EdgeAt(model, 0.01, 0.0, 0.01, 1)
13107: stepName = "helpers.BodyVolume"
13108: volume15 = BodyVolume(doc)
13109: stepName = "model.Chamfers.AddEqualSetback"
13110: array284 = TypedArray("Edge", New Object() {edge13})
13111: chamfer14 = model.Chamfers.AddEqualSetback(1, array284, 0.001)
13112: stepName = "helpers.CheckFeature"
13113: CheckFeature(doc, chamfer14, volume15, "change", "model.Chamfers.AddEqualSetback", False)
13114: stepName = "helpers.EdgeAt"
13115: edge16 = EdgeAt(model, 0.01, 0.015, 0.005, 2)
13116: stepName = "helpers.BodyVolume"
13117: volume18 = BodyVolume(doc)
13118: stepName = "model.Rounds.Add"
13119: array285 = TypedArray("Edge", New Object() {edge16})
13120: array286 = TypedArray("Double", New Object() {0.002})
13121: round17 = model.Rounds.Add(1, array285, array286)
13122: stepName = "helpers.CheckFeature"
13123: CheckFeature(doc, round17, volume18, "change", "model.Rounds.Add", False)
            Case "X15b"
13125: stepName = "helpers.BasePlane"
13126: plane1 = BasePlane(doc, "XY")
13127: stepName = "doc.ProfileSets.Add"
13128: ps2 = doc.ProfileSets.Add()
13129: stepName = "ps2.Profiles.Add"
13130: profile3 = ps2.Profiles.Add(plane1)
13131: stepName = "profile3.Lines2d.AddBy2Points"
13132: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
13133: stepName = "profile3.Lines2d.AddBy2Points"
13134: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
13135: stepName = "profile3.Lines2d.AddBy2Points"
13136: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
13137: stepName = "profile3.Lines2d.AddBy2Points"
13138: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
13139: stepName = "profile3.Relations2d.AddKeypoint"
13140: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
13141: stepName = "profile3.Relations2d.AddKeypoint"
13142: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
13143: stepName = "profile3.Relations2d.AddKeypoint"
13144: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
13145: stepName = "profile3.Relations2d.AddKeypoint"
13146: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
13147: stepName = "profile3.Relations2d.AddFix"
13148: profile3.Relations2d.AddFix(line4)
13149: stepName = "profile3.Relations2d.AddFix"
13150: profile3.Relations2d.AddFix(line6)
13151: stepName = "profile3.Dimensions.Constraint"
13152: profile3.Dimensions.Constraint = False
13153: stepName = "profile3.Dimensions.AddLength"
13154: dimension8 = profile3.Dimensions.AddLength(line4)
13155: stepName = "profile3.Dimensions.AddLength"
13156: dimension9 = profile3.Dimensions.AddLength(line5)
13157: stepName = "profile3.End"
13158: validation10 = profile3.[End](12)
13159: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
13160: stepName = "profile3.Visible"
13161: profile3.Visible = False
13162: stepName = "helpers.BodyVolume"
13163: volume11 = BodyVolume(doc)
13164: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
13165: array287 = TypedArray("Profile", New Object() {profile3})
13166: model = doc.Models.AddFiniteExtrudedProtrusion(1, array287, PlaneSide(plane1, 2, 2), 0.01)
13167: stepName = "helpers.CheckFeature"
13168: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
13169: stepName = "model.ExtrudedProtrusions.Item"
13170: feature12 = model.ExtrudedProtrusions.Item(1)
13171: stepName = "helpers.EdgeAt"
13172: edge13 = EdgeAt(model, 0.01, 0.015, 0.005, 2)
13173: stepName = "helpers.BodyVolume"
13174: volume15 = BodyVolume(doc)
13175: stepName = "model.Rounds.Add"
13176: array288 = TypedArray("Edge", New Object() {edge13})
13177: array289 = TypedArray("Double", New Object() {0.002})
13178: round14 = model.Rounds.Add(1, array288, array289)
13179: stepName = "helpers.CheckFeature"
13180: CheckFeature(doc, round14, volume15, "change", "model.Rounds.Add", False)
            Case "E01a"
13182: stepName = "helpers.BasePlane"
13183: plane1 = BasePlane(doc, "XY")
13184: stepName = "doc.RefPlanes.AddParallelByDistance"
13185: plane2 = doc.RefPlanes.AddParallelByDistance(plane1, 0.012, PlaneSide(plane1, 2, 2))
13186: stepName = "helpers.BasePlane"
13187: plane3 = BasePlane(doc, "XY")
13188: stepName = "doc.RefPlanes.AddParallelByDistance"
13189: plane4 = doc.RefPlanes.AddParallelByDistance(plane3, 0.003, PlaneSide(plane3, 2, 1))
13190: stepName = "helpers.BasePlane"
13191: plane5 = BasePlane(doc, "XY")
13192: stepName = "doc.ProfileSets.Add"
13193: ps6 = doc.ProfileSets.Add()
13194: stepName = "ps6.Profiles.Add"
13195: profile7 = ps6.Profiles.Add(plane5)
13196: stepName = "profile7.Lines2d.AddBy2Points"
13197: line8 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, -0.01, -0.015, 0.0, 0), Coordinate(profile7, -0.01, -0.015, 0.0, 1), Coordinate(profile7, 0.01, -0.015, 0.0, 0), Coordinate(profile7, 0.01, -0.015, 0.0, 1))
13198: stepName = "profile7.Lines2d.AddBy2Points"
13199: line9 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, 0.01, -0.015, 0.0, 0), Coordinate(profile7, 0.01, -0.015, 0.0, 1), Coordinate(profile7, 0.01, 0.015, 0.0, 0), Coordinate(profile7, 0.01, 0.015, 0.0, 1))
13200: stepName = "profile7.Lines2d.AddBy2Points"
13201: line10 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, 0.01, 0.015, 0.0, 0), Coordinate(profile7, 0.01, 0.015, 0.0, 1), Coordinate(profile7, -0.01, 0.015, 0.0, 0), Coordinate(profile7, -0.01, 0.015, 0.0, 1))
13202: stepName = "profile7.Lines2d.AddBy2Points"
13203: line11 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, -0.01, 0.015, 0.0, 0), Coordinate(profile7, -0.01, 0.015, 0.0, 1), Coordinate(profile7, -0.01, -0.015, 0.0, 0), Coordinate(profile7, -0.01, -0.015, 0.0, 1))
13204: stepName = "profile7.Relations2d.AddKeypoint"
13205: profile7.Relations2d.AddKeypoint(line8, 1, line9, 0)
13206: stepName = "profile7.Relations2d.AddKeypoint"
13207: profile7.Relations2d.AddKeypoint(line9, 1, line10, 0)
13208: stepName = "profile7.Relations2d.AddKeypoint"
13209: profile7.Relations2d.AddKeypoint(line10, 1, line11, 0)
13210: stepName = "profile7.Relations2d.AddKeypoint"
13211: profile7.Relations2d.AddKeypoint(line11, 1, line8, 0)
13212: stepName = "profile7.Relations2d.AddFix"
13213: profile7.Relations2d.AddFix(line8)
13214: stepName = "profile7.Relations2d.AddFix"
13215: profile7.Relations2d.AddFix(line10)
13216: stepName = "profile7.Dimensions.Constraint"
13217: profile7.Dimensions.Constraint = False
13218: stepName = "profile7.Dimensions.AddLength"
13219: dimension12 = profile7.Dimensions.AddLength(line8)
13220: stepName = "profile7.Dimensions.AddLength"
13221: dimension13 = profile7.Dimensions.AddLength(line9)
13222: stepName = "profile7.End"
13223: validation14 = profile7.[End](12)
13224: If CInt(validation14) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation14))
13225: stepName = "profile7.Visible"
13226: profile7.Visible = False
13227: stepName = "helpers.BodyVolume"
13228: volume15 = BodyVolume(doc)
13229: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
13230: array290 = TypedArray("Profile", New Object() {profile7})
13231: model = doc.Models.AddFiniteExtrudedProtrusion(1, array290, PlaneSide(plane5, 2, 2), 0.01)
13232: stepName = "helpers.CheckFeature"
13233: CheckFeature(doc, model, volume15, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
13234: stepName = "model.ExtrudedProtrusions.Item"
13235: feature16 = model.ExtrudedProtrusions.Item(1)
            Case "E01b"
13237: stepName = "helpers.BasePlane"
13238: plane1 = BasePlane(doc, "XY")
13239: stepName = "doc.RefPlanes.AddParallelByDistance"
13240: plane2 = doc.RefPlanes.AddParallelByDistance(plane1, 0.012, PlaneSide(plane1, 2, 2))
13241: stepName = "helpers.BasePlane"
13242: plane3 = BasePlane(doc, "XY")
13243: stepName = "doc.RefPlanes.AddParallelByDistance"
13244: plane4 = doc.RefPlanes.AddParallelByDistance(plane3, 0.003, PlaneSide(plane3, 2, 1))
13245: stepName = "helpers.BasePlane"
13246: plane5 = BasePlane(doc, "XY")
13247: stepName = "doc.ProfileSets.Add"
13248: ps6 = doc.ProfileSets.Add()
13249: stepName = "ps6.Profiles.Add"
13250: profile7 = ps6.Profiles.Add(plane5)
13251: stepName = "profile7.Lines2d.AddBy2Points"
13252: line8 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, -0.01, -0.015, 0.0, 0), Coordinate(profile7, -0.01, -0.015, 0.0, 1), Coordinate(profile7, 0.01, -0.015, 0.0, 0), Coordinate(profile7, 0.01, -0.015, 0.0, 1))
13253: stepName = "profile7.Lines2d.AddBy2Points"
13254: line9 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, 0.01, -0.015, 0.0, 0), Coordinate(profile7, 0.01, -0.015, 0.0, 1), Coordinate(profile7, 0.01, 0.015, 0.0, 0), Coordinate(profile7, 0.01, 0.015, 0.0, 1))
13255: stepName = "profile7.Lines2d.AddBy2Points"
13256: line10 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, 0.01, 0.015, 0.0, 0), Coordinate(profile7, 0.01, 0.015, 0.0, 1), Coordinate(profile7, -0.01, 0.015, 0.0, 0), Coordinate(profile7, -0.01, 0.015, 0.0, 1))
13257: stepName = "profile7.Lines2d.AddBy2Points"
13258: line11 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, -0.01, 0.015, 0.0, 0), Coordinate(profile7, -0.01, 0.015, 0.0, 1), Coordinate(profile7, -0.01, -0.015, 0.0, 0), Coordinate(profile7, -0.01, -0.015, 0.0, 1))
13259: stepName = "profile7.Relations2d.AddKeypoint"
13260: profile7.Relations2d.AddKeypoint(line8, 1, line9, 0)
13261: stepName = "profile7.Relations2d.AddKeypoint"
13262: profile7.Relations2d.AddKeypoint(line9, 1, line10, 0)
13263: stepName = "profile7.Relations2d.AddKeypoint"
13264: profile7.Relations2d.AddKeypoint(line10, 1, line11, 0)
13265: stepName = "profile7.Relations2d.AddKeypoint"
13266: profile7.Relations2d.AddKeypoint(line11, 1, line8, 0)
13267: stepName = "profile7.Relations2d.AddFix"
13268: profile7.Relations2d.AddFix(line8)
13269: stepName = "profile7.Relations2d.AddFix"
13270: profile7.Relations2d.AddFix(line10)
13271: stepName = "profile7.Dimensions.Constraint"
13272: profile7.Dimensions.Constraint = False
13273: stepName = "profile7.Dimensions.AddLength"
13274: dimension12 = profile7.Dimensions.AddLength(line8)
13275: stepName = "profile7.Dimensions.AddLength"
13276: dimension13 = profile7.Dimensions.AddLength(line9)
13277: stepName = "profile7.End"
13278: validation14 = profile7.[End](12)
13279: If CInt(validation14) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation14))
13280: stepName = "profile7.Visible"
13281: profile7.Visible = False
13282: stepName = "helpers.BodyVolume"
13283: volume15 = BodyVolume(doc)
13284: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
13285: array291 = TypedArray("Profile", New Object() {profile7})
13286: model = doc.Models.AddFiniteExtrudedProtrusion(1, array291, PlaneSide(plane5, 2, 3), 0.01)
13287: stepName = "helpers.CheckFeature"
13288: CheckFeature(doc, model, volume15, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
13289: stepName = "model.ExtrudedProtrusions.Item"
13290: feature16 = model.ExtrudedProtrusions.Item(1)
            Case "E01c"
13292: stepName = "helpers.BasePlane"
13293: plane1 = BasePlane(doc, "XY")
13294: stepName = "doc.RefPlanes.AddParallelByDistance"
13295: plane2 = doc.RefPlanes.AddParallelByDistance(plane1, 0.012, PlaneSide(plane1, 2, 2))
13296: stepName = "helpers.BasePlane"
13297: plane3 = BasePlane(doc, "XY")
13298: stepName = "doc.RefPlanes.AddParallelByDistance"
13299: plane4 = doc.RefPlanes.AddParallelByDistance(plane3, 0.003, PlaneSide(plane3, 2, 1))
13300: stepName = "helpers.BasePlane"
13301: plane5 = BasePlane(doc, "XY")
13302: stepName = "doc.ProfileSets.Add"
13303: ps6 = doc.ProfileSets.Add()
13304: stepName = "ps6.Profiles.Add"
13305: profile7 = ps6.Profiles.Add(plane5)
13306: stepName = "profile7.Lines2d.AddBy2Points"
13307: line8 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, -0.01, -0.015, 0.0, 0), Coordinate(profile7, -0.01, -0.015, 0.0, 1), Coordinate(profile7, 0.01, -0.015, 0.0, 0), Coordinate(profile7, 0.01, -0.015, 0.0, 1))
13308: stepName = "profile7.Lines2d.AddBy2Points"
13309: line9 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, 0.01, -0.015, 0.0, 0), Coordinate(profile7, 0.01, -0.015, 0.0, 1), Coordinate(profile7, 0.01, 0.015, 0.0, 0), Coordinate(profile7, 0.01, 0.015, 0.0, 1))
13310: stepName = "profile7.Lines2d.AddBy2Points"
13311: line10 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, 0.01, 0.015, 0.0, 0), Coordinate(profile7, 0.01, 0.015, 0.0, 1), Coordinate(profile7, -0.01, 0.015, 0.0, 0), Coordinate(profile7, -0.01, 0.015, 0.0, 1))
13312: stepName = "profile7.Lines2d.AddBy2Points"
13313: line11 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, -0.01, 0.015, 0.0, 0), Coordinate(profile7, -0.01, 0.015, 0.0, 1), Coordinate(profile7, -0.01, -0.015, 0.0, 0), Coordinate(profile7, -0.01, -0.015, 0.0, 1))
13314: stepName = "profile7.Relations2d.AddKeypoint"
13315: profile7.Relations2d.AddKeypoint(line8, 1, line9, 0)
13316: stepName = "profile7.Relations2d.AddKeypoint"
13317: profile7.Relations2d.AddKeypoint(line9, 1, line10, 0)
13318: stepName = "profile7.Relations2d.AddKeypoint"
13319: profile7.Relations2d.AddKeypoint(line10, 1, line11, 0)
13320: stepName = "profile7.Relations2d.AddKeypoint"
13321: profile7.Relations2d.AddKeypoint(line11, 1, line8, 0)
13322: stepName = "profile7.Relations2d.AddFix"
13323: profile7.Relations2d.AddFix(line8)
13324: stepName = "profile7.Relations2d.AddFix"
13325: profile7.Relations2d.AddFix(line10)
13326: stepName = "profile7.Dimensions.Constraint"
13327: profile7.Dimensions.Constraint = False
13328: stepName = "profile7.Dimensions.AddLength"
13329: dimension12 = profile7.Dimensions.AddLength(line8)
13330: stepName = "profile7.Dimensions.AddLength"
13331: dimension13 = profile7.Dimensions.AddLength(line9)
13332: stepName = "profile7.End"
13333: validation14 = profile7.[End](12)
13334: If CInt(validation14) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation14))
13335: stepName = "profile7.Visible"
13336: profile7.Visible = False
13337: stepName = "helpers.BodyVolume"
13338: volume15 = BodyVolume(doc)
13339: stepName = "helpers.ExtrudeTwoSided"
13340: model = ExtrudeTwoSided(doc, profile7, 0.01, 0.004)
13341: stepName = "helpers.CheckFeature"
13342: CheckFeature(doc, model, volume15, "add", "two-sided extrusion", True)
13343: stepName = "model.ExtrudedProtrusions.Item"
13344: feature16 = model.ExtrudedProtrusions.Item(1)
            Case "E01d"
13346: stepName = "helpers.BasePlane"
13347: plane1 = BasePlane(doc, "XY")
13348: stepName = "doc.RefPlanes.AddParallelByDistance"
13349: plane2 = doc.RefPlanes.AddParallelByDistance(plane1, 0.012, PlaneSide(plane1, 2, 2))
13350: stepName = "helpers.BasePlane"
13351: plane3 = BasePlane(doc, "XY")
13352: stepName = "doc.RefPlanes.AddParallelByDistance"
13353: plane4 = doc.RefPlanes.AddParallelByDistance(plane3, 0.003, PlaneSide(plane3, 2, 1))
13354: stepName = "helpers.BasePlane"
13355: plane5 = BasePlane(doc, "XY")
13356: stepName = "doc.ProfileSets.Add"
13357: ps6 = doc.ProfileSets.Add()
13358: stepName = "ps6.Profiles.Add"
13359: profile7 = ps6.Profiles.Add(plane5)
13360: stepName = "profile7.Lines2d.AddBy2Points"
13361: line8 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, -0.01, -0.015, 0.0, 0), Coordinate(profile7, -0.01, -0.015, 0.0, 1), Coordinate(profile7, 0.01, -0.015, 0.0, 0), Coordinate(profile7, 0.01, -0.015, 0.0, 1))
13362: stepName = "profile7.Lines2d.AddBy2Points"
13363: line9 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, 0.01, -0.015, 0.0, 0), Coordinate(profile7, 0.01, -0.015, 0.0, 1), Coordinate(profile7, 0.01, 0.015, 0.0, 0), Coordinate(profile7, 0.01, 0.015, 0.0, 1))
13364: stepName = "profile7.Lines2d.AddBy2Points"
13365: line10 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, 0.01, 0.015, 0.0, 0), Coordinate(profile7, 0.01, 0.015, 0.0, 1), Coordinate(profile7, -0.01, 0.015, 0.0, 0), Coordinate(profile7, -0.01, 0.015, 0.0, 1))
13366: stepName = "profile7.Lines2d.AddBy2Points"
13367: line11 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, -0.01, 0.015, 0.0, 0), Coordinate(profile7, -0.01, 0.015, 0.0, 1), Coordinate(profile7, -0.01, -0.015, 0.0, 0), Coordinate(profile7, -0.01, -0.015, 0.0, 1))
13368: stepName = "profile7.Relations2d.AddKeypoint"
13369: profile7.Relations2d.AddKeypoint(line8, 1, line9, 0)
13370: stepName = "profile7.Relations2d.AddKeypoint"
13371: profile7.Relations2d.AddKeypoint(line9, 1, line10, 0)
13372: stepName = "profile7.Relations2d.AddKeypoint"
13373: profile7.Relations2d.AddKeypoint(line10, 1, line11, 0)
13374: stepName = "profile7.Relations2d.AddKeypoint"
13375: profile7.Relations2d.AddKeypoint(line11, 1, line8, 0)
13376: stepName = "profile7.Relations2d.AddFix"
13377: profile7.Relations2d.AddFix(line8)
13378: stepName = "profile7.Relations2d.AddFix"
13379: profile7.Relations2d.AddFix(line10)
13380: stepName = "profile7.Dimensions.Constraint"
13381: profile7.Dimensions.Constraint = False
13382: stepName = "profile7.Dimensions.AddLength"
13383: dimension12 = profile7.Dimensions.AddLength(line8)
13384: stepName = "profile7.Dimensions.AddLength"
13385: dimension13 = profile7.Dimensions.AddLength(line9)
13386: stepName = "profile7.End"
13387: validation14 = profile7.[End](12)
13388: If CInt(validation14) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation14))
13389: stepName = "profile7.Visible"
13390: profile7.Visible = False
13391: stepName = "helpers.BasePlane"
13392: plane15 = BasePlane(doc, "XY")
13393: stepName = "doc.RefPlanes.AddParallelByDistance"
13394: plane16 = doc.RefPlanes.AddParallelByDistance(plane15, 0.012, PlaneSide(plane15, 2, 2))
13395: stepName = "helpers.BodyVolume"
13396: volume17 = BodyVolume(doc)
13397: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
13398: array292 = TypedArray("Profile", New Object() {profile7})
13399: model = doc.Models.AddFiniteExtrudedProtrusion(1, array292, PlaneSide(plane5, 2, 2), 0.01, System.Reflection.Missing.Value, System.Reflection.Missing.Value, plane5, plane16)
13400: stepName = "helpers.CheckFeature"
13401: CheckFeature(doc, model, volume17, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
13402: stepName = "model.ExtrudedProtrusions.Item"
13403: feature18 = model.ExtrudedProtrusions.Item(1)
            Case "E01e"
13405: stepName = "helpers.BasePlane"
13406: plane1 = BasePlane(doc, "XY")
13407: stepName = "doc.RefPlanes.AddParallelByDistance"
13408: plane2 = doc.RefPlanes.AddParallelByDistance(plane1, 0.012, PlaneSide(plane1, 2, 2))
13409: stepName = "helpers.BasePlane"
13410: plane3 = BasePlane(doc, "XY")
13411: stepName = "doc.RefPlanes.AddParallelByDistance"
13412: plane4 = doc.RefPlanes.AddParallelByDistance(plane3, 0.003, PlaneSide(plane3, 2, 1))
13413: stepName = "helpers.BasePlane"
13414: plane5 = BasePlane(doc, "XY")
13415: stepName = "doc.ProfileSets.Add"
13416: ps6 = doc.ProfileSets.Add()
13417: stepName = "ps6.Profiles.Add"
13418: profile7 = ps6.Profiles.Add(plane5)
13419: stepName = "profile7.Lines2d.AddBy2Points"
13420: line8 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, -0.01, -0.015, 0.0, 0), Coordinate(profile7, -0.01, -0.015, 0.0, 1), Coordinate(profile7, 0.01, -0.015, 0.0, 0), Coordinate(profile7, 0.01, -0.015, 0.0, 1))
13421: stepName = "profile7.Lines2d.AddBy2Points"
13422: line9 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, 0.01, -0.015, 0.0, 0), Coordinate(profile7, 0.01, -0.015, 0.0, 1), Coordinate(profile7, 0.01, 0.015, 0.0, 0), Coordinate(profile7, 0.01, 0.015, 0.0, 1))
13423: stepName = "profile7.Lines2d.AddBy2Points"
13424: line10 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, 0.01, 0.015, 0.0, 0), Coordinate(profile7, 0.01, 0.015, 0.0, 1), Coordinate(profile7, -0.01, 0.015, 0.0, 0), Coordinate(profile7, -0.01, 0.015, 0.0, 1))
13425: stepName = "profile7.Lines2d.AddBy2Points"
13426: line11 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, -0.01, 0.015, 0.0, 0), Coordinate(profile7, -0.01, 0.015, 0.0, 1), Coordinate(profile7, -0.01, -0.015, 0.0, 0), Coordinate(profile7, -0.01, -0.015, 0.0, 1))
13427: stepName = "profile7.Relations2d.AddKeypoint"
13428: profile7.Relations2d.AddKeypoint(line8, 1, line9, 0)
13429: stepName = "profile7.Relations2d.AddKeypoint"
13430: profile7.Relations2d.AddKeypoint(line9, 1, line10, 0)
13431: stepName = "profile7.Relations2d.AddKeypoint"
13432: profile7.Relations2d.AddKeypoint(line10, 1, line11, 0)
13433: stepName = "profile7.Relations2d.AddKeypoint"
13434: profile7.Relations2d.AddKeypoint(line11, 1, line8, 0)
13435: stepName = "profile7.Relations2d.AddFix"
13436: profile7.Relations2d.AddFix(line8)
13437: stepName = "profile7.Relations2d.AddFix"
13438: profile7.Relations2d.AddFix(line10)
13439: stepName = "profile7.Dimensions.Constraint"
13440: profile7.Dimensions.Constraint = False
13441: stepName = "profile7.Dimensions.AddLength"
13442: dimension12 = profile7.Dimensions.AddLength(line8)
13443: stepName = "profile7.Dimensions.AddLength"
13444: dimension13 = profile7.Dimensions.AddLength(line9)
13445: stepName = "profile7.End"
13446: validation14 = profile7.[End](12)
13447: If CInt(validation14) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation14))
13448: stepName = "profile7.Visible"
13449: profile7.Visible = False
13450: stepName = "helpers.BasePlane"
13451: plane15 = BasePlane(doc, "XY")
13452: stepName = "doc.RefPlanes.AddParallelByDistance"
13453: plane16 = doc.RefPlanes.AddParallelByDistance(plane15, 0.012, PlaneSide(plane15, 2, 2))
13454: stepName = "helpers.BasePlane"
13455: plane17 = BasePlane(doc, "XY")
13456: stepName = "doc.RefPlanes.AddParallelByDistance"
13457: plane18 = doc.RefPlanes.AddParallelByDistance(plane17, 0.003, PlaneSide(plane17, 2, 1))
13458: stepName = "helpers.BodyVolume"
13459: volume19 = BodyVolume(doc)
13460: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
13461: array293 = TypedArray("Profile", New Object() {profile7})
13462: model = doc.Models.AddFiniteExtrudedProtrusion(1, array293, PlaneSide(plane5, 2, 2), 0.01, System.Reflection.Missing.Value, System.Reflection.Missing.Value, plane18, plane16)
13463: stepName = "helpers.CheckFeature"
13464: CheckFeature(doc, model, volume19, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
13465: stepName = "model.ExtrudedProtrusions.Item"
13466: feature20 = model.ExtrudedProtrusions.Item(1)
            Case "E01f"
13468: stepName = "helpers.BasePlane"
13469: plane1 = BasePlane(doc, "XY")
13470: stepName = "doc.RefPlanes.AddParallelByDistance"
13471: plane2 = doc.RefPlanes.AddParallelByDistance(plane1, 0.012, PlaneSide(plane1, 2, 2))
13472: stepName = "helpers.BasePlane"
13473: plane3 = BasePlane(doc, "XY")
13474: stepName = "doc.RefPlanes.AddParallelByDistance"
13475: plane4 = doc.RefPlanes.AddParallelByDistance(plane3, 0.003, PlaneSide(plane3, 2, 1))
13476: stepName = "helpers.BasePlane"
13477: plane5 = BasePlane(doc, "XY")
13478: stepName = "doc.ProfileSets.Add"
13479: ps6 = doc.ProfileSets.Add()
13480: stepName = "ps6.Profiles.Add"
13481: profile7 = ps6.Profiles.Add(plane5)
13482: stepName = "profile7.Lines2d.AddBy2Points"
13483: line8 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, -0.01, -0.015, 0.0, 0), Coordinate(profile7, -0.01, -0.015, 0.0, 1), Coordinate(profile7, 0.01, -0.015, 0.0, 0), Coordinate(profile7, 0.01, -0.015, 0.0, 1))
13484: stepName = "profile7.Lines2d.AddBy2Points"
13485: line9 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, 0.01, -0.015, 0.0, 0), Coordinate(profile7, 0.01, -0.015, 0.0, 1), Coordinate(profile7, 0.01, 0.015, 0.0, 0), Coordinate(profile7, 0.01, 0.015, 0.0, 1))
13486: stepName = "profile7.Lines2d.AddBy2Points"
13487: line10 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, 0.01, 0.015, 0.0, 0), Coordinate(profile7, 0.01, 0.015, 0.0, 1), Coordinate(profile7, -0.01, 0.015, 0.0, 0), Coordinate(profile7, -0.01, 0.015, 0.0, 1))
13488: stepName = "profile7.Lines2d.AddBy2Points"
13489: line11 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, -0.01, 0.015, 0.0, 0), Coordinate(profile7, -0.01, 0.015, 0.0, 1), Coordinate(profile7, -0.01, -0.015, 0.0, 0), Coordinate(profile7, -0.01, -0.015, 0.0, 1))
13490: stepName = "profile7.Relations2d.AddKeypoint"
13491: profile7.Relations2d.AddKeypoint(line8, 1, line9, 0)
13492: stepName = "profile7.Relations2d.AddKeypoint"
13493: profile7.Relations2d.AddKeypoint(line9, 1, line10, 0)
13494: stepName = "profile7.Relations2d.AddKeypoint"
13495: profile7.Relations2d.AddKeypoint(line10, 1, line11, 0)
13496: stepName = "profile7.Relations2d.AddKeypoint"
13497: profile7.Relations2d.AddKeypoint(line11, 1, line8, 0)
13498: stepName = "profile7.Relations2d.AddFix"
13499: profile7.Relations2d.AddFix(line8)
13500: stepName = "profile7.Relations2d.AddFix"
13501: profile7.Relations2d.AddFix(line10)
13502: stepName = "profile7.Dimensions.Constraint"
13503: profile7.Dimensions.Constraint = False
13504: stepName = "profile7.Dimensions.AddLength"
13505: dimension12 = profile7.Dimensions.AddLength(line8)
13506: stepName = "profile7.Dimensions.AddLength"
13507: dimension13 = profile7.Dimensions.AddLength(line9)
13508: stepName = "profile7.End"
13509: validation14 = profile7.[End](12)
13510: If CInt(validation14) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation14))
13511: stepName = "profile7.Visible"
13512: profile7.Visible = False
13513: stepName = "helpers.BodyVolume"
13514: volume15 = BodyVolume(doc)
13515: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
13516: array294 = TypedArray("Profile", New Object() {profile7})
13517: model = doc.Models.AddFiniteExtrudedProtrusion(1, array294, PlaneSide(plane5, 2, 2), 0.01)
13518: stepName = "helpers.CheckFeature"
13519: CheckFeature(doc, model, volume15, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
13520: stepName = "model.ExtrudedProtrusions.Item"
13521: feature16 = model.ExtrudedProtrusions.Item(1)
13522: stepName = "helpers.BodyVolume"
13523: volume17 = BodyVolume(doc)
13524: stepName = "helpers.TaperExtrusion"
13525: TaperExtrusion(doc, feature16, 0.08726646259971647, True)
13526: stepName = "helpers.CheckFeature"
13527: CheckFeature(doc, model, volume17, "change", "taper", True)
            Case "E02a"
13529: stepName = "helpers.BasePlane"
13530: plane1 = BasePlane(doc, "XY")
13531: stepName = "doc.ProfileSets.Add"
13532: ps2 = doc.ProfileSets.Add()
13533: stepName = "ps2.Profiles.Add"
13534: profile3 = ps2.Profiles.Add(plane1)
13535: stepName = "profile3.Lines2d.AddBy2Points"
13536: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
13537: stepName = "profile3.Lines2d.AddBy2Points"
13538: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
13539: stepName = "profile3.Lines2d.AddBy2Points"
13540: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
13541: stepName = "profile3.Lines2d.AddBy2Points"
13542: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
13543: stepName = "profile3.Relations2d.AddKeypoint"
13544: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
13545: stepName = "profile3.Relations2d.AddKeypoint"
13546: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
13547: stepName = "profile3.Relations2d.AddKeypoint"
13548: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
13549: stepName = "profile3.Relations2d.AddKeypoint"
13550: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
13551: stepName = "profile3.Relations2d.AddFix"
13552: profile3.Relations2d.AddFix(line4)
13553: stepName = "profile3.Relations2d.AddFix"
13554: profile3.Relations2d.AddFix(line6)
13555: stepName = "profile3.Dimensions.Constraint"
13556: profile3.Dimensions.Constraint = False
13557: stepName = "profile3.Dimensions.AddLength"
13558: dimension8 = profile3.Dimensions.AddLength(line4)
13559: stepName = "profile3.Dimensions.AddLength"
13560: dimension9 = profile3.Dimensions.AddLength(line5)
13561: stepName = "profile3.End"
13562: validation10 = profile3.[End](12)
13563: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
13564: stepName = "profile3.Visible"
13565: profile3.Visible = False
13566: stepName = "helpers.BodyVolume"
13567: volume11 = BodyVolume(doc)
13568: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
13569: array295 = TypedArray("Profile", New Object() {profile3})
13570: model = doc.Models.AddFiniteExtrudedProtrusion(1, array295, PlaneSide(plane1, 2, 2), 0.01)
13571: stepName = "helpers.CheckFeature"
13572: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
13573: stepName = "model.ExtrudedProtrusions.Item"
13574: feature12 = model.ExtrudedProtrusions.Item(1)
13575: stepName = "helpers.BasePlane"
13576: plane13 = BasePlane(doc, "XY")
13577: stepName = "doc.ProfileSets.Add"
13578: ps14 = doc.ProfileSets.Add()
13579: stepName = "ps14.Profiles.Add"
13580: profile15 = ps14.Profiles.Add(plane13)
13581: stepName = "profile15.Circles2d.AddByCenterRadius"
13582: circle16 = profile15.Circles2d.AddByCenterRadius(Coordinate(profile15, 0.0, 0.0, 0.0, 0), Coordinate(profile15, 0.0, 0.0, 0.0, 1), 0.008)
13583: stepName = "profile15.Relations2d.AddFix"
13584: profile15.Relations2d.AddFix(circle16)
13585: stepName = "profile15.Dimensions.Constraint"
13586: profile15.Dimensions.Constraint = False
13587: stepName = "profile15.Dimensions.AddCircularDiameter"
13588: dimension17 = profile15.Dimensions.AddCircularDiameter(circle16)
13589: stepName = "profile15.End"
13590: validation18 = profile15.[End](12)
13591: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
13592: stepName = "profile15.Visible"
13593: profile15.Visible = False
13594: stepName = "helpers.NewBody"
13595: NewBody(doc, "Body3")
13596: stepName = "helpers.BodyVolume"
13597: volume19 = BodyVolume(doc)
13598: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
13599: array296 = TypedArray("Profile", New Object() {profile15})
13600: model = doc.Models.AddFiniteExtrudedProtrusion(1, array296, PlaneSide(plane13, 2, 2), 0.015)
13601: stepName = "helpers.CheckFeature"
13602: CheckFeature(doc, model, volume19, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
            Case "E02b"
13604: stepName = "helpers.BasePlane"
13605: plane1 = BasePlane(doc, "XY")
13606: stepName = "doc.ProfileSets.Add"
13607: ps2 = doc.ProfileSets.Add()
13608: stepName = "ps2.Profiles.Add"
13609: profile3 = ps2.Profiles.Add(plane1)
13610: stepName = "profile3.Lines2d.AddBy2Points"
13611: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
13612: stepName = "profile3.Lines2d.AddBy2Points"
13613: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
13614: stepName = "profile3.Lines2d.AddBy2Points"
13615: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
13616: stepName = "profile3.Lines2d.AddBy2Points"
13617: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
13618: stepName = "profile3.Relations2d.AddKeypoint"
13619: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
13620: stepName = "profile3.Relations2d.AddKeypoint"
13621: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
13622: stepName = "profile3.Relations2d.AddKeypoint"
13623: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
13624: stepName = "profile3.Relations2d.AddKeypoint"
13625: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
13626: stepName = "profile3.Relations2d.AddFix"
13627: profile3.Relations2d.AddFix(line4)
13628: stepName = "profile3.Relations2d.AddFix"
13629: profile3.Relations2d.AddFix(line6)
13630: stepName = "profile3.Dimensions.Constraint"
13631: profile3.Dimensions.Constraint = False
13632: stepName = "profile3.Dimensions.AddLength"
13633: dimension8 = profile3.Dimensions.AddLength(line4)
13634: stepName = "profile3.Dimensions.AddLength"
13635: dimension9 = profile3.Dimensions.AddLength(line5)
13636: stepName = "profile3.End"
13637: validation10 = profile3.[End](12)
13638: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
13639: stepName = "profile3.Visible"
13640: profile3.Visible = False
13641: stepName = "helpers.BodyVolume"
13642: volume11 = BodyVolume(doc)
13643: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
13644: array297 = TypedArray("Profile", New Object() {profile3})
13645: model = doc.Models.AddFiniteExtrudedProtrusion(1, array297, PlaneSide(plane1, 2, 2), 0.01)
13646: stepName = "helpers.CheckFeature"
13647: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
13648: stepName = "model.ExtrudedProtrusions.Item"
13649: feature12 = model.ExtrudedProtrusions.Item(1)
13650: stepName = "helpers.BasePlane"
13651: plane13 = BasePlane(doc, "XY")
13652: stepName = "doc.ProfileSets.Add"
13653: ps14 = doc.ProfileSets.Add()
13654: stepName = "ps14.Profiles.Add"
13655: profile15 = ps14.Profiles.Add(plane13)
13656: stepName = "profile15.Circles2d.AddByCenterRadius"
13657: circle16 = profile15.Circles2d.AddByCenterRadius(Coordinate(profile15, 0.0, 0.0, 0.0, 0), Coordinate(profile15, 0.0, 0.0, 0.0, 1), 0.008)
13658: stepName = "profile15.Relations2d.AddFix"
13659: profile15.Relations2d.AddFix(circle16)
13660: stepName = "profile15.Dimensions.Constraint"
13661: profile15.Dimensions.Constraint = False
13662: stepName = "profile15.Dimensions.AddCircularDiameter"
13663: dimension17 = profile15.Dimensions.AddCircularDiameter(circle16)
13664: stepName = "profile15.End"
13665: validation18 = profile15.[End](12)
13666: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
13667: stepName = "profile15.Visible"
13668: profile15.Visible = False
13669: stepName = "helpers.BodyVolume"
13670: volume20 = BodyVolume(doc)
13671: stepName = "model.ExtrudedProtrusions.AddFinite"
13672: feature19 = model.ExtrudedProtrusions.AddFinite(profile15, 1, PlaneSide(plane13, 2, 2), 0.015)
13673: stepName = "helpers.CheckFeature"
13674: CheckFeature(doc, feature19, volume20, "add", "model.ExtrudedProtrusions.AddFinite", False)
            Case "E02c"
13676: stepName = "helpers.BasePlane"
13677: plane1 = BasePlane(doc, "XY")
13678: stepName = "doc.ProfileSets.Add"
13679: ps2 = doc.ProfileSets.Add()
13680: stepName = "ps2.Profiles.Add"
13681: profile3 = ps2.Profiles.Add(plane1)
13682: stepName = "profile3.Lines2d.AddBy2Points"
13683: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
13684: stepName = "profile3.Lines2d.AddBy2Points"
13685: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
13686: stepName = "profile3.Lines2d.AddBy2Points"
13687: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
13688: stepName = "profile3.Lines2d.AddBy2Points"
13689: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
13690: stepName = "profile3.Relations2d.AddKeypoint"
13691: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
13692: stepName = "profile3.Relations2d.AddKeypoint"
13693: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
13694: stepName = "profile3.Relations2d.AddKeypoint"
13695: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
13696: stepName = "profile3.Relations2d.AddKeypoint"
13697: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
13698: stepName = "profile3.Relations2d.AddFix"
13699: profile3.Relations2d.AddFix(line4)
13700: stepName = "profile3.Relations2d.AddFix"
13701: profile3.Relations2d.AddFix(line6)
13702: stepName = "profile3.Dimensions.Constraint"
13703: profile3.Dimensions.Constraint = False
13704: stepName = "profile3.Dimensions.AddLength"
13705: dimension8 = profile3.Dimensions.AddLength(line4)
13706: stepName = "profile3.Dimensions.AddLength"
13707: dimension9 = profile3.Dimensions.AddLength(line5)
13708: stepName = "profile3.End"
13709: validation10 = profile3.[End](12)
13710: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
13711: stepName = "profile3.Visible"
13712: profile3.Visible = False
13713: stepName = "helpers.BodyVolume"
13714: volume11 = BodyVolume(doc)
13715: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
13716: array298 = TypedArray("Profile", New Object() {profile3})
13717: model = doc.Models.AddFiniteExtrudedProtrusion(1, array298, PlaneSide(plane1, 2, 2), 0.01)
13718: stepName = "helpers.CheckFeature"
13719: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
13720: stepName = "model.ExtrudedProtrusions.Item"
13721: feature12 = model.ExtrudedProtrusions.Item(1)
13722: stepName = "helpers.BasePlane"
13723: plane13 = BasePlane(doc, "XY")
13724: stepName = "doc.ProfileSets.Add"
13725: ps14 = doc.ProfileSets.Add()
13726: stepName = "ps14.Profiles.Add"
13727: profile15 = ps14.Profiles.Add(plane13)
13728: stepName = "profile15.Circles2d.AddByCenterRadius"
13729: circle16 = profile15.Circles2d.AddByCenterRadius(Coordinate(profile15, 0.0, 0.0, 0.0, 0), Coordinate(profile15, 0.0, 0.0, 0.0, 1), 0.008)
13730: stepName = "profile15.Relations2d.AddFix"
13731: profile15.Relations2d.AddFix(circle16)
13732: stepName = "profile15.Dimensions.Constraint"
13733: profile15.Dimensions.Constraint = False
13734: stepName = "profile15.Dimensions.AddCircularDiameter"
13735: dimension17 = profile15.Dimensions.AddCircularDiameter(circle16)
13736: stepName = "profile15.End"
13737: validation18 = profile15.[End](12)
13738: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
13739: stepName = "profile15.Visible"
13740: profile15.Visible = False
13741: stepName = "helpers.BodyVolume"
13742: volume20 = BodyVolume(doc)
13743: stepName = "model.ExtrudedCutouts.AddFinite"
13744: feature19 = model.ExtrudedCutouts.AddFinite(profile15, 1, PlaneSide(plane13, 2, 2), 0.015)
13745: stepName = "helpers.CheckFeature"
13746: CheckFeature(doc, feature19, volume20, "change", "model.ExtrudedCutouts.AddFinite", False)
            Case "E02d"
13748: stepName = "helpers.BasePlane"
13749: plane1 = BasePlane(doc, "XY")
13750: stepName = "doc.ProfileSets.Add"
13751: ps2 = doc.ProfileSets.Add()
13752: stepName = "ps2.Profiles.Add"
13753: profile3 = ps2.Profiles.Add(plane1)
13754: stepName = "profile3.Lines2d.AddBy2Points"
13755: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
13756: stepName = "profile3.Lines2d.AddBy2Points"
13757: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
13758: stepName = "profile3.Lines2d.AddBy2Points"
13759: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
13760: stepName = "profile3.Lines2d.AddBy2Points"
13761: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
13762: stepName = "profile3.Relations2d.AddKeypoint"
13763: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
13764: stepName = "profile3.Relations2d.AddKeypoint"
13765: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
13766: stepName = "profile3.Relations2d.AddKeypoint"
13767: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
13768: stepName = "profile3.Relations2d.AddKeypoint"
13769: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
13770: stepName = "profile3.Relations2d.AddFix"
13771: profile3.Relations2d.AddFix(line4)
13772: stepName = "profile3.Relations2d.AddFix"
13773: profile3.Relations2d.AddFix(line6)
13774: stepName = "profile3.Dimensions.Constraint"
13775: profile3.Dimensions.Constraint = False
13776: stepName = "profile3.Dimensions.AddLength"
13777: dimension8 = profile3.Dimensions.AddLength(line4)
13778: stepName = "profile3.Dimensions.AddLength"
13779: dimension9 = profile3.Dimensions.AddLength(line5)
13780: stepName = "profile3.End"
13781: validation10 = profile3.[End](12)
13782: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
13783: stepName = "profile3.Visible"
13784: profile3.Visible = False
13785: stepName = "helpers.BodyVolume"
13786: volume11 = BodyVolume(doc)
13787: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
13788: array299 = TypedArray("Profile", New Object() {profile3})
13789: model = doc.Models.AddFiniteExtrudedProtrusion(1, array299, PlaneSide(plane1, 2, 2), 0.01)
13790: stepName = "helpers.CheckFeature"
13791: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
13792: stepName = "model.ExtrudedProtrusions.Item"
13793: feature12 = model.ExtrudedProtrusions.Item(1)
13794: stepName = "helpers.BasePlane"
13795: plane13 = BasePlane(doc, "XY")
13796: stepName = "doc.ProfileSets.Add"
13797: ps14 = doc.ProfileSets.Add()
13798: stepName = "ps14.Profiles.Add"
13799: profile15 = ps14.Profiles.Add(plane13)
13800: stepName = "profile15.Circles2d.AddByCenterRadius"
13801: circle16 = profile15.Circles2d.AddByCenterRadius(Coordinate(profile15, 0.0, 0.0, 0.0, 0), Coordinate(profile15, 0.0, 0.0, 0.0, 1), 0.008)
13802: stepName = "profile15.Relations2d.AddFix"
13803: profile15.Relations2d.AddFix(circle16)
13804: stepName = "profile15.Dimensions.Constraint"
13805: profile15.Dimensions.Constraint = False
13806: stepName = "profile15.Dimensions.AddCircularDiameter"
13807: dimension17 = profile15.Dimensions.AddCircularDiameter(circle16)
13808: stepName = "profile15.End"
13809: validation18 = profile15.[End](12)
13810: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
13811: stepName = "profile15.Visible"
13812: profile15.Visible = False
13813: stepName = "helpers.NewBody"
13814: NewBody(doc, "Body3")
13815: stepName = "helpers.BodyVolume"
13816: volume19 = BodyVolume(doc)
13817: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
13818: array300 = TypedArray("Profile", New Object() {profile15})
13819: model = doc.Models.AddFiniteExtrudedProtrusion(1, array300, PlaneSide(plane13, 2, 2), 0.015)
13820: stepName = "helpers.CheckFeature"
13821: CheckFeature(doc, model, volume19, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
13822: stepName = "helpers.BodyVolume"
13823: volume20 = BodyVolume(doc)
13824: stepName = "helpers.IntersectBodies"
13825: IntersectBodies(doc, 1, 2)
13826: stepName = "helpers.CheckFeature"
13827: CheckFeature(doc, model, volume20, "change", "intersect", True)
            Case "E02e"
13829: stepName = "helpers.BasePlane"
13830: plane1 = BasePlane(doc, "XY")
13831: stepName = "doc.ProfileSets.Add"
13832: ps2 = doc.ProfileSets.Add()
13833: stepName = "ps2.Profiles.Add"
13834: profile3 = ps2.Profiles.Add(plane1)
13835: stepName = "profile3.Lines2d.AddBy2Points"
13836: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
13837: stepName = "profile3.Lines2d.AddBy2Points"
13838: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
13839: stepName = "profile3.Lines2d.AddBy2Points"
13840: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
13841: stepName = "profile3.Lines2d.AddBy2Points"
13842: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
13843: stepName = "profile3.Relations2d.AddKeypoint"
13844: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
13845: stepName = "profile3.Relations2d.AddKeypoint"
13846: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
13847: stepName = "profile3.Relations2d.AddKeypoint"
13848: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
13849: stepName = "profile3.Relations2d.AddKeypoint"
13850: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
13851: stepName = "profile3.Relations2d.AddFix"
13852: profile3.Relations2d.AddFix(line4)
13853: stepName = "profile3.Relations2d.AddFix"
13854: profile3.Relations2d.AddFix(line6)
13855: stepName = "profile3.Dimensions.Constraint"
13856: profile3.Dimensions.Constraint = False
13857: stepName = "profile3.Dimensions.AddLength"
13858: dimension8 = profile3.Dimensions.AddLength(line4)
13859: stepName = "profile3.Dimensions.AddLength"
13860: dimension9 = profile3.Dimensions.AddLength(line5)
13861: stepName = "profile3.End"
13862: validation10 = profile3.[End](12)
13863: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
13864: stepName = "profile3.Visible"
13865: profile3.Visible = False
13866: stepName = "helpers.BodyVolume"
13867: volume11 = BodyVolume(doc)
13868: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
13869: array301 = TypedArray("Profile", New Object() {profile3})
13870: model = doc.Models.AddFiniteExtrudedProtrusion(1, array301, PlaneSide(plane1, 2, 2), 0.01)
13871: stepName = "helpers.CheckFeature"
13872: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
13873: stepName = "model.ExtrudedProtrusions.Item"
13874: feature12 = model.ExtrudedProtrusions.Item(1)
13875: stepName = "helpers.BasePlane"
13876: plane13 = BasePlane(doc, "XY")
13877: stepName = "doc.ProfileSets.Add"
13878: ps14 = doc.ProfileSets.Add()
13879: stepName = "ps14.Profiles.Add"
13880: profile15 = ps14.Profiles.Add(plane13)
13881: stepName = "profile15.Circles2d.AddByCenterRadius"
13882: circle16 = profile15.Circles2d.AddByCenterRadius(Coordinate(profile15, 0.0, 0.0, 0.0, 0), Coordinate(profile15, 0.0, 0.0, 0.0, 1), 0.008)
13883: stepName = "profile15.Relations2d.AddFix"
13884: profile15.Relations2d.AddFix(circle16)
13885: stepName = "profile15.Dimensions.Constraint"
13886: profile15.Dimensions.Constraint = False
13887: stepName = "profile15.Dimensions.AddCircularDiameter"
13888: dimension17 = profile15.Dimensions.AddCircularDiameter(circle16)
13889: stepName = "profile15.End"
13890: validation18 = profile15.[End](12)
13891: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
13892: stepName = "profile15.Visible"
13893: profile15.Visible = False
13894: stepName = "helpers.BodyVolume"
13895: volume20 = BodyVolume(doc)
13896: stepName = "model.ExtrudedCutouts.AddThroughAll"
13897: feature19 = model.ExtrudedCutouts.AddThroughAll(profile15, 1, PlaneSide(plane13, 2, 2))
13898: stepName = "helpers.CheckFeature"
13899: CheckFeature(doc, feature19, volume20, "change", "model.ExtrudedCutouts.AddThroughAll", False)
            Case "E03a"
13901: stepName = "helpers.BasePlane"
13902: plane1 = BasePlane(doc, "XY")
13903: stepName = "doc.ProfileSets.Add"
13904: ps2 = doc.ProfileSets.Add()
13905: stepName = "ps2.Profiles.Add"
13906: profile3 = ps2.Profiles.Add(plane1)
13907: stepName = "profile3.Lines2d.AddBy2Points"
13908: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
13909: stepName = "profile3.Lines2d.AddBy2Points"
13910: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
13911: stepName = "profile3.Lines2d.AddBy2Points"
13912: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
13913: stepName = "profile3.Lines2d.AddBy2Points"
13914: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
13915: stepName = "profile3.Relations2d.AddKeypoint"
13916: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
13917: stepName = "profile3.Relations2d.AddKeypoint"
13918: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
13919: stepName = "profile3.Relations2d.AddKeypoint"
13920: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
13921: stepName = "profile3.Relations2d.AddKeypoint"
13922: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
13923: stepName = "profile3.Relations2d.AddFix"
13924: profile3.Relations2d.AddFix(line4)
13925: stepName = "profile3.Relations2d.AddFix"
13926: profile3.Relations2d.AddFix(line6)
13927: stepName = "profile3.Dimensions.Constraint"
13928: profile3.Dimensions.Constraint = False
13929: stepName = "profile3.Dimensions.AddLength"
13930: dimension8 = profile3.Dimensions.AddLength(line4)
13931: stepName = "profile3.Dimensions.AddLength"
13932: dimension9 = profile3.Dimensions.AddLength(line5)
13933: stepName = "profile3.End"
13934: validation10 = profile3.[End](12)
13935: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
13936: stepName = "profile3.Visible"
13937: profile3.Visible = False
13938: stepName = "helpers.BodyVolume"
13939: volume11 = BodyVolume(doc)
13940: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
13941: array302 = TypedArray("Profile", New Object() {profile3})
13942: model = doc.Models.AddFiniteExtrudedProtrusion(1, array302, PlaneSide(plane1, 2, 2), 0.01)
13943: stepName = "helpers.CheckFeature"
13944: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
13945: stepName = "model.ExtrudedProtrusions.Item"
13946: feature12 = model.ExtrudedProtrusions.Item(1)
13947: stepName = "helpers.BasePlane"
13948: plane13 = BasePlane(doc, "YZ")
13949: stepName = "doc.RefPlanes.AddParallelByDistance"
13950: plane14 = doc.RefPlanes.AddParallelByDistance(plane13, 0.03, PlaneSide(plane13, 0, 2))
13951: stepName = "helpers.BasePlane"
13952: plane15 = BasePlane(doc, "YZ")
13953: stepName = "doc.RefPlanes.AddParallelByDistance"
13954: plane16 = doc.RefPlanes.AddParallelByDistance(plane15, 0.03, PlaneSide(plane15, 0, 2))
13955: stepName = "helpers.SplitBody"
13956: SplitBody(doc, model, plane16)
            Case "E03b"
13958: stepName = "helpers.BasePlane"
13959: plane1 = BasePlane(doc, "XY")
13960: stepName = "doc.ProfileSets.Add"
13961: ps2 = doc.ProfileSets.Add()
13962: stepName = "ps2.Profiles.Add"
13963: profile3 = ps2.Profiles.Add(plane1)
13964: stepName = "profile3.Lines2d.AddBy2Points"
13965: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
13966: stepName = "profile3.Lines2d.AddBy2Points"
13967: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
13968: stepName = "profile3.Lines2d.AddBy2Points"
13969: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
13970: stepName = "profile3.Lines2d.AddBy2Points"
13971: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
13972: stepName = "profile3.Relations2d.AddKeypoint"
13973: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
13974: stepName = "profile3.Relations2d.AddKeypoint"
13975: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
13976: stepName = "profile3.Relations2d.AddKeypoint"
13977: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
13978: stepName = "profile3.Relations2d.AddKeypoint"
13979: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
13980: stepName = "profile3.Relations2d.AddFix"
13981: profile3.Relations2d.AddFix(line4)
13982: stepName = "profile3.Relations2d.AddFix"
13983: profile3.Relations2d.AddFix(line6)
13984: stepName = "profile3.Dimensions.Constraint"
13985: profile3.Dimensions.Constraint = False
13986: stepName = "profile3.Dimensions.AddLength"
13987: dimension8 = profile3.Dimensions.AddLength(line4)
13988: stepName = "profile3.Dimensions.AddLength"
13989: dimension9 = profile3.Dimensions.AddLength(line5)
13990: stepName = "profile3.End"
13991: validation10 = profile3.[End](12)
13992: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
13993: stepName = "profile3.Visible"
13994: profile3.Visible = False
13995: stepName = "helpers.BodyVolume"
13996: volume11 = BodyVolume(doc)
13997: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
13998: array303 = TypedArray("Profile", New Object() {profile3})
13999: model = doc.Models.AddFiniteExtrudedProtrusion(1, array303, PlaneSide(plane1, 2, 2), 0.01)
14000: stepName = "helpers.CheckFeature"
14001: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
14002: stepName = "model.ExtrudedProtrusions.Item"
14003: feature12 = model.ExtrudedProtrusions.Item(1)
14004: stepName = "helpers.BasePlane"
14005: plane13 = BasePlane(doc, "YZ")
14006: stepName = "doc.RefPlanes.AddParallelByDistance"
14007: plane14 = doc.RefPlanes.AddParallelByDistance(plane13, 0.03, PlaneSide(plane13, 0, 2))
14008: stepName = "helpers.BodyVolume"
14009: volume15 = BodyVolume(doc)
14010: stepName = "helpers.BasePlane"
14011: plane16 = BasePlane(doc, "YZ")
14012: stepName = "doc.RefPlanes.AddParallelByDistance"
14013: plane17 = doc.RefPlanes.AddParallelByDistance(plane16, 0.03, PlaneSide(plane16, 0, 2))
14014: stepName = "helpers.TrimBody"
14015: TrimBody(model, plane17, 5)
14016: stepName = "helpers.CheckFeature"
14017: CheckFeature(doc, model, volume15, "change", "trim", True)
            Case "E03c"
14019: stepName = "helpers.BasePlane"
14020: plane1 = BasePlane(doc, "XY")
14021: stepName = "doc.ProfileSets.Add"
14022: ps2 = doc.ProfileSets.Add()
14023: stepName = "ps2.Profiles.Add"
14024: profile3 = ps2.Profiles.Add(plane1)
14025: stepName = "profile3.Lines2d.AddBy2Points"
14026: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
14027: stepName = "profile3.Lines2d.AddBy2Points"
14028: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
14029: stepName = "profile3.Lines2d.AddBy2Points"
14030: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
14031: stepName = "profile3.Lines2d.AddBy2Points"
14032: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
14033: stepName = "profile3.Relations2d.AddKeypoint"
14034: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
14035: stepName = "profile3.Relations2d.AddKeypoint"
14036: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
14037: stepName = "profile3.Relations2d.AddKeypoint"
14038: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
14039: stepName = "profile3.Relations2d.AddKeypoint"
14040: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
14041: stepName = "profile3.Relations2d.AddFix"
14042: profile3.Relations2d.AddFix(line4)
14043: stepName = "profile3.Relations2d.AddFix"
14044: profile3.Relations2d.AddFix(line6)
14045: stepName = "profile3.Dimensions.Constraint"
14046: profile3.Dimensions.Constraint = False
14047: stepName = "profile3.Dimensions.AddLength"
14048: dimension8 = profile3.Dimensions.AddLength(line4)
14049: stepName = "profile3.Dimensions.AddLength"
14050: dimension9 = profile3.Dimensions.AddLength(line5)
14051: stepName = "profile3.End"
14052: validation10 = profile3.[End](12)
14053: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
14054: stepName = "profile3.Visible"
14055: profile3.Visible = False
14056: stepName = "helpers.BodyVolume"
14057: volume11 = BodyVolume(doc)
14058: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
14059: array304 = TypedArray("Profile", New Object() {profile3})
14060: model = doc.Models.AddFiniteExtrudedProtrusion(1, array304, PlaneSide(plane1, 2, 2), 0.01)
14061: stepName = "helpers.CheckFeature"
14062: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
14063: stepName = "model.ExtrudedProtrusions.Item"
14064: feature12 = model.ExtrudedProtrusions.Item(1)
14065: stepName = "helpers.BasePlane"
14066: plane13 = BasePlane(doc, "YZ")
14067: stepName = "doc.RefPlanes.AddParallelByDistance"
14068: plane14 = doc.RefPlanes.AddParallelByDistance(plane13, 0.03, PlaneSide(plane13, 0, 2))
14069: stepName = "helpers.BodyVolume"
14070: volume15 = BodyVolume(doc)
14071: stepName = "helpers.BasePlane"
14072: plane16 = BasePlane(doc, "YZ")
14073: stepName = "doc.RefPlanes.AddParallelByDistance"
14074: plane17 = doc.RefPlanes.AddParallelByDistance(plane16, 0.03, PlaneSide(plane16, 0, 2))
14075: stepName = "helpers.TrimBody"
14076: TrimBody(model, plane17, 4)
14077: stepName = "helpers.CheckFeature"
14078: CheckFeature(doc, model, volume15, "change", "trim", True)
            Case "E03d"
14080: stepName = "helpers.BasePlane"
14081: plane1 = BasePlane(doc, "XY")
14082: stepName = "doc.ProfileSets.Add"
14083: ps2 = doc.ProfileSets.Add()
14084: stepName = "ps2.Profiles.Add"
14085: profile3 = ps2.Profiles.Add(plane1)
14086: stepName = "profile3.Lines2d.AddBy2Points"
14087: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
14088: stepName = "profile3.Lines2d.AddBy2Points"
14089: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
14090: stepName = "profile3.Lines2d.AddBy2Points"
14091: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
14092: stepName = "profile3.Lines2d.AddBy2Points"
14093: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
14094: stepName = "profile3.Relations2d.AddKeypoint"
14095: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
14096: stepName = "profile3.Relations2d.AddKeypoint"
14097: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
14098: stepName = "profile3.Relations2d.AddKeypoint"
14099: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
14100: stepName = "profile3.Relations2d.AddKeypoint"
14101: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
14102: stepName = "profile3.Relations2d.AddFix"
14103: profile3.Relations2d.AddFix(line4)
14104: stepName = "profile3.Relations2d.AddFix"
14105: profile3.Relations2d.AddFix(line6)
14106: stepName = "profile3.Dimensions.Constraint"
14107: profile3.Dimensions.Constraint = False
14108: stepName = "profile3.Dimensions.AddLength"
14109: dimension8 = profile3.Dimensions.AddLength(line4)
14110: stepName = "profile3.Dimensions.AddLength"
14111: dimension9 = profile3.Dimensions.AddLength(line5)
14112: stepName = "profile3.End"
14113: validation10 = profile3.[End](12)
14114: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
14115: stepName = "profile3.Visible"
14116: profile3.Visible = False
14117: stepName = "helpers.BodyVolume"
14118: volume11 = BodyVolume(doc)
14119: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
14120: array305 = TypedArray("Profile", New Object() {profile3})
14121: model = doc.Models.AddFiniteExtrudedProtrusion(1, array305, PlaneSide(plane1, 2, 2), 0.01)
14122: stepName = "helpers.CheckFeature"
14123: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
14124: stepName = "model.ExtrudedProtrusions.Item"
14125: feature12 = model.ExtrudedProtrusions.Item(1)
14126: stepName = "helpers.BasePlane"
14127: plane13 = BasePlane(doc, "YZ")
14128: stepName = "doc.RefPlanes.AddParallelByDistance"
14129: plane14 = doc.RefPlanes.AddParallelByDistance(plane13, 0.03, PlaneSide(plane13, 0, 2))
14130: stepName = "helpers.FaceAt"
14131: face15 = FaceAt(model, 0.05, 0.03, 0.01, 0, 0, 1)
14132: stepName = "helpers.BasePlane"
14133: plane16 = BasePlane(doc, "YZ")
14134: stepName = "doc.RefPlanes.AddParallelByDistance"
14135: plane17 = doc.RefPlanes.AddParallelByDistance(plane16, 0.03, PlaneSide(plane16, 0, 2))
14136: stepName = "helpers.SplitFaceBy"
14137: SplitFaceBy(model, face15, plane17)
            Case "E03e"
14139: stepName = "helpers.BasePlane"
14140: plane1 = BasePlane(doc, "XY")
14141: stepName = "doc.ProfileSets.Add"
14142: ps2 = doc.ProfileSets.Add()
14143: stepName = "ps2.Profiles.Add"
14144: profile3 = ps2.Profiles.Add(plane1)
14145: stepName = "profile3.Lines2d.AddBy2Points"
14146: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
14147: stepName = "profile3.Lines2d.AddBy2Points"
14148: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
14149: stepName = "profile3.Lines2d.AddBy2Points"
14150: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
14151: stepName = "profile3.Lines2d.AddBy2Points"
14152: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
14153: stepName = "profile3.Relations2d.AddKeypoint"
14154: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
14155: stepName = "profile3.Relations2d.AddKeypoint"
14156: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
14157: stepName = "profile3.Relations2d.AddKeypoint"
14158: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
14159: stepName = "profile3.Relations2d.AddKeypoint"
14160: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
14161: stepName = "profile3.Relations2d.AddFix"
14162: profile3.Relations2d.AddFix(line4)
14163: stepName = "profile3.Relations2d.AddFix"
14164: profile3.Relations2d.AddFix(line6)
14165: stepName = "profile3.Dimensions.Constraint"
14166: profile3.Dimensions.Constraint = False
14167: stepName = "profile3.Dimensions.AddLength"
14168: dimension8 = profile3.Dimensions.AddLength(line4)
14169: stepName = "profile3.Dimensions.AddLength"
14170: dimension9 = profile3.Dimensions.AddLength(line5)
14171: stepName = "profile3.End"
14172: validation10 = profile3.[End](12)
14173: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
14174: stepName = "profile3.Visible"
14175: profile3.Visible = False
14176: stepName = "helpers.BodyVolume"
14177: volume11 = BodyVolume(doc)
14178: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
14179: array306 = TypedArray("Profile", New Object() {profile3})
14180: model = doc.Models.AddFiniteExtrudedProtrusion(1, array306, PlaneSide(plane1, 2, 2), 0.01)
14181: stepName = "helpers.CheckFeature"
14182: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
14183: stepName = "model.ExtrudedProtrusions.Item"
14184: feature12 = model.ExtrudedProtrusions.Item(1)
14185: stepName = "helpers.BasePlane"
14186: plane13 = BasePlane(doc, "YZ")
14187: stepName = "doc.RefPlanes.AddParallelByDistance"
14188: plane14 = doc.RefPlanes.AddParallelByDistance(plane13, 0.03, PlaneSide(plane13, 0, 2))
14189: stepName = "helpers.BasePlane"
14190: plane15 = BasePlane(doc, "XY")
14191: stepName = "doc.ProfileSets.Add"
14192: ps16 = doc.ProfileSets.Add()
14193: stepName = "ps16.Profiles.Add"
14194: profile17 = ps16.Profiles.Add(plane15)
14195: stepName = "profile17.Lines2d.AddBy2Points"
14196: line18 = profile17.Lines2d.AddBy2Points(Coordinate(profile17, 0.03, -0.01, 0.0, 0), Coordinate(profile17, 0.03, -0.01, 0.0, 1), Coordinate(profile17, 0.03, 0.07, 0.0, 0), Coordinate(profile17, 0.03, 0.07, 0.0, 1))
14197: stepName = "profile17.Dimensions.Constraint"
14198: profile17.Dimensions.Constraint = False
14199: stepName = "profile17.Dimensions.AddLength"
14200: dimension19 = profile17.Dimensions.AddLength(line18)
14201: stepName = "profile17.Relations2d.AddFix"
14202: profile17.Relations2d.AddFix(line18)
14203: stepName = "profile17.End"
14204: validation20 = profile17.[End](12)
14205: If CInt(validation20) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation20))
14206: stepName = "profile17.Visible"
14207: profile17.Visible = False
14208: stepName = "helpers.SurfaceBody"
14209: surface21 = SurfaceBody(doc, profile17, PlaneSide(plane15, 2, 3), 0.03)
14210: stepName = "helpers.SplitBody"
14211: SplitBody(doc, model, surface21)
            Case "F01a"
14213: stepName = "helpers.BasePlane"
14214: plane1 = BasePlane(doc, "XY")
14215: stepName = "doc.ProfileSets.Add"
14216: ps2 = doc.ProfileSets.Add()
14217: stepName = "ps2.Profiles.Add"
14218: profile3 = ps2.Profiles.Add(plane1)
14219: stepName = "profile3.Lines2d.AddBy2Points"
14220: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
14221: stepName = "profile3.Lines2d.AddBy2Points"
14222: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
14223: stepName = "profile3.Lines2d.AddBy2Points"
14224: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
14225: stepName = "profile3.Lines2d.AddBy2Points"
14226: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
14227: stepName = "profile3.Relations2d.AddKeypoint"
14228: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
14229: stepName = "profile3.Relations2d.AddKeypoint"
14230: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
14231: stepName = "profile3.Relations2d.AddKeypoint"
14232: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
14233: stepName = "profile3.Relations2d.AddKeypoint"
14234: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
14235: stepName = "profile3.Relations2d.AddFix"
14236: profile3.Relations2d.AddFix(line4)
14237: stepName = "profile3.Relations2d.AddFix"
14238: profile3.Relations2d.AddFix(line6)
14239: stepName = "profile3.Dimensions.Constraint"
14240: profile3.Dimensions.Constraint = False
14241: stepName = "profile3.Dimensions.AddLength"
14242: dimension8 = profile3.Dimensions.AddLength(line4)
14243: stepName = "profile3.Dimensions.AddLength"
14244: dimension9 = profile3.Dimensions.AddLength(line5)
14245: stepName = "profile3.End"
14246: validation10 = profile3.[End](12)
14247: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
14248: stepName = "profile3.Visible"
14249: profile3.Visible = False
14250: stepName = "helpers.BodyVolume"
14251: volume11 = BodyVolume(doc)
14252: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
14253: array307 = TypedArray("Profile", New Object() {profile3})
14254: model = doc.Models.AddFiniteExtrudedProtrusion(1, array307, PlaneSide(plane1, 2, 2), 0.01)
14255: stepName = "helpers.CheckFeature"
14256: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
14257: stepName = "model.ExtrudedProtrusions.Item"
14258: feature12 = model.ExtrudedProtrusions.Item(1)
            Case "F01b"
14260: stepName = "helpers.BasePlane"
14261: plane1 = BasePlane(doc, "XY")
14262: stepName = "doc.ProfileSets.Add"
14263: ps2 = doc.ProfileSets.Add()
14264: stepName = "ps2.Profiles.Add"
14265: profile3 = ps2.Profiles.Add(plane1)
14266: stepName = "profile3.Lines2d.AddBy2Points"
14267: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
14268: stepName = "profile3.Lines2d.AddBy2Points"
14269: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
14270: stepName = "profile3.Lines2d.AddBy2Points"
14271: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
14272: stepName = "profile3.Lines2d.AddBy2Points"
14273: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
14274: stepName = "profile3.Relations2d.AddKeypoint"
14275: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
14276: stepName = "profile3.Relations2d.AddKeypoint"
14277: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
14278: stepName = "profile3.Relations2d.AddKeypoint"
14279: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
14280: stepName = "profile3.Relations2d.AddKeypoint"
14281: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
14282: stepName = "profile3.Relations2d.AddFix"
14283: profile3.Relations2d.AddFix(line4)
14284: stepName = "profile3.Relations2d.AddFix"
14285: profile3.Relations2d.AddFix(line6)
14286: stepName = "profile3.Dimensions.Constraint"
14287: profile3.Dimensions.Constraint = False
14288: stepName = "profile3.Dimensions.AddLength"
14289: dimension8 = profile3.Dimensions.AddLength(line4)
14290: stepName = "profile3.Dimensions.AddLength"
14291: dimension9 = profile3.Dimensions.AddLength(line5)
14292: stepName = "profile3.End"
14293: validation10 = profile3.[End](12)
14294: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
14295: stepName = "profile3.Visible"
14296: profile3.Visible = False
14297: stepName = "helpers.BodyVolume"
14298: volume11 = BodyVolume(doc)
14299: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
14300: array308 = TypedArray("Profile", New Object() {profile3})
14301: model = doc.Models.AddFiniteExtrudedProtrusion(1, array308, PlaneSide(plane1, 2, 2), 0.012)
14302: stepName = "helpers.CheckFeature"
14303: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
14304: stepName = "model.ExtrudedProtrusions.Item"
14305: feature12 = model.ExtrudedProtrusions.Item(1)
            Case "F04a"
14307: stepName = "helpers.BasePlane"
14308: plane1 = BasePlane(doc, "XY")
14309: stepName = "doc.ProfileSets.Add"
14310: ps2 = doc.ProfileSets.Add()
14311: stepName = "ps2.Profiles.Add"
14312: profile3 = ps2.Profiles.Add(plane1)
14313: stepName = "profile3.Lines2d.AddBy2Points"
14314: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
14315: stepName = "profile3.Lines2d.AddBy2Points"
14316: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
14317: stepName = "profile3.Lines2d.AddBy2Points"
14318: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
14319: stepName = "profile3.Lines2d.AddBy2Points"
14320: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
14321: stepName = "profile3.Relations2d.AddKeypoint"
14322: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
14323: stepName = "profile3.Relations2d.AddKeypoint"
14324: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
14325: stepName = "profile3.Relations2d.AddKeypoint"
14326: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
14327: stepName = "profile3.Relations2d.AddKeypoint"
14328: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
14329: stepName = "profile3.Relations2d.AddFix"
14330: profile3.Relations2d.AddFix(line4)
14331: stepName = "profile3.Relations2d.AddFix"
14332: profile3.Relations2d.AddFix(line6)
14333: stepName = "profile3.Dimensions.Constraint"
14334: profile3.Dimensions.Constraint = False
14335: stepName = "profile3.Dimensions.AddLength"
14336: dimension8 = profile3.Dimensions.AddLength(line4)
14337: stepName = "profile3.Dimensions.AddLength"
14338: dimension9 = profile3.Dimensions.AddLength(line5)
14339: stepName = "profile3.End"
14340: validation10 = profile3.[End](12)
14341: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
14342: stepName = "profile3.Visible"
14343: profile3.Visible = False
14344: stepName = "helpers.BodyVolume"
14345: volume11 = BodyVolume(doc)
14346: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
14347: array309 = TypedArray("Profile", New Object() {profile3})
14348: model = doc.Models.AddFiniteExtrudedProtrusion(1, array309, PlaneSide(plane1, 2, 2), 0.01)
14349: stepName = "helpers.CheckFeature"
14350: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
14351: stepName = "model.ExtrudedProtrusions.Item"
14352: feature12 = model.ExtrudedProtrusions.Item(1)
14353: stepName = "helpers.FaceAt"
14354: face13 = FaceAt(model, 0.0, 0.0, 0.01, 0, 0, 1)
14355: stepName = "doc.RefPlanes.AddParallelByDistance"
14356: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
14357: stepName = "doc.ProfileSets.Add"
14358: ps15 = doc.ProfileSets.Add()
14359: stepName = "ps15.Profiles.Add"
14360: profile16 = ps15.Profiles.Add(plane14)
14361: stepName = "profile16.Holes2d.Add"
14362: point17 = profile16.Holes2d.Add(Coordinate(profile16, 0.0, 0.0, 0.01, 0), Coordinate(profile16, 0.0, 0.0, 0.01, 1))
14363: stepName = "profile16.End"
14364: validation18 = profile16.[End](1)
14365: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
14366: stepName = "profile16.Visible"
14367: profile16.Visible = False
14368: stepName = "doc.HoleDataCollection.Add"
14369: holedata19 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.005, 0.0, 0.0, 0.0, 0.0, 0)
14370: stepName = "helpers.BodyVolume"
14371: volume21 = BodyVolume(doc)
14372: stepName = "model.Holes.AddThroughAll"
14373: hole20 = model.Holes.AddThroughAll(profile16, 1, holedata19)
14374: stepName = "helpers.CheckFeature"
14375: CheckFeature(doc, hole20, volume21, "change", "model.Holes.AddThroughAll", False)
            Case "F04b"
14377: stepName = "helpers.BasePlane"
14378: plane1 = BasePlane(doc, "XY")
14379: stepName = "doc.ProfileSets.Add"
14380: ps2 = doc.ProfileSets.Add()
14381: stepName = "ps2.Profiles.Add"
14382: profile3 = ps2.Profiles.Add(plane1)
14383: stepName = "profile3.Lines2d.AddBy2Points"
14384: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
14385: stepName = "profile3.Lines2d.AddBy2Points"
14386: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
14387: stepName = "profile3.Lines2d.AddBy2Points"
14388: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
14389: stepName = "profile3.Lines2d.AddBy2Points"
14390: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
14391: stepName = "profile3.Relations2d.AddKeypoint"
14392: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
14393: stepName = "profile3.Relations2d.AddKeypoint"
14394: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
14395: stepName = "profile3.Relations2d.AddKeypoint"
14396: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
14397: stepName = "profile3.Relations2d.AddKeypoint"
14398: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
14399: stepName = "profile3.Relations2d.AddFix"
14400: profile3.Relations2d.AddFix(line4)
14401: stepName = "profile3.Relations2d.AddFix"
14402: profile3.Relations2d.AddFix(line6)
14403: stepName = "profile3.Dimensions.Constraint"
14404: profile3.Dimensions.Constraint = False
14405: stepName = "profile3.Dimensions.AddLength"
14406: dimension8 = profile3.Dimensions.AddLength(line4)
14407: stepName = "profile3.Dimensions.AddLength"
14408: dimension9 = profile3.Dimensions.AddLength(line5)
14409: stepName = "profile3.End"
14410: validation10 = profile3.[End](12)
14411: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
14412: stepName = "profile3.Visible"
14413: profile3.Visible = False
14414: stepName = "helpers.BodyVolume"
14415: volume11 = BodyVolume(doc)
14416: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
14417: array310 = TypedArray("Profile", New Object() {profile3})
14418: model = doc.Models.AddFiniteExtrudedProtrusion(1, array310, PlaneSide(plane1, 2, 2), 0.01)
14419: stepName = "helpers.CheckFeature"
14420: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
14421: stepName = "model.ExtrudedProtrusions.Item"
14422: feature12 = model.ExtrudedProtrusions.Item(1)
14423: stepName = "helpers.FaceAt"
14424: face13 = FaceAt(model, 0.0, 0.0, 0.01, 0, 0, 1)
14425: stepName = "doc.RefPlanes.AddParallelByDistance"
14426: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
14427: stepName = "doc.ProfileSets.Add"
14428: ps15 = doc.ProfileSets.Add()
14429: stepName = "ps15.Profiles.Add"
14430: profile16 = ps15.Profiles.Add(plane14)
14431: stepName = "profile16.Holes2d.Add"
14432: point17 = profile16.Holes2d.Add(Coordinate(profile16, 0.0, 0.0, 0.01, 0), Coordinate(profile16, 0.0, 0.0, 0.01, 1))
14433: stepName = "profile16.End"
14434: validation18 = profile16.[End](1)
14435: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
14436: stepName = "profile16.Visible"
14437: profile16.Visible = False
14438: stepName = "doc.HoleDataCollection.Add"
14439: holedata19 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igCounterboreHole"), 0.005, 0.009, 0.003, 0.0, 0.0, 0)
14440: stepName = "helpers.BodyVolume"
14441: volume21 = BodyVolume(doc)
14442: stepName = "model.Holes.AddThroughAll"
14443: hole20 = model.Holes.AddThroughAll(profile16, 1, holedata19)
14444: stepName = "helpers.CheckFeature"
14445: CheckFeature(doc, hole20, volume21, "change", "model.Holes.AddThroughAll", False)
            Case "F04c"
14447: stepName = "helpers.BasePlane"
14448: plane1 = BasePlane(doc, "XY")
14449: stepName = "doc.ProfileSets.Add"
14450: ps2 = doc.ProfileSets.Add()
14451: stepName = "ps2.Profiles.Add"
14452: profile3 = ps2.Profiles.Add(plane1)
14453: stepName = "profile3.Lines2d.AddBy2Points"
14454: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
14455: stepName = "profile3.Lines2d.AddBy2Points"
14456: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
14457: stepName = "profile3.Lines2d.AddBy2Points"
14458: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
14459: stepName = "profile3.Lines2d.AddBy2Points"
14460: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
14461: stepName = "profile3.Relations2d.AddKeypoint"
14462: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
14463: stepName = "profile3.Relations2d.AddKeypoint"
14464: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
14465: stepName = "profile3.Relations2d.AddKeypoint"
14466: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
14467: stepName = "profile3.Relations2d.AddKeypoint"
14468: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
14469: stepName = "profile3.Relations2d.AddFix"
14470: profile3.Relations2d.AddFix(line4)
14471: stepName = "profile3.Relations2d.AddFix"
14472: profile3.Relations2d.AddFix(line6)
14473: stepName = "profile3.Dimensions.Constraint"
14474: profile3.Dimensions.Constraint = False
14475: stepName = "profile3.Dimensions.AddLength"
14476: dimension8 = profile3.Dimensions.AddLength(line4)
14477: stepName = "profile3.Dimensions.AddLength"
14478: dimension9 = profile3.Dimensions.AddLength(line5)
14479: stepName = "profile3.End"
14480: validation10 = profile3.[End](12)
14481: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
14482: stepName = "profile3.Visible"
14483: profile3.Visible = False
14484: stepName = "helpers.BodyVolume"
14485: volume11 = BodyVolume(doc)
14486: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
14487: array311 = TypedArray("Profile", New Object() {profile3})
14488: model = doc.Models.AddFiniteExtrudedProtrusion(1, array311, PlaneSide(plane1, 2, 2), 0.01)
14489: stepName = "helpers.CheckFeature"
14490: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
14491: stepName = "model.ExtrudedProtrusions.Item"
14492: feature12 = model.ExtrudedProtrusions.Item(1)
14493: stepName = "helpers.FaceAt"
14494: face13 = FaceAt(model, 0.0, 0.0, 0.01, 0, 0, 1)
14495: stepName = "doc.RefPlanes.AddParallelByDistance"
14496: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
14497: stepName = "doc.ProfileSets.Add"
14498: ps15 = doc.ProfileSets.Add()
14499: stepName = "ps15.Profiles.Add"
14500: profile16 = ps15.Profiles.Add(plane14)
14501: stepName = "profile16.Holes2d.Add"
14502: point17 = profile16.Holes2d.Add(Coordinate(profile16, 0.0, 0.0, 0.01, 0), Coordinate(profile16, 0.0, 0.0, 0.01, 1))
14503: stepName = "profile16.End"
14504: validation18 = profile16.[End](1)
14505: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
14506: stepName = "profile16.Visible"
14507: profile16.Visible = False
14508: stepName = "doc.HoleDataCollection.Add"
14509: holedata19 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.005, 0.0, 0.0, 0.0, 0.0, 0)
14510: stepName = "helpers.BodyVolume"
14511: volume21 = BodyVolume(doc)
14512: stepName = "model.Holes.AddFinite"
14513: hole20 = model.Holes.AddFinite(profile16, 1, 0.006, holedata19)
14514: stepName = "helpers.CheckFeature"
14515: CheckFeature(doc, hole20, volume21, "change", "model.Holes.AddFinite", False)
            Case "F04d"
14517: stepName = "helpers.BasePlane"
14518: plane1 = BasePlane(doc, "XY")
14519: stepName = "doc.ProfileSets.Add"
14520: ps2 = doc.ProfileSets.Add()
14521: stepName = "ps2.Profiles.Add"
14522: profile3 = ps2.Profiles.Add(plane1)
14523: stepName = "profile3.Lines2d.AddBy2Points"
14524: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
14525: stepName = "profile3.Lines2d.AddBy2Points"
14526: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
14527: stepName = "profile3.Lines2d.AddBy2Points"
14528: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
14529: stepName = "profile3.Lines2d.AddBy2Points"
14530: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
14531: stepName = "profile3.Relations2d.AddKeypoint"
14532: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
14533: stepName = "profile3.Relations2d.AddKeypoint"
14534: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
14535: stepName = "profile3.Relations2d.AddKeypoint"
14536: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
14537: stepName = "profile3.Relations2d.AddKeypoint"
14538: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
14539: stepName = "profile3.Relations2d.AddFix"
14540: profile3.Relations2d.AddFix(line4)
14541: stepName = "profile3.Relations2d.AddFix"
14542: profile3.Relations2d.AddFix(line6)
14543: stepName = "profile3.Dimensions.Constraint"
14544: profile3.Dimensions.Constraint = False
14545: stepName = "profile3.Dimensions.AddLength"
14546: dimension8 = profile3.Dimensions.AddLength(line4)
14547: stepName = "profile3.Dimensions.AddLength"
14548: dimension9 = profile3.Dimensions.AddLength(line5)
14549: stepName = "profile3.End"
14550: validation10 = profile3.[End](12)
14551: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
14552: stepName = "profile3.Visible"
14553: profile3.Visible = False
14554: stepName = "helpers.BodyVolume"
14555: volume11 = BodyVolume(doc)
14556: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
14557: array312 = TypedArray("Profile", New Object() {profile3})
14558: model = doc.Models.AddFiniteExtrudedProtrusion(1, array312, PlaneSide(plane1, 2, 2), 0.01)
14559: stepName = "helpers.CheckFeature"
14560: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
14561: stepName = "model.ExtrudedProtrusions.Item"
14562: feature12 = model.ExtrudedProtrusions.Item(1)
14563: stepName = "helpers.FaceAt"
14564: face13 = FaceAt(model, 0.0, 0.0, 0.01, 0, 0, 1)
14565: stepName = "doc.RefPlanes.AddParallelByDistance"
14566: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
14567: stepName = "doc.ProfileSets.Add"
14568: ps15 = doc.ProfileSets.Add()
14569: stepName = "ps15.Profiles.Add"
14570: profile16 = ps15.Profiles.Add(plane14)
14571: stepName = "profile16.Holes2d.Add"
14572: point17 = profile16.Holes2d.Add(Coordinate(profile16, 0.0, 0.0, 0.01, 0), Coordinate(profile16, 0.0, 0.0, 0.01, 1))
14573: stepName = "profile16.End"
14574: validation18 = profile16.[End](1)
14575: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
14576: stepName = "profile16.Visible"
14577: profile16.Visible = False
14578: stepName = "doc.HoleDataCollection.Add"
14579: holedata19 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.005, 0.0, 0.0, 0.0, 0.0, 0)
14580: stepName = "helpers.FaceAt"
14581: face21 = FaceAt(model, 0.0, 0.0, 0.01, 0, 0, 1)
14582: stepName = "helpers.FaceAt"
14583: face22 = FaceAt(model, 0.0, 0.0, 0.0, 0, 0, -1)
14584: stepName = "helpers.BodyVolume"
14585: volume23 = BodyVolume(doc)
14586: stepName = "model.Holes.AddFromTo"
14587: hole20 = model.Holes.AddFromTo(profile16, face21, face22, holedata19)
14588: stepName = "helpers.CheckFeature"
14589: CheckFeature(doc, hole20, volume23, "change", "model.Holes.AddFromTo", False)
            Case "F04e"
14591: stepName = "helpers.BasePlane"
14592: plane1 = BasePlane(doc, "XY")
14593: stepName = "doc.ProfileSets.Add"
14594: ps2 = doc.ProfileSets.Add()
14595: stepName = "ps2.Profiles.Add"
14596: profile3 = ps2.Profiles.Add(plane1)
14597: stepName = "profile3.Lines2d.AddBy2Points"
14598: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
14599: stepName = "profile3.Lines2d.AddBy2Points"
14600: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
14601: stepName = "profile3.Lines2d.AddBy2Points"
14602: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
14603: stepName = "profile3.Lines2d.AddBy2Points"
14604: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
14605: stepName = "profile3.Relations2d.AddKeypoint"
14606: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
14607: stepName = "profile3.Relations2d.AddKeypoint"
14608: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
14609: stepName = "profile3.Relations2d.AddKeypoint"
14610: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
14611: stepName = "profile3.Relations2d.AddKeypoint"
14612: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
14613: stepName = "profile3.Relations2d.AddFix"
14614: profile3.Relations2d.AddFix(line4)
14615: stepName = "profile3.Relations2d.AddFix"
14616: profile3.Relations2d.AddFix(line6)
14617: stepName = "profile3.Dimensions.Constraint"
14618: profile3.Dimensions.Constraint = False
14619: stepName = "profile3.Dimensions.AddLength"
14620: dimension8 = profile3.Dimensions.AddLength(line4)
14621: stepName = "profile3.Dimensions.AddLength"
14622: dimension9 = profile3.Dimensions.AddLength(line5)
14623: stepName = "profile3.End"
14624: validation10 = profile3.[End](12)
14625: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
14626: stepName = "profile3.Visible"
14627: profile3.Visible = False
14628: stepName = "helpers.BodyVolume"
14629: volume11 = BodyVolume(doc)
14630: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
14631: array313 = TypedArray("Profile", New Object() {profile3})
14632: model = doc.Models.AddFiniteExtrudedProtrusion(1, array313, PlaneSide(plane1, 2, 2), 0.01)
14633: stepName = "helpers.CheckFeature"
14634: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
14635: stepName = "model.ExtrudedProtrusions.Item"
14636: feature12 = model.ExtrudedProtrusions.Item(1)
14637: stepName = "helpers.FaceAt"
14638: face13 = FaceAt(model, 0.0, 0.0, 0.01, 0, 0, 1)
14639: stepName = "doc.RefPlanes.AddParallelByDistance"
14640: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
14641: stepName = "doc.ProfileSets.Add"
14642: ps15 = doc.ProfileSets.Add()
14643: stepName = "ps15.Profiles.Add"
14644: profile16 = ps15.Profiles.Add(plane14)
14645: stepName = "profile16.Holes2d.Add"
14646: point17 = profile16.Holes2d.Add(Coordinate(profile16, 0.0, 0.0, 0.01, 0), Coordinate(profile16, 0.0, 0.0, 0.01, 1))
14647: stepName = "profile16.End"
14648: validation18 = profile16.[End](1)
14649: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
14650: stepName = "profile16.Visible"
14651: profile16.Visible = False
14652: stepName = "doc.HoleDataCollection.Add"
14653: holedata19 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.005, 0.0, 0.0, 0.0, 0.0, 118)
14654: stepName = "helpers.BodyVolume"
14655: volume21 = BodyVolume(doc)
14656: stepName = "model.Holes.AddFinite"
14657: hole20 = model.Holes.AddFinite(profile16, 1, 0.006, holedata19)
14658: stepName = "helpers.CheckFeature"
14659: CheckFeature(doc, hole20, volume21, "change", "model.Holes.AddFinite", False)
            Case "F10a"
14661: stepName = "helpers.ComponentFile"
14662: filename1 = ComponentFile(doc, "F10a-block")
14663: stepName = "doc.Occurrences.AddByFilename"
14664: occurrence2 = doc.Occurrences.AddByFilename(filename1)
14665: stepName = "helpers.ClearInitialRelations"
14666: ClearInitialRelations(occurrence2)
14667: stepName = "occurrence2.PutTransform"
14668: occurrence2.PutTransform(0, 0, 0, 0, 0, 0)
14669: stepName = "doc.Relations3d.AddGround"
14670: ground3 = doc.Relations3d.AddGround(occurrence2)
14671: stepName = "helpers.ComponentFile"
14672: filename4 = ComponentFile(doc, "F10a-pin")
14673: stepName = "doc.Occurrences.AddByFilename"
14674: occurrence5 = doc.Occurrences.AddByFilename(filename4)
14675: stepName = "helpers.ClearInitialRelations"
14676: ClearInitialRelations(occurrence5)
14677: stepName = "occurrence5.PutTransform"
14678: occurrence5.PutTransform(0, 0, 0, 0, 0, 0)
14679: stepName = "helpers.FusionJoint"
14680: FusionJoint(doc, occurrence2, occurrence5, "rigid", 0.0)
14681: stepName = "helpers.CheckAssembly"
14682: CheckAssembly(doc, 2, 4, 3)
            Case "F10b"
14684: stepName = "helpers.ComponentFile"
14685: filename1 = ComponentFile(doc, "F10b-block")
14686: stepName = "doc.Occurrences.AddByFilename"
14687: occurrence2 = doc.Occurrences.AddByFilename(filename1)
14688: stepName = "helpers.ClearInitialRelations"
14689: ClearInitialRelations(occurrence2)
14690: stepName = "occurrence2.PutTransform"
14691: occurrence2.PutTransform(0, 0, 0, 0, 0, 0)
14692: stepName = "doc.Relations3d.AddGround"
14693: ground3 = doc.Relations3d.AddGround(occurrence2)
14694: stepName = "helpers.ComponentFile"
14695: filename4 = ComponentFile(doc, "F10b-pin")
14696: stepName = "doc.Occurrences.AddByFilename"
14697: occurrence5 = doc.Occurrences.AddByFilename(filename4)
14698: stepName = "helpers.ClearInitialRelations"
14699: ClearInitialRelations(occurrence5)
14700: stepName = "occurrence5.PutTransform"
14701: occurrence5.PutTransform(0, 0, 0, 0, 0, 0)
14702: stepName = "helpers.FusionJoint"
14703: FusionJoint(doc, occurrence2, occurrence5, "revolute", 0.0)
14704: stepName = "helpers.CheckAssembly"
14705: CheckAssembly(doc, 2, 3, 2)
            Case "F10c"
14707: stepName = "helpers.ComponentFile"
14708: filename1 = ComponentFile(doc, "F10c-block")
14709: stepName = "doc.Occurrences.AddByFilename"
14710: occurrence2 = doc.Occurrences.AddByFilename(filename1)
14711: stepName = "helpers.ClearInitialRelations"
14712: ClearInitialRelations(occurrence2)
14713: stepName = "occurrence2.PutTransform"
14714: occurrence2.PutTransform(0, 0, 0, 0, 0, 0)
14715: stepName = "doc.Relations3d.AddGround"
14716: ground3 = doc.Relations3d.AddGround(occurrence2)
14717: stepName = "helpers.ComponentFile"
14718: filename4 = ComponentFile(doc, "F10c-pin")
14719: stepName = "doc.Occurrences.AddByFilename"
14720: occurrence5 = doc.Occurrences.AddByFilename(filename4)
14721: stepName = "helpers.ClearInitialRelations"
14722: ClearInitialRelations(occurrence5)
14723: stepName = "occurrence5.PutTransform"
14724: occurrence5.PutTransform(0, 0, 0, 0, 0, 0)
14725: stepName = "helpers.FusionJoint"
14726: FusionJoint(doc, occurrence2, occurrence5, "slider", 0.0)
14727: stepName = "helpers.CheckAssembly"
14728: CheckAssembly(doc, 2, 3, 2)
            Case "F10d"
14730: stepName = "helpers.ComponentFile"
14731: filename1 = ComponentFile(doc, "F10d-block")
14732: stepName = "doc.Occurrences.AddByFilename"
14733: occurrence2 = doc.Occurrences.AddByFilename(filename1)
14734: stepName = "helpers.ClearInitialRelations"
14735: ClearInitialRelations(occurrence2)
14736: stepName = "occurrence2.PutTransform"
14737: occurrence2.PutTransform(0, 0, 0, 0, 0, 0)
14738: stepName = "doc.Relations3d.AddGround"
14739: ground3 = doc.Relations3d.AddGround(occurrence2)
14740: stepName = "helpers.ComponentFile"
14741: filename4 = ComponentFile(doc, "F10d-pin")
14742: stepName = "doc.Occurrences.AddByFilename"
14743: occurrence5 = doc.Occurrences.AddByFilename(filename4)
14744: stepName = "helpers.ClearInitialRelations"
14745: ClearInitialRelations(occurrence5)
14746: stepName = "occurrence5.PutTransform"
14747: occurrence5.PutTransform(0, 0, 0, 0, 0, 0)
14748: stepName = "helpers.FusionJoint"
14749: FusionJoint(doc, occurrence2, occurrence5, "rigid", 0.0)
14750: stepName = "ground3.Delete"
14751: ground3.Delete()
14752: stepName = "helpers.CheckAssembly"
14753: CheckAssembly(doc, 2, 3, 3)
            Case "F10e"
14755: stepName = "helpers.ComponentFile"
14756: filename1 = ComponentFile(doc, "F10e-block")
14757: stepName = "doc.Occurrences.AddByFilename"
14758: occurrence2 = doc.Occurrences.AddByFilename(filename1)
14759: stepName = "helpers.ClearInitialRelations"
14760: ClearInitialRelations(occurrence2)
14761: stepName = "occurrence2.PutTransform"
14762: occurrence2.PutTransform(0, 0, 0, 0, 0, 0)
14763: stepName = "doc.Relations3d.AddGround"
14764: ground3 = doc.Relations3d.AddGround(occurrence2)
14765: stepName = "helpers.ComponentFile"
14766: filename4 = ComponentFile(doc, "F10e-pin")
14767: stepName = "doc.Occurrences.AddByFilename"
14768: occurrence5 = doc.Occurrences.AddByFilename(filename4)
14769: stepName = "helpers.ClearInitialRelations"
14770: ClearInitialRelations(occurrence5)
14771: stepName = "occurrence5.PutTransform"
14772: occurrence5.PutTransform(0, 0, 0, 0, 0, 0)
14773: stepName = "helpers.FusionJoint"
14774: FusionJoint(doc, occurrence2, occurrence5, "rigid", 0.0)
14775: stepName = "occurrence5.Visible"
14776: occurrence5.Visible = False
14777: stepName = "helpers.CheckAssembly"
14778: CheckAssembly(doc, 2, 4, 3)
            Case "F10f"
14780: stepName = "helpers.ComponentFile"
14781: filename1 = ComponentFile(doc, "F10f-block")
14782: stepName = "doc.Occurrences.AddByFilename"
14783: occurrence2 = doc.Occurrences.AddByFilename(filename1)
14784: stepName = "helpers.ClearInitialRelations"
14785: ClearInitialRelations(occurrence2)
14786: stepName = "occurrence2.PutTransform"
14787: occurrence2.PutTransform(0, 0, 0, 0, 0, 0)
14788: stepName = "doc.Relations3d.AddGround"
14789: ground3 = doc.Relations3d.AddGround(occurrence2)
14790: stepName = "helpers.ComponentFile"
14791: filename4 = ComponentFile(doc, "F10f-pin")
14792: stepName = "doc.Occurrences.AddByFilename"
14793: occurrence5 = doc.Occurrences.AddByFilename(filename4)
14794: stepName = "helpers.ClearInitialRelations"
14795: ClearInitialRelations(occurrence5)
14796: stepName = "occurrence5.PutTransform"
14797: occurrence5.PutTransform(0, 0, 0, 0, 0, 0)
14798: stepName = "helpers.FusionJoint"
14799: FusionJoint(doc, occurrence2, occurrence5, "slider", 0.0)
14800: stepName = "helpers.DriveJoint"
14801: DriveJoint(occurrence5, "slider", 0.005, 0)
14802: stepName = "helpers.CheckAssembly"
14803: CheckAssembly(doc, 2, 3, 2)
            Case "F10g"
14805: stepName = "helpers.ComponentFile"
14806: filename1 = ComponentFile(doc, "F10g-block")
14807: stepName = "doc.Occurrences.AddByFilename"
14808: occurrence2 = doc.Occurrences.AddByFilename(filename1)
14809: stepName = "helpers.ClearInitialRelations"
14810: ClearInitialRelations(occurrence2)
14811: stepName = "occurrence2.PutTransform"
14812: occurrence2.PutTransform(0, 0, 0, 0, 0, 0)
14813: stepName = "doc.Relations3d.AddGround"
14814: ground3 = doc.Relations3d.AddGround(occurrence2)
14815: stepName = "helpers.ComponentFile"
14816: filename4 = ComponentFile(doc, "F10g-pin")
14817: stepName = "doc.Occurrences.AddByFilename"
14818: occurrence5 = doc.Occurrences.AddByFilename(filename4)
14819: stepName = "helpers.ClearInitialRelations"
14820: ClearInitialRelations(occurrence5)
14821: stepName = "occurrence5.PutTransform"
14822: occurrence5.PutTransform(0, 0, 0, 0, 0, 0)
14823: stepName = "helpers.FusionJoint"
14824: FusionJoint(doc, occurrence2, occurrence5, "revolute", 0.0)
14825: stepName = "helpers.DriveJoint"
14826: DriveJoint(occurrence5, "revolute", 0.0, 90)
14827: stepName = "helpers.CheckAssembly"
14828: CheckAssembly(doc, 2, 3, 2)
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
14842: stepName = "helpers.BasePlane"
14843: plane1 = BasePlane(doc, "XZ")
14844: stepName = "doc.ProfileSets.Add"
14845: ps2 = doc.ProfileSets.Add()
14846: stepName = "ps2.Profiles.Add"
14847: profile3 = ps2.Profiles.Add(plane1)
14848: stepName = "profile3.Lines2d.AddBy2Points"
14849: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.04, 0.0, 0.0, 0), Coordinate(profile3, 0.04, 0.0, 0.0, 1))
14850: stepName = "profile3.Dimensions.Constraint"
14851: profile3.Dimensions.Constraint = False
14852: stepName = "profile3.Dimensions.AddLength"
14853: dimension5 = profile3.Dimensions.AddLength(line4)
14854: stepName = "profile3.Lines2d.AddBy2Points"
14855: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.04, 0.0, 0.0, 0), Coordinate(profile3, 0.04, 0.0, 0.0, 1), Coordinate(profile3, 0.04, 0.0, 0.005, 0), Coordinate(profile3, 0.04, 0.0, 0.005, 1))
14856: stepName = "profile3.Dimensions.Constraint"
14857: profile3.Dimensions.Constraint = False
14858: stepName = "profile3.Dimensions.AddLength"
14859: dimension7 = profile3.Dimensions.AddLength(line6)
14860: stepName = "profile3.Lines2d.AddBy2Points"
14861: line8 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.04, 0.0, 0.005, 0), Coordinate(profile3, 0.04, 0.0, 0.005, 1), Coordinate(profile3, 0.005, 0.0, 0.005, 0), Coordinate(profile3, 0.005, 0.0, 0.005, 1))
14862: stepName = "profile3.Dimensions.Constraint"
14863: profile3.Dimensions.Constraint = False
14864: stepName = "profile3.Dimensions.AddLength"
14865: dimension9 = profile3.Dimensions.AddLength(line8)
14866: stepName = "profile3.Lines2d.AddBy2Points"
14867: line10 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.005, 0.0, 0.005, 0), Coordinate(profile3, 0.005, 0.0, 0.005, 1), Coordinate(profile3, 0.005, 0.0, 0.03, 0), Coordinate(profile3, 0.005, 0.0, 0.03, 1))
14868: stepName = "profile3.Dimensions.Constraint"
14869: profile3.Dimensions.Constraint = False
14870: stepName = "profile3.Dimensions.AddLength"
14871: dimension11 = profile3.Dimensions.AddLength(line10)
14872: stepName = "profile3.Lines2d.AddBy2Points"
14873: line12 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.005, 0.0, 0.03, 0), Coordinate(profile3, 0.005, 0.0, 0.03, 1), Coordinate(profile3, 0.0, 0.0, 0.03, 0), Coordinate(profile3, 0.0, 0.0, 0.03, 1))
14874: stepName = "profile3.Dimensions.Constraint"
14875: profile3.Dimensions.Constraint = False
14876: stepName = "profile3.Dimensions.AddLength"
14877: dimension13 = profile3.Dimensions.AddLength(line12)
14878: stepName = "profile3.Lines2d.AddBy2Points"
14879: line14 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.03, 0), Coordinate(profile3, 0.0, 0.0, 0.03, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
14880: stepName = "profile3.Dimensions.Constraint"
14881: profile3.Dimensions.Constraint = False
14882: stepName = "profile3.Dimensions.AddLength"
14883: dimension15 = profile3.Dimensions.AddLength(line14)
14884: stepName = "profile3.Relations2d.AddKeypoint"
14885: profile3.Relations2d.AddKeypoint(line4, 1, line6, 0)
14886: stepName = "profile3.Relations2d.AddKeypoint"
14887: profile3.Relations2d.AddKeypoint(line6, 1, line8, 0)
14888: stepName = "profile3.Relations2d.AddKeypoint"
14889: profile3.Relations2d.AddKeypoint(line8, 1, line10, 0)
14890: stepName = "profile3.Relations2d.AddKeypoint"
14891: profile3.Relations2d.AddKeypoint(line10, 1, line12, 0)
14892: stepName = "profile3.Relations2d.AddKeypoint"
14893: profile3.Relations2d.AddKeypoint(line12, 1, line14, 0)
14894: stepName = "profile3.Relations2d.AddFix"
14895: profile3.Relations2d.AddFix(line4)
14896: stepName = "profile3.End"
14897: validation16 = profile3.[End](12)
14898: If CInt(validation16) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation16))
14899: stepName = "profile3.Visible"
14900: profile3.Visible = False
14901: stepName = "helpers.BodyVolume"
14902: volume17 = BodyVolume(doc)
14903: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
14904: array314 = TypedArray("Profile", New Object() {profile3})
14905: model = doc.Models.AddFiniteExtrudedProtrusion(1, array314, PlaneSide(plane1, 1, 2), 0.03)
14906: stepName = "helpers.CheckFeature"
14907: CheckFeature(doc, model, volume17, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
14908: stepName = "model.ExtrudedProtrusions.Item"
14909: feature18 = model.ExtrudedProtrusions.Item(1)
14910: stepName = "helpers.FaceAt"
14911: face19 = FaceAt(model, 0.025, 0.015, 0.005, 0, 0, 1)
14912: stepName = "doc.RefPlanes.AddParallelByDistance"
14913: plane20 = doc.RefPlanes.AddParallelByDistance(face19, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
14914: stepName = "doc.ProfileSets.Add"
14915: ps21 = doc.ProfileSets.Add()
14916: stepName = "ps21.Profiles.Add"
14917: profile22 = ps21.Profiles.Add(plane20)
14918: stepName = "profile22.Holes2d.Add"
14919: point23 = profile22.Holes2d.Add(Coordinate(profile22, 0.025, 0.015, 0.005, 0), Coordinate(profile22, 0.025, 0.015, 0.005, 1))
14920: stepName = "profile22.End"
14921: validation24 = profile22.[End](1)
14922: If CInt(validation24) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation24))
14923: stepName = "profile22.Visible"
14924: profile22.Visible = False
14925: stepName = "doc.HoleDataCollection.Add"
14926: holedata25 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.006, 0.0, 0.0, 0.0, 0.0, 0)
14927: stepName = "helpers.BodyVolume"
14928: volume27 = BodyVolume(doc)
14929: stepName = "model.Holes.AddThroughAll"
14930: hole26 = model.Holes.AddThroughAll(profile22, 1, holedata25)
14931: stepName = "helpers.CheckFeature"
14932: CheckFeature(doc, hole26, volume27, "change", "model.Holes.AddThroughAll", False)
            Case "D05a"
            Case "D06a"
14935: stepName = "helpers.BasePlane"
14936: plane1 = BasePlane(doc, "XY")
14937: stepName = "doc.ProfileSets.Add"
14938: ps2 = doc.ProfileSets.Add()
14939: stepName = "ps2.Profiles.Add"
14940: profile3 = ps2.Profiles.Add(plane1)
14941: stepName = "profile3.Lines2d.AddBy2Points"
14942: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.06, 0.0, 0.0, 0), Coordinate(profile3, 0.06, 0.0, 0.0, 1))
14943: stepName = "profile3.Dimensions.Constraint"
14944: profile3.Dimensions.Constraint = False
14945: stepName = "profile3.Dimensions.AddLength"
14946: dimension5 = profile3.Dimensions.AddLength(line4)
14947: stepName = "profile3.Lines2d.AddBy2Points"
14948: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.06, 0.0, 0.0, 0), Coordinate(profile3, 0.06, 0.0, 0.0, 1), Coordinate(profile3, 0.06, 0.02, 0.0, 0), Coordinate(profile3, 0.06, 0.02, 0.0, 1))
14949: stepName = "profile3.Dimensions.Constraint"
14950: profile3.Dimensions.Constraint = False
14951: stepName = "profile3.Dimensions.AddLength"
14952: dimension7 = profile3.Dimensions.AddLength(line6)
14953: stepName = "profile3.Lines2d.AddBy2Points"
14954: line8 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.06, 0.02, 0.0, 0), Coordinate(profile3, 0.06, 0.02, 0.0, 1), Coordinate(profile3, 0.04, 0.04, 0.0, 0), Coordinate(profile3, 0.04, 0.04, 0.0, 1))
14955: stepName = "profile3.Dimensions.Constraint"
14956: profile3.Dimensions.Constraint = False
14957: stepName = "profile3.Dimensions.AddLength"
14958: dimension9 = profile3.Dimensions.AddLength(line8)
14959: stepName = "profile3.Lines2d.AddBy2Points"
14960: line10 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.04, 0.04, 0.0, 0), Coordinate(profile3, 0.04, 0.04, 0.0, 1), Coordinate(profile3, 0.0, 0.04, 0.0, 0), Coordinate(profile3, 0.0, 0.04, 0.0, 1))
14961: stepName = "profile3.Dimensions.Constraint"
14962: profile3.Dimensions.Constraint = False
14963: stepName = "profile3.Dimensions.AddLength"
14964: dimension11 = profile3.Dimensions.AddLength(line10)
14965: stepName = "profile3.Lines2d.AddBy2Points"
14966: line12 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.04, 0.0, 0), Coordinate(profile3, 0.0, 0.04, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
14967: stepName = "profile3.Dimensions.Constraint"
14968: profile3.Dimensions.Constraint = False
14969: stepName = "profile3.Dimensions.AddLength"
14970: dimension13 = profile3.Dimensions.AddLength(line12)
14971: stepName = "profile3.Relations2d.AddKeypoint"
14972: profile3.Relations2d.AddKeypoint(line4, 1, line6, 0)
14973: stepName = "profile3.Relations2d.AddKeypoint"
14974: profile3.Relations2d.AddKeypoint(line6, 1, line8, 0)
14975: stepName = "profile3.Relations2d.AddKeypoint"
14976: profile3.Relations2d.AddKeypoint(line8, 1, line10, 0)
14977: stepName = "profile3.Relations2d.AddKeypoint"
14978: profile3.Relations2d.AddKeypoint(line10, 1, line12, 0)
14979: stepName = "profile3.Relations2d.AddFix"
14980: profile3.Relations2d.AddFix(line4)
14981: stepName = "profile3.End"
14982: validation14 = profile3.[End](12)
14983: If CInt(validation14) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation14))
14984: stepName = "profile3.Visible"
14985: profile3.Visible = False
14986: stepName = "helpers.BodyVolume"
14987: volume15 = BodyVolume(doc)
14988: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
14989: array315 = TypedArray("Profile", New Object() {profile3})
14990: model = doc.Models.AddFiniteExtrudedProtrusion(1, array315, PlaneSide(plane1, 2, 2), 0.01)
14991: stepName = "helpers.CheckFeature"
14992: CheckFeature(doc, model, volume15, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
14993: stepName = "model.ExtrudedProtrusions.Item"
14994: feature16 = model.ExtrudedProtrusions.Item(1)
14995: stepName = "helpers.FaceAt"
14996: face17 = FaceAt(model, 0.02, 0.02, 0.01, 0, 0, 1)
14997: stepName = "doc.RefPlanes.AddParallelByDistance"
14998: plane18 = doc.RefPlanes.AddParallelByDistance(face17, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
14999: stepName = "doc.ProfileSets.Add"
15000: ps19 = doc.ProfileSets.Add()
15001: stepName = "ps19.Profiles.Add"
15002: profile20 = ps19.Profiles.Add(plane18)
15003: stepName = "profile20.Holes2d.Add"
15004: point21 = profile20.Holes2d.Add(Coordinate(profile20, 0.02, 0.02, 0.01, 0), Coordinate(profile20, 0.02, 0.02, 0.01, 1))
15005: stepName = "profile20.End"
15006: validation22 = profile20.[End](1)
15007: If CInt(validation22) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation22))
15008: stepName = "profile20.Visible"
15009: profile20.Visible = False
15010: stepName = "doc.HoleDataCollection.Add"
15011: holedata23 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.01, 0.0, 0.0, 0.0, 0.0, 0)
15012: stepName = "helpers.BodyVolume"
15013: volume25 = BodyVolume(doc)
15014: stepName = "model.Holes.AddThroughAll"
15015: hole24 = model.Holes.AddThroughAll(profile20, 1, holedata23)
15016: stepName = "helpers.CheckFeature"
15017: CheckFeature(doc, hole24, volume25, "change", "model.Holes.AddThroughAll", False)
            Case "D08a"
            Case "D08b"
            Case "D09a"
            Case "D09b"
            Case "A12a/A12-sub"
15023: stepName = "helpers.Dependency"
15024: filename1 = Dependency("P01a")
15025: stepName = "doc.Occurrences.AddByFilename"
15026: occurrence2 = doc.Occurrences.AddByFilename(filename1)
15027: stepName = "helpers.ClearInitialRelations"
15028: ClearInitialRelations(occurrence2)
15029: stepName = "occurrence2.PutTransform"
15030: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
15031: stepName = "doc.Relations3d.AddGround"
15032: ground3 = doc.Relations3d.AddGround(occurrence2)
15033: stepName = "helpers.Dependency"
15034: filename4 = Dependency("P16a")
15035: stepName = "doc.Occurrences.AddByFilename"
15036: occurrence5 = doc.Occurrences.AddByFilename(filename4)
15037: stepName = "helpers.ClearInitialRelations"
15038: ClearInitialRelations(occurrence5)
15039: stepName = "occurrence5.PutTransform"
15040: occurrence5.PutTransform(0.0, 0.0, 0.01, 0, 0, 0)
15041: stepName = "doc.Relations3d.AddGround"
15042: ground6 = doc.Relations3d.AddGround(occurrence5)
15043: stepName = "helpers.CheckAssembly"
15044: CheckAssembly(doc, 2, 2, 0)
            Case "A12b/A12-sub"
15046: stepName = "helpers.Dependency"
15047: filename1 = Dependency("P01a")
15048: stepName = "doc.Occurrences.AddByFilename"
15049: occurrence2 = doc.Occurrences.AddByFilename(filename1)
15050: stepName = "helpers.ClearInitialRelations"
15051: ClearInitialRelations(occurrence2)
15052: stepName = "occurrence2.PutTransform"
15053: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
15054: stepName = "doc.Relations3d.AddGround"
15055: ground3 = doc.Relations3d.AddGround(occurrence2)
15056: stepName = "helpers.Dependency"
15057: filename4 = Dependency("P16a")
15058: stepName = "doc.Occurrences.AddByFilename"
15059: occurrence5 = doc.Occurrences.AddByFilename(filename4)
15060: stepName = "helpers.ClearInitialRelations"
15061: ClearInitialRelations(occurrence5)
15062: stepName = "occurrence5.PutTransform"
15063: occurrence5.PutTransform(0.0, 0.0, 0.01, 0, 0, 0)
15064: stepName = "doc.Relations3d.AddGround"
15065: ground6 = doc.Relations3d.AddGround(occurrence5)
15066: stepName = "helpers.CheckAssembly"
15067: CheckAssembly(doc, 2, 2, 0)
            Case "A12c/A12-sub"
15069: stepName = "helpers.Dependency"
15070: filename1 = Dependency("P01a")
15071: stepName = "doc.Occurrences.AddByFilename"
15072: occurrence2 = doc.Occurrences.AddByFilename(filename1)
15073: stepName = "helpers.ClearInitialRelations"
15074: ClearInitialRelations(occurrence2)
15075: stepName = "occurrence2.PutTransform"
15076: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
15077: stepName = "doc.Relations3d.AddGround"
15078: ground3 = doc.Relations3d.AddGround(occurrence2)
15079: stepName = "helpers.Dependency"
15080: filename4 = Dependency("P16a")
15081: stepName = "doc.Occurrences.AddByFilename"
15082: occurrence5 = doc.Occurrences.AddByFilename(filename4)
15083: stepName = "helpers.ClearInitialRelations"
15084: ClearInitialRelations(occurrence5)
15085: stepName = "occurrence5.PutTransform"
15086: occurrence5.PutTransform(0.0, 0.0, 0.01, 0, 0, 0)
15087: stepName = "doc.Relations3d.AddGround"
15088: ground6 = doc.Relations3d.AddGround(occurrence5)
15089: stepName = "helpers.CheckAssembly"
15090: CheckAssembly(doc, 2, 2, 0)
            Case "A13a/A13-pair"
15092: stepName = "helpers.Dependency"
15093: filename1 = Dependency("P01a")
15094: stepName = "doc.Occurrences.AddByFilename"
15095: occurrence2 = doc.Occurrences.AddByFilename(filename1)
15096: stepName = "helpers.ClearInitialRelations"
15097: ClearInitialRelations(occurrence2)
15098: stepName = "occurrence2.PutTransform"
15099: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
15100: stepName = "doc.Relations3d.AddGround"
15101: ground3 = doc.Relations3d.AddGround(occurrence2)
15102: stepName = "helpers.Dependency"
15103: filename4 = Dependency("P16a")
15104: stepName = "doc.Occurrences.AddByFilename"
15105: occurrence5 = doc.Occurrences.AddByFilename(filename4)
15106: stepName = "helpers.ClearInitialRelations"
15107: ClearInitialRelations(occurrence5)
15108: stepName = "occurrence5.PutTransform"
15109: occurrence5.PutTransform(0.0, 0.0, 0.01, 0, 0, 0)
15110: stepName = "doc.Relations3d.AddGround"
15111: ground6 = doc.Relations3d.AddGround(occurrence5)
15112: stepName = "helpers.CheckAssembly"
15113: CheckAssembly(doc, 2, 2, 0)
            Case "A13a/A13-mid"
15115: stepName = "helpers.Dependency"
15116: filename1 = Dependency("P02a")
15117: stepName = "doc.Occurrences.AddByFilename"
15118: occurrence2 = doc.Occurrences.AddByFilename(filename1)
15119: stepName = "helpers.ClearInitialRelations"
15120: ClearInitialRelations(occurrence2)
15121: stepName = "occurrence2.PutTransform"
15122: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
15123: stepName = "doc.Relations3d.AddGround"
15124: ground3 = doc.Relations3d.AddGround(occurrence2)
15125: stepName = "helpers.SubAssemblyFile"
15126: filename4 = SubAssemblyFile(doc, "A13a/A13-pair", "A13-pair")
15127: stepName = "doc.Occurrences.AddByFilename"
15128: occurrence5 = doc.Occurrences.AddByFilename(filename4)
15129: stepName = "helpers.ClearInitialRelations"
15130: ClearInitialRelations(occurrence5)
15131: stepName = "occurrence5.PutTransform"
15132: occurrence5.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
15133: stepName = "doc.Relations3d.AddGround"
15134: ground6 = doc.Relations3d.AddGround(occurrence5)
15135: stepName = "helpers.CheckAssembly"
15136: CheckAssembly(doc, 2, 2, 0)
            Case "A13b/A13-pair"
15138: stepName = "helpers.Dependency"
15139: filename1 = Dependency("P01a")
15140: stepName = "doc.Occurrences.AddByFilename"
15141: occurrence2 = doc.Occurrences.AddByFilename(filename1)
15142: stepName = "helpers.ClearInitialRelations"
15143: ClearInitialRelations(occurrence2)
15144: stepName = "occurrence2.PutTransform"
15145: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
15146: stepName = "doc.Relations3d.AddGround"
15147: ground3 = doc.Relations3d.AddGround(occurrence2)
15148: stepName = "helpers.Dependency"
15149: filename4 = Dependency("P16a")
15150: stepName = "doc.Occurrences.AddByFilename"
15151: occurrence5 = doc.Occurrences.AddByFilename(filename4)
15152: stepName = "helpers.ClearInitialRelations"
15153: ClearInitialRelations(occurrence5)
15154: stepName = "occurrence5.PutTransform"
15155: occurrence5.PutTransform(0.0, 0.0, 0.01, 0, 0, 0)
15156: stepName = "doc.Relations3d.AddGround"
15157: ground6 = doc.Relations3d.AddGround(occurrence5)
15158: stepName = "helpers.CheckAssembly"
15159: CheckAssembly(doc, 2, 2, 0)
            Case "A13b/A13-mid"
15161: stepName = "helpers.Dependency"
15162: filename1 = Dependency("P02a")
15163: stepName = "doc.Occurrences.AddByFilename"
15164: occurrence2 = doc.Occurrences.AddByFilename(filename1)
15165: stepName = "helpers.ClearInitialRelations"
15166: ClearInitialRelations(occurrence2)
15167: stepName = "occurrence2.PutTransform"
15168: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
15169: stepName = "doc.Relations3d.AddGround"
15170: ground3 = doc.Relations3d.AddGround(occurrence2)
15171: stepName = "helpers.SubAssemblyFile"
15172: filename4 = SubAssemblyFile(doc, "A13b/A13-pair", "A13-pair")
15173: stepName = "doc.Occurrences.AddByFilename"
15174: occurrence5 = doc.Occurrences.AddByFilename(filename4)
15175: stepName = "helpers.ClearInitialRelations"
15176: ClearInitialRelations(occurrence5)
15177: stepName = "occurrence5.PutTransform"
15178: occurrence5.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
15179: stepName = "doc.Relations3d.AddGround"
15180: ground6 = doc.Relations3d.AddGround(occurrence5)
15181: stepName = "helpers.CheckAssembly"
15182: CheckAssembly(doc, 2, 2, 0)
            Case "A21a/A21-pair"
15184: stepName = "helpers.Dependency"
15185: filename1 = Dependency("P01a")
15186: stepName = "doc.Occurrences.AddByFilename"
15187: occurrence2 = doc.Occurrences.AddByFilename(filename1)
15188: stepName = "helpers.ClearInitialRelations"
15189: ClearInitialRelations(occurrence2)
15190: stepName = "occurrence2.PutTransform"
15191: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
15192: stepName = "doc.Relations3d.AddGround"
15193: ground3 = doc.Relations3d.AddGround(occurrence2)
15194: stepName = "helpers.Dependency"
15195: filename4 = Dependency("P16a")
15196: stepName = "doc.Occurrences.AddByFilename"
15197: occurrence5 = doc.Occurrences.AddByFilename(filename4)
15198: stepName = "helpers.ClearInitialRelations"
15199: ClearInitialRelations(occurrence5)
15200: stepName = "occurrence5.PutTransform"
15201: occurrence5.PutTransform(0.0, 0.0, 0.01, 0, 0, 0)
15202: stepName = "doc.Relations3d.AddGround"
15203: ground6 = doc.Relations3d.AddGround(occurrence5)
15204: stepName = "helpers.CheckAssembly"
15205: CheckAssembly(doc, 2, 2, 0)
            Case "A21b/A21-pair"
15207: stepName = "helpers.Dependency"
15208: filename1 = Dependency("P01a")
15209: stepName = "doc.Occurrences.AddByFilename"
15210: occurrence2 = doc.Occurrences.AddByFilename(filename1)
15211: stepName = "helpers.ClearInitialRelations"
15212: ClearInitialRelations(occurrence2)
15213: stepName = "occurrence2.PutTransform"
15214: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
15215: stepName = "doc.Relations3d.AddGround"
15216: ground3 = doc.Relations3d.AddGround(occurrence2)
15217: stepName = "helpers.Dependency"
15218: filename4 = Dependency("P16a")
15219: stepName = "doc.Occurrences.AddByFilename"
15220: occurrence5 = doc.Occurrences.AddByFilename(filename4)
15221: stepName = "helpers.ClearInitialRelations"
15222: ClearInitialRelations(occurrence5)
15223: stepName = "occurrence5.PutTransform"
15224: occurrence5.PutTransform(0.0, 0.0, 0.01, 0, 0, 0)
15225: stepName = "doc.Relations3d.AddGround"
15226: ground6 = doc.Relations3d.AddGround(occurrence5)
15227: stepName = "helpers.CheckAssembly"
15228: CheckAssembly(doc, 2, 2, 0)
            Case "A21c/A21-pair"
15230: stepName = "helpers.Dependency"
15231: filename1 = Dependency("P01a")
15232: stepName = "doc.Occurrences.AddByFilename"
15233: occurrence2 = doc.Occurrences.AddByFilename(filename1)
15234: stepName = "helpers.ClearInitialRelations"
15235: ClearInitialRelations(occurrence2)
15236: stepName = "occurrence2.PutTransform"
15237: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
15238: stepName = "doc.Relations3d.AddGround"
15239: ground3 = doc.Relations3d.AddGround(occurrence2)
15240: stepName = "helpers.Dependency"
15241: filename4 = Dependency("P16a")
15242: stepName = "doc.Occurrences.AddByFilename"
15243: occurrence5 = doc.Occurrences.AddByFilename(filename4)
15244: stepName = "helpers.ClearInitialRelations"
15245: ClearInitialRelations(occurrence5)
15246: stepName = "occurrence5.PutTransform"
15247: occurrence5.PutTransform(0.0, 0.0, 0.01, 0, 0, 0)
15248: stepName = "doc.Relations3d.AddGround"
15249: ground6 = doc.Relations3d.AddGround(occurrence5)
15250: stepName = "helpers.CheckAssembly"
15251: CheckAssembly(doc, 2, 2, 0)
            Case "A22a/A21-pair"
15253: stepName = "helpers.Dependency"
15254: filename1 = Dependency("P01a")
15255: stepName = "doc.Occurrences.AddByFilename"
15256: occurrence2 = doc.Occurrences.AddByFilename(filename1)
15257: stepName = "helpers.ClearInitialRelations"
15258: ClearInitialRelations(occurrence2)
15259: stepName = "occurrence2.PutTransform"
15260: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
15261: stepName = "doc.Relations3d.AddGround"
15262: ground3 = doc.Relations3d.AddGround(occurrence2)
15263: stepName = "helpers.Dependency"
15264: filename4 = Dependency("P16a")
15265: stepName = "doc.Occurrences.AddByFilename"
15266: occurrence5 = doc.Occurrences.AddByFilename(filename4)
15267: stepName = "helpers.ClearInitialRelations"
15268: ClearInitialRelations(occurrence5)
15269: stepName = "occurrence5.PutTransform"
15270: occurrence5.PutTransform(0.0, 0.0, 0.01, 0, 0, 0)
15271: stepName = "doc.Relations3d.AddGround"
15272: ground6 = doc.Relations3d.AddGround(occurrence5)
15273: stepName = "helpers.CheckAssembly"
15274: CheckAssembly(doc, 2, 2, 0)
            Case "A22b/A21-pair"
15276: stepName = "helpers.Dependency"
15277: filename1 = Dependency("P01a")
15278: stepName = "doc.Occurrences.AddByFilename"
15279: occurrence2 = doc.Occurrences.AddByFilename(filename1)
15280: stepName = "helpers.ClearInitialRelations"
15281: ClearInitialRelations(occurrence2)
15282: stepName = "occurrence2.PutTransform"
15283: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
15284: stepName = "doc.Relations3d.AddGround"
15285: ground3 = doc.Relations3d.AddGround(occurrence2)
15286: stepName = "helpers.Dependency"
15287: filename4 = Dependency("P16a")
15288: stepName = "doc.Occurrences.AddByFilename"
15289: occurrence5 = doc.Occurrences.AddByFilename(filename4)
15290: stepName = "helpers.ClearInitialRelations"
15291: ClearInitialRelations(occurrence5)
15292: stepName = "occurrence5.PutTransform"
15293: occurrence5.PutTransform(0.0, 0.0, 0.01, 0, 0, 0)
15294: stepName = "doc.Relations3d.AddGround"
15295: ground6 = doc.Relations3d.AddGround(occurrence5)
15296: stepName = "helpers.CheckAssembly"
15297: CheckAssembly(doc, 2, 2, 0)
            Case "A24a/A24-pair"
15299: stepName = "helpers.Dependency"
15300: filename1 = Dependency("P01a")
15301: stepName = "doc.Occurrences.AddByFilename"
15302: occurrence2 = doc.Occurrences.AddByFilename(filename1)
15303: stepName = "helpers.ClearInitialRelations"
15304: ClearInitialRelations(occurrence2)
15305: stepName = "occurrence2.PutTransform"
15306: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
15307: stepName = "doc.Relations3d.AddGround"
15308: ground3 = doc.Relations3d.AddGround(occurrence2)
15309: stepName = "helpers.Dependency"
15310: filename4 = Dependency("P16a")
15311: stepName = "doc.Occurrences.AddByFilename"
15312: occurrence5 = doc.Occurrences.AddByFilename(filename4)
15313: stepName = "helpers.ClearInitialRelations"
15314: ClearInitialRelations(occurrence5)
15315: stepName = "occurrence5.PutTransform"
15316: occurrence5.PutTransform(0.0, 0.0, 0.01, 0, 0, 0)
15317: stepName = "occurrence5.OccurrenceDocument.Models.Item"
15318: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
15319: stepName = "helpers.FaceAt"
15320: face7 = FaceAt(componentmodel6, 0.0, 0.0, 0.0, 0, 0, -1)
15321: stepName = "doc.CreateReference"
15322: reference8 = doc.CreateReference(occurrence5, face7)
15323: stepName = "occurrence2.OccurrenceDocument.Models.Item"
15324: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
15325: stepName = "helpers.FaceAt"
15326: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.01, 0, 0, 1)
15327: stepName = "doc.CreateReference"
15328: reference11 = doc.CreateReference(occurrence2, face10)
15329: stepName = "doc.Relations3d.AddPlanar"
15330: array316 = TypedArray("Double", New Object() {0.0, 0.0, 0.0})
15331: array317 = TypedArray("Double", New Object() {0.0, 0.0, 0.01})
15332: relation12 = doc.Relations3d.AddPlanar(reference8, reference11, False, array316, array317)
15333: stepName = "relation12.FixedOffset"
15334: relation12.FixedOffset = True
15335: stepName = "relation12.Offset"
15336: relation12.Offset = 0.0
15337: stepName = "relation12.NormalsAligned"
15338: relation12.NormalsAligned = False
15339: stepName = "helpers.CheckJoint"
15340: CheckJoint(relation12, "planar", 0.0, 0.0, False)
15341: stepName = "helpers.CheckAssembly"
15342: CheckAssembly(doc, 2, 2, 1)
            Case "A24b/A24-pair"
15344: stepName = "helpers.Dependency"
15345: filename1 = Dependency("P01a")
15346: stepName = "doc.Occurrences.AddByFilename"
15347: occurrence2 = doc.Occurrences.AddByFilename(filename1)
15348: stepName = "helpers.ClearInitialRelations"
15349: ClearInitialRelations(occurrence2)
15350: stepName = "occurrence2.PutTransform"
15351: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
15352: stepName = "doc.Relations3d.AddGround"
15353: ground3 = doc.Relations3d.AddGround(occurrence2)
15354: stepName = "helpers.Dependency"
15355: filename4 = Dependency("P16a")
15356: stepName = "doc.Occurrences.AddByFilename"
15357: occurrence5 = doc.Occurrences.AddByFilename(filename4)
15358: stepName = "helpers.ClearInitialRelations"
15359: ClearInitialRelations(occurrence5)
15360: stepName = "occurrence5.PutTransform"
15361: occurrence5.PutTransform(0.0, 0.0, 0.01, 0, 0, 0)
15362: stepName = "occurrence5.OccurrenceDocument.Models.Item"
15363: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
15364: stepName = "helpers.FaceAt"
15365: face7 = FaceAt(componentmodel6, 0.0, 0.0, 0.0, 0, 0, -1)
15366: stepName = "doc.CreateReference"
15367: reference8 = doc.CreateReference(occurrence5, face7)
15368: stepName = "occurrence2.OccurrenceDocument.Models.Item"
15369: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
15370: stepName = "helpers.FaceAt"
15371: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.01, 0, 0, 1)
15372: stepName = "doc.CreateReference"
15373: reference11 = doc.CreateReference(occurrence2, face10)
15374: stepName = "doc.Relations3d.AddPlanar"
15375: array318 = TypedArray("Double", New Object() {0.0, 0.0, 0.0})
15376: array319 = TypedArray("Double", New Object() {0.0, 0.0, 0.01})
15377: relation12 = doc.Relations3d.AddPlanar(reference8, reference11, False, array318, array319)
15378: stepName = "relation12.FixedOffset"
15379: relation12.FixedOffset = True
15380: stepName = "relation12.Offset"
15381: relation12.Offset = 0.0
15382: stepName = "relation12.NormalsAligned"
15383: relation12.NormalsAligned = False
15384: stepName = "helpers.CheckJoint"
15385: CheckJoint(relation12, "planar", 0.0, 0.0, False)
15386: stepName = "helpers.CheckAssembly"
15387: CheckAssembly(doc, 2, 2, 1)
            Case "F10a-block"
15389: stepName = "helpers.BasePlane"
15390: plane1 = BasePlane(doc, "XY")
15391: stepName = "doc.ProfileSets.Add"
15392: ps2 = doc.ProfileSets.Add()
15393: stepName = "ps2.Profiles.Add"
15394: profile3 = ps2.Profiles.Add(plane1)
15395: stepName = "profile3.Lines2d.AddBy2Points"
15396: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
15397: stepName = "profile3.Lines2d.AddBy2Points"
15398: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
15399: stepName = "profile3.Lines2d.AddBy2Points"
15400: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
15401: stepName = "profile3.Lines2d.AddBy2Points"
15402: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
15403: stepName = "profile3.Relations2d.AddKeypoint"
15404: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
15405: stepName = "profile3.Relations2d.AddKeypoint"
15406: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
15407: stepName = "profile3.Relations2d.AddKeypoint"
15408: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
15409: stepName = "profile3.Relations2d.AddKeypoint"
15410: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
15411: stepName = "profile3.Relations2d.AddFix"
15412: profile3.Relations2d.AddFix(line4)
15413: stepName = "profile3.Relations2d.AddFix"
15414: profile3.Relations2d.AddFix(line6)
15415: stepName = "profile3.Dimensions.Constraint"
15416: profile3.Dimensions.Constraint = False
15417: stepName = "profile3.Dimensions.AddLength"
15418: dimension8 = profile3.Dimensions.AddLength(line4)
15419: stepName = "profile3.Dimensions.AddLength"
15420: dimension9 = profile3.Dimensions.AddLength(line5)
15421: stepName = "profile3.End"
15422: validation10 = profile3.[End](12)
15423: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
15424: stepName = "profile3.Visible"
15425: profile3.Visible = False
15426: stepName = "helpers.BodyVolume"
15427: volume11 = BodyVolume(doc)
15428: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
15429: array320 = TypedArray("Profile", New Object() {profile3})
15430: model = doc.Models.AddFiniteExtrudedProtrusion(1, array320, PlaneSide(plane1, 2, 2), 0.01)
15431: stepName = "helpers.CheckFeature"
15432: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
15433: stepName = "model.ExtrudedProtrusions.Item"
15434: feature12 = model.ExtrudedProtrusions.Item(1)
            Case "F10a-pin"
15436: stepName = "helpers.BasePlane"
15437: plane1 = BasePlane(doc, "XY")
15438: stepName = "doc.ProfileSets.Add"
15439: ps2 = doc.ProfileSets.Add()
15440: stepName = "ps2.Profiles.Add"
15441: profile3 = ps2.Profiles.Add(plane1)
15442: stepName = "profile3.Circles2d.AddByCenterRadius"
15443: circle4 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), 0.0025)
15444: stepName = "profile3.Relations2d.AddFix"
15445: profile3.Relations2d.AddFix(circle4)
15446: stepName = "profile3.Dimensions.Constraint"
15447: profile3.Dimensions.Constraint = False
15448: stepName = "profile3.Dimensions.AddCircularDiameter"
15449: dimension5 = profile3.Dimensions.AddCircularDiameter(circle4)
15450: stepName = "profile3.End"
15451: validation6 = profile3.[End](12)
15452: If CInt(validation6) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation6))
15453: stepName = "profile3.Visible"
15454: profile3.Visible = False
15455: stepName = "helpers.BodyVolume"
15456: volume7 = BodyVolume(doc)
15457: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
15458: array321 = TypedArray("Profile", New Object() {profile3})
15459: model = doc.Models.AddFiniteExtrudedProtrusion(1, array321, PlaneSide(plane1, 2, 2), 0.02)
15460: stepName = "helpers.CheckFeature"
15461: CheckFeature(doc, model, volume7, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
15462: stepName = "model.ExtrudedProtrusions.Item"
15463: feature8 = model.ExtrudedProtrusions.Item(1)
            Case "F10b-block"
15465: stepName = "helpers.BasePlane"
15466: plane1 = BasePlane(doc, "XY")
15467: stepName = "doc.ProfileSets.Add"
15468: ps2 = doc.ProfileSets.Add()
15469: stepName = "ps2.Profiles.Add"
15470: profile3 = ps2.Profiles.Add(plane1)
15471: stepName = "profile3.Lines2d.AddBy2Points"
15472: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
15473: stepName = "profile3.Lines2d.AddBy2Points"
15474: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
15475: stepName = "profile3.Lines2d.AddBy2Points"
15476: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
15477: stepName = "profile3.Lines2d.AddBy2Points"
15478: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
15479: stepName = "profile3.Relations2d.AddKeypoint"
15480: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
15481: stepName = "profile3.Relations2d.AddKeypoint"
15482: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
15483: stepName = "profile3.Relations2d.AddKeypoint"
15484: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
15485: stepName = "profile3.Relations2d.AddKeypoint"
15486: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
15487: stepName = "profile3.Relations2d.AddFix"
15488: profile3.Relations2d.AddFix(line4)
15489: stepName = "profile3.Relations2d.AddFix"
15490: profile3.Relations2d.AddFix(line6)
15491: stepName = "profile3.Dimensions.Constraint"
15492: profile3.Dimensions.Constraint = False
15493: stepName = "profile3.Dimensions.AddLength"
15494: dimension8 = profile3.Dimensions.AddLength(line4)
15495: stepName = "profile3.Dimensions.AddLength"
15496: dimension9 = profile3.Dimensions.AddLength(line5)
15497: stepName = "profile3.End"
15498: validation10 = profile3.[End](12)
15499: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
15500: stepName = "profile3.Visible"
15501: profile3.Visible = False
15502: stepName = "helpers.BodyVolume"
15503: volume11 = BodyVolume(doc)
15504: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
15505: array322 = TypedArray("Profile", New Object() {profile3})
15506: model = doc.Models.AddFiniteExtrudedProtrusion(1, array322, PlaneSide(plane1, 2, 2), 0.01)
15507: stepName = "helpers.CheckFeature"
15508: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
15509: stepName = "model.ExtrudedProtrusions.Item"
15510: feature12 = model.ExtrudedProtrusions.Item(1)
            Case "F10b-pin"
15512: stepName = "helpers.BasePlane"
15513: plane1 = BasePlane(doc, "XY")
15514: stepName = "doc.ProfileSets.Add"
15515: ps2 = doc.ProfileSets.Add()
15516: stepName = "ps2.Profiles.Add"
15517: profile3 = ps2.Profiles.Add(plane1)
15518: stepName = "profile3.Circles2d.AddByCenterRadius"
15519: circle4 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), 0.0025)
15520: stepName = "profile3.Relations2d.AddFix"
15521: profile3.Relations2d.AddFix(circle4)
15522: stepName = "profile3.Dimensions.Constraint"
15523: profile3.Dimensions.Constraint = False
15524: stepName = "profile3.Dimensions.AddCircularDiameter"
15525: dimension5 = profile3.Dimensions.AddCircularDiameter(circle4)
15526: stepName = "profile3.End"
15527: validation6 = profile3.[End](12)
15528: If CInt(validation6) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation6))
15529: stepName = "profile3.Visible"
15530: profile3.Visible = False
15531: stepName = "helpers.BodyVolume"
15532: volume7 = BodyVolume(doc)
15533: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
15534: array323 = TypedArray("Profile", New Object() {profile3})
15535: model = doc.Models.AddFiniteExtrudedProtrusion(1, array323, PlaneSide(plane1, 2, 2), 0.02)
15536: stepName = "helpers.CheckFeature"
15537: CheckFeature(doc, model, volume7, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
15538: stepName = "model.ExtrudedProtrusions.Item"
15539: feature8 = model.ExtrudedProtrusions.Item(1)
            Case "F10c-block"
15541: stepName = "helpers.BasePlane"
15542: plane1 = BasePlane(doc, "XY")
15543: stepName = "doc.ProfileSets.Add"
15544: ps2 = doc.ProfileSets.Add()
15545: stepName = "ps2.Profiles.Add"
15546: profile3 = ps2.Profiles.Add(plane1)
15547: stepName = "profile3.Lines2d.AddBy2Points"
15548: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
15549: stepName = "profile3.Lines2d.AddBy2Points"
15550: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
15551: stepName = "profile3.Lines2d.AddBy2Points"
15552: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
15553: stepName = "profile3.Lines2d.AddBy2Points"
15554: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
15555: stepName = "profile3.Relations2d.AddKeypoint"
15556: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
15557: stepName = "profile3.Relations2d.AddKeypoint"
15558: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
15559: stepName = "profile3.Relations2d.AddKeypoint"
15560: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
15561: stepName = "profile3.Relations2d.AddKeypoint"
15562: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
15563: stepName = "profile3.Relations2d.AddFix"
15564: profile3.Relations2d.AddFix(line4)
15565: stepName = "profile3.Relations2d.AddFix"
15566: profile3.Relations2d.AddFix(line6)
15567: stepName = "profile3.Dimensions.Constraint"
15568: profile3.Dimensions.Constraint = False
15569: stepName = "profile3.Dimensions.AddLength"
15570: dimension8 = profile3.Dimensions.AddLength(line4)
15571: stepName = "profile3.Dimensions.AddLength"
15572: dimension9 = profile3.Dimensions.AddLength(line5)
15573: stepName = "profile3.End"
15574: validation10 = profile3.[End](12)
15575: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
15576: stepName = "profile3.Visible"
15577: profile3.Visible = False
15578: stepName = "helpers.BodyVolume"
15579: volume11 = BodyVolume(doc)
15580: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
15581: array324 = TypedArray("Profile", New Object() {profile3})
15582: model = doc.Models.AddFiniteExtrudedProtrusion(1, array324, PlaneSide(plane1, 2, 2), 0.01)
15583: stepName = "helpers.CheckFeature"
15584: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
15585: stepName = "model.ExtrudedProtrusions.Item"
15586: feature12 = model.ExtrudedProtrusions.Item(1)
            Case "F10c-pin"
15588: stepName = "helpers.BasePlane"
15589: plane1 = BasePlane(doc, "XY")
15590: stepName = "doc.ProfileSets.Add"
15591: ps2 = doc.ProfileSets.Add()
15592: stepName = "ps2.Profiles.Add"
15593: profile3 = ps2.Profiles.Add(plane1)
15594: stepName = "profile3.Circles2d.AddByCenterRadius"
15595: circle4 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), 0.0025)
15596: stepName = "profile3.Relations2d.AddFix"
15597: profile3.Relations2d.AddFix(circle4)
15598: stepName = "profile3.Dimensions.Constraint"
15599: profile3.Dimensions.Constraint = False
15600: stepName = "profile3.Dimensions.AddCircularDiameter"
15601: dimension5 = profile3.Dimensions.AddCircularDiameter(circle4)
15602: stepName = "profile3.End"
15603: validation6 = profile3.[End](12)
15604: If CInt(validation6) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation6))
15605: stepName = "profile3.Visible"
15606: profile3.Visible = False
15607: stepName = "helpers.BodyVolume"
15608: volume7 = BodyVolume(doc)
15609: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
15610: array325 = TypedArray("Profile", New Object() {profile3})
15611: model = doc.Models.AddFiniteExtrudedProtrusion(1, array325, PlaneSide(plane1, 2, 2), 0.02)
15612: stepName = "helpers.CheckFeature"
15613: CheckFeature(doc, model, volume7, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
15614: stepName = "model.ExtrudedProtrusions.Item"
15615: feature8 = model.ExtrudedProtrusions.Item(1)
            Case "F10d-block"
15617: stepName = "helpers.BasePlane"
15618: plane1 = BasePlane(doc, "XY")
15619: stepName = "doc.ProfileSets.Add"
15620: ps2 = doc.ProfileSets.Add()
15621: stepName = "ps2.Profiles.Add"
15622: profile3 = ps2.Profiles.Add(plane1)
15623: stepName = "profile3.Lines2d.AddBy2Points"
15624: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
15625: stepName = "profile3.Lines2d.AddBy2Points"
15626: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
15627: stepName = "profile3.Lines2d.AddBy2Points"
15628: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
15629: stepName = "profile3.Lines2d.AddBy2Points"
15630: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
15631: stepName = "profile3.Relations2d.AddKeypoint"
15632: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
15633: stepName = "profile3.Relations2d.AddKeypoint"
15634: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
15635: stepName = "profile3.Relations2d.AddKeypoint"
15636: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
15637: stepName = "profile3.Relations2d.AddKeypoint"
15638: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
15639: stepName = "profile3.Relations2d.AddFix"
15640: profile3.Relations2d.AddFix(line4)
15641: stepName = "profile3.Relations2d.AddFix"
15642: profile3.Relations2d.AddFix(line6)
15643: stepName = "profile3.Dimensions.Constraint"
15644: profile3.Dimensions.Constraint = False
15645: stepName = "profile3.Dimensions.AddLength"
15646: dimension8 = profile3.Dimensions.AddLength(line4)
15647: stepName = "profile3.Dimensions.AddLength"
15648: dimension9 = profile3.Dimensions.AddLength(line5)
15649: stepName = "profile3.End"
15650: validation10 = profile3.[End](12)
15651: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
15652: stepName = "profile3.Visible"
15653: profile3.Visible = False
15654: stepName = "helpers.BodyVolume"
15655: volume11 = BodyVolume(doc)
15656: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
15657: array326 = TypedArray("Profile", New Object() {profile3})
15658: model = doc.Models.AddFiniteExtrudedProtrusion(1, array326, PlaneSide(plane1, 2, 2), 0.01)
15659: stepName = "helpers.CheckFeature"
15660: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
15661: stepName = "model.ExtrudedProtrusions.Item"
15662: feature12 = model.ExtrudedProtrusions.Item(1)
            Case "F10d-pin"
15664: stepName = "helpers.BasePlane"
15665: plane1 = BasePlane(doc, "XY")
15666: stepName = "doc.ProfileSets.Add"
15667: ps2 = doc.ProfileSets.Add()
15668: stepName = "ps2.Profiles.Add"
15669: profile3 = ps2.Profiles.Add(plane1)
15670: stepName = "profile3.Circles2d.AddByCenterRadius"
15671: circle4 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), 0.0025)
15672: stepName = "profile3.Relations2d.AddFix"
15673: profile3.Relations2d.AddFix(circle4)
15674: stepName = "profile3.Dimensions.Constraint"
15675: profile3.Dimensions.Constraint = False
15676: stepName = "profile3.Dimensions.AddCircularDiameter"
15677: dimension5 = profile3.Dimensions.AddCircularDiameter(circle4)
15678: stepName = "profile3.End"
15679: validation6 = profile3.[End](12)
15680: If CInt(validation6) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation6))
15681: stepName = "profile3.Visible"
15682: profile3.Visible = False
15683: stepName = "helpers.BodyVolume"
15684: volume7 = BodyVolume(doc)
15685: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
15686: array327 = TypedArray("Profile", New Object() {profile3})
15687: model = doc.Models.AddFiniteExtrudedProtrusion(1, array327, PlaneSide(plane1, 2, 2), 0.02)
15688: stepName = "helpers.CheckFeature"
15689: CheckFeature(doc, model, volume7, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
15690: stepName = "model.ExtrudedProtrusions.Item"
15691: feature8 = model.ExtrudedProtrusions.Item(1)
            Case "F10e-block"
15693: stepName = "helpers.BasePlane"
15694: plane1 = BasePlane(doc, "XY")
15695: stepName = "doc.ProfileSets.Add"
15696: ps2 = doc.ProfileSets.Add()
15697: stepName = "ps2.Profiles.Add"
15698: profile3 = ps2.Profiles.Add(plane1)
15699: stepName = "profile3.Lines2d.AddBy2Points"
15700: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
15701: stepName = "profile3.Lines2d.AddBy2Points"
15702: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
15703: stepName = "profile3.Lines2d.AddBy2Points"
15704: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
15705: stepName = "profile3.Lines2d.AddBy2Points"
15706: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
15707: stepName = "profile3.Relations2d.AddKeypoint"
15708: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
15709: stepName = "profile3.Relations2d.AddKeypoint"
15710: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
15711: stepName = "profile3.Relations2d.AddKeypoint"
15712: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
15713: stepName = "profile3.Relations2d.AddKeypoint"
15714: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
15715: stepName = "profile3.Relations2d.AddFix"
15716: profile3.Relations2d.AddFix(line4)
15717: stepName = "profile3.Relations2d.AddFix"
15718: profile3.Relations2d.AddFix(line6)
15719: stepName = "profile3.Dimensions.Constraint"
15720: profile3.Dimensions.Constraint = False
15721: stepName = "profile3.Dimensions.AddLength"
15722: dimension8 = profile3.Dimensions.AddLength(line4)
15723: stepName = "profile3.Dimensions.AddLength"
15724: dimension9 = profile3.Dimensions.AddLength(line5)
15725: stepName = "profile3.End"
15726: validation10 = profile3.[End](12)
15727: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
15728: stepName = "profile3.Visible"
15729: profile3.Visible = False
15730: stepName = "helpers.BodyVolume"
15731: volume11 = BodyVolume(doc)
15732: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
15733: array328 = TypedArray("Profile", New Object() {profile3})
15734: model = doc.Models.AddFiniteExtrudedProtrusion(1, array328, PlaneSide(plane1, 2, 2), 0.01)
15735: stepName = "helpers.CheckFeature"
15736: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
15737: stepName = "model.ExtrudedProtrusions.Item"
15738: feature12 = model.ExtrudedProtrusions.Item(1)
            Case "F10e-pin"
15740: stepName = "helpers.BasePlane"
15741: plane1 = BasePlane(doc, "XY")
15742: stepName = "doc.ProfileSets.Add"
15743: ps2 = doc.ProfileSets.Add()
15744: stepName = "ps2.Profiles.Add"
15745: profile3 = ps2.Profiles.Add(plane1)
15746: stepName = "profile3.Circles2d.AddByCenterRadius"
15747: circle4 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), 0.0025)
15748: stepName = "profile3.Relations2d.AddFix"
15749: profile3.Relations2d.AddFix(circle4)
15750: stepName = "profile3.Dimensions.Constraint"
15751: profile3.Dimensions.Constraint = False
15752: stepName = "profile3.Dimensions.AddCircularDiameter"
15753: dimension5 = profile3.Dimensions.AddCircularDiameter(circle4)
15754: stepName = "profile3.End"
15755: validation6 = profile3.[End](12)
15756: If CInt(validation6) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation6))
15757: stepName = "profile3.Visible"
15758: profile3.Visible = False
15759: stepName = "helpers.BodyVolume"
15760: volume7 = BodyVolume(doc)
15761: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
15762: array329 = TypedArray("Profile", New Object() {profile3})
15763: model = doc.Models.AddFiniteExtrudedProtrusion(1, array329, PlaneSide(plane1, 2, 2), 0.02)
15764: stepName = "helpers.CheckFeature"
15765: CheckFeature(doc, model, volume7, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
15766: stepName = "model.ExtrudedProtrusions.Item"
15767: feature8 = model.ExtrudedProtrusions.Item(1)
            Case "F10f-block"
15769: stepName = "helpers.BasePlane"
15770: plane1 = BasePlane(doc, "XY")
15771: stepName = "doc.ProfileSets.Add"
15772: ps2 = doc.ProfileSets.Add()
15773: stepName = "ps2.Profiles.Add"
15774: profile3 = ps2.Profiles.Add(plane1)
15775: stepName = "profile3.Lines2d.AddBy2Points"
15776: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
15777: stepName = "profile3.Lines2d.AddBy2Points"
15778: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
15779: stepName = "profile3.Lines2d.AddBy2Points"
15780: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
15781: stepName = "profile3.Lines2d.AddBy2Points"
15782: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
15783: stepName = "profile3.Relations2d.AddKeypoint"
15784: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
15785: stepName = "profile3.Relations2d.AddKeypoint"
15786: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
15787: stepName = "profile3.Relations2d.AddKeypoint"
15788: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
15789: stepName = "profile3.Relations2d.AddKeypoint"
15790: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
15791: stepName = "profile3.Relations2d.AddFix"
15792: profile3.Relations2d.AddFix(line4)
15793: stepName = "profile3.Relations2d.AddFix"
15794: profile3.Relations2d.AddFix(line6)
15795: stepName = "profile3.Dimensions.Constraint"
15796: profile3.Dimensions.Constraint = False
15797: stepName = "profile3.Dimensions.AddLength"
15798: dimension8 = profile3.Dimensions.AddLength(line4)
15799: stepName = "profile3.Dimensions.AddLength"
15800: dimension9 = profile3.Dimensions.AddLength(line5)
15801: stepName = "profile3.End"
15802: validation10 = profile3.[End](12)
15803: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
15804: stepName = "profile3.Visible"
15805: profile3.Visible = False
15806: stepName = "helpers.BodyVolume"
15807: volume11 = BodyVolume(doc)
15808: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
15809: array330 = TypedArray("Profile", New Object() {profile3})
15810: model = doc.Models.AddFiniteExtrudedProtrusion(1, array330, PlaneSide(plane1, 2, 2), 0.01)
15811: stepName = "helpers.CheckFeature"
15812: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
15813: stepName = "model.ExtrudedProtrusions.Item"
15814: feature12 = model.ExtrudedProtrusions.Item(1)
            Case "F10f-pin"
15816: stepName = "helpers.BasePlane"
15817: plane1 = BasePlane(doc, "XY")
15818: stepName = "doc.ProfileSets.Add"
15819: ps2 = doc.ProfileSets.Add()
15820: stepName = "ps2.Profiles.Add"
15821: profile3 = ps2.Profiles.Add(plane1)
15822: stepName = "profile3.Circles2d.AddByCenterRadius"
15823: circle4 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), 0.0025)
15824: stepName = "profile3.Relations2d.AddFix"
15825: profile3.Relations2d.AddFix(circle4)
15826: stepName = "profile3.Dimensions.Constraint"
15827: profile3.Dimensions.Constraint = False
15828: stepName = "profile3.Dimensions.AddCircularDiameter"
15829: dimension5 = profile3.Dimensions.AddCircularDiameter(circle4)
15830: stepName = "profile3.End"
15831: validation6 = profile3.[End](12)
15832: If CInt(validation6) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation6))
15833: stepName = "profile3.Visible"
15834: profile3.Visible = False
15835: stepName = "helpers.BodyVolume"
15836: volume7 = BodyVolume(doc)
15837: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
15838: array331 = TypedArray("Profile", New Object() {profile3})
15839: model = doc.Models.AddFiniteExtrudedProtrusion(1, array331, PlaneSide(plane1, 2, 2), 0.02)
15840: stepName = "helpers.CheckFeature"
15841: CheckFeature(doc, model, volume7, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
15842: stepName = "model.ExtrudedProtrusions.Item"
15843: feature8 = model.ExtrudedProtrusions.Item(1)
            Case "F10g-block"
15845: stepName = "helpers.BasePlane"
15846: plane1 = BasePlane(doc, "XY")
15847: stepName = "doc.ProfileSets.Add"
15848: ps2 = doc.ProfileSets.Add()
15849: stepName = "ps2.Profiles.Add"
15850: profile3 = ps2.Profiles.Add(plane1)
15851: stepName = "profile3.Lines2d.AddBy2Points"
15852: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
15853: stepName = "profile3.Lines2d.AddBy2Points"
15854: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
15855: stepName = "profile3.Lines2d.AddBy2Points"
15856: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
15857: stepName = "profile3.Lines2d.AddBy2Points"
15858: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
15859: stepName = "profile3.Relations2d.AddKeypoint"
15860: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
15861: stepName = "profile3.Relations2d.AddKeypoint"
15862: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
15863: stepName = "profile3.Relations2d.AddKeypoint"
15864: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
15865: stepName = "profile3.Relations2d.AddKeypoint"
15866: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
15867: stepName = "profile3.Relations2d.AddFix"
15868: profile3.Relations2d.AddFix(line4)
15869: stepName = "profile3.Relations2d.AddFix"
15870: profile3.Relations2d.AddFix(line6)
15871: stepName = "profile3.Dimensions.Constraint"
15872: profile3.Dimensions.Constraint = False
15873: stepName = "profile3.Dimensions.AddLength"
15874: dimension8 = profile3.Dimensions.AddLength(line4)
15875: stepName = "profile3.Dimensions.AddLength"
15876: dimension9 = profile3.Dimensions.AddLength(line5)
15877: stepName = "profile3.End"
15878: validation10 = profile3.[End](12)
15879: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
15880: stepName = "profile3.Visible"
15881: profile3.Visible = False
15882: stepName = "helpers.BodyVolume"
15883: volume11 = BodyVolume(doc)
15884: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
15885: array332 = TypedArray("Profile", New Object() {profile3})
15886: model = doc.Models.AddFiniteExtrudedProtrusion(1, array332, PlaneSide(plane1, 2, 2), 0.01)
15887: stepName = "helpers.CheckFeature"
15888: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
15889: stepName = "model.ExtrudedProtrusions.Item"
15890: feature12 = model.ExtrudedProtrusions.Item(1)
            Case "F10g-pin"
15892: stepName = "helpers.BasePlane"
15893: plane1 = BasePlane(doc, "XY")
15894: stepName = "doc.ProfileSets.Add"
15895: ps2 = doc.ProfileSets.Add()
15896: stepName = "ps2.Profiles.Add"
15897: profile3 = ps2.Profiles.Add(plane1)
15898: stepName = "profile3.Circles2d.AddByCenterRadius"
15899: circle4 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), 0.0025)
15900: stepName = "profile3.Relations2d.AddFix"
15901: profile3.Relations2d.AddFix(circle4)
15902: stepName = "profile3.Dimensions.Constraint"
15903: profile3.Dimensions.Constraint = False
15904: stepName = "profile3.Dimensions.AddCircularDiameter"
15905: dimension5 = profile3.Dimensions.AddCircularDiameter(circle4)
15906: stepName = "profile3.End"
15907: validation6 = profile3.[End](12)
15908: If CInt(validation6) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation6))
15909: stepName = "profile3.Visible"
15910: profile3.Visible = False
15911: stepName = "helpers.BodyVolume"
15912: volume7 = BodyVolume(doc)
15913: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
15914: array333 = TypedArray("Profile", New Object() {profile3})
15915: model = doc.Models.AddFiniteExtrudedProtrusion(1, array333, PlaneSide(plane1, 2, 2), 0.02)
15916: stepName = "helpers.CheckFeature"
15917: CheckFeature(doc, model, volume7, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
15918: stepName = "model.ExtrudedProtrusions.Item"
15919: feature8 = model.ExtrudedProtrusions.Item(1)
            Case "D09a-D09-part"
15921: stepName = "helpers.BasePlane"
15922: plane1 = BasePlane(doc, "XY")
15923: stepName = "doc.ProfileSets.Add"
15924: ps2 = doc.ProfileSets.Add()
15925: stepName = "ps2.Profiles.Add"
15926: profile3 = ps2.Profiles.Add(plane1)
15927: stepName = "profile3.Lines2d.AddBy2Points"
15928: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
15929: stepName = "profile3.Lines2d.AddBy2Points"
15930: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
15931: stepName = "profile3.Lines2d.AddBy2Points"
15932: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
15933: stepName = "profile3.Lines2d.AddBy2Points"
15934: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
15935: stepName = "profile3.Relations2d.AddKeypoint"
15936: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
15937: stepName = "profile3.Relations2d.AddKeypoint"
15938: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
15939: stepName = "profile3.Relations2d.AddKeypoint"
15940: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
15941: stepName = "profile3.Relations2d.AddKeypoint"
15942: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
15943: stepName = "profile3.Relations2d.AddFix"
15944: profile3.Relations2d.AddFix(line4)
15945: stepName = "profile3.Relations2d.AddFix"
15946: profile3.Relations2d.AddFix(line6)
15947: stepName = "profile3.Dimensions.Constraint"
15948: profile3.Dimensions.Constraint = False
15949: stepName = "profile3.Dimensions.AddLength"
15950: dimension8 = profile3.Dimensions.AddLength(line4)
15951: stepName = "profile3.Dimensions.AddLength"
15952: dimension9 = profile3.Dimensions.AddLength(line5)
15953: stepName = "profile3.End"
15954: validation10 = profile3.[End](12)
15955: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
15956: stepName = "profile3.Visible"
15957: profile3.Visible = False
15958: stepName = "helpers.BodyVolume"
15959: volume11 = BodyVolume(doc)
15960: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
15961: array334 = TypedArray("Profile", New Object() {profile3})
15962: model = doc.Models.AddFiniteExtrudedProtrusion(1, array334, PlaneSide(plane1, 2, 2), 0.01)
15963: stepName = "helpers.CheckFeature"
15964: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
15965: stepName = "model.ExtrudedProtrusions.Item"
15966: feature12 = model.ExtrudedProtrusions.Item(1)
            Case "D09b-D09-part"
15968: stepName = "helpers.BasePlane"
15969: plane1 = BasePlane(doc, "XY")
15970: stepName = "doc.ProfileSets.Add"
15971: ps2 = doc.ProfileSets.Add()
15972: stepName = "ps2.Profiles.Add"
15973: profile3 = ps2.Profiles.Add(plane1)
15974: stepName = "profile3.Lines2d.AddBy2Points"
15975: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
15976: stepName = "profile3.Lines2d.AddBy2Points"
15977: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
15978: stepName = "profile3.Lines2d.AddBy2Points"
15979: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
15980: stepName = "profile3.Lines2d.AddBy2Points"
15981: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
15982: stepName = "profile3.Relations2d.AddKeypoint"
15983: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
15984: stepName = "profile3.Relations2d.AddKeypoint"
15985: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
15986: stepName = "profile3.Relations2d.AddKeypoint"
15987: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
15988: stepName = "profile3.Relations2d.AddKeypoint"
15989: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
15990: stepName = "profile3.Relations2d.AddFix"
15991: profile3.Relations2d.AddFix(line4)
15992: stepName = "profile3.Relations2d.AddFix"
15993: profile3.Relations2d.AddFix(line6)
15994: stepName = "profile3.Dimensions.Constraint"
15995: profile3.Dimensions.Constraint = False
15996: stepName = "profile3.Dimensions.AddLength"
15997: dimension8 = profile3.Dimensions.AddLength(line4)
15998: stepName = "profile3.Dimensions.AddLength"
15999: dimension9 = profile3.Dimensions.AddLength(line5)
16000: stepName = "profile3.End"
16001: validation10 = profile3.[End](12)
16002: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
16003: stepName = "profile3.Visible"
16004: profile3.Visible = False
16005: stepName = "helpers.BodyVolume"
16006: volume11 = BodyVolume(doc)
16007: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
16008: array335 = TypedArray("Profile", New Object() {profile3})
16009: model = doc.Models.AddFiniteExtrudedProtrusion(1, array335, PlaneSide(plane1, 2, 2), 0.01)
16010: stepName = "helpers.CheckFeature"
16011: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
16012: stepName = "model.ExtrudedProtrusions.Item"
16013: feature12 = model.ExtrudedProtrusions.Item(1)
            Case Else
16015: Throw New Exception("No emitted design: " & id)
        End Select
        Catch ex As Exception
16018: If flangeDiagnosticText <> "" Then LogMessage(id & ": " & flangeDiagnosticText)
16019: If Not ex.Data.Contains("FixtureLine") Then ex.Data("FixtureLine") = Erl()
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
16030: Return ConvertLibrary(DirectCast(library, System.Runtime.InteropServices.ComTypes.ITypeLib))
    End Function
    Public Shared Function ConvertLibrary(ByVal library As System.Runtime.InteropServices.ComTypes.ITypeLib) As System.Reflection.Assembly
16033: Dim name As String = System.Runtime.InteropServices.Marshal.GetTypeLibName(library)
16034: If Cache.ContainsKey(name) Then Return Cache(name)
16035: Dim converter As New System.Runtime.InteropServices.TypeLibConverter()
16036: Dim result As System.Reflection.Assembly = converter.ConvertTypeLibToAssembly(library, "Interop." & name & ".dll", System.Runtime.InteropServices.TypeLibImporterFlags.None, New InteropSink(), Nothing, Nothing, "Interop." & name, Nothing)
        Cache.Add(name, result)
16038: Return result
    End Function
End Class

'@
Add-Type -TypeDefinition $source -Language VisualBasic -ReferencedAssemblies 'System.dll','System.Core.dll','Microsoft.VisualBasic.dll','System.Web.Extensions.dll'
[SolidEdgeFixtureBuilder]::DiagnoseFlange($OutputFolder)
