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
2785: Dim length As Double = Math.Max(Math.Max(dx, dy), dz) / 1000
2786: Dim pickView As Object = view
2787: Dim index As Integer = 0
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
2798: If index <> 0 Then Exit For
                Next
2800: If index = 0 Then Throw New Exception("no view shows an edge of " & CStr(Math.Max(Math.Max(dx, dy), dz)) & " mm")
                d = sh.Dimensions.AddLength(pickView.DVLines2d.Item(index))
            End If
        Else
            ' linear: width (horizontal) or height (vertical) of the view; without an axis, the bottom horizontal edge of that length
2805: Dim horizontal As Boolean = (Not DHas(spec, "axis")) OrElse (CStr(spec("axis")) = "width")
2806: Dim index As Integer = DLineIndex(view, horizontal, want / 1000, "min")
            d = sh.Dimensions.AddLength(view.DVLines2d.Item(index))
        End If
2809: Dim got As Double = DDimValue(d)
2810: If kind = "angle" Then
            record("got") = got * 180.0 / Math.PI
            record("unit") = "deg"
        Else
            record("got") = got * 1000
            record("unit") = "mm"
        End If
2817: Dim wantCmp As Double = want
2818: If kind = "angle" Then
            ' between the top edge and the sloped edge of the plate: 135 degrees inside the part (45 as the supplement)
2820: Dim g As Double = CDbl(record("got"))
            record("want") = 135.0
2822: If Math.Abs(g - 135.0) > 0.05 AndAlso Math.Abs(g - 45.0) > 0.05 Then Throw New Exception("angle dimension reads " & CStr(Math.Round(g, 4)) & " degrees, expected 135 (or 45)")
        Else
2824: If Math.Abs(CDbl(record("got")) - want) > 0.01 Then Throw New Exception(kind & " dimension reads " & CStr(Math.Round(CDbl(record("got")), 4)) & " mm, expected " & CStr(want) & "; view edges " & DDump(view))
        End If
2826: Return record
    End Function

    Private Sub DDraftRun(ByVal app As Object, ByVal runId As String, ByVal data As Dictionary(Of String, Object), ByVal row As Dictionary(Of String, Object))
        ' The files are named by the drawing's own file stem when it has one (a drawing companion: F04a-drawing), else by the recipe id.
2831: Dim id As String = If(DHas(data, "file"), CStr(data("file")), runId)
2832: Dim notes As New List(Of String)()
2833: Dim models As New Dictionary(Of String, Dictionary(Of String, Object))()
        For Each m As Object In DList(data("models"))
2835: Dim md As Dictionary(Of String, Object) = DDict(m)
            models(CStr(md("name"))) = md
            DBuildModel(app, md)
        Next
2839: Dim dft As Object = Nothing
2840: Dim sheetsData As Object() = DList(data("sheets"))
2841: Dim dftPath As String = Path.Combine(RunFolder, id & ".dft")
2842: Dim pdfPath As String = Path.Combine(RunFolder, id & ".pdf")
2843: Dim files As New List(Of String)()
2844: Dim dimRecords As New List(Of Object)()
2845: Dim viewCounts As New List(Of Object)()
2846: Dim extentBefore As String = ""
        Try
2848: stepName = "Documents.Add draft"
            dft = app.Documents.Add("SolidEdge.DraftDocument", DTemplate())
2850: Dim links As New Dictionary(Of String, Object)()
2851: Dim projection As String = ""
            Try
2853: Dim pv As Integer = CInt(dft.FilePreferences.DVProjectionAngle)
                projection = Convert.ToString([Enum].GetName(ApiType("DrawingViewProjectionAngleConstants"), pv)) & "=" & CStr(pv)
            Catch ex As Exception
                projection = "unknown"
            End Try
            notes.Add("projection angle " & projection)
2859: Dim firstAngle As Boolean = projection.ToLowerInvariant().Contains("first")
2860: Dim number As Integer = 0
            For Each s As Object In sheetsData
                number += 1
2863: Dim sd As Dictionary(Of String, Object) = DDict(s)
2864: stepName = "sheet " & CStr(number)
2865: Dim sh As Object
2866: If number = 1 Then
                    sh = dft.ActiveSheet
                Else
                    sh = dft.Sheets.Add("Sheet" & CStr(number), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value)
                    sh.Activate()
                End If
                sh.SheetSetup.SheetSizeOption = DSheetCode(CStr(sd("size")), CStr(sd("orientation")))
2873: Dim w As Double = CDbl(sh.SheetSetup.SheetWidth), h As Double = CDbl(sh.SheetSetup.SheetHeight)
2874: Dim modelName As String = CStr(sd("model"))
2875: Dim model As Dictionary(Of String, Object) = models(modelName)
2876: Dim modelPath As String = Path.Combine(RunFolder, CStr(model("file")))
2877: If Not links.ContainsKey(modelPath) Then links(modelPath) = dft.ModelLinks.Add(modelPath)
2878: Dim ml As Object = links(modelPath)
2879: Dim isAssembly As Boolean = (CStr(model("kind")) = "assembly")
2880: Dim viewObjs As New List(Of Object)()
2881: Dim baseView As Object = Nothing
2882: Dim baseScale As Double = 1.0
2883: Dim bw As Double = 0, bh As Double = 0
2884: Dim bx As Double = 0, by As Double = h * 0.5
                For Each vv As Object In DList(sd("views"))
2886: Dim v As Dictionary(Of String, Object) = DDict(vv)
2887: Dim t As String = CStr(v("type"))
2888: stepName = "sheet " & CStr(number) & " view " & t
2889: Dim scale As Double = If(DHas(v, "scale"), DScale(v("scale")), baseScale)
2890: Dim dv As Object = Nothing
2891: If t = "base" Then
2892: Dim orient As Integer = 4
2893: If DHas(v, "orientation") Then
2894: Dim o As String = CStr(v("orientation"))
2895: If o = "Top" Then orient = 1
2896: If o = "Front" Then orient = 4
                        ElseIf modelName = "D06a" Then
                            orient = 1
                        End If
                        bx = 0.05 + 0.04
2901: If baseView Is Nothing AndAlso viewObjs.Count = 0 Then
                            bx = If(w > 0.25, w * 0.30, w * 0.38)
                        End If
2904: If isAssembly Then
                            dv = sh.DrawingViews.AddAssemblyView(ml, orient, scale, bx, by, 0, "", False, 0)
                        Else
                            dv = sh.DrawingViews.AddPartView(ml, orient, scale, bx, by, 0)
                        End If
2909: If baseView Is Nothing Then
                            baseView = dv
                            baseScale = scale
                        End If
2913: Dim x0, y0, x1, y1 As Double
                        dv.Range(x0, y0, x1, y1)
                        bw = x1 - x0
                        bh = y1 - y0
                    ElseIf t = "projected" OrElse t = "iso" Then
2918: If baseView Is Nothing Then Throw New Exception("a projected view needs a base view")
2919: Dim ratio As Double = scale / baseScale
2920: Dim fold As Integer
2921: Dim px As Double, py As Double
2922: Dim dir As String = If(t = "iso", "iso", If(DHas(v, "direction"), CStr(v("direction")), If(CStr(v("orientation")) = "Top", "vertical", If(CStr(v("orientation")) = "Right", "beside", "iso"))))
2923: If dir = "iso" Then
                            ' the isometric view (view orientation 9) of the whole model, at its own scale, a view of its own beside the others
2925: If isAssembly Then
                                dv = sh.DrawingViews.AddAssemblyView(ml, 9, scale, w * 0.75, h * 0.62, 0, "", False, 0)
                            Else
                                dv = sh.DrawingViews.AddPartView(ml, 9, scale, w * 0.75, h * 0.62, 0)
                            End If
                        Else
2931: Dim wantTop As Boolean = (dir = "vertical")
2932: If wantTop Then
                                fold = If(firstAngle AndAlso DHas(v, "orientation"), 2, 1)
                                px = bx
                                py = by + If(fold = 1, 1, -1) * (bh / 2 + Math.Max(bw, bh) * ratio / 2 + 0.02)
                            Else
                                fold = If(firstAngle AndAlso DHas(v, "orientation"), 4, 3)
                                px = bx + If(fold = 3, 1, -1) * (bw / 2 + Math.Max(bw, bh) * ratio / 2 + 0.02)
                                py = by
                            End If
                            dv = sh.DrawingViews.AddByFold(baseView, fold, px, py)
2942: If Math.Abs(ratio - 1.0) > 0.000001 Then
                                dv.ScaleFactor = scale
                            End If
                        End If
                    ElseIf t = "section" Then
2947: Dim cp As Object = baseView.CuttingPlanes.Add()
2948: Dim bx0, by0 As Double
                        baseView.GetOrigin(bx0, by0)
2950: Dim lx As Double = bx0 + DNum(DDict(v("line"))("x")) / 1000 * baseScale
2951: If DHas(sd, "x_min") Then
                            ' A part not centred on x = 0: measure the cut from the left edge of the base view, which is the part's lowest x.
2953: Dim rx0, ry0, rx1, ry1 As Double
                            baseView.Range(rx0, ry0, rx1, ry1)
                            lx = rx0 + (DNum(DDict(v("line"))("x")) - DNum(sd("x_min"))) / 1000 * baseScale
                        End If
                        cp.Profile.Lines2d.AddBy2Points(lx, by0 - bh / 2 - 0.01, lx, by0 + bh / 2 + 0.01)
                        cp.Caption = "A"
                        dv = cp.CreateView(0)
                        dv.SetOrigin(bx0 + bw / 2 + 0.04 + bw / 2, by0)
                    ElseIf t = "detail" Then
2962: Dim bx0, by0 As Double
                        baseView.GetOrigin(bx0, by0)
2964: Dim radius As Double = DNum(v("diameter")) / 2000 * baseScale
2965: Dim cx As Double = bx0 + bw / 2, cy As Double = by0 + bh / 2
                        dv = sh.DrawingViews.AddDetailView(baseView, cx, cy, radius, scale, bx0 + bw / 2 + 0.05, by0 + bh / 2 + 0.03, False)
                    Else
2968: Throw New Exception("view type " & t)
                    End If
                    viewObjs.Add(dv)
2971: If DHas(v, "labels") AndAlso CBool(v("labels")) Then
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
2986: stepName = "sheet " & CStr(number) & " dimension"
2987: Dim spec As Dictionary(Of String, Object) = DDict(dd)
2988: Dim target As New List(Of Object)()
2989: If DHas(spec, "view") AndAlso viewObjs.Count > 1 Then target.Add(viewObjs(0))
                    target.Add(viewObjs(If(DHas(spec, "view") AndAlso viewObjs.Count > 1, viewObjs.Count - 1, 0)))
2991: If Not DHas(spec, "view") Then
                        target.Clear()
                        For Each vo As Object In viewObjs
                            target.Add(vo)
                        Next
                    End If
                    dimRecords.Add(DMakeDimension(sh, target, spec, modelName))
                Next
                For Each cc As Object In DList(sd("centerlines"))
3000: stepName = "sheet " & CStr(number) & " centerline"
3001: Dim cview As Object = viewObjs(viewObjs.Count - 1)
                    DMakeHoleCenterline(sh, cview)
                Next
3004: If DHas(sd, "note") Then
3005: stepName = "sheet " & CStr(number) & " note"
3006: Dim note As Dictionary(Of String, Object) = DDict(sd("note"))
3007: Dim x0, y0, x1, y1 As Double
                    baseView.Range(x0, y0, x1, y1)
3009: Dim topIdx As Integer = 0
3010: Dim allLines As List(Of Double()) = DLines(baseView)
                    For i As Integer = 0 To allLines.Count - 1
3012: If Math.Abs(allLines(i)(3) - allLines(i)(1)) < 0.0000001 AndAlso (topIdx = 0 OrElse allLines(i)(1) > allLines(topIdx - 1)(1)) Then topIdx = i + 1
                    Next
3014: If topIdx = 0 Then Throw New Exception("the base view has no horizontal top edge")
3015: Dim tl As Object = baseView.DVLines2d.Item(topIdx)
3016: Dim tx, ty As Double
                    tl.GetStartPoint(tx, ty)
                    ' The note: a rectangle balloon whose text is the note and whose leader ends on the top edge. Measured on Solid Edge 2026:
                    ' Leaders.Add leaves the document unsaveable (TabletPC inking error), the rectangle balloon saves, exports to PDF and reads back.
3020: Dim balloonTypes As Type = ApiType("DimBalloonTypeConstants")
3021: Dim calloutType As Object = [Enum].Parse(balloonTypes, "igDimBalloonRectangle")
                    notes.Add("note drawn as a rectangle balloon with a leader to the top edge")
3023: Dim bal As Object = sh.Balloons.AddByTerminator(tl, (x0 + x1) / 2, ty, 0, True)
                    bal.BalloonType = CInt(calloutType)
                    bal.BalloonText = CStr(note("text"))
                    bal.SetFreeSpacePoint(x1 + 0.03, y1 + 0.02, 0)
                End If
3028: If DHas(sd, "parts_list") Then
3029: stepName = "sheet " & CStr(number) & " parts list"
3030: Dim pls As Object = Nothing
3031: Dim last As String = ""
                    For Each holder As Object In New Object() {dft, sh, baseView}
                        Try
                            pls = holder.PartsLists
3035: If pls IsNot Nothing Then Exit For
                        Catch ex As Exception
                            last = ex.Message
                        End Try
                    Next
3040: If pls Is Nothing Then Throw New Exception("no PartsLists collection on the draft document, sheet or view: " & last)
3041: Dim balloons As Integer = If(DList(sd("balloons")).Length > 0, 1, 0)
3042: Dim pl As Object = pls.Add(baseView, "", balloons, 1)
                    pl.SetOrigin(w - 0.12, h - 0.03)
                    pl.Update()
                End If
            Next
3047: If DHas(data, "edit") Then
3048: stepName = "edit the part and update the drawing"
3049: Dim edit As Dictionary(Of String, Object) = DDict(data("edit"))
3050: Dim v1 As Object = dft.Sheets.Item(1).DrawingViews.Item(1)
3051: Dim a0, b0, a1, b1 As Double
                v1.Range(a0, b0, a1, b1)
                extentBefore = CStr(Math.Round((a1 - a0) * 1000, 3)) & " x " & CStr(Math.Round((b1 - b0) * 1000, 3))
3054: Dim partFile As String = Path.Combine(RunFolder, CStr(DDict(DList(data("models"))(0))("file")))
3055: Dim partDoc As Object = app.Documents.Open(partFile)
                Try
3057: Dim ext As Object = partDoc.Models.Item(1).ExtrudedProtrusions.Item(1)
                    Try
                        ext.Depth = DNum(edit("distance")) / 1000
                    Catch ex As Exception
3061: Dim names As New List(Of String)()
                        For Each mi As System.Reflection.MemberInfo In ApiType("ExtrudedProtrusion").GetMembers()
3063: If System.Text.RegularExpressions.Regex.IsMatch(mi.Name, "Depth|Length|Distance|Extent|Dimension|Offset") Then names.Add(mi.Name)
                        Next
3065: Throw New Exception("ExtrudedProtrusion length not settable (" & ex.Message & "); members: " & String.Join(" ", names.ToArray()))
                    End Try
3067: BlankProperties(partDoc)
                    partDoc.Save()
                    ' The part's STEP copy follows the edit, so it stays the reference for the saved part.
3070: BlankProperties(partDoc)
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
3083: Dim extentAfter As String = CStr(Math.Round((a1 - a0) * 1000, 3)) & " x " & CStr(Math.Round((b1 - b0) * 1000, 3))
                notes.Add("view extent before the part edit " & extentBefore & " mm, after " & extentAfter & " mm")
3085: If extentBefore = extentAfter Then Throw New Exception("the drawing view did not change when its part was edited (" & extentBefore & " mm)")
            End If
            ' title block fields: the recipe's own values; author and company are the fixed builder identity
3088: stepName = "title block"
3089: BlankProperties(dft)
            dft.SummaryInfo.Author = "Fixture Builder"
            dft.SummaryInfo.Company = "Fixture Builder"
3092: Dim tb2 As Object = data("title_block")
3093: If TypeOf tb2 Is Dictionary(Of String, Object) Then
3094: Dim t2 As Dictionary(Of String, Object) = DDict(tb2)
3095: If DHas(t2, "title") Then dft.SummaryInfo.Title = CStr(t2("title"))
3096: If DHas(t2, "part_number") Then dft.SummaryInfo.DocumentNumber = CStr(t2("part_number"))
3097: If DHas(t2, "designer") Then dft.SummaryInfo.Manager = CStr(t2("designer"))
            End If
3099: stepName = "SaveAs draft"
            dft.SaveAs(dftPath)
            files.Add(id & ".dft")
3102: stepName = "SaveAs PDF"
            dft.SaveAs(pdfPath)
            files.Add(id & ".pdf")
3105: If DHas(data, "export") Then
3106: stepName = "export DXF"
                files.AddRange(DExportDxf(dft, id, sheetsData.Length))
            End If
        Finally
3110: If dft IsNot Nothing Then dft.Close(False, System.Reflection.Missing.Value, False)
        End Try
3112: stepName = "draft readback"
3113: Dim problems As List(Of String) = DReadback(app, id, dftPath, data, dimRecords, notes, pdfPath)
3114: Dim pdfInfo As New FileInfo(pdfPath)
3115: If Not pdfInfo.Exists OrElse pdfInfo.Length < 600 Then problems.Add("the exported PDF is empty (" & CStr(If(pdfInfo.Exists, pdfInfo.Length, -1)) & " bytes)")
        row("measured") = New Dictionary(Of String, Object) From {{"sheets", sheetsData.Length}, {"views", viewCounts.ToArray()}, {"dimensions", dimRecords.ToArray()}, {"pdf_bytes", pdfInfo.Length}}
        row("observations") = notes.ToArray()
3118: If problems.Count > 0 Then
            row("status") = "fail"
            row("mismatches") = problems
3121: Throw New Exception(String.Join("; ", problems.ToArray()))
        End If
        For Each m As Object In DList(data("models"))
3124: Dim md As Dictionary(Of String, Object) = DDict(m)
            For Each part As Object In DList(md("parts"))
                files.Add(CStr(DDict(part)("id")) & ".par")
3127: If File.Exists(Path.Combine(RunFolder, CStr(DDict(part)("id")) & ".step")) Then files.Add(CStr(DDict(part)("id")) & ".step")
            Next
3129: If CStr(md("kind")) = "assembly" Then
                files.Add(CStr(md("file")))
3131: If File.Exists(Path.Combine(RunFolder, Path.ChangeExtension(CStr(md("file")), ".step"))) Then files.Add(Path.ChangeExtension(CStr(md("file")), ".step"))
            End If
        Next
        row("files") = files.ToArray()
    End Sub
    Private Function DExportDxf(ByVal dft As Object, ByVal id As String, ByVal sheetCount As Integer) As List(Of String)
3137: Dim made As New List(Of String)()
3138: If sheetCount <= 1 Then
            dft.SaveCopyAs(Path.Combine(RunFolder, id & ".dxf"))
            made.Add(id & ".dxf")
        Else
3142: Dim folder As String = Path.Combine(RunFolder, id & "-dxf")
            Directory.CreateDirectory(folder)
            For n As Integer = 1 To sheetCount
                dft.Sheets.Item(n).Activate()
                dft.SaveCopyAs(Path.Combine(folder, id & "-sheet" & CStr(n) & ".dxf"))
            Next
3148: Dim asm As System.Reflection.Assembly = System.Reflection.Assembly.Load("System.IO.Compression.FileSystem, Version=4.0.0.0, Culture=neutral, PublicKeyToken=b77a5c561934e089")
3149: Dim zipType As Type = asm.GetType("System.IO.Compression.ZipFile")
            zipType.GetMethod("CreateFromDirectory", New Type() {GetType(String), GetType(String)}).Invoke(Nothing, New Object() {folder, Path.Combine(RunFolder, id & ".zip")})
            made.Add(id & ".zip")
        End If
        For Each f As String In made
3154: If New FileInfo(Path.Combine(RunFolder, f)).Length = 0 Then Throw New Exception("export " & f & " is empty")
        Next
3156: Return made
    End Function
    Private Function DReadback(ByVal app As Object, ByVal id As String, ByVal path As String, ByVal data As Dictionary(Of String, Object), ByVal dimRecords As List(Of Object), ByVal notes As List(Of String), ByVal pdfPath As String) As List(Of String)
3159: Dim problems As New List(Of String)()
3160: Dim doc As Object = Nothing
        Try
3162: doc = app.Documents.Open(path)
3163: Dim sheetsData As Object() = DList(data("sheets"))
3164: Dim sheetCount As Integer = CInt(doc.Sheets.Count)
3165: Dim workSheets As New List(Of Object)()
            For i As Integer = 1 To sheetCount
3167: Dim sh As Object = doc.Sheets.Item(i)
3168: If CInt(sh.SectionType) = 0 Then workSheets.Add(sh)
            Next
3170: If workSheets.Count <> sheetsData.Length Then problems.Add("sheets: read back " & CStr(workSheets.Count) & ", expected " & CStr(sheetsData.Length))
3171: Dim dimsTotal As Integer = 0
            For i As Integer = 0 To Math.Min(workSheets.Count, sheetsData.Length) - 1
3173: Dim sh As Object = workSheets(i)
3174: Dim sd As Dictionary(Of String, Object) = DDict(sheetsData(i))
3175: Dim expectViews As Integer = DList(sd("views")).Length
3176: Dim gotViews As Integer = CInt(sh.DrawingViews.Count)
3177: If gotViews <> expectViews Then problems.Add("sheet " & CStr(i + 1) & " views: read back " & CStr(gotViews) & ", expected " & CStr(expectViews))
3178: Dim code As Integer = DSheetCode(CStr(sd("size")), CStr(sd("orientation")))
3179: If CInt(sh.SheetSetup.SheetSizeOption) <> code Then problems.Add("sheet " & CStr(i + 1) & " size code: read back " & CStr(sh.SheetSetup.SheetSizeOption) & ", expected " & CStr(code))
3180: Dim types As New List(Of String)()
                For k As Integer = 1 To gotViews
3182: Dim vw As Object = sh.DrawingViews.Item(k)
3183: Dim cap As String = ""
3184: If CInt(vw.DrawingViewType) = 4 Then
                        Try
                            cap = " caption " & CStr(vw.CaptionDisplayedTextPrimary)
                        Catch ex As Exception
                        End Try
                    End If
                    types.Add(CStr(CInt(vw.DrawingViewType)) & "@" & CStr(Math.Round(CDbl(vw.ScaleFactor), 4)) & cap)
                Next
                notes.Add("sheet " & CStr(i + 1) & " " & CStr(sd("size")) & " " & CStr(sd("orientation")) & " " & CStr(Math.Round(CDbl(sh.SheetSetup.SheetWidth) * 1000, 1)) & "x" & CStr(Math.Round(CDbl(sh.SheetSetup.SheetHeight) * 1000, 1)) & " mm, view type@scale: " & String.Join(", ", types.ToArray()))
3193: Dim expectScales As New List(Of Double)()
3194: Dim baseScale As Double = 1.0
                For Each vv As Object In DList(sd("views"))
3196: Dim v As Dictionary(Of String, Object) = DDict(vv)
3197: If DHas(v, "scale") Then
                        expectScales.Add(DScale(v("scale")))
3199: If CStr(v("type")) = "base" Then baseScale = DScale(v("scale"))
                    ElseIf CStr(v("type")) = "projected" OrElse CStr(v("type")) = "section" Then
                        expectScales.Add(baseScale)
                    End If
                Next
3204: Dim expectCenterlines As Integer = DList(sd("centerlines")).Length
3205: If expectCenterlines > 0 AndAlso CInt(sh.CenterLines.Count) <> expectCenterlines Then problems.Add("sheet " & CStr(i + 1) & " centerlines: read back " & CStr(sh.CenterLines.Count) & ", expected " & CStr(expectCenterlines))
3206: Dim gotDims As Integer = CInt(sh.Dimensions.Count)
                dimsTotal += gotDims
3208: Dim expectDims As Integer = DList(sd("dimensions")).Length
3209: If gotDims <> expectDims Then problems.Add("sheet " & CStr(i + 1) & " dimensions: read back " & CStr(gotDims) & ", expected " & CStr(expectDims))
3210: If DHas(sd, "note") Then
3211: Dim found As Boolean = False
                    For k As Integer = 1 To CInt(sh.Balloons.Count)
3213: If CStr(sh.Balloons.Item(k).BalloonText).Contains(CStr(DDict(sd("note"))("text"))) Then found = True
                    Next
3215: If Not found Then problems.Add("note text " & CStr(DDict(sd("note"))("text")) & " not found on the reopened sheet")
                End If
3217: If DHas(sd, "parts_list") Then
3218: Dim plc As Integer = 0
                    For Each holder As Object In New Object() {doc, sh}
                        Try
                            plc = Math.Max(plc, CInt(holder.PartsLists.Count))
                        Catch ex As Exception
                        End Try
                    Next
3225: If plc < 1 Then problems.Add("parts list missing after reopen")
3226: Dim expectBalloons As Integer = DList(sd("balloons")).Length
3227: If expectBalloons > 0 Then
3228: Dim bc As Integer = CInt(sh.Balloons.Count)
3229: If bc < expectBalloons Then problems.Add("balloons: read back " & CStr(bc) & ", expected " & CStr(expectBalloons))
                    End If
                End If
                ' dimension values as stored
3233: Dim stored As New List(Of String)()
                For k As Integer = 1 To gotDims
3235: Dim dm As Object = sh.Dimensions.Item(k)
                    stored.Add(CStr(Math.Round(CDbl(dm.Value) * 1000, 4)))
                Next
                notes.Add("sheet " & CStr(i + 1) & " dimension values as stored (m x 1000; an angle is in radians x 1000): " & String.Join(", ", stored.ToArray()))
3239: Dim recorded As Integer = 0
                For Each rec As Object In dimRecords
                    recorded += 1
                Next
            Next
3244: Dim tbd As Object = data("title_block")
3245: If TypeOf tbd Is Dictionary(Of String, Object) Then
3246: Dim t2 As Dictionary(Of String, Object) = DDict(tbd)
3247: If DHas(t2, "title") AndAlso CStr(doc.SummaryInfo.Title) <> CStr(t2("title")) Then problems.Add("title: read back " & CStr(doc.SummaryInfo.Title) & ", expected " & CStr(t2("title")))
3248: If DHas(t2, "part_number") AndAlso CStr(doc.SummaryInfo.DocumentNumber) <> CStr(t2("part_number")) Then problems.Add("part number: read back " & CStr(doc.SummaryInfo.DocumentNumber) & ", expected " & CStr(t2("part_number")))
3249: If DHas(t2, "designer") AndAlso CStr(doc.SummaryInfo.Manager) <> CStr(t2("designer")) Then problems.Add("designer: read back " & CStr(doc.SummaryInfo.Manager) & ", expected " & CStr(t2("designer")))
            End If
            notes.Add("author/company read back: " & CStr(doc.SummaryInfo.Author) & " / " & CStr(doc.SummaryInfo.Company))
3252: If DHas(data, "edit") Then
                ' Measured on Solid Edge 2026: a PDF saved from the drawing in the session that updated it after a part edit is 16 bytes;
                ' the same export from the reopened drawing is the full page.
                doc.UpdateAll(True)
3256: doc.SaveAs(pdfPath)
            End If
        Finally
3259: If doc IsNot Nothing Then doc.Close(False, System.Reflection.Missing.Value, False)
        End Try
3261: Return problems
    End Function

    Public Sub Run(ByVal output As String, ByVal payload As String)
3265: Dim app As Object = System.Runtime.InteropServices.Marshal.GetActiveObject("SolidEdge.Application")
3266: Dim oldAlerts As Boolean = CBool(app.DisplayAlerts)
3267: Dim serializer As New JavaScriptSerializer()
        serializer.MaxJsonLength = Integer.MaxValue
3269: Dim rows As New List(Of Object)()
        acceptedMeasurements.Clear()
        Try
            app.DisplayAlerts = False
3273: Dim version As String = CStr(app.Version)
3274: Dim parts As String() = version.Split("."c)
3275: If parts.Length <> 4 Then Throw New Exception("Expected Solid Edge aa.bb.cc.dd version")
3276: Dim build As String = parts(2) & "." & parts(3)
            ' Never reuse, empty or overwrite an existing folder: take the first free build_solidedge-<version>[-n].
3278: Dim stem As String = "build_solidedge-SolidEdge-" & BuilderVersion
3279: Dim attempt As Integer = 1
            Do
                RunFolder = Path.Combine(output, If(attempt = 1, stem, stem & "-" & CStr(attempt)))
3282: If Not Directory.Exists(RunFolder) AndAlso Not File.Exists(RunFolder) AndAlso Not File.Exists(RunFolder & ".zip") Then Exit Do
                attempt += 1
            Loop
            Directory.CreateDirectory(RunFolder)
            RunFolder = Path.GetFullPath(RunFolder)
            LogMessage("Output folder: " & RunFolder)
            For Each design As Object In CType(serializer.DeserializeObject(payload), Object())
3289: Dim id As String = CStr(design("id"))
                currentRecipe=id
                cardNotes.Clear()
3292: Dim row As New Dictionary(Of String, Object) From {{"id", id}, {"app", "SolidEdge"}, {"version", version}, {"build", build}, {"output", System.IO.Path.GetFileName(RunFolder)}, {"status", "not_scripted"}, {"error", CStr(design("why_not"))}, {"files", New String() {}}, {"seconds", 0.0}}
3293: Dim nativeSuffix As String = CStr(design("suffix"))
3294: Dim clock As System.Diagnostics.Stopwatch = System.Diagnostics.Stopwatch.StartNew()
3295: Dim doc As Object = Nothing
                Try
3297: If CBool(design("scripted")) AndAlso design.ContainsKey("draft") Then
                        DDraftRun(app, id, CType(design("draft"), Dictionary(Of String, Object)), row)
                        row("status") = "ok"
                        row("error") = ""
                    ElseIf CBool(design("scripted")) Then
3302: stepName = "Documents.Add"
3303: doc = app.Documents.Add(CStr(design("progid")))
3304: stepName = "ModelingMode"
3305: If CStr(design("suffix")) <> ".asm" Then doc.ModelingMode = 2
3306: stepName = "runtime interop"
                        InitializeInterop(app)
3308: If nativeSuffix=".asm" Then
                            stepName="privacy/initial assembly save"
3310: BlankProperties(doc)
3311: doc.SaveAs(Path.Combine(RunFolder,id & nativeSuffix))
                        End If
3313: BuildDesign(doc, id)
3314: If nativeSuffix=".asm" Then row("measured")=New Dictionary(Of String,Object) From {{"components",CInt(doc.Occurrences.Count)},{"relationships",CInt(doc.Relations3d.Count)},{"joints",jointRecords.ToArray()}}
3315: If cardNotes.Count>0 Then row("notes")=cardNotes.ToArray()
3316: stepName = "measure/expect"
3317: If nativeSuffix <> ".asm" Then
3318: Dim measured As Dictionary(Of String, Object) = MeasurePart(doc)
3319: If nativeSuffix=".psm" Then MeasureSheet(doc,measured)
                            row("measured") = measured
3321: Dim misses As List(Of String) = CompareExpected(measured, design("expect"))
                            CompareTwin(id,measured,design("expect"),misses)
                            row("mismatches") = misses
3324: If misses.Count > 0 Then
                                row("status") = "fail"
3326: Throw New Exception(String.Join("; ", misses.ToArray()))
                            End If
                        End If
3329: stepName = "privacy/native"
3330: BlankProperties(doc)
3331: stepName = "SaveAs/native"
3332: doc.SaveAs(Path.Combine(RunFolder, id & nativeSuffix))
3333: stepName = "privacy/STEP"
3334: BlankProperties(doc)
3335: stepName = "SaveAs/STEP"
3336: doc.SaveAs(Path.Combine(RunFolder, id & ".step"))
3337: If nativeSuffix <> ".asm" Then CompleteStepBodies(app, doc, id, row)
                        For Each suffix As String In New String() {nativeSuffix, ".step"}
3339: Dim saved As New FileInfo(Path.Combine(RunFolder, id & suffix))
3340: If Not saved.Exists OrElse saved.Length = 0 Then Throw New Exception("Save did not produce " & id & suffix)
                        Next
                        row("status") = "ok"
                        row("error") = ""
                        row("files") = New String() {id & nativeSuffix, id & ".step"}
3345: If nativeSuffix<>".asm" Then acceptedMeasurements(id)=CType(row("measured"),Dictionary(Of String,Object))
                    End If
                Catch ex As Exception
                    LogDispatchFailure(ex, stepName)
3349: Dim location As Integer = Erl()
3350: If ex.Data.Contains("FixtureLine") Then location = CInt(ex.Data("FixtureLine"))
3351: Dim errorText As String = id & ": " & stepName & ": line " & CStr(location) & ": " & SafeError(ex)
                    File.AppendAllText(Path.Combine(RunFolder, "FixtureBuilder.log"), errorText & Environment.NewLine)
3353: If CStr(row("status")) <> "fail" Then row("status") = If(ex.Data.Contains("ExpectationMismatch"),"fail",If(ex.Data.Contains("NotScripted"),"not_scripted","failed"))
3354: If nativeSuffix=".asm" Then row("joints")=jointRecords.ToArray()
                    row("error") = If(ex.Data.Contains("NotScripted"), SafeError(ex), errorText)
                Finally
3357: If doc IsNot Nothing Then
                        Try
3359: stepName = "Close"
3360: doc.Close(False, System.Reflection.Missing.Value, False)
                        Catch ex As Exception
3362: Dim errorText As String = id & ": Close: line " & CStr(Erl()) & ": " & SafeError(ex)
                            File.AppendAllText(Path.Combine(RunFolder, "FixtureBuilder.log"), errorText & Environment.NewLine)
                            row("status") = "failed"
                            row("error") = If(CStr(row("error")) = "", errorText, CStr(row("error")) & "; " & errorText)
                        End Try
                    End If
3368: If CStr(row("status")) = "ok" AndAlso nativeSuffix <> ".dft" Then
                        Try
                            Readback(app, id, nativeSuffix, row)
                        Catch ex As Exception
3372: Dim location As Integer = Erl()
3373: If ex.Data.Contains("FixtureLine") Then location = CInt(ex.Data("FixtureLine"))
3374: Dim errorText As String = id & ": " & stepName & ": line " & CStr(location) & ": " & SafeError(ex)
                            File.AppendAllText(Path.Combine(RunFolder, "FixtureBuilder.log"), errorText & Environment.NewLine)
                            row("status") = "failed"
                            row("error") = errorText
                        End Try
                    End If
3380: If CStr(row("status")) = "failed" OrElse CStr(row("status")) = "fail" OrElse (CStr(row("status")) = "not_scripted" AndAlso CBool(design("scripted"))) Then
                        ' Close first: Windows may lock a partially saved document.
                        ' A drawing companion's files carry its own stem (F04a-drawing), not the recipe id.
3383: Dim cleanStem As String = id
3384: If design.ContainsKey("draft") AndAlso DHas(DDict(design("draft")), "file") Then cleanStem = CStr(DDict(design("draft"))("file"))
                        For Each suffix As String In New String() {nativeSuffix, ".step", ".pdf", ".dxf", ".zip"}
                            Try
                                File.Delete(Path.Combine(RunFolder, id & suffix))
3388: If cleanStem <> id Then File.Delete(Path.Combine(RunFolder, cleanStem & suffix))
                            Catch ex As Exception
3390: Dim errorText As String = id & ": cleanup: line " & CStr(Erl()) & ": " & SafeError(ex)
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
3412: Dim arc10, arc6, arc8, axial18, axial6, axis12, axis7, axisline11, axisline6, bend18, bend21, bend34, chamfer14, chamfer15, chamfer16, circle10, circle14, circle15, circle16, circle4, circle5, componentmodel10, componentmodel12, componentmodel13, componentmodel15, componentmodel16, componentmodel19, componentmodel20, componentmodel22, componentmodel23, componentmodel6, componentmodel7, componentmodel9, corner13, diagnostic13, diagnostic16, dimension11, dimension12, dimension13, dimension14, dimension15, dimension16, dimension17, dimension18, dimension19, dimension20, dimension21, dimension22, dimension24, dimension25, dimension28, dimension29, dimension5, dimension6, dimension7, dimension8, dimension9, edge10, edge12, edge13, edge14, edge15, edge16, edge23, edge26, edge27, edge28, edge29, edge7, extent13, face10, face11, face12, face13, face14, face15, face16, face17, face19, face20, face21, face22, face23, face24, face7, face8, face9, feature10, feature12, feature14, feature16, feature18, feature19, feature20, feature22, feature24, feature25, feature27, feature31, feature7, feature8, feature9, filename1, filename13, filename2, filename4, filename5, flange14, flange17, ground15, ground3, ground4, ground5, ground6, hem17, hole16, hole19, hole20, hole24, hole26, holedata15, holedata18, holedata19, holedata23, holedata25, line10, line11, line12, line13, line14, line15, line16, line17, line18, line19, line20, line21, line22, line23, line24, line25, line26, line27, line4, line5, line6, line7, line8, line9, mirror20, mirror27, mirror28, mirror33, model, occurrence14, occurrence2, occurrence3, occurrence4, occurrence5, occurrence6, path1, pattern19, pattern22, pattern23, plane1, plane10, plane11, plane12, plane13, plane14, plane15, plane16, plane17, plane18, plane19, plane2, plane20, plane21, plane22, plane24, plane25, plane26, plane27, plane3, plane32, plane4, plane5, point13, point16, point17, point21, point23, profile12, profile13, profile14, profile15, profile16, profile17, profile19, profile20, profile22, profile23, profile3, profile4, profile7, ps11, ps12, ps13, ps14, ps15, ps16, ps18, ps19, ps2, ps21, ps22, ps3, ps6, rebend20, rebend33, reference11, reference12, reference14, reference15, reference17, reference18, reference21, reference22, reference24, reference25, reference8, reference9, relation12, relation13, relation14, relation19, relation25, relation26, relation7, round13, round14, round15, round16, round17, round30, spline4, surface21, thinwall13, unbend16, validation10, validation12, validation14, validation16, validation17, validation18, validation20, validation21, validation22, validation23, validation24, validation26, validation30, validation5, validation6, validation7, validation8, vertex14, vertex15, volume11, volume12, volume13, volume14, volume15, volume16, volume17, volume18, volume19, volume20, volume21, volume22, volume23, volume24, volume25, volume26, volume27, volume28, volume29, volume31, volume32, volume34, volume35, volume6, volume7, volume8, volume9, width114, width215 As Object
3413: Dim array1, array10, array100, array101, array102, array103, array104, array105, array106, array107, array108, array109, array11, array110, array111, array112, array113, array114, array115, array116, array117, array118, array119, array12, array120, array121, array122, array123, array124, array125, array126, array127, array128, array129, array13, array130, array131, array132, array133, array134, array135, array136, array137, array138, array139, array14, array140, array141, array142, array143, array144, array145, array146, array147, array148, array149, array15, array150, array151, array152, array153, array154, array155, array156, array157, array158, array159, array16, array160, array161, array162, array163, array164, array165, array166, array167, array168, array169, array17, array170, array171, array172, array173, array174, array175, array176, array177, array178, array179, array18, array180, array181, array182, array183, array184, array185, array186, array187, array188, array189, array19, array190, array191, array192, array193, array194, array195, array196, array197, array198, array199, array2, array20, array200, array201, array202, array203, array204, array205, array206, array207, array208, array209, array21, array210, array211, array212, array213, array214, array215, array216, array217, array218, array219, array22, array220, array221, array222, array223, array224, array225, array226, array227, array228, array229, array23, array230, array231, array232, array233, array234, array235, array236, array237, array238, array239, array24, array240, array241, array242, array243, array244, array245, array246, array247, array248, array249, array25, array250, array251, array252, array253, array254, array255, array256, array257, array258, array259, array26, array260, array261, array262, array263, array264, array265, array266, array267, array268, array269, array27, array270, array271, array272, array273, array274, array275, array276, array277, array278, array279, array28, array280, array281, array282, array283, array284, array285, array286, array287, array288, array289, array29, array290, array291, array292, array293, array294, array295, array296, array297, array298, array299, array3, array30, array300, array301, array302, array303, array304, array305, array306, array307, array308, array309, array31, array310, array311, array312, array313, array314, array315, array316, array317, array318, array319, array32, array320, array321, array322, array323, array324, array325, array326, array327, array328, array329, array33, array330, array331, array332, array333, array334, array335, array34, array35, array36, array37, array38, array39, array4, array40, array41, array42, array43, array44, array45, array46, array47, array48, array49, array5, array50, array51, array52, array53, array54, array55, array56, array57, array58, array59, array6, array60, array61, array62, array63, array64, array65, array66, array67, array68, array69, array7, array70, array71, array72, array73, array74, array75, array76, array77, array78, array79, array8, array80, array81, array82, array83, array84, array85, array86, array87, array88, array89, array9, array90, array91, array92, array93, array94, array95, array96, array97, array98, array99 As Array
        Try
        flangeDiagnosticText = ""
        jointRecords.Clear()
        Select Case id
            Case "P01a"
3419: stepName = "helpers.BasePlane"
3420: plane1 = BasePlane(doc, "XY")
3421: stepName = "doc.ProfileSets.Add"
3422: ps2 = doc.ProfileSets.Add()
3423: stepName = "ps2.Profiles.Add"
3424: profile3 = ps2.Profiles.Add(plane1)
3425: stepName = "profile3.Lines2d.AddBy2Points"
3426: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
3427: stepName = "profile3.Lines2d.AddBy2Points"
3428: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
3429: stepName = "profile3.Lines2d.AddBy2Points"
3430: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
3431: stepName = "profile3.Lines2d.AddBy2Points"
3432: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
3433: stepName = "profile3.Relations2d.AddKeypoint"
3434: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
3435: stepName = "profile3.Relations2d.AddKeypoint"
3436: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
3437: stepName = "profile3.Relations2d.AddKeypoint"
3438: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
3439: stepName = "profile3.Relations2d.AddKeypoint"
3440: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
3441: stepName = "profile3.Relations2d.AddFix"
3442: profile3.Relations2d.AddFix(line4)
3443: stepName = "profile3.Relations2d.AddFix"
3444: profile3.Relations2d.AddFix(line6)
3445: stepName = "profile3.Dimensions.Constraint"
3446: profile3.Dimensions.Constraint = False
3447: stepName = "profile3.Dimensions.AddLength"
3448: dimension8 = profile3.Dimensions.AddLength(line4)
3449: stepName = "profile3.Dimensions.AddLength"
3450: dimension9 = profile3.Dimensions.AddLength(line5)
3451: stepName = "profile3.End"
3452: validation10 = profile3.[End](12)
3453: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
3454: stepName = "profile3.Visible"
3455: profile3.Visible = False
3456: stepName = "helpers.BodyVolume"
3457: volume11 = BodyVolume(doc)
3458: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
3459: array1 = TypedArray("Profile", New Object() {profile3})
3460: model = doc.Models.AddFiniteExtrudedProtrusion(1, array1, PlaneSide(plane1, 2, 2), 0.01)
3461: stepName = "helpers.CheckFeature"
3462: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
3463: stepName = "model.ExtrudedProtrusions.Item"
3464: feature12 = model.ExtrudedProtrusions.Item(1)
            Case "P01b"
3466: stepName = "helpers.BasePlane"
3467: plane1 = BasePlane(doc, "XY")
3468: stepName = "doc.ProfileSets.Add"
3469: ps2 = doc.ProfileSets.Add()
3470: stepName = "ps2.Profiles.Add"
3471: profile3 = ps2.Profiles.Add(plane1)
3472: stepName = "profile3.Lines2d.AddBy2Points"
3473: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
3474: stepName = "profile3.Lines2d.AddBy2Points"
3475: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
3476: stepName = "profile3.Lines2d.AddBy2Points"
3477: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
3478: stepName = "profile3.Lines2d.AddBy2Points"
3479: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
3480: stepName = "profile3.Relations2d.AddKeypoint"
3481: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
3482: stepName = "profile3.Relations2d.AddKeypoint"
3483: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
3484: stepName = "profile3.Relations2d.AddKeypoint"
3485: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
3486: stepName = "profile3.Relations2d.AddKeypoint"
3487: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
3488: stepName = "profile3.Relations2d.AddFix"
3489: profile3.Relations2d.AddFix(line4)
3490: stepName = "profile3.Relations2d.AddFix"
3491: profile3.Relations2d.AddFix(line6)
3492: stepName = "profile3.Dimensions.Constraint"
3493: profile3.Dimensions.Constraint = False
3494: stepName = "profile3.Dimensions.AddLength"
3495: dimension8 = profile3.Dimensions.AddLength(line4)
3496: stepName = "profile3.Dimensions.AddLength"
3497: dimension9 = profile3.Dimensions.AddLength(line5)
3498: stepName = "profile3.End"
3499: validation10 = profile3.[End](12)
3500: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
3501: stepName = "profile3.Visible"
3502: profile3.Visible = False
3503: stepName = "helpers.BodyVolume"
3504: volume11 = BodyVolume(doc)
3505: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
3506: array2 = TypedArray("Profile", New Object() {profile3})
3507: model = doc.Models.AddFiniteExtrudedProtrusion(1, array2, PlaneSide(plane1, 2, 2), 0.012)
3508: stepName = "helpers.CheckFeature"
3509: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
3510: stepName = "model.ExtrudedProtrusions.Item"
3511: feature12 = model.ExtrudedProtrusions.Item(1)
            Case "P02a"
3513: stepName = "helpers.BasePlane"
3514: plane1 = BasePlane(doc, "XZ")
3515: stepName = "doc.ProfileSets.Add"
3516: ps2 = doc.ProfileSets.Add()
3517: stepName = "ps2.Profiles.Add"
3518: profile3 = ps2.Profiles.Add(plane1)
3519: stepName = "profile3.Lines2d.AddBy2Points"
3520: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1))
3521: stepName = "profile3.Lines2d.AddBy2Points"
3522: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.04, 0), Coordinate(profile3, 0.03, 0.0, 0.04, 1))
3523: stepName = "profile3.Lines2d.AddBy2Points"
3524: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.0, 0.04, 0), Coordinate(profile3, 0.03, 0.0, 0.04, 1), Coordinate(profile3, 0.02, 0.0, 0.04, 0), Coordinate(profile3, 0.02, 0.0, 0.04, 1))
3525: stepName = "profile3.Lines2d.AddBy2Points"
3526: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.0, 0.04, 0), Coordinate(profile3, 0.02, 0.0, 0.04, 1), Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1))
3527: stepName = "profile3.Relations2d.AddKeypoint"
3528: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
3529: stepName = "profile3.Relations2d.AddKeypoint"
3530: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
3531: stepName = "profile3.Relations2d.AddKeypoint"
3532: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
3533: stepName = "profile3.Relations2d.AddKeypoint"
3534: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
3535: stepName = "profile3.Relations2d.AddFix"
3536: profile3.Relations2d.AddFix(line4)
3537: stepName = "profile3.Relations2d.AddFix"
3538: profile3.Relations2d.AddFix(line6)
3539: stepName = "profile3.Dimensions.Constraint"
3540: profile3.Dimensions.Constraint = False
3541: stepName = "profile3.Dimensions.AddLength"
3542: dimension8 = profile3.Dimensions.AddLength(line4)
3543: stepName = "profile3.Dimensions.AddLength"
3544: dimension9 = profile3.Dimensions.AddLength(line5)
3545: stepName = "profile3.End"
3546: validation10 = profile3.[End](12)
3547: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
3548: stepName = "profile3.Visible"
3549: profile3.Visible = False
3550: stepName = "profile3.Lines2d.AddBy2Points"
3551: axisline11 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.1, 0), Coordinate(profile3, 0.0, 0.0, 0.1, 1))
3552: stepName = "profile3.SetAxisOfRevolution"
3553: axis12 = profile3.SetAxisOfRevolution(axisline11)
3554: stepName = "helpers.BodyVolume"
3555: volume13 = BodyVolume(doc)
3556: stepName = "doc.Models.AddFiniteRevolvedProtrusion"
3557: array3 = TypedArray("Profile", New Object() {profile3})
3558: model = doc.Models.AddFiniteRevolvedProtrusion(1, array3, axis12, 2, 6.283185307179586)
3559: stepName = "helpers.CheckFeature"
3560: CheckFeature(doc, model, volume13, "add", "doc.Models.AddFiniteRevolvedProtrusion", True)
3561: stepName = "model.RevolvedProtrusions.Item"
3562: feature14 = model.RevolvedProtrusions.Item(1)
            Case "P02b"
3564: stepName = "helpers.BasePlane"
3565: plane1 = BasePlane(doc, "XZ")
3566: stepName = "doc.ProfileSets.Add"
3567: ps2 = doc.ProfileSets.Add()
3568: stepName = "ps2.Profiles.Add"
3569: profile3 = ps2.Profiles.Add(plane1)
3570: stepName = "profile3.Lines2d.AddBy2Points"
3571: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1))
3572: stepName = "profile3.Lines2d.AddBy2Points"
3573: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.04, 0), Coordinate(profile3, 0.03, 0.0, 0.04, 1))
3574: stepName = "profile3.Lines2d.AddBy2Points"
3575: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.0, 0.04, 0), Coordinate(profile3, 0.03, 0.0, 0.04, 1), Coordinate(profile3, 0.02, 0.0, 0.04, 0), Coordinate(profile3, 0.02, 0.0, 0.04, 1))
3576: stepName = "profile3.Lines2d.AddBy2Points"
3577: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.0, 0.04, 0), Coordinate(profile3, 0.02, 0.0, 0.04, 1), Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1))
3578: stepName = "profile3.Relations2d.AddKeypoint"
3579: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
3580: stepName = "profile3.Relations2d.AddKeypoint"
3581: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
3582: stepName = "profile3.Relations2d.AddKeypoint"
3583: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
3584: stepName = "profile3.Relations2d.AddKeypoint"
3585: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
3586: stepName = "profile3.Relations2d.AddFix"
3587: profile3.Relations2d.AddFix(line4)
3588: stepName = "profile3.Relations2d.AddFix"
3589: profile3.Relations2d.AddFix(line6)
3590: stepName = "profile3.Dimensions.Constraint"
3591: profile3.Dimensions.Constraint = False
3592: stepName = "profile3.Dimensions.AddLength"
3593: dimension8 = profile3.Dimensions.AddLength(line4)
3594: stepName = "profile3.Dimensions.AddLength"
3595: dimension9 = profile3.Dimensions.AddLength(line5)
3596: stepName = "profile3.End"
3597: validation10 = profile3.[End](12)
3598: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
3599: stepName = "profile3.Visible"
3600: profile3.Visible = False
3601: stepName = "profile3.Lines2d.AddBy2Points"
3602: axisline11 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.1, 0), Coordinate(profile3, 0.0, 0.0, 0.1, 1))
3603: stepName = "profile3.SetAxisOfRevolution"
3604: axis12 = profile3.SetAxisOfRevolution(axisline11)
3605: stepName = "helpers.BodyVolume"
3606: volume13 = BodyVolume(doc)
3607: stepName = "doc.Models.AddFiniteRevolvedProtrusion"
3608: array4 = TypedArray("Profile", New Object() {profile3})
3609: model = doc.Models.AddFiniteRevolvedProtrusion(1, array4, axis12, 2, 4.71238898038469)
3610: stepName = "helpers.CheckFeature"
3611: CheckFeature(doc, model, volume13, "add", "doc.Models.AddFiniteRevolvedProtrusion", True)
3612: stepName = "model.RevolvedProtrusions.Item"
3613: feature14 = model.RevolvedProtrusions.Item(1)
            Case "P03a"
3615: stepName = "helpers.BasePlane"
3616: plane1 = BasePlane(doc, "XY")
3617: stepName = "doc.ProfileSets.Add"
3618: ps2 = doc.ProfileSets.Add()
3619: stepName = "ps2.Profiles.Add"
3620: profile3 = ps2.Profiles.Add(plane1)
3621: stepName = "profile3.Lines2d.AddBy2Points"
3622: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
3623: stepName = "profile3.Lines2d.AddBy2Points"
3624: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
3625: stepName = "profile3.Lines2d.AddBy2Points"
3626: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
3627: stepName = "profile3.Lines2d.AddBy2Points"
3628: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
3629: stepName = "profile3.Relations2d.AddKeypoint"
3630: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
3631: stepName = "profile3.Relations2d.AddKeypoint"
3632: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
3633: stepName = "profile3.Relations2d.AddKeypoint"
3634: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
3635: stepName = "profile3.Relations2d.AddKeypoint"
3636: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
3637: stepName = "profile3.Relations2d.AddFix"
3638: profile3.Relations2d.AddFix(line4)
3639: stepName = "profile3.Relations2d.AddFix"
3640: profile3.Relations2d.AddFix(line6)
3641: stepName = "profile3.Dimensions.Constraint"
3642: profile3.Dimensions.Constraint = False
3643: stepName = "profile3.Dimensions.AddLength"
3644: dimension8 = profile3.Dimensions.AddLength(line4)
3645: stepName = "profile3.Dimensions.AddLength"
3646: dimension9 = profile3.Dimensions.AddLength(line5)
3647: stepName = "profile3.End"
3648: validation10 = profile3.[End](12)
3649: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
3650: stepName = "profile3.Visible"
3651: profile3.Visible = False
3652: stepName = "helpers.BodyVolume"
3653: volume11 = BodyVolume(doc)
3654: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
3655: array5 = TypedArray("Profile", New Object() {profile3})
3656: model = doc.Models.AddFiniteExtrudedProtrusion(1, array5, PlaneSide(plane1, 2, 2), 0.01)
3657: stepName = "helpers.CheckFeature"
3658: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
3659: stepName = "model.ExtrudedProtrusions.Item"
3660: feature12 = model.ExtrudedProtrusions.Item(1)
3661: stepName = "helpers.FaceAt"
3662: face13 = FaceAt(model, 0.0, 0.0, 0.01, 0, 0, 1)
3663: stepName = "doc.RefPlanes.AddParallelByDistance"
3664: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
3665: stepName = "doc.ProfileSets.Add"
3666: ps15 = doc.ProfileSets.Add()
3667: stepName = "ps15.Profiles.Add"
3668: profile16 = ps15.Profiles.Add(plane14)
3669: stepName = "profile16.Holes2d.Add"
3670: point17 = profile16.Holes2d.Add(Coordinate(profile16, 0.0, 0.0, 0.01, 0), Coordinate(profile16, 0.0, 0.0, 0.01, 1))
3671: stepName = "profile16.End"
3672: validation18 = profile16.[End](1)
3673: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
3674: stepName = "profile16.Visible"
3675: profile16.Visible = False
3676: stepName = "doc.HoleDataCollection.Add"
3677: holedata19 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.005, 0.0, 0.0, 0.0, 0.0, 0)
3678: stepName = "helpers.BodyVolume"
3679: volume21 = BodyVolume(doc)
3680: stepName = "model.Holes.AddThroughAll"
3681: hole20 = model.Holes.AddThroughAll(profile16, 1, holedata19)
3682: stepName = "helpers.CheckFeature"
3683: CheckFeature(doc, hole20, volume21, "change", "model.Holes.AddThroughAll", False)
            Case "P03b"
3685: stepName = "helpers.BasePlane"
3686: plane1 = BasePlane(doc, "XY")
3687: stepName = "doc.ProfileSets.Add"
3688: ps2 = doc.ProfileSets.Add()
3689: stepName = "ps2.Profiles.Add"
3690: profile3 = ps2.Profiles.Add(plane1)
3691: stepName = "profile3.Lines2d.AddBy2Points"
3692: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
3693: stepName = "profile3.Lines2d.AddBy2Points"
3694: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
3695: stepName = "profile3.Lines2d.AddBy2Points"
3696: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
3697: stepName = "profile3.Lines2d.AddBy2Points"
3698: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
3699: stepName = "profile3.Relations2d.AddKeypoint"
3700: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
3701: stepName = "profile3.Relations2d.AddKeypoint"
3702: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
3703: stepName = "profile3.Relations2d.AddKeypoint"
3704: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
3705: stepName = "profile3.Relations2d.AddKeypoint"
3706: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
3707: stepName = "profile3.Relations2d.AddFix"
3708: profile3.Relations2d.AddFix(line4)
3709: stepName = "profile3.Relations2d.AddFix"
3710: profile3.Relations2d.AddFix(line6)
3711: stepName = "profile3.Dimensions.Constraint"
3712: profile3.Dimensions.Constraint = False
3713: stepName = "profile3.Dimensions.AddLength"
3714: dimension8 = profile3.Dimensions.AddLength(line4)
3715: stepName = "profile3.Dimensions.AddLength"
3716: dimension9 = profile3.Dimensions.AddLength(line5)
3717: stepName = "profile3.End"
3718: validation10 = profile3.[End](12)
3719: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
3720: stepName = "profile3.Visible"
3721: profile3.Visible = False
3722: stepName = "helpers.BodyVolume"
3723: volume11 = BodyVolume(doc)
3724: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
3725: array6 = TypedArray("Profile", New Object() {profile3})
3726: model = doc.Models.AddFiniteExtrudedProtrusion(1, array6, PlaneSide(plane1, 2, 2), 0.01)
3727: stepName = "helpers.CheckFeature"
3728: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
3729: stepName = "model.ExtrudedProtrusions.Item"
3730: feature12 = model.ExtrudedProtrusions.Item(1)
3731: stepName = "helpers.FaceAt"
3732: face13 = FaceAt(model, 0.0, 0.0, 0.01, 0, 0, 1)
3733: stepName = "doc.RefPlanes.AddParallelByDistance"
3734: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
3735: stepName = "doc.ProfileSets.Add"
3736: ps15 = doc.ProfileSets.Add()
3737: stepName = "ps15.Profiles.Add"
3738: profile16 = ps15.Profiles.Add(plane14)
3739: stepName = "profile16.Holes2d.Add"
3740: point17 = profile16.Holes2d.Add(Coordinate(profile16, 0.0, 0.0, 0.01, 0), Coordinate(profile16, 0.0, 0.0, 0.01, 1))
3741: stepName = "profile16.End"
3742: validation18 = profile16.[End](1)
3743: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
3744: stepName = "profile16.Visible"
3745: profile16.Visible = False
3746: stepName = "doc.HoleDataCollection.Add"
3747: holedata19 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igCounterboreHole"), 0.005, 0.009, 0.003, 0.0, 0.0, 0)
3748: stepName = "helpers.BodyVolume"
3749: volume21 = BodyVolume(doc)
3750: stepName = "model.Holes.AddThroughAll"
3751: hole20 = model.Holes.AddThroughAll(profile16, 1, holedata19)
3752: stepName = "helpers.CheckFeature"
3753: CheckFeature(doc, hole20, volume21, "change", "model.Holes.AddThroughAll", False)
            Case "P04a"
3755: stepName = "helpers.BasePlane"
3756: plane1 = BasePlane(doc, "XY")
3757: stepName = "doc.ProfileSets.Add"
3758: ps2 = doc.ProfileSets.Add()
3759: stepName = "ps2.Profiles.Add"
3760: profile3 = ps2.Profiles.Add(plane1)
3761: stepName = "profile3.Lines2d.AddBy2Points"
3762: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
3763: stepName = "profile3.Lines2d.AddBy2Points"
3764: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
3765: stepName = "profile3.Lines2d.AddBy2Points"
3766: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
3767: stepName = "profile3.Lines2d.AddBy2Points"
3768: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
3769: stepName = "profile3.Relations2d.AddKeypoint"
3770: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
3771: stepName = "profile3.Relations2d.AddKeypoint"
3772: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
3773: stepName = "profile3.Relations2d.AddKeypoint"
3774: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
3775: stepName = "profile3.Relations2d.AddKeypoint"
3776: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
3777: stepName = "profile3.Relations2d.AddFix"
3778: profile3.Relations2d.AddFix(line4)
3779: stepName = "profile3.Relations2d.AddFix"
3780: profile3.Relations2d.AddFix(line6)
3781: stepName = "profile3.Dimensions.Constraint"
3782: profile3.Dimensions.Constraint = False
3783: stepName = "profile3.Dimensions.AddLength"
3784: dimension8 = profile3.Dimensions.AddLength(line4)
3785: stepName = "profile3.Dimensions.AddLength"
3786: dimension9 = profile3.Dimensions.AddLength(line5)
3787: stepName = "profile3.End"
3788: validation10 = profile3.[End](12)
3789: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
3790: stepName = "profile3.Visible"
3791: profile3.Visible = False
3792: stepName = "helpers.BodyVolume"
3793: volume11 = BodyVolume(doc)
3794: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
3795: array7 = TypedArray("Profile", New Object() {profile3})
3796: model = doc.Models.AddFiniteExtrudedProtrusion(1, array7, PlaneSide(plane1, 2, 2), 0.01)
3797: stepName = "helpers.CheckFeature"
3798: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
3799: stepName = "model.ExtrudedProtrusions.Item"
3800: feature12 = model.ExtrudedProtrusions.Item(1)
3801: stepName = "helpers.EdgeAt"
3802: edge13 = EdgeAt(model, 0.01, 0.015, 0.005, 2)
3803: stepName = "helpers.BodyVolume"
3804: volume15 = BodyVolume(doc)
3805: stepName = "model.Rounds.Add"
3806: array8 = TypedArray("Edge", New Object() {edge13})
3807: array9 = TypedArray("Double", New Object() {0.002})
3808: round14 = model.Rounds.Add(1, array8, array9)
3809: stepName = "helpers.CheckFeature"
3810: CheckFeature(doc, round14, volume15, "change", "model.Rounds.Add", False)
            Case "P04b"
3812: stepName = "helpers.BasePlane"
3813: plane1 = BasePlane(doc, "XY")
3814: stepName = "doc.ProfileSets.Add"
3815: ps2 = doc.ProfileSets.Add()
3816: stepName = "ps2.Profiles.Add"
3817: profile3 = ps2.Profiles.Add(plane1)
3818: stepName = "profile3.Lines2d.AddBy2Points"
3819: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
3820: stepName = "profile3.Lines2d.AddBy2Points"
3821: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
3822: stepName = "profile3.Lines2d.AddBy2Points"
3823: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
3824: stepName = "profile3.Lines2d.AddBy2Points"
3825: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
3826: stepName = "profile3.Relations2d.AddKeypoint"
3827: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
3828: stepName = "profile3.Relations2d.AddKeypoint"
3829: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
3830: stepName = "profile3.Relations2d.AddKeypoint"
3831: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
3832: stepName = "profile3.Relations2d.AddKeypoint"
3833: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
3834: stepName = "profile3.Relations2d.AddFix"
3835: profile3.Relations2d.AddFix(line4)
3836: stepName = "profile3.Relations2d.AddFix"
3837: profile3.Relations2d.AddFix(line6)
3838: stepName = "profile3.Dimensions.Constraint"
3839: profile3.Dimensions.Constraint = False
3840: stepName = "profile3.Dimensions.AddLength"
3841: dimension8 = profile3.Dimensions.AddLength(line4)
3842: stepName = "profile3.Dimensions.AddLength"
3843: dimension9 = profile3.Dimensions.AddLength(line5)
3844: stepName = "profile3.End"
3845: validation10 = profile3.[End](12)
3846: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
3847: stepName = "profile3.Visible"
3848: profile3.Visible = False
3849: stepName = "helpers.BodyVolume"
3850: volume11 = BodyVolume(doc)
3851: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
3852: array10 = TypedArray("Profile", New Object() {profile3})
3853: model = doc.Models.AddFiniteExtrudedProtrusion(1, array10, PlaneSide(plane1, 2, 2), 0.01)
3854: stepName = "helpers.CheckFeature"
3855: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
3856: stepName = "model.ExtrudedProtrusions.Item"
3857: feature12 = model.ExtrudedProtrusions.Item(1)
3858: stepName = "helpers.EdgeAt"
3859: edge13 = EdgeAt(model, 0.01, 0.015, 0.005, 2)
3860: stepName = "helpers.BodyVolume"
3861: volume15 = BodyVolume(doc)
3862: stepName = "model.Rounds.Add"
3863: array11 = TypedArray("Edge", New Object() {edge13})
3864: array12 = TypedArray("Double", New Object() {0.003})
3865: round14 = model.Rounds.Add(1, array11, array12)
3866: stepName = "helpers.CheckFeature"
3867: CheckFeature(doc, round14, volume15, "change", "model.Rounds.Add", False)
            Case "P04c"
3869: stepName = "helpers.BasePlane"
3870: plane1 = BasePlane(doc, "XY")
3871: stepName = "doc.ProfileSets.Add"
3872: ps2 = doc.ProfileSets.Add()
3873: stepName = "ps2.Profiles.Add"
3874: profile3 = ps2.Profiles.Add(plane1)
3875: stepName = "profile3.Lines2d.AddBy2Points"
3876: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
3877: stepName = "profile3.Lines2d.AddBy2Points"
3878: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
3879: stepName = "profile3.Lines2d.AddBy2Points"
3880: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
3881: stepName = "profile3.Lines2d.AddBy2Points"
3882: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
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
3906: stepName = "helpers.BodyVolume"
3907: volume11 = BodyVolume(doc)
3908: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
3909: array13 = TypedArray("Profile", New Object() {profile3})
3910: model = doc.Models.AddFiniteExtrudedProtrusion(1, array13, PlaneSide(plane1, 2, 2), 0.01)
3911: stepName = "helpers.CheckFeature"
3912: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
3913: stepName = "model.ExtrudedProtrusions.Item"
3914: feature12 = model.ExtrudedProtrusions.Item(1)
3915: stepName = "helpers.EdgeAt"
3916: edge13 = EdgeAt(model, 0.01, 0.015, 0.005, 2)
3917: stepName = "helpers.EdgeAt"
3918: edge14 = EdgeAt(model, -0.01, 0.015, 0.005, 2)
3919: stepName = "helpers.BodyVolume"
3920: volume16 = BodyVolume(doc)
3921: stepName = "model.Rounds.Add"
3922: array14 = TypedArray("Edge", New Object() {edge13, edge14})
3923: array15 = TypedArray("Double", New Object() {0.002, 0.002})
3924: round15 = model.Rounds.Add(2, array14, array15)
3925: stepName = "helpers.CheckFeature"
3926: CheckFeature(doc, round15, volume16, "change", "model.Rounds.Add", False)
            Case "P04d"
3928: stepName = "helpers.BasePlane"
3929: plane1 = BasePlane(doc, "XY")
3930: stepName = "doc.ProfileSets.Add"
3931: ps2 = doc.ProfileSets.Add()
3932: stepName = "ps2.Profiles.Add"
3933: profile3 = ps2.Profiles.Add(plane1)
3934: stepName = "profile3.Lines2d.AddBy2Points"
3935: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
3936: stepName = "profile3.Lines2d.AddBy2Points"
3937: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
3938: stepName = "profile3.Lines2d.AddBy2Points"
3939: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
3940: stepName = "profile3.Lines2d.AddBy2Points"
3941: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
3942: stepName = "profile3.Relations2d.AddKeypoint"
3943: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
3944: stepName = "profile3.Relations2d.AddKeypoint"
3945: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
3946: stepName = "profile3.Relations2d.AddKeypoint"
3947: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
3948: stepName = "profile3.Relations2d.AddKeypoint"
3949: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
3950: stepName = "profile3.Relations2d.AddFix"
3951: profile3.Relations2d.AddFix(line4)
3952: stepName = "profile3.Relations2d.AddFix"
3953: profile3.Relations2d.AddFix(line6)
3954: stepName = "profile3.Dimensions.Constraint"
3955: profile3.Dimensions.Constraint = False
3956: stepName = "profile3.Dimensions.AddLength"
3957: dimension8 = profile3.Dimensions.AddLength(line4)
3958: stepName = "profile3.Dimensions.AddLength"
3959: dimension9 = profile3.Dimensions.AddLength(line5)
3960: stepName = "profile3.End"
3961: validation10 = profile3.[End](12)
3962: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
3963: stepName = "profile3.Visible"
3964: profile3.Visible = False
3965: stepName = "helpers.BodyVolume"
3966: volume11 = BodyVolume(doc)
3967: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
3968: array16 = TypedArray("Profile", New Object() {profile3})
3969: model = doc.Models.AddFiniteExtrudedProtrusion(1, array16, PlaneSide(plane1, 2, 2), 0.01)
3970: stepName = "helpers.CheckFeature"
3971: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
3972: stepName = "model.ExtrudedProtrusions.Item"
3973: feature12 = model.ExtrudedProtrusions.Item(1)
3974: stepName = "helpers.EdgeAt"
3975: edge13 = EdgeAt(model, 0.01, 0.015, 0.005, 2)
3976: stepName = "helpers.VertexAt"
3977: vertex14 = VertexAt(edge13, 0.01, 0.015, 0.0)
3978: stepName = "helpers.VertexAt"
3979: vertex15 = VertexAt(edge13, 0.01, 0.015, 0.01)
3980: stepName = "helpers.BodyVolume"
3981: volume17 = BodyVolume(doc)
3982: stepName = "model.Rounds.AddVariable"
3983: array17 = TypedArray("Edge", New Object() {edge13})
3984: array18 = TypedArray("Vertex", New Object() {vertex14, vertex15})
3985: array19 = TypedArray("Double", New Object() {0.001, 0.003})
3986: round16 = model.Rounds.AddVariable(1, array17, 2, array18, array19)
3987: stepName = "helpers.CheckFeature"
3988: CheckFeature(doc, round16, volume17, "change", "model.Rounds.AddVariable", False)
            Case "P04e"
3990: stepName = "helpers.BasePlane"
3991: plane1 = BasePlane(doc, "XY")
3992: stepName = "doc.ProfileSets.Add"
3993: ps2 = doc.ProfileSets.Add()
3994: stepName = "ps2.Profiles.Add"
3995: profile3 = ps2.Profiles.Add(plane1)
3996: stepName = "profile3.Lines2d.AddBy2Points"
3997: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
3998: stepName = "profile3.Lines2d.AddBy2Points"
3999: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
4000: stepName = "profile3.Lines2d.AddBy2Points"
4001: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
4002: stepName = "profile3.Lines2d.AddBy2Points"
4003: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
4004: stepName = "profile3.Relations2d.AddKeypoint"
4005: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
4006: stepName = "profile3.Relations2d.AddKeypoint"
4007: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
4008: stepName = "profile3.Relations2d.AddKeypoint"
4009: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
4010: stepName = "profile3.Relations2d.AddKeypoint"
4011: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
4012: stepName = "profile3.Relations2d.AddFix"
4013: profile3.Relations2d.AddFix(line4)
4014: stepName = "profile3.Relations2d.AddFix"
4015: profile3.Relations2d.AddFix(line6)
4016: stepName = "profile3.Dimensions.Constraint"
4017: profile3.Dimensions.Constraint = False
4018: stepName = "profile3.Dimensions.AddLength"
4019: dimension8 = profile3.Dimensions.AddLength(line4)
4020: stepName = "profile3.Dimensions.AddLength"
4021: dimension9 = profile3.Dimensions.AddLength(line5)
4022: stepName = "profile3.End"
4023: validation10 = profile3.[End](12)
4024: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
4025: stepName = "profile3.Visible"
4026: profile3.Visible = False
4027: stepName = "helpers.BodyVolume"
4028: volume11 = BodyVolume(doc)
4029: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
4030: array20 = TypedArray("Profile", New Object() {profile3})
4031: model = doc.Models.AddFiniteExtrudedProtrusion(1, array20, PlaneSide(plane1, 2, 2), 0.01)
4032: stepName = "helpers.CheckFeature"
4033: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
4034: stepName = "model.ExtrudedProtrusions.Item"
4035: feature12 = model.ExtrudedProtrusions.Item(1)
4036: stepName = "helpers.EdgeAt"
4037: edge13 = EdgeAt(model, 0.01, 0.015, 0.005, 2)
4038: stepName = "helpers.VertexAt"
4039: vertex14 = VertexAt(edge13, 0.01, 0.015, 0.0)
4040: stepName = "helpers.VertexAt"
4041: vertex15 = VertexAt(edge13, 0.01, 0.015, 0.01)
4042: stepName = "helpers.BodyVolume"
4043: volume17 = BodyVolume(doc)
4044: stepName = "model.Rounds.AddVariable"
4045: array21 = TypedArray("Edge", New Object() {edge13})
4046: array22 = TypedArray("Vertex", New Object() {vertex14, vertex15})
4047: array23 = TypedArray("Double", New Object() {0.003, 0.001})
4048: round16 = model.Rounds.AddVariable(1, array21, 2, array22, array23)
4049: stepName = "helpers.CheckFeature"
4050: CheckFeature(doc, round16, volume17, "change", "model.Rounds.AddVariable", False)
            Case "P05a"
4052: stepName = "helpers.BasePlane"
4053: plane1 = BasePlane(doc, "XY")
4054: stepName = "doc.ProfileSets.Add"
4055: ps2 = doc.ProfileSets.Add()
4056: stepName = "ps2.Profiles.Add"
4057: profile3 = ps2.Profiles.Add(plane1)
4058: stepName = "profile3.Lines2d.AddBy2Points"
4059: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
4060: stepName = "profile3.Lines2d.AddBy2Points"
4061: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
4062: stepName = "profile3.Lines2d.AddBy2Points"
4063: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
4064: stepName = "profile3.Lines2d.AddBy2Points"
4065: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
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
4089: stepName = "helpers.BodyVolume"
4090: volume11 = BodyVolume(doc)
4091: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
4092: array24 = TypedArray("Profile", New Object() {profile3})
4093: model = doc.Models.AddFiniteExtrudedProtrusion(1, array24, PlaneSide(plane1, 2, 2), 0.01)
4094: stepName = "helpers.CheckFeature"
4095: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
4096: stepName = "model.ExtrudedProtrusions.Item"
4097: feature12 = model.ExtrudedProtrusions.Item(1)
4098: stepName = "helpers.EdgeAt"
4099: edge13 = EdgeAt(model, 0.0, 0.015, 0.01, 0)
4100: stepName = "helpers.BodyVolume"
4101: volume15 = BodyVolume(doc)
4102: stepName = "model.Chamfers.AddEqualSetback"
4103: array25 = TypedArray("Edge", New Object() {edge13})
4104: chamfer14 = model.Chamfers.AddEqualSetback(1, array25, 0.001)
4105: stepName = "helpers.CheckFeature"
4106: CheckFeature(doc, chamfer14, volume15, "change", "model.Chamfers.AddEqualSetback", False)
            Case "P05b"
4108: stepName = "helpers.BasePlane"
4109: plane1 = BasePlane(doc, "XY")
4110: stepName = "doc.ProfileSets.Add"
4111: ps2 = doc.ProfileSets.Add()
4112: stepName = "ps2.Profiles.Add"
4113: profile3 = ps2.Profiles.Add(plane1)
4114: stepName = "profile3.Lines2d.AddBy2Points"
4115: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
4116: stepName = "profile3.Lines2d.AddBy2Points"
4117: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
4118: stepName = "profile3.Lines2d.AddBy2Points"
4119: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
4120: stepName = "profile3.Lines2d.AddBy2Points"
4121: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
4122: stepName = "profile3.Relations2d.AddKeypoint"
4123: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
4124: stepName = "profile3.Relations2d.AddKeypoint"
4125: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
4126: stepName = "profile3.Relations2d.AddKeypoint"
4127: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
4128: stepName = "profile3.Relations2d.AddKeypoint"
4129: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
4130: stepName = "profile3.Relations2d.AddFix"
4131: profile3.Relations2d.AddFix(line4)
4132: stepName = "profile3.Relations2d.AddFix"
4133: profile3.Relations2d.AddFix(line6)
4134: stepName = "profile3.Dimensions.Constraint"
4135: profile3.Dimensions.Constraint = False
4136: stepName = "profile3.Dimensions.AddLength"
4137: dimension8 = profile3.Dimensions.AddLength(line4)
4138: stepName = "profile3.Dimensions.AddLength"
4139: dimension9 = profile3.Dimensions.AddLength(line5)
4140: stepName = "profile3.End"
4141: validation10 = profile3.[End](12)
4142: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
4143: stepName = "profile3.Visible"
4144: profile3.Visible = False
4145: stepName = "helpers.BodyVolume"
4146: volume11 = BodyVolume(doc)
4147: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
4148: array26 = TypedArray("Profile", New Object() {profile3})
4149: model = doc.Models.AddFiniteExtrudedProtrusion(1, array26, PlaneSide(plane1, 2, 2), 0.01)
4150: stepName = "helpers.CheckFeature"
4151: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
4152: stepName = "model.ExtrudedProtrusions.Item"
4153: feature12 = model.ExtrudedProtrusions.Item(1)
4154: stepName = "helpers.EdgeAt"
4155: edge13 = EdgeAt(model, 0.0, 0.015, 0.01, 0)
4156: stepName = "helpers.BodyVolume"
4157: volume15 = BodyVolume(doc)
4158: stepName = "model.Chamfers.AddEqualSetback"
4159: array27 = TypedArray("Edge", New Object() {edge13})
4160: chamfer14 = model.Chamfers.AddEqualSetback(1, array27, 0.0015)
4161: stepName = "helpers.CheckFeature"
4162: CheckFeature(doc, chamfer14, volume15, "change", "model.Chamfers.AddEqualSetback", False)
            Case "P05c"
4164: stepName = "helpers.BasePlane"
4165: plane1 = BasePlane(doc, "XY")
4166: stepName = "doc.ProfileSets.Add"
4167: ps2 = doc.ProfileSets.Add()
4168: stepName = "ps2.Profiles.Add"
4169: profile3 = ps2.Profiles.Add(plane1)
4170: stepName = "profile3.Lines2d.AddBy2Points"
4171: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
4172: stepName = "profile3.Lines2d.AddBy2Points"
4173: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
4174: stepName = "profile3.Lines2d.AddBy2Points"
4175: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
4176: stepName = "profile3.Lines2d.AddBy2Points"
4177: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
4178: stepName = "profile3.Relations2d.AddKeypoint"
4179: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
4180: stepName = "profile3.Relations2d.AddKeypoint"
4181: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
4182: stepName = "profile3.Relations2d.AddKeypoint"
4183: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
4184: stepName = "profile3.Relations2d.AddKeypoint"
4185: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
4186: stepName = "profile3.Relations2d.AddFix"
4187: profile3.Relations2d.AddFix(line4)
4188: stepName = "profile3.Relations2d.AddFix"
4189: profile3.Relations2d.AddFix(line6)
4190: stepName = "profile3.Dimensions.Constraint"
4191: profile3.Dimensions.Constraint = False
4192: stepName = "profile3.Dimensions.AddLength"
4193: dimension8 = profile3.Dimensions.AddLength(line4)
4194: stepName = "profile3.Dimensions.AddLength"
4195: dimension9 = profile3.Dimensions.AddLength(line5)
4196: stepName = "profile3.End"
4197: validation10 = profile3.[End](12)
4198: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
4199: stepName = "profile3.Visible"
4200: profile3.Visible = False
4201: stepName = "helpers.BodyVolume"
4202: volume11 = BodyVolume(doc)
4203: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
4204: array28 = TypedArray("Profile", New Object() {profile3})
4205: model = doc.Models.AddFiniteExtrudedProtrusion(1, array28, PlaneSide(plane1, 2, 2), 0.01)
4206: stepName = "helpers.CheckFeature"
4207: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
4208: stepName = "model.ExtrudedProtrusions.Item"
4209: feature12 = model.ExtrudedProtrusions.Item(1)
4210: stepName = "helpers.EdgeAt"
4211: edge13 = EdgeAt(model, 0.0, 0.015, 0.01, 0)
4212: stepName = "helpers.ChamferFace"
4213: face14 = ChamferFace(model, edge13, False)
4214: stepName = "helpers.BodyVolume"
4215: volume16 = BodyVolume(doc)
4216: stepName = "model.Chamfers.AddUnequalSetback"
4217: array29 = TypedArray("Edge", New Object() {edge13})
4218: chamfer15 = model.Chamfers.AddUnequalSetback(face14, 1, array29, 0.001, 0.002)
4219: stepName = "helpers.CheckFeature"
4220: CheckFeature(doc, chamfer15, volume16, "change", "model.Chamfers.AddUnequalSetback", False)
            Case "P05d"
4222: stepName = "helpers.BasePlane"
4223: plane1 = BasePlane(doc, "XY")
4224: stepName = "doc.ProfileSets.Add"
4225: ps2 = doc.ProfileSets.Add()
4226: stepName = "ps2.Profiles.Add"
4227: profile3 = ps2.Profiles.Add(plane1)
4228: stepName = "profile3.Lines2d.AddBy2Points"
4229: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
4230: stepName = "profile3.Lines2d.AddBy2Points"
4231: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
4232: stepName = "profile3.Lines2d.AddBy2Points"
4233: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
4234: stepName = "profile3.Lines2d.AddBy2Points"
4235: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
4236: stepName = "profile3.Relations2d.AddKeypoint"
4237: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
4238: stepName = "profile3.Relations2d.AddKeypoint"
4239: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
4240: stepName = "profile3.Relations2d.AddKeypoint"
4241: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
4242: stepName = "profile3.Relations2d.AddKeypoint"
4243: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
4244: stepName = "profile3.Relations2d.AddFix"
4245: profile3.Relations2d.AddFix(line4)
4246: stepName = "profile3.Relations2d.AddFix"
4247: profile3.Relations2d.AddFix(line6)
4248: stepName = "profile3.Dimensions.Constraint"
4249: profile3.Dimensions.Constraint = False
4250: stepName = "profile3.Dimensions.AddLength"
4251: dimension8 = profile3.Dimensions.AddLength(line4)
4252: stepName = "profile3.Dimensions.AddLength"
4253: dimension9 = profile3.Dimensions.AddLength(line5)
4254: stepName = "profile3.End"
4255: validation10 = profile3.[End](12)
4256: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
4257: stepName = "profile3.Visible"
4258: profile3.Visible = False
4259: stepName = "helpers.BodyVolume"
4260: volume11 = BodyVolume(doc)
4261: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
4262: array30 = TypedArray("Profile", New Object() {profile3})
4263: model = doc.Models.AddFiniteExtrudedProtrusion(1, array30, PlaneSide(plane1, 2, 2), 0.01)
4264: stepName = "helpers.CheckFeature"
4265: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
4266: stepName = "model.ExtrudedProtrusions.Item"
4267: feature12 = model.ExtrudedProtrusions.Item(1)
4268: stepName = "helpers.EdgeAt"
4269: edge13 = EdgeAt(model, 0.0, 0.015, 0.01, 0)
4270: stepName = "helpers.ChamferFace"
4271: face14 = ChamferFace(model, edge13, True)
4272: stepName = "helpers.BodyVolume"
4273: volume16 = BodyVolume(doc)
4274: stepName = "model.Chamfers.AddUnequalSetback"
4275: array31 = TypedArray("Edge", New Object() {edge13})
4276: chamfer15 = model.Chamfers.AddUnequalSetback(face14, 1, array31, 0.001, 0.002)
4277: stepName = "helpers.CheckFeature"
4278: CheckFeature(doc, chamfer15, volume16, "change", "model.Chamfers.AddUnequalSetback", False)
            Case "P05e"
4280: stepName = "helpers.BasePlane"
4281: plane1 = BasePlane(doc, "XY")
4282: stepName = "doc.ProfileSets.Add"
4283: ps2 = doc.ProfileSets.Add()
4284: stepName = "ps2.Profiles.Add"
4285: profile3 = ps2.Profiles.Add(plane1)
4286: stepName = "profile3.Lines2d.AddBy2Points"
4287: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
4288: stepName = "profile3.Lines2d.AddBy2Points"
4289: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
4290: stepName = "profile3.Lines2d.AddBy2Points"
4291: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
4292: stepName = "profile3.Lines2d.AddBy2Points"
4293: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
4294: stepName = "profile3.Relations2d.AddKeypoint"
4295: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
4296: stepName = "profile3.Relations2d.AddKeypoint"
4297: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
4298: stepName = "profile3.Relations2d.AddKeypoint"
4299: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
4300: stepName = "profile3.Relations2d.AddKeypoint"
4301: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
4302: stepName = "profile3.Relations2d.AddFix"
4303: profile3.Relations2d.AddFix(line4)
4304: stepName = "profile3.Relations2d.AddFix"
4305: profile3.Relations2d.AddFix(line6)
4306: stepName = "profile3.Dimensions.Constraint"
4307: profile3.Dimensions.Constraint = False
4308: stepName = "profile3.Dimensions.AddLength"
4309: dimension8 = profile3.Dimensions.AddLength(line4)
4310: stepName = "profile3.Dimensions.AddLength"
4311: dimension9 = profile3.Dimensions.AddLength(line5)
4312: stepName = "profile3.End"
4313: validation10 = profile3.[End](12)
4314: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
4315: stepName = "profile3.Visible"
4316: profile3.Visible = False
4317: stepName = "helpers.BodyVolume"
4318: volume11 = BodyVolume(doc)
4319: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
4320: array32 = TypedArray("Profile", New Object() {profile3})
4321: model = doc.Models.AddFiniteExtrudedProtrusion(1, array32, PlaneSide(plane1, 2, 2), 0.01)
4322: stepName = "helpers.CheckFeature"
4323: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
4324: stepName = "model.ExtrudedProtrusions.Item"
4325: feature12 = model.ExtrudedProtrusions.Item(1)
4326: stepName = "helpers.EdgeAt"
4327: edge13 = EdgeAt(model, 0.0, 0.015, 0.01, 0)
4328: stepName = "helpers.FaceAt"
4329: face14 = FaceAt(model, 0.0, 0.0, 0.01, 0, 0, 1)
4330: stepName = "helpers.BodyVolume"
4331: volume16 = BodyVolume(doc)
4332: stepName = "model.Chamfers.AddSetbackAngle"
4333: array33 = TypedArray("Edge", New Object() {edge13})
4334: chamfer15 = model.Chamfers.AddSetbackAngle(face14, 1, array33, 0.002, 0.5235987755982988)
4335: stepName = "helpers.CheckFeature"
4336: CheckFeature(doc, chamfer15, volume16, "change", "model.Chamfers.AddSetbackAngle", False)
            Case "P05f"
4338: stepName = "helpers.BasePlane"
4339: plane1 = BasePlane(doc, "XY")
4340: stepName = "doc.ProfileSets.Add"
4341: ps2 = doc.ProfileSets.Add()
4342: stepName = "ps2.Profiles.Add"
4343: profile3 = ps2.Profiles.Add(plane1)
4344: stepName = "profile3.Lines2d.AddBy2Points"
4345: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
4346: stepName = "profile3.Lines2d.AddBy2Points"
4347: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
4348: stepName = "profile3.Lines2d.AddBy2Points"
4349: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
4350: stepName = "profile3.Lines2d.AddBy2Points"
4351: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
4352: stepName = "profile3.Relations2d.AddKeypoint"
4353: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
4354: stepName = "profile3.Relations2d.AddKeypoint"
4355: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
4356: stepName = "profile3.Relations2d.AddKeypoint"
4357: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
4358: stepName = "profile3.Relations2d.AddKeypoint"
4359: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
4360: stepName = "profile3.Relations2d.AddFix"
4361: profile3.Relations2d.AddFix(line4)
4362: stepName = "profile3.Relations2d.AddFix"
4363: profile3.Relations2d.AddFix(line6)
4364: stepName = "profile3.Dimensions.Constraint"
4365: profile3.Dimensions.Constraint = False
4366: stepName = "profile3.Dimensions.AddLength"
4367: dimension8 = profile3.Dimensions.AddLength(line4)
4368: stepName = "profile3.Dimensions.AddLength"
4369: dimension9 = profile3.Dimensions.AddLength(line5)
4370: stepName = "profile3.End"
4371: validation10 = profile3.[End](12)
4372: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
4373: stepName = "profile3.Visible"
4374: profile3.Visible = False
4375: stepName = "helpers.BodyVolume"
4376: volume11 = BodyVolume(doc)
4377: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
4378: array34 = TypedArray("Profile", New Object() {profile3})
4379: model = doc.Models.AddFiniteExtrudedProtrusion(1, array34, PlaneSide(plane1, 2, 2), 0.01)
4380: stepName = "helpers.CheckFeature"
4381: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
4382: stepName = "model.ExtrudedProtrusions.Item"
4383: feature12 = model.ExtrudedProtrusions.Item(1)
4384: stepName = "helpers.EdgeAt"
4385: edge13 = EdgeAt(model, 0.0, 0.015, 0.01, 0)
4386: stepName = "helpers.FaceAt"
4387: face14 = FaceAt(model, 0.0, 0.0, 0.01, 0, 0, 1)
4388: stepName = "helpers.OtherFace"
4389: face15 = OtherFace(model, edge13, face14)
4390: stepName = "helpers.BodyVolume"
4391: volume17 = BodyVolume(doc)
4392: stepName = "model.Chamfers.AddSetbackAngle"
4393: array35 = TypedArray("Edge", New Object() {edge13})
4394: chamfer16 = model.Chamfers.AddSetbackAngle(face15, 1, array35, 0.002, 0.5235987755982988)
4395: stepName = "helpers.CheckFeature"
4396: CheckFeature(doc, chamfer16, volume17, "change", "model.Chamfers.AddSetbackAngle", False)
            Case "P06a"
4398: stepName = "helpers.BasePlane"
4399: plane1 = BasePlane(doc, "XY")
4400: stepName = "doc.ProfileSets.Add"
4401: ps2 = doc.ProfileSets.Add()
4402: stepName = "ps2.Profiles.Add"
4403: profile3 = ps2.Profiles.Add(plane1)
4404: stepName = "profile3.Lines2d.AddBy2Points"
4405: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
4406: stepName = "profile3.Lines2d.AddBy2Points"
4407: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
4408: stepName = "profile3.Lines2d.AddBy2Points"
4409: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
4410: stepName = "profile3.Lines2d.AddBy2Points"
4411: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
4412: stepName = "profile3.Relations2d.AddKeypoint"
4413: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
4414: stepName = "profile3.Relations2d.AddKeypoint"
4415: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
4416: stepName = "profile3.Relations2d.AddKeypoint"
4417: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
4418: stepName = "profile3.Relations2d.AddKeypoint"
4419: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
4420: stepName = "profile3.Relations2d.AddFix"
4421: profile3.Relations2d.AddFix(line4)
4422: stepName = "profile3.Relations2d.AddFix"
4423: profile3.Relations2d.AddFix(line6)
4424: stepName = "profile3.Dimensions.Constraint"
4425: profile3.Dimensions.Constraint = False
4426: stepName = "profile3.Dimensions.AddLength"
4427: dimension8 = profile3.Dimensions.AddLength(line4)
4428: stepName = "profile3.Dimensions.AddLength"
4429: dimension9 = profile3.Dimensions.AddLength(line5)
4430: stepName = "profile3.End"
4431: validation10 = profile3.[End](12)
4432: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
4433: stepName = "profile3.Visible"
4434: profile3.Visible = False
4435: stepName = "helpers.BodyVolume"
4436: volume11 = BodyVolume(doc)
4437: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
4438: array36 = TypedArray("Profile", New Object() {profile3})
4439: model = doc.Models.AddFiniteExtrudedProtrusion(1, array36, PlaneSide(plane1, 2, 2), 0.01)
4440: stepName = "helpers.CheckFeature"
4441: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
4442: stepName = "model.ExtrudedProtrusions.Item"
4443: feature12 = model.ExtrudedProtrusions.Item(1)
4444: stepName = "helpers.FaceAt"
4445: face14 = FaceAt(model, 0.0, 0.0, 0.01, 0, 0, 1)
4446: stepName = "helpers.BodyVolume"
4447: volume15 = BodyVolume(doc)
4448: stepName = "model.Thinwalls.Add"
4449: array37 = TypedArray("Face", New Object() {face14})
4450: thinwall13 = model.Thinwalls.Add(ApiConstant("FeaturePropertyConstants", "igInside"), 0.0015, array37)
4451: stepName = "helpers.CheckFeature"
4452: CheckFeature(doc, thinwall13, volume15, "change", "model.Thinwalls.Add", False)
            Case "P06b"
4454: stepName = "helpers.BasePlane"
4455: plane1 = BasePlane(doc, "XY")
4456: stepName = "doc.ProfileSets.Add"
4457: ps2 = doc.ProfileSets.Add()
4458: stepName = "ps2.Profiles.Add"
4459: profile3 = ps2.Profiles.Add(plane1)
4460: stepName = "profile3.Lines2d.AddBy2Points"
4461: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
4462: stepName = "profile3.Lines2d.AddBy2Points"
4463: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
4464: stepName = "profile3.Lines2d.AddBy2Points"
4465: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
4466: stepName = "profile3.Lines2d.AddBy2Points"
4467: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
4468: stepName = "profile3.Relations2d.AddKeypoint"
4469: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
4470: stepName = "profile3.Relations2d.AddKeypoint"
4471: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
4472: stepName = "profile3.Relations2d.AddKeypoint"
4473: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
4474: stepName = "profile3.Relations2d.AddKeypoint"
4475: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
4476: stepName = "profile3.Relations2d.AddFix"
4477: profile3.Relations2d.AddFix(line4)
4478: stepName = "profile3.Relations2d.AddFix"
4479: profile3.Relations2d.AddFix(line6)
4480: stepName = "profile3.Dimensions.Constraint"
4481: profile3.Dimensions.Constraint = False
4482: stepName = "profile3.Dimensions.AddLength"
4483: dimension8 = profile3.Dimensions.AddLength(line4)
4484: stepName = "profile3.Dimensions.AddLength"
4485: dimension9 = profile3.Dimensions.AddLength(line5)
4486: stepName = "profile3.End"
4487: validation10 = profile3.[End](12)
4488: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
4489: stepName = "profile3.Visible"
4490: profile3.Visible = False
4491: stepName = "helpers.BodyVolume"
4492: volume11 = BodyVolume(doc)
4493: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
4494: array38 = TypedArray("Profile", New Object() {profile3})
4495: model = doc.Models.AddFiniteExtrudedProtrusion(1, array38, PlaneSide(plane1, 2, 2), 0.01)
4496: stepName = "helpers.CheckFeature"
4497: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
4498: stepName = "model.ExtrudedProtrusions.Item"
4499: feature12 = model.ExtrudedProtrusions.Item(1)
4500: stepName = "helpers.FaceAt"
4501: face14 = FaceAt(model, 0.0, 0.0, 0.01, 0, 0, 1)
4502: stepName = "helpers.BodyVolume"
4503: volume15 = BodyVolume(doc)
4504: stepName = "model.Thinwalls.Add"
4505: array39 = TypedArray("Face", New Object() {face14})
4506: thinwall13 = model.Thinwalls.Add(ApiConstant("FeaturePropertyConstants", "igInside"), 0.002, array39)
4507: stepName = "helpers.CheckFeature"
4508: CheckFeature(doc, thinwall13, volume15, "change", "model.Thinwalls.Add", False)
            Case "P07a"
4510: stepName = "helpers.BasePlane"
4511: plane1 = BasePlane(doc, "XY")
4512: stepName = "doc.ProfileSets.Add"
4513: ps2 = doc.ProfileSets.Add()
4514: stepName = "ps2.Profiles.Add"
4515: profile3 = ps2.Profiles.Add(plane1)
4516: stepName = "profile3.Lines2d.AddBy2Points"
4517: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.06, 0.0, 0.0, 0), Coordinate(profile3, 0.06, 0.0, 0.0, 1))
4518: stepName = "profile3.Lines2d.AddBy2Points"
4519: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.06, 0.0, 0.0, 0), Coordinate(profile3, 0.06, 0.0, 0.0, 1), Coordinate(profile3, 0.06, 0.04, 0.0, 0), Coordinate(profile3, 0.06, 0.04, 0.0, 1))
4520: stepName = "profile3.Lines2d.AddBy2Points"
4521: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.06, 0.04, 0.0, 0), Coordinate(profile3, 0.06, 0.04, 0.0, 1), Coordinate(profile3, 0.0, 0.04, 0.0, 0), Coordinate(profile3, 0.0, 0.04, 0.0, 1))
4522: stepName = "profile3.Lines2d.AddBy2Points"
4523: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.04, 0.0, 0), Coordinate(profile3, 0.0, 0.04, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
4524: stepName = "profile3.Relations2d.AddKeypoint"
4525: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
4526: stepName = "profile3.Relations2d.AddKeypoint"
4527: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
4528: stepName = "profile3.Relations2d.AddKeypoint"
4529: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
4530: stepName = "profile3.Relations2d.AddKeypoint"
4531: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
4532: stepName = "profile3.Relations2d.AddFix"
4533: profile3.Relations2d.AddFix(line4)
4534: stepName = "profile3.Relations2d.AddFix"
4535: profile3.Relations2d.AddFix(line6)
4536: stepName = "profile3.Dimensions.Constraint"
4537: profile3.Dimensions.Constraint = False
4538: stepName = "profile3.Dimensions.AddLength"
4539: dimension8 = profile3.Dimensions.AddLength(line4)
4540: stepName = "profile3.Dimensions.AddLength"
4541: dimension9 = profile3.Dimensions.AddLength(line5)
4542: stepName = "profile3.End"
4543: validation10 = profile3.[End](12)
4544: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
4545: stepName = "profile3.Visible"
4546: profile3.Visible = False
4547: stepName = "helpers.BodyVolume"
4548: volume11 = BodyVolume(doc)
4549: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
4550: array40 = TypedArray("Profile", New Object() {profile3})
4551: model = doc.Models.AddFiniteExtrudedProtrusion(1, array40, PlaneSide(plane1, 2, 2), 0.005)
4552: stepName = "helpers.CheckFeature"
4553: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
4554: stepName = "model.ExtrudedProtrusions.Item"
4555: feature12 = model.ExtrudedProtrusions.Item(1)
4556: stepName = "helpers.FaceAt"
4557: face13 = FaceAt(model, 0.005, 0.005, 0.005, 0, 0, 1)
4558: stepName = "doc.RefPlanes.AddParallelByDistance"
4559: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
4560: stepName = "doc.ProfileSets.Add"
4561: ps15 = doc.ProfileSets.Add()
4562: stepName = "ps15.Profiles.Add"
4563: profile16 = ps15.Profiles.Add(plane14)
4564: stepName = "profile16.Holes2d.Add"
4565: point17 = profile16.Holes2d.Add(Coordinate(profile16, 0.005, 0.005, 0.005, 0), Coordinate(profile16, 0.005, 0.005, 0.005, 1))
4566: stepName = "profile16.End"
4567: validation18 = profile16.[End](1)
4568: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
4569: stepName = "profile16.Visible"
4570: profile16.Visible = False
4571: stepName = "doc.HoleDataCollection.Add"
4572: holedata19 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.004, 0.0, 0.0, 0.0, 0.0, 0)
4573: stepName = "helpers.BodyVolume"
4574: volume21 = BodyVolume(doc)
4575: stepName = "model.Holes.AddThroughAll"
4576: hole20 = model.Holes.AddThroughAll(profile16, 1, holedata19)
4577: stepName = "helpers.CheckFeature"
4578: CheckFeature(doc, hole20, volume21, "change", "model.Holes.AddThroughAll", False)
4579: stepName = "helpers.BasePlane"
4580: plane22 = BasePlane(doc, "XY")
4581: stepName = "helpers.BodyVolume"
4582: volume24 = BodyVolume(doc)
4583: stepName = "model.Patterns.AddByRectangular"
4584: array41 = TypedArray("Hole", New Object() {hole20})
4585: pattern23 = model.Patterns.AddByRectangular(1, array41, plane22, 3, 2, 0.01, 0.01, 0, ApiConstant("PatternOffsetTypeConstants", "sePatternFixedOffset"), 0)
4586: stepName = "helpers.CheckFeature"
4587: CheckFeature(doc, pattern23, volume24, "change", "model.Patterns.AddByRectangular", False)
            Case "P07b"
4589: stepName = "helpers.BasePlane"
4590: plane1 = BasePlane(doc, "XY")
4591: stepName = "doc.ProfileSets.Add"
4592: ps2 = doc.ProfileSets.Add()
4593: stepName = "ps2.Profiles.Add"
4594: profile3 = ps2.Profiles.Add(plane1)
4595: stepName = "profile3.Lines2d.AddBy2Points"
4596: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.06, 0.0, 0.0, 0), Coordinate(profile3, 0.06, 0.0, 0.0, 1))
4597: stepName = "profile3.Lines2d.AddBy2Points"
4598: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.06, 0.0, 0.0, 0), Coordinate(profile3, 0.06, 0.0, 0.0, 1), Coordinate(profile3, 0.06, 0.04, 0.0, 0), Coordinate(profile3, 0.06, 0.04, 0.0, 1))
4599: stepName = "profile3.Lines2d.AddBy2Points"
4600: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.06, 0.04, 0.0, 0), Coordinate(profile3, 0.06, 0.04, 0.0, 1), Coordinate(profile3, 0.0, 0.04, 0.0, 0), Coordinate(profile3, 0.0, 0.04, 0.0, 1))
4601: stepName = "profile3.Lines2d.AddBy2Points"
4602: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.04, 0.0, 0), Coordinate(profile3, 0.0, 0.04, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
4603: stepName = "profile3.Relations2d.AddKeypoint"
4604: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
4605: stepName = "profile3.Relations2d.AddKeypoint"
4606: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
4607: stepName = "profile3.Relations2d.AddKeypoint"
4608: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
4609: stepName = "profile3.Relations2d.AddKeypoint"
4610: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
4611: stepName = "profile3.Relations2d.AddFix"
4612: profile3.Relations2d.AddFix(line4)
4613: stepName = "profile3.Relations2d.AddFix"
4614: profile3.Relations2d.AddFix(line6)
4615: stepName = "profile3.Dimensions.Constraint"
4616: profile3.Dimensions.Constraint = False
4617: stepName = "profile3.Dimensions.AddLength"
4618: dimension8 = profile3.Dimensions.AddLength(line4)
4619: stepName = "profile3.Dimensions.AddLength"
4620: dimension9 = profile3.Dimensions.AddLength(line5)
4621: stepName = "profile3.End"
4622: validation10 = profile3.[End](12)
4623: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
4624: stepName = "profile3.Visible"
4625: profile3.Visible = False
4626: stepName = "helpers.BodyVolume"
4627: volume11 = BodyVolume(doc)
4628: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
4629: array42 = TypedArray("Profile", New Object() {profile3})
4630: model = doc.Models.AddFiniteExtrudedProtrusion(1, array42, PlaneSide(plane1, 2, 2), 0.005)
4631: stepName = "helpers.CheckFeature"
4632: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
4633: stepName = "model.ExtrudedProtrusions.Item"
4634: feature12 = model.ExtrudedProtrusions.Item(1)
4635: stepName = "helpers.FaceAt"
4636: face13 = FaceAt(model, 0.005, 0.005, 0.005, 0, 0, 1)
4637: stepName = "doc.RefPlanes.AddParallelByDistance"
4638: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
4639: stepName = "doc.ProfileSets.Add"
4640: ps15 = doc.ProfileSets.Add()
4641: stepName = "ps15.Profiles.Add"
4642: profile16 = ps15.Profiles.Add(plane14)
4643: stepName = "profile16.Holes2d.Add"
4644: point17 = profile16.Holes2d.Add(Coordinate(profile16, 0.005, 0.005, 0.005, 0), Coordinate(profile16, 0.005, 0.005, 0.005, 1))
4645: stepName = "profile16.End"
4646: validation18 = profile16.[End](1)
4647: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
4648: stepName = "profile16.Visible"
4649: profile16.Visible = False
4650: stepName = "doc.HoleDataCollection.Add"
4651: holedata19 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.004, 0.0, 0.0, 0.0, 0.0, 0)
4652: stepName = "helpers.BodyVolume"
4653: volume21 = BodyVolume(doc)
4654: stepName = "model.Holes.AddThroughAll"
4655: hole20 = model.Holes.AddThroughAll(profile16, 1, holedata19)
4656: stepName = "helpers.CheckFeature"
4657: CheckFeature(doc, hole20, volume21, "change", "model.Holes.AddThroughAll", False)
4658: stepName = "helpers.BasePlane"
4659: plane22 = BasePlane(doc, "XY")
4660: stepName = "helpers.BodyVolume"
4661: volume24 = BodyVolume(doc)
4662: stepName = "model.Patterns.AddByRectangular"
4663: array43 = TypedArray("Hole", New Object() {hole20})
4664: pattern23 = model.Patterns.AddByRectangular(1, array43, plane22, 4, 2, 0.01, 0.01, 0, ApiConstant("PatternOffsetTypeConstants", "sePatternFixedOffset"), 0)
4665: stepName = "helpers.CheckFeature"
4666: CheckFeature(doc, pattern23, volume24, "change", "model.Patterns.AddByRectangular", False)
            Case "P08a"
4668: stepName = "helpers.BasePlane"
4669: plane1 = BasePlane(doc, "XY")
4670: stepName = "doc.ProfileSets.Add"
4671: ps2 = doc.ProfileSets.Add()
4672: stepName = "ps2.Profiles.Add"
4673: profile3 = ps2.Profiles.Add(plane1)
4674: stepName = "profile3.Circles2d.AddByCenterRadius"
4675: circle4 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), 0.03)
4676: stepName = "profile3.Relations2d.AddFix"
4677: profile3.Relations2d.AddFix(circle4)
4678: stepName = "profile3.Dimensions.Constraint"
4679: profile3.Dimensions.Constraint = False
4680: stepName = "profile3.Dimensions.AddCircularDiameter"
4681: dimension5 = profile3.Dimensions.AddCircularDiameter(circle4)
4682: stepName = "profile3.End"
4683: validation6 = profile3.[End](12)
4684: If CInt(validation6) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation6))
4685: stepName = "profile3.Visible"
4686: profile3.Visible = False
4687: stepName = "helpers.BodyVolume"
4688: volume7 = BodyVolume(doc)
4689: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
4690: array44 = TypedArray("Profile", New Object() {profile3})
4691: model = doc.Models.AddFiniteExtrudedProtrusion(1, array44, PlaneSide(plane1, 2, 2), 0.005)
4692: stepName = "helpers.CheckFeature"
4693: CheckFeature(doc, model, volume7, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
4694: stepName = "model.ExtrudedProtrusions.Item"
4695: feature8 = model.ExtrudedProtrusions.Item(1)
4696: stepName = "helpers.FaceAt"
4697: face9 = FaceAt(model, 0.02, 0.0, 0.005, 0, 0, 1)
4698: stepName = "doc.RefPlanes.AddParallelByDistance"
4699: plane10 = doc.RefPlanes.AddParallelByDistance(face9, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
4700: stepName = "doc.ProfileSets.Add"
4701: ps11 = doc.ProfileSets.Add()
4702: stepName = "ps11.Profiles.Add"
4703: profile12 = ps11.Profiles.Add(plane10)
4704: stepName = "profile12.Holes2d.Add"
4705: point13 = profile12.Holes2d.Add(Coordinate(profile12, 0.02, 0.0, 0.005, 0), Coordinate(profile12, 0.02, 0.0, 0.005, 1))
4706: stepName = "profile12.End"
4707: validation14 = profile12.[End](1)
4708: If CInt(validation14) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation14))
4709: stepName = "profile12.Visible"
4710: profile12.Visible = False
4711: stepName = "doc.HoleDataCollection.Add"
4712: holedata15 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.006, 0.0, 0.0, 0.0, 0.0, 0)
4713: stepName = "helpers.BodyVolume"
4714: volume17 = BodyVolume(doc)
4715: stepName = "model.Holes.AddThroughAll"
4716: hole16 = model.Holes.AddThroughAll(profile12, 1, holedata15)
4717: stepName = "helpers.CheckFeature"
4718: CheckFeature(doc, hole16, volume17, "change", "model.Holes.AddThroughAll", False)
4719: stepName = "helpers.BasePlane"
4720: plane18 = BasePlane(doc, "XY")
4721: stepName = "helpers.BodyVolume"
4722: volume20 = BodyVolume(doc)
4723: stepName = "model.Patterns.AddByCircular"
4724: array45 = TypedArray("Hole", New Object() {hole16})
4725: array46 = TypedArray("Double", New Object() {0, 0, 0})
4726: pattern19 = model.Patterns.AddByCircular(1, array45, plane18, 6, 1.0471975511965976, array46, ApiConstant("PatternOffsetTypeConstants", "sePatternFixedOffset"), ApiConstant("PatternCurveAnchorSideConstants", "sePatternCurveLeftSide"), False)
4727: stepName = "helpers.CheckFeature"
4728: CheckFeature(doc, pattern19, volume20, "change", "model.Patterns.AddByCircular", False)
            Case "P08b"
4730: stepName = "helpers.BasePlane"
4731: plane1 = BasePlane(doc, "XY")
4732: stepName = "doc.ProfileSets.Add"
4733: ps2 = doc.ProfileSets.Add()
4734: stepName = "ps2.Profiles.Add"
4735: profile3 = ps2.Profiles.Add(plane1)
4736: stepName = "profile3.Circles2d.AddByCenterRadius"
4737: circle4 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), 0.03)
4738: stepName = "profile3.Relations2d.AddFix"
4739: profile3.Relations2d.AddFix(circle4)
4740: stepName = "profile3.Dimensions.Constraint"
4741: profile3.Dimensions.Constraint = False
4742: stepName = "profile3.Dimensions.AddCircularDiameter"
4743: dimension5 = profile3.Dimensions.AddCircularDiameter(circle4)
4744: stepName = "profile3.End"
4745: validation6 = profile3.[End](12)
4746: If CInt(validation6) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation6))
4747: stepName = "profile3.Visible"
4748: profile3.Visible = False
4749: stepName = "helpers.BodyVolume"
4750: volume7 = BodyVolume(doc)
4751: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
4752: array47 = TypedArray("Profile", New Object() {profile3})
4753: model = doc.Models.AddFiniteExtrudedProtrusion(1, array47, PlaneSide(plane1, 2, 2), 0.005)
4754: stepName = "helpers.CheckFeature"
4755: CheckFeature(doc, model, volume7, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
4756: stepName = "model.ExtrudedProtrusions.Item"
4757: feature8 = model.ExtrudedProtrusions.Item(1)
4758: stepName = "helpers.FaceAt"
4759: face9 = FaceAt(model, 0.02, 0.0, 0.005, 0, 0, 1)
4760: stepName = "doc.RefPlanes.AddParallelByDistance"
4761: plane10 = doc.RefPlanes.AddParallelByDistance(face9, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
4762: stepName = "doc.ProfileSets.Add"
4763: ps11 = doc.ProfileSets.Add()
4764: stepName = "ps11.Profiles.Add"
4765: profile12 = ps11.Profiles.Add(plane10)
4766: stepName = "profile12.Holes2d.Add"
4767: point13 = profile12.Holes2d.Add(Coordinate(profile12, 0.02, 0.0, 0.005, 0), Coordinate(profile12, 0.02, 0.0, 0.005, 1))
4768: stepName = "profile12.End"
4769: validation14 = profile12.[End](1)
4770: If CInt(validation14) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation14))
4771: stepName = "profile12.Visible"
4772: profile12.Visible = False
4773: stepName = "doc.HoleDataCollection.Add"
4774: holedata15 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.006, 0.0, 0.0, 0.0, 0.0, 0)
4775: stepName = "helpers.BodyVolume"
4776: volume17 = BodyVolume(doc)
4777: stepName = "model.Holes.AddThroughAll"
4778: hole16 = model.Holes.AddThroughAll(profile12, 1, holedata15)
4779: stepName = "helpers.CheckFeature"
4780: CheckFeature(doc, hole16, volume17, "change", "model.Holes.AddThroughAll", False)
4781: stepName = "helpers.BasePlane"
4782: plane18 = BasePlane(doc, "XY")
4783: stepName = "helpers.BodyVolume"
4784: volume20 = BodyVolume(doc)
4785: stepName = "model.Patterns.AddByCircular"
4786: array48 = TypedArray("Hole", New Object() {hole16})
4787: array49 = TypedArray("Double", New Object() {0, 0, 0})
4788: pattern19 = model.Patterns.AddByCircular(1, array48, plane18, 8, 0.7853981633974483, array49, ApiConstant("PatternOffsetTypeConstants", "sePatternFixedOffset"), ApiConstant("PatternCurveAnchorSideConstants", "sePatternCurveLeftSide"), False)
4789: stepName = "helpers.CheckFeature"
4790: CheckFeature(doc, pattern19, volume20, "change", "model.Patterns.AddByCircular", False)
            Case "P09a"
4792: stepName = "helpers.BasePlane"
4793: plane1 = BasePlane(doc, "XY")
4794: stepName = "doc.ProfileSets.Add"
4795: ps2 = doc.ProfileSets.Add()
4796: stepName = "ps2.Profiles.Add"
4797: profile3 = ps2.Profiles.Add(plane1)
4798: stepName = "profile3.Lines2d.AddBy2Points"
4799: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
4800: stepName = "profile3.Lines2d.AddBy2Points"
4801: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
4802: stepName = "profile3.Lines2d.AddBy2Points"
4803: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
4804: stepName = "profile3.Lines2d.AddBy2Points"
4805: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
4806: stepName = "profile3.Relations2d.AddKeypoint"
4807: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
4808: stepName = "profile3.Relations2d.AddKeypoint"
4809: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
4810: stepName = "profile3.Relations2d.AddKeypoint"
4811: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
4812: stepName = "profile3.Relations2d.AddKeypoint"
4813: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
4814: stepName = "profile3.Relations2d.AddFix"
4815: profile3.Relations2d.AddFix(line4)
4816: stepName = "profile3.Relations2d.AddFix"
4817: profile3.Relations2d.AddFix(line6)
4818: stepName = "profile3.Dimensions.Constraint"
4819: profile3.Dimensions.Constraint = False
4820: stepName = "profile3.Dimensions.AddLength"
4821: dimension8 = profile3.Dimensions.AddLength(line4)
4822: stepName = "profile3.Dimensions.AddLength"
4823: dimension9 = profile3.Dimensions.AddLength(line5)
4824: stepName = "profile3.End"
4825: validation10 = profile3.[End](12)
4826: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
4827: stepName = "profile3.Visible"
4828: profile3.Visible = False
4829: stepName = "helpers.BodyVolume"
4830: volume11 = BodyVolume(doc)
4831: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
4832: array50 = TypedArray("Profile", New Object() {profile3})
4833: model = doc.Models.AddFiniteExtrudedProtrusion(1, array50, PlaneSide(plane1, 2, 2), 0.01)
4834: stepName = "helpers.CheckFeature"
4835: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
4836: stepName = "model.ExtrudedProtrusions.Item"
4837: feature12 = model.ExtrudedProtrusions.Item(1)
4838: stepName = "helpers.FaceAt"
4839: face13 = FaceAt(model, 0.0, 0.015, 0.005, 0, 1, 0)
4840: stepName = "doc.RefPlanes.AddParallelByDistance"
4841: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
4842: stepName = "doc.ProfileSets.Add"
4843: ps15 = doc.ProfileSets.Add()
4844: stepName = "ps15.Profiles.Add"
4845: profile16 = ps15.Profiles.Add(plane14)
4846: stepName = "profile16.Lines2d.AddBy2Points"
4847: line17 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, -0.0025, 0.015, 0.0025, 0), Coordinate(profile16, -0.0025, 0.015, 0.0025, 1), Coordinate(profile16, 0.0025, 0.015, 0.0025, 0), Coordinate(profile16, 0.0025, 0.015, 0.0025, 1))
4848: stepName = "profile16.Lines2d.AddBy2Points"
4849: line18 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, 0.0025, 0.015, 0.0025, 0), Coordinate(profile16, 0.0025, 0.015, 0.0025, 1), Coordinate(profile16, 0.0025, 0.015, 0.0075, 0), Coordinate(profile16, 0.0025, 0.015, 0.0075, 1))
4850: stepName = "profile16.Lines2d.AddBy2Points"
4851: line19 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, 0.0025, 0.015, 0.0075, 0), Coordinate(profile16, 0.0025, 0.015, 0.0075, 1), Coordinate(profile16, -0.0025, 0.015, 0.0075, 0), Coordinate(profile16, -0.0025, 0.015, 0.0075, 1))
4852: stepName = "profile16.Lines2d.AddBy2Points"
4853: line20 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, -0.0025, 0.015, 0.0075, 0), Coordinate(profile16, -0.0025, 0.015, 0.0075, 1), Coordinate(profile16, -0.0025, 0.015, 0.0025, 0), Coordinate(profile16, -0.0025, 0.015, 0.0025, 1))
4854: stepName = "profile16.Relations2d.AddKeypoint"
4855: profile16.Relations2d.AddKeypoint(line17, 1, line18, 0)
4856: stepName = "profile16.Relations2d.AddKeypoint"
4857: profile16.Relations2d.AddKeypoint(line18, 1, line19, 0)
4858: stepName = "profile16.Relations2d.AddKeypoint"
4859: profile16.Relations2d.AddKeypoint(line19, 1, line20, 0)
4860: stepName = "profile16.Relations2d.AddKeypoint"
4861: profile16.Relations2d.AddKeypoint(line20, 1, line17, 0)
4862: stepName = "profile16.Relations2d.AddFix"
4863: profile16.Relations2d.AddFix(line17)
4864: stepName = "profile16.Relations2d.AddFix"
4865: profile16.Relations2d.AddFix(line19)
4866: stepName = "profile16.Dimensions.Constraint"
4867: profile16.Dimensions.Constraint = False
4868: stepName = "profile16.Dimensions.AddLength"
4869: dimension21 = profile16.Dimensions.AddLength(line17)
4870: stepName = "profile16.Dimensions.AddLength"
4871: dimension22 = profile16.Dimensions.AddLength(line18)
4872: stepName = "profile16.End"
4873: validation23 = profile16.[End](1)
4874: If CInt(validation23) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation23))
4875: stepName = "profile16.Visible"
4876: profile16.Visible = False
4877: stepName = "helpers.BodyVolume"
4878: volume25 = BodyVolume(doc)
4879: stepName = "model.ExtrudedProtrusions.AddFinite"
4880: feature24 = model.ExtrudedProtrusions.AddFinite(profile16, 1, PlaneSide(plane14, 1, 2), 0.005)
4881: stepName = "helpers.CheckFeature"
4882: CheckFeature(doc, feature24, volume25, "add", "model.ExtrudedProtrusions.AddFinite", False)
4883: stepName = "helpers.BasePlane"
4884: plane26 = BasePlane(doc, "XZ")
4885: stepName = "helpers.BodyVolume"
4886: volume28 = BodyVolume(doc)
4887: stepName = "model.MirrorCopies.Add"
4888: array51 = TypedArray("ExtrudedProtrusion", New Object() {feature24})
4889: mirror27 = model.MirrorCopies.Add(plane26, 1, array51)
4890: stepName = "helpers.CheckFeature"
4891: CheckFeature(doc, mirror27, volume28, "add", "model.MirrorCopies.Add", False)
            Case "P09b"
4893: stepName = "helpers.BasePlane"
4894: plane1 = BasePlane(doc, "XY")
4895: stepName = "doc.ProfileSets.Add"
4896: ps2 = doc.ProfileSets.Add()
4897: stepName = "ps2.Profiles.Add"
4898: profile3 = ps2.Profiles.Add(plane1)
4899: stepName = "profile3.Lines2d.AddBy2Points"
4900: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
4901: stepName = "profile3.Lines2d.AddBy2Points"
4902: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
4903: stepName = "profile3.Lines2d.AddBy2Points"
4904: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
4905: stepName = "profile3.Lines2d.AddBy2Points"
4906: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
4907: stepName = "profile3.Relations2d.AddKeypoint"
4908: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
4909: stepName = "profile3.Relations2d.AddKeypoint"
4910: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
4911: stepName = "profile3.Relations2d.AddKeypoint"
4912: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
4913: stepName = "profile3.Relations2d.AddKeypoint"
4914: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
4915: stepName = "profile3.Relations2d.AddFix"
4916: profile3.Relations2d.AddFix(line4)
4917: stepName = "profile3.Relations2d.AddFix"
4918: profile3.Relations2d.AddFix(line6)
4919: stepName = "profile3.Dimensions.Constraint"
4920: profile3.Dimensions.Constraint = False
4921: stepName = "profile3.Dimensions.AddLength"
4922: dimension8 = profile3.Dimensions.AddLength(line4)
4923: stepName = "profile3.Dimensions.AddLength"
4924: dimension9 = profile3.Dimensions.AddLength(line5)
4925: stepName = "profile3.End"
4926: validation10 = profile3.[End](12)
4927: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
4928: stepName = "profile3.Visible"
4929: profile3.Visible = False
4930: stepName = "helpers.BodyVolume"
4931: volume11 = BodyVolume(doc)
4932: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
4933: array52 = TypedArray("Profile", New Object() {profile3})
4934: model = doc.Models.AddFiniteExtrudedProtrusion(1, array52, PlaneSide(plane1, 2, 2), 0.01)
4935: stepName = "helpers.CheckFeature"
4936: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
4937: stepName = "model.ExtrudedProtrusions.Item"
4938: feature12 = model.ExtrudedProtrusions.Item(1)
4939: stepName = "helpers.FaceAt"
4940: face13 = FaceAt(model, 0.0, 0.015, 0.005, 0, 1, 0)
4941: stepName = "doc.RefPlanes.AddParallelByDistance"
4942: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
4943: stepName = "doc.ProfileSets.Add"
4944: ps15 = doc.ProfileSets.Add()
4945: stepName = "ps15.Profiles.Add"
4946: profile16 = ps15.Profiles.Add(plane14)
4947: stepName = "profile16.Lines2d.AddBy2Points"
4948: line17 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, -0.003, 0.015, 0.0025, 0), Coordinate(profile16, -0.003, 0.015, 0.0025, 1), Coordinate(profile16, 0.003, 0.015, 0.0025, 0), Coordinate(profile16, 0.003, 0.015, 0.0025, 1))
4949: stepName = "profile16.Lines2d.AddBy2Points"
4950: line18 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, 0.003, 0.015, 0.0025, 0), Coordinate(profile16, 0.003, 0.015, 0.0025, 1), Coordinate(profile16, 0.003, 0.015, 0.0075, 0), Coordinate(profile16, 0.003, 0.015, 0.0075, 1))
4951: stepName = "profile16.Lines2d.AddBy2Points"
4952: line19 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, 0.003, 0.015, 0.0075, 0), Coordinate(profile16, 0.003, 0.015, 0.0075, 1), Coordinate(profile16, -0.003, 0.015, 0.0075, 0), Coordinate(profile16, -0.003, 0.015, 0.0075, 1))
4953: stepName = "profile16.Lines2d.AddBy2Points"
4954: line20 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, -0.003, 0.015, 0.0075, 0), Coordinate(profile16, -0.003, 0.015, 0.0075, 1), Coordinate(profile16, -0.003, 0.015, 0.0025, 0), Coordinate(profile16, -0.003, 0.015, 0.0025, 1))
4955: stepName = "profile16.Relations2d.AddKeypoint"
4956: profile16.Relations2d.AddKeypoint(line17, 1, line18, 0)
4957: stepName = "profile16.Relations2d.AddKeypoint"
4958: profile16.Relations2d.AddKeypoint(line18, 1, line19, 0)
4959: stepName = "profile16.Relations2d.AddKeypoint"
4960: profile16.Relations2d.AddKeypoint(line19, 1, line20, 0)
4961: stepName = "profile16.Relations2d.AddKeypoint"
4962: profile16.Relations2d.AddKeypoint(line20, 1, line17, 0)
4963: stepName = "profile16.Relations2d.AddFix"
4964: profile16.Relations2d.AddFix(line17)
4965: stepName = "profile16.Relations2d.AddFix"
4966: profile16.Relations2d.AddFix(line19)
4967: stepName = "profile16.Dimensions.Constraint"
4968: profile16.Dimensions.Constraint = False
4969: stepName = "profile16.Dimensions.AddLength"
4970: dimension21 = profile16.Dimensions.AddLength(line17)
4971: stepName = "profile16.Dimensions.AddLength"
4972: dimension22 = profile16.Dimensions.AddLength(line18)
4973: stepName = "profile16.End"
4974: validation23 = profile16.[End](1)
4975: If CInt(validation23) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation23))
4976: stepName = "profile16.Visible"
4977: profile16.Visible = False
4978: stepName = "helpers.BodyVolume"
4979: volume25 = BodyVolume(doc)
4980: stepName = "model.ExtrudedProtrusions.AddFinite"
4981: feature24 = model.ExtrudedProtrusions.AddFinite(profile16, 1, PlaneSide(plane14, 1, 2), 0.005)
4982: stepName = "helpers.CheckFeature"
4983: CheckFeature(doc, feature24, volume25, "add", "model.ExtrudedProtrusions.AddFinite", False)
4984: stepName = "helpers.BasePlane"
4985: plane26 = BasePlane(doc, "XZ")
4986: stepName = "helpers.BodyVolume"
4987: volume28 = BodyVolume(doc)
4988: stepName = "model.MirrorCopies.Add"
4989: array53 = TypedArray("ExtrudedProtrusion", New Object() {feature24})
4990: mirror27 = model.MirrorCopies.Add(plane26, 1, array53)
4991: stepName = "helpers.CheckFeature"
4992: CheckFeature(doc, mirror27, volume28, "add", "model.MirrorCopies.Add", False)
            Case "P10a"
4994: stepName = "helpers.BasePlane"
4995: plane1 = BasePlane(doc, "XY")
4996: stepName = "doc.ProfileSets.Add"
4997: ps2 = doc.ProfileSets.Add()
4998: stepName = "ps2.Profiles.Add"
4999: profile3 = ps2.Profiles.Add(plane1)
5000: stepName = "profile3.Lines2d.AddBy2Points"
5001: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1))
5002: stepName = "profile3.Dimensions.Constraint"
5003: profile3.Dimensions.Constraint = False
5004: stepName = "profile3.Dimensions.AddLength"
5005: dimension5 = profile3.Dimensions.AddLength(line4)
5006: stepName = "profile3.Arcs2d.AddByCenterStartEnd"
5007: arc6 = profile3.Arcs2d.AddByCenterStartEnd(Coordinate(profile3, 0.03, 0.01, 0.0, 0), Coordinate(profile3, 0.03, 0.01, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1), Coordinate(profile3, 0.04, 0.01, 0.0, 0), Coordinate(profile3, 0.04, 0.01, 0.0, 1))
5008: stepName = "profile3.Dimensions.Constraint"
5009: profile3.Dimensions.Constraint = False
5010: stepName = "profile3.Dimensions.AddCircularDiameter"
5011: dimension7 = profile3.Dimensions.AddCircularDiameter(arc6)
5012: stepName = "profile3.Lines2d.AddBy2Points"
5013: line8 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.04, 0.01, 0.0, 0), Coordinate(profile3, 0.04, 0.01, 0.0, 1), Coordinate(profile3, 0.04, 0.03, 0.0, 0), Coordinate(profile3, 0.04, 0.03, 0.0, 1))
5014: stepName = "profile3.Dimensions.Constraint"
5015: profile3.Dimensions.Constraint = False
5016: stepName = "profile3.Dimensions.AddLength"
5017: dimension9 = profile3.Dimensions.AddLength(line8)
5018: stepName = "profile3.Relations2d.AddKeypoint"
5019: profile3.Relations2d.AddKeypoint(line4, 1, arc6, 1)
5020: stepName = "profile3.Relations2d.AddKeypoint"
5021: profile3.Relations2d.AddKeypoint(arc6, 2, line8, 0)
5022: stepName = "profile3.Relations2d.AddFix"
5023: profile3.Relations2d.AddFix(line4)
5024: stepName = "profile3.End"
5025: validation10 = profile3.[End](12)
5026: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
5027: stepName = "profile3.Visible"
5028: profile3.Visible = False
5029: stepName = "helpers.BasePlane"
5030: plane11 = BasePlane(doc, "YZ")
5031: stepName = "doc.ProfileSets.Add"
5032: ps12 = doc.ProfileSets.Add()
5033: stepName = "ps12.Profiles.Add"
5034: profile13 = ps12.Profiles.Add(plane11)
5035: stepName = "profile13.Circles2d.AddByCenterRadius"
5036: circle14 = profile13.Circles2d.AddByCenterRadius(Coordinate(profile13, 0.0, 0.0, 0.0, 0), Coordinate(profile13, 0.0, 0.0, 0.0, 1), 0.002)
5037: stepName = "profile13.Relations2d.AddFix"
5038: profile13.Relations2d.AddFix(circle14)
5039: stepName = "profile13.Dimensions.Constraint"
5040: profile13.Dimensions.Constraint = False
5041: stepName = "profile13.Dimensions.AddCircularDiameter"
5042: dimension15 = profile13.Dimensions.AddCircularDiameter(circle14)
5043: stepName = "profile13.End"
5044: validation16 = profile13.[End](1)
5045: If CInt(validation16) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation16))
5046: stepName = "profile13.Visible"
5047: profile13.Visible = False
5048: stepName = "helpers.BodyVolume"
5049: volume17 = BodyVolume(doc)
5050: stepName = "doc.Models.AddSweptProtrusion"
5051: array54 = TypedArray("Profile", New Object() {profile3})
5052: array55 = TypedArray("Int32", New Object() {ApiConstant("FeaturePropertyConstants", "igProfileBasedCrossSection")})
5053: array56 = TypedArray("Profile", New Object() {profile13})
5054: array57 = TypedArray("Int32", New Object() {ApiConstant("FeaturePropertyConstants", "igProfileBasedCrossSection")})
5055: array58 = TypedArray("Object", New Object() {TypedArray("Double", New Object() {0, 0})})
5056: model = TrySectionShapes(doc.Models, "AddSweptProtrusion", New Object() {1, array54, array55, 1, array56, array57, array58, Nothing, ApiConstant("FeaturePropertyConstants", "igLeft"), ApiConstant("FeaturePropertyConstants", "igNone"), 0, Nothing, ApiConstant("FeaturePropertyConstants", "igNone"), 0, Nothing})
5057: stepName = "helpers.CheckFeature"
5058: CheckFeature(doc, model, volume17, "add", "doc.Models.AddSweptProtrusion", True)
5059: stepName = "model.SweptProtrusions.Item"
5060: feature18 = model.SweptProtrusions.Item(1)
            Case "P10b"
5062: stepName = "helpers.BasePlane"
5063: plane1 = BasePlane(doc, "XY")
5064: stepName = "doc.ProfileSets.Add"
5065: ps2 = doc.ProfileSets.Add()
5066: stepName = "ps2.Profiles.Add"
5067: profile3 = ps2.Profiles.Add(plane1)
5068: stepName = "profile3.Lines2d.AddBy2Points"
5069: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1))
5070: stepName = "profile3.Dimensions.Constraint"
5071: profile3.Dimensions.Constraint = False
5072: stepName = "profile3.Dimensions.AddLength"
5073: dimension5 = profile3.Dimensions.AddLength(line4)
5074: stepName = "profile3.Arcs2d.AddByCenterStartEnd"
5075: arc6 = profile3.Arcs2d.AddByCenterStartEnd(Coordinate(profile3, 0.03, 0.01, 0.0, 0), Coordinate(profile3, 0.03, 0.01, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1), Coordinate(profile3, 0.04, 0.01, 0.0, 0), Coordinate(profile3, 0.04, 0.01, 0.0, 1))
5076: stepName = "profile3.Dimensions.Constraint"
5077: profile3.Dimensions.Constraint = False
5078: stepName = "profile3.Dimensions.AddCircularDiameter"
5079: dimension7 = profile3.Dimensions.AddCircularDiameter(arc6)
5080: stepName = "profile3.Lines2d.AddBy2Points"
5081: line8 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.04, 0.01, 0.0, 0), Coordinate(profile3, 0.04, 0.01, 0.0, 1), Coordinate(profile3, 0.04, 0.03, 0.0, 0), Coordinate(profile3, 0.04, 0.03, 0.0, 1))
5082: stepName = "profile3.Dimensions.Constraint"
5083: profile3.Dimensions.Constraint = False
5084: stepName = "profile3.Dimensions.AddLength"
5085: dimension9 = profile3.Dimensions.AddLength(line8)
5086: stepName = "profile3.Relations2d.AddKeypoint"
5087: profile3.Relations2d.AddKeypoint(line4, 1, arc6, 1)
5088: stepName = "profile3.Relations2d.AddKeypoint"
5089: profile3.Relations2d.AddKeypoint(arc6, 2, line8, 0)
5090: stepName = "profile3.Relations2d.AddFix"
5091: profile3.Relations2d.AddFix(line4)
5092: stepName = "profile3.End"
5093: validation10 = profile3.[End](12)
5094: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
5095: stepName = "profile3.Visible"
5096: profile3.Visible = False
5097: stepName = "helpers.BasePlane"
5098: plane11 = BasePlane(doc, "YZ")
5099: stepName = "doc.ProfileSets.Add"
5100: ps12 = doc.ProfileSets.Add()
5101: stepName = "ps12.Profiles.Add"
5102: profile13 = ps12.Profiles.Add(plane11)
5103: stepName = "profile13.Circles2d.AddByCenterRadius"
5104: circle14 = profile13.Circles2d.AddByCenterRadius(Coordinate(profile13, 0.0, 0.0, 0.0, 0), Coordinate(profile13, 0.0, 0.0, 0.0, 1), 0.0025)
5105: stepName = "profile13.Relations2d.AddFix"
5106: profile13.Relations2d.AddFix(circle14)
5107: stepName = "profile13.Dimensions.Constraint"
5108: profile13.Dimensions.Constraint = False
5109: stepName = "profile13.Dimensions.AddCircularDiameter"
5110: dimension15 = profile13.Dimensions.AddCircularDiameter(circle14)
5111: stepName = "profile13.End"
5112: validation16 = profile13.[End](1)
5113: If CInt(validation16) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation16))
5114: stepName = "profile13.Visible"
5115: profile13.Visible = False
5116: stepName = "helpers.BodyVolume"
5117: volume17 = BodyVolume(doc)
5118: stepName = "doc.Models.AddSweptProtrusion"
5119: array59 = TypedArray("Profile", New Object() {profile3})
5120: array60 = TypedArray("Int32", New Object() {ApiConstant("FeaturePropertyConstants", "igProfileBasedCrossSection")})
5121: array61 = TypedArray("Profile", New Object() {profile13})
5122: array62 = TypedArray("Int32", New Object() {ApiConstant("FeaturePropertyConstants", "igProfileBasedCrossSection")})
5123: array63 = TypedArray("Object", New Object() {TypedArray("Double", New Object() {0, 0})})
5124: model = TrySectionShapes(doc.Models, "AddSweptProtrusion", New Object() {1, array59, array60, 1, array61, array62, array63, Nothing, ApiConstant("FeaturePropertyConstants", "igLeft"), ApiConstant("FeaturePropertyConstants", "igNone"), 0, Nothing, ApiConstant("FeaturePropertyConstants", "igNone"), 0, Nothing})
5125: stepName = "helpers.CheckFeature"
5126: CheckFeature(doc, model, volume17, "add", "doc.Models.AddSweptProtrusion", True)
5127: stepName = "model.SweptProtrusions.Item"
5128: feature18 = model.SweptProtrusions.Item(1)
            Case "P11a"
5130: stepName = "helpers.BasePlane"
5131: plane1 = BasePlane(doc, "XY")
5132: stepName = "doc.ProfileSets.Add"
5133: ps2 = doc.ProfileSets.Add()
5134: stepName = "ps2.Profiles.Add"
5135: profile3 = ps2.Profiles.Add(plane1)
5136: stepName = "profile3.Lines2d.AddBy2Points"
5137: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.01, 0.0, 0), Coordinate(profile3, -0.01, -0.01, 0.0, 1), Coordinate(profile3, 0.01, -0.01, 0.0, 0), Coordinate(profile3, 0.01, -0.01, 0.0, 1))
5138: stepName = "profile3.Lines2d.AddBy2Points"
5139: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.01, 0.0, 0), Coordinate(profile3, 0.01, -0.01, 0.0, 1), Coordinate(profile3, 0.01, 0.01, 0.0, 0), Coordinate(profile3, 0.01, 0.01, 0.0, 1))
5140: stepName = "profile3.Lines2d.AddBy2Points"
5141: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.01, 0.0, 0), Coordinate(profile3, 0.01, 0.01, 0.0, 1), Coordinate(profile3, -0.01, 0.01, 0.0, 0), Coordinate(profile3, -0.01, 0.01, 0.0, 1))
5142: stepName = "profile3.Lines2d.AddBy2Points"
5143: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.01, 0.0, 0), Coordinate(profile3, -0.01, 0.01, 0.0, 1), Coordinate(profile3, -0.01, -0.01, 0.0, 0), Coordinate(profile3, -0.01, -0.01, 0.0, 1))
5144: stepName = "profile3.Relations2d.AddKeypoint"
5145: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
5146: stepName = "profile3.Relations2d.AddKeypoint"
5147: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
5148: stepName = "profile3.Relations2d.AddKeypoint"
5149: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
5150: stepName = "profile3.Relations2d.AddKeypoint"
5151: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
5152: stepName = "profile3.Relations2d.AddFix"
5153: profile3.Relations2d.AddFix(line4)
5154: stepName = "profile3.Relations2d.AddFix"
5155: profile3.Relations2d.AddFix(line6)
5156: stepName = "profile3.Dimensions.Constraint"
5157: profile3.Dimensions.Constraint = False
5158: stepName = "profile3.Dimensions.AddLength"
5159: dimension8 = profile3.Dimensions.AddLength(line4)
5160: stepName = "profile3.Dimensions.AddLength"
5161: dimension9 = profile3.Dimensions.AddLength(line5)
5162: stepName = "profile3.End"
5163: validation10 = profile3.[End](1)
5164: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
5165: stepName = "profile3.Visible"
5166: profile3.Visible = False
5167: stepName = "helpers.BasePlane"
5168: plane11 = BasePlane(doc, "XY")
5169: stepName = "doc.RefPlanes.AddParallelByDistance"
5170: plane12 = doc.RefPlanes.AddParallelByDistance(plane11, 0.03, PlaneSide(plane11, 2, 2))
5171: stepName = "doc.ProfileSets.Add"
5172: ps13 = doc.ProfileSets.Add()
5173: stepName = "ps13.Profiles.Add"
5174: profile14 = ps13.Profiles.Add(plane12)
5175: stepName = "profile14.Circles2d.AddByCenterRadius"
5176: circle15 = profile14.Circles2d.AddByCenterRadius(Coordinate(profile14, 0.0, 0.0, 0.03, 0), Coordinate(profile14, 0.0, 0.0, 0.03, 1), 0.005)
5177: stepName = "profile14.Relations2d.AddFix"
5178: profile14.Relations2d.AddFix(circle15)
5179: stepName = "profile14.Dimensions.Constraint"
5180: profile14.Dimensions.Constraint = False
5181: stepName = "profile14.Dimensions.AddCircularDiameter"
5182: dimension16 = profile14.Dimensions.AddCircularDiameter(circle15)
5183: stepName = "profile14.End"
5184: validation17 = profile14.[End](1)
5185: If CInt(validation17) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation17))
5186: stepName = "profile14.Visible"
5187: profile14.Visible = False
5188: stepName = "helpers.ValidateLoftSections"
5189: array64 = TypedArray("Profile", New Object() {profile3, profile14})
5190: array65 = TypedArray("Object", New Object() {plane1, plane12})
5191: ValidateLoftSections(array64, array65)
5192: stepName = "helpers.BodyVolume"
5193: volume18 = BodyVolume(doc)
5194: stepName = "doc.Models.AddLoftedProtrusion"
5195: array66 = TypedArray("Profile", New Object() {profile3, profile14})
5196: array67 = TypedArray("Int32", New Object() {ApiConstant("FeaturePropertyConstants", "igProfileBasedCrossSection"), ApiConstant("FeaturePropertyConstants", "igProfileBasedCrossSection")})
5197: array68 = TypedArray("Object", New Object() {TypedArray("Double", New Object() {Coordinate(profile3, -0.01, -0.01, 0.0, 0), Coordinate(profile3, -0.01, -0.01, 0.0, 1)}), TypedArray("Double", New Object() {0, 0})})
5198: model = TrySectionShapes(doc.Models, "AddLoftedProtrusion", New Object() {2, array66, array67, array68, Nothing, ApiConstant("FeaturePropertyConstants", "igLeft"), ApiConstant("FeaturePropertyConstants", "igNone"), 0, Nothing, ApiConstant("FeaturePropertyConstants", "igNone"), 0, Nothing, ApiConstant("FeaturePropertyConstants", "igNone"), 0, ApiConstant("FeaturePropertyConstants", "igNone"), 0})
5199: stepName = "helpers.CheckFeature"
5200: CheckFeature(doc, model, volume18, "add", "doc.Models.AddLoftedProtrusion", True)
5201: stepName = "model.LoftedProtrusions.Item"
5202: feature19 = model.LoftedProtrusions.Item(1)
            Case "P11b"
5204: stepName = "helpers.BasePlane"
5205: plane1 = BasePlane(doc, "XY")
5206: stepName = "doc.ProfileSets.Add"
5207: ps2 = doc.ProfileSets.Add()
5208: stepName = "ps2.Profiles.Add"
5209: profile3 = ps2.Profiles.Add(plane1)
5210: stepName = "profile3.Lines2d.AddBy2Points"
5211: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.01, 0.0, 0), Coordinate(profile3, -0.01, -0.01, 0.0, 1), Coordinate(profile3, 0.01, -0.01, 0.0, 0), Coordinate(profile3, 0.01, -0.01, 0.0, 1))
5212: stepName = "profile3.Lines2d.AddBy2Points"
5213: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.01, 0.0, 0), Coordinate(profile3, 0.01, -0.01, 0.0, 1), Coordinate(profile3, 0.01, 0.01, 0.0, 0), Coordinate(profile3, 0.01, 0.01, 0.0, 1))
5214: stepName = "profile3.Lines2d.AddBy2Points"
5215: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.01, 0.0, 0), Coordinate(profile3, 0.01, 0.01, 0.0, 1), Coordinate(profile3, -0.01, 0.01, 0.0, 0), Coordinate(profile3, -0.01, 0.01, 0.0, 1))
5216: stepName = "profile3.Lines2d.AddBy2Points"
5217: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.01, 0.0, 0), Coordinate(profile3, -0.01, 0.01, 0.0, 1), Coordinate(profile3, -0.01, -0.01, 0.0, 0), Coordinate(profile3, -0.01, -0.01, 0.0, 1))
5218: stepName = "profile3.Relations2d.AddKeypoint"
5219: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
5220: stepName = "profile3.Relations2d.AddKeypoint"
5221: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
5222: stepName = "profile3.Relations2d.AddKeypoint"
5223: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
5224: stepName = "profile3.Relations2d.AddKeypoint"
5225: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
5226: stepName = "profile3.Relations2d.AddFix"
5227: profile3.Relations2d.AddFix(line4)
5228: stepName = "profile3.Relations2d.AddFix"
5229: profile3.Relations2d.AddFix(line6)
5230: stepName = "profile3.Dimensions.Constraint"
5231: profile3.Dimensions.Constraint = False
5232: stepName = "profile3.Dimensions.AddLength"
5233: dimension8 = profile3.Dimensions.AddLength(line4)
5234: stepName = "profile3.Dimensions.AddLength"
5235: dimension9 = profile3.Dimensions.AddLength(line5)
5236: stepName = "profile3.End"
5237: validation10 = profile3.[End](1)
5238: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
5239: stepName = "profile3.Visible"
5240: profile3.Visible = False
5241: stepName = "helpers.BasePlane"
5242: plane11 = BasePlane(doc, "XY")
5243: stepName = "doc.RefPlanes.AddParallelByDistance"
5244: plane12 = doc.RefPlanes.AddParallelByDistance(plane11, 0.04, PlaneSide(plane11, 2, 2))
5245: stepName = "doc.ProfileSets.Add"
5246: ps13 = doc.ProfileSets.Add()
5247: stepName = "ps13.Profiles.Add"
5248: profile14 = ps13.Profiles.Add(plane12)
5249: stepName = "profile14.Circles2d.AddByCenterRadius"
5250: circle15 = profile14.Circles2d.AddByCenterRadius(Coordinate(profile14, 0.0, 0.0, 0.04, 0), Coordinate(profile14, 0.0, 0.0, 0.04, 1), 0.005)
5251: stepName = "profile14.Relations2d.AddFix"
5252: profile14.Relations2d.AddFix(circle15)
5253: stepName = "profile14.Dimensions.Constraint"
5254: profile14.Dimensions.Constraint = False
5255: stepName = "profile14.Dimensions.AddCircularDiameter"
5256: dimension16 = profile14.Dimensions.AddCircularDiameter(circle15)
5257: stepName = "profile14.End"
5258: validation17 = profile14.[End](1)
5259: If CInt(validation17) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation17))
5260: stepName = "profile14.Visible"
5261: profile14.Visible = False
5262: stepName = "helpers.ValidateLoftSections"
5263: array69 = TypedArray("Profile", New Object() {profile3, profile14})
5264: array70 = TypedArray("Object", New Object() {plane1, plane12})
5265: ValidateLoftSections(array69, array70)
5266: stepName = "helpers.BodyVolume"
5267: volume18 = BodyVolume(doc)
5268: stepName = "doc.Models.AddLoftedProtrusion"
5269: array71 = TypedArray("Profile", New Object() {profile3, profile14})
5270: array72 = TypedArray("Int32", New Object() {ApiConstant("FeaturePropertyConstants", "igProfileBasedCrossSection"), ApiConstant("FeaturePropertyConstants", "igProfileBasedCrossSection")})
5271: array73 = TypedArray("Object", New Object() {TypedArray("Double", New Object() {Coordinate(profile3, -0.01, -0.01, 0.0, 0), Coordinate(profile3, -0.01, -0.01, 0.0, 1)}), TypedArray("Double", New Object() {0, 0})})
5272: model = TrySectionShapes(doc.Models, "AddLoftedProtrusion", New Object() {2, array71, array72, array73, Nothing, ApiConstant("FeaturePropertyConstants", "igLeft"), ApiConstant("FeaturePropertyConstants", "igNone"), 0, Nothing, ApiConstant("FeaturePropertyConstants", "igNone"), 0, Nothing, ApiConstant("FeaturePropertyConstants", "igNone"), 0, ApiConstant("FeaturePropertyConstants", "igNone"), 0})
5273: stepName = "helpers.CheckFeature"
5274: CheckFeature(doc, model, volume18, "add", "doc.Models.AddLoftedProtrusion", True)
5275: stepName = "model.LoftedProtrusions.Item"
5276: feature19 = model.LoftedProtrusions.Item(1)
            Case "P12a"
5278: stepName = "helpers.ParametricPlate"
5279: model = ParametricPlate(doc, "plate_w", 20, 30, 10, "plate_w/2")
5280: stepName = "helpers.CheckFeature"
5281: CheckFeature(doc, model, 0.0, "add", "parametric plate", True)
            Case "P12b"
5283: stepName = "helpers.ParametricPlate"
5284: model = ParametricPlate(doc, "plate_w", 25, 30, 12.5, "plate_w/2")
5285: stepName = "helpers.CheckFeature"
5286: CheckFeature(doc, model, 0.0, "add", "parametric plate", True)
            Case "P13a"
5288: stepName = "helpers.BasePlane"
5289: plane1 = BasePlane(doc, "XY")
5290: stepName = "doc.RefPlanes.AddParallelByDistance"
5291: plane2 = doc.RefPlanes.AddParallelByDistance(plane1, 0.015, PlaneSide(plane1, 2, 2))
5292: stepName = "doc.ProfileSets.Add"
5293: ps3 = doc.ProfileSets.Add()
5294: stepName = "ps3.Profiles.Add"
5295: profile4 = ps3.Profiles.Add(plane2)
5296: stepName = "profile4.Circles2d.AddByCenterRadius"
5297: circle5 = profile4.Circles2d.AddByCenterRadius(Coordinate(profile4, 0.0, 0.0, 0.015, 0), Coordinate(profile4, 0.0, 0.0, 0.015, 1), 0.005)
5298: stepName = "profile4.Relations2d.AddFix"
5299: profile4.Relations2d.AddFix(circle5)
5300: stepName = "profile4.Dimensions.Constraint"
5301: profile4.Dimensions.Constraint = False
5302: stepName = "profile4.Dimensions.AddCircularDiameter"
5303: dimension6 = profile4.Dimensions.AddCircularDiameter(circle5)
5304: stepName = "profile4.End"
5305: validation7 = profile4.[End](12)
5306: If CInt(validation7) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation7))
5307: stepName = "profile4.Visible"
5308: profile4.Visible = False
5309: stepName = "helpers.BodyVolume"
5310: volume8 = BodyVolume(doc)
5311: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
5312: array74 = TypedArray("Profile", New Object() {profile4})
5313: model = doc.Models.AddFiniteExtrudedProtrusion(1, array74, PlaneSide(plane2, 2, 2), 0.005)
5314: stepName = "helpers.CheckFeature"
5315: CheckFeature(doc, model, volume8, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
5316: stepName = "model.ExtrudedProtrusions.Item"
5317: feature9 = model.ExtrudedProtrusions.Item(1)
            Case "P13b"
5319: stepName = "helpers.BasePlane"
5320: plane1 = BasePlane(doc, "XY")
5321: stepName = "doc.RefPlanes.AddParallelByDistance"
5322: plane2 = doc.RefPlanes.AddParallelByDistance(plane1, 0.02, PlaneSide(plane1, 2, 2))
5323: stepName = "doc.ProfileSets.Add"
5324: ps3 = doc.ProfileSets.Add()
5325: stepName = "ps3.Profiles.Add"
5326: profile4 = ps3.Profiles.Add(plane2)
5327: stepName = "profile4.Circles2d.AddByCenterRadius"
5328: circle5 = profile4.Circles2d.AddByCenterRadius(Coordinate(profile4, 0.0, 0.0, 0.02, 0), Coordinate(profile4, 0.0, 0.0, 0.02, 1), 0.005)
5329: stepName = "profile4.Relations2d.AddFix"
5330: profile4.Relations2d.AddFix(circle5)
5331: stepName = "profile4.Dimensions.Constraint"
5332: profile4.Dimensions.Constraint = False
5333: stepName = "profile4.Dimensions.AddCircularDiameter"
5334: dimension6 = profile4.Dimensions.AddCircularDiameter(circle5)
5335: stepName = "profile4.End"
5336: validation7 = profile4.[End](12)
5337: If CInt(validation7) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation7))
5338: stepName = "profile4.Visible"
5339: profile4.Visible = False
5340: stepName = "helpers.BodyVolume"
5341: volume8 = BodyVolume(doc)
5342: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
5343: array75 = TypedArray("Profile", New Object() {profile4})
5344: model = doc.Models.AddFiniteExtrudedProtrusion(1, array75, PlaneSide(plane2, 2, 2), 0.005)
5345: stepName = "helpers.CheckFeature"
5346: CheckFeature(doc, model, volume8, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
5347: stepName = "model.ExtrudedProtrusions.Item"
5348: feature9 = model.ExtrudedProtrusions.Item(1)
            Case "P14a"
5350: stepName = "helpers.Path3D"
5351: array76 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 0.02, 0.0, 0.0, 0.02, 0.02, 0.01})
5352: path1 = Path3D(doc, array76)
5353: stepName = "helpers.BasePlane"
5354: plane2 = BasePlane(doc, "YZ")
5355: stepName = "doc.ProfileSets.Add"
5356: ps3 = doc.ProfileSets.Add()
5357: stepName = "ps3.Profiles.Add"
5358: profile4 = ps3.Profiles.Add(plane2)
5359: stepName = "profile4.Circles2d.AddByCenterRadius"
5360: circle5 = profile4.Circles2d.AddByCenterRadius(Coordinate(profile4, 0.0, 0.0, 0.0, 0), Coordinate(profile4, 0.0, 0.0, 0.0, 1), 0.0015)
5361: stepName = "profile4.Relations2d.AddFix"
5362: profile4.Relations2d.AddFix(circle5)
5363: stepName = "profile4.Dimensions.Constraint"
5364: profile4.Dimensions.Constraint = False
5365: stepName = "profile4.Dimensions.AddCircularDiameter"
5366: dimension6 = profile4.Dimensions.AddCircularDiameter(circle5)
5367: stepName = "profile4.End"
5368: validation7 = profile4.[End](1)
5369: If CInt(validation7) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation7))
5370: stepName = "profile4.Visible"
5371: profile4.Visible = False
5372: stepName = "helpers.BodyVolume"
5373: volume8 = BodyVolume(doc)
5374: stepName = "helpers.Sweep3D"
5375: model = Sweep3D(doc, path1, profile4)
5376: stepName = "helpers.CheckFeature"
5377: CheckFeature(doc, model, volume8, "add", "doc.Models.AddSweptProtrusion", True)
5378: stepName = "model.SweptProtrusions.Item"
5379: feature9 = model.SweptProtrusions.Item(1)
            Case "P14b"
5381: stepName = "helpers.Path3D"
5382: array77 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 0.02, 0.0, 0.0, 0.02, 0.02, 0.015})
5383: path1 = Path3D(doc, array77)
5384: stepName = "helpers.BasePlane"
5385: plane2 = BasePlane(doc, "YZ")
5386: stepName = "doc.ProfileSets.Add"
5387: ps3 = doc.ProfileSets.Add()
5388: stepName = "ps3.Profiles.Add"
5389: profile4 = ps3.Profiles.Add(plane2)
5390: stepName = "profile4.Circles2d.AddByCenterRadius"
5391: circle5 = profile4.Circles2d.AddByCenterRadius(Coordinate(profile4, 0.0, 0.0, 0.0, 0), Coordinate(profile4, 0.0, 0.0, 0.0, 1), 0.0015)
5392: stepName = "profile4.Relations2d.AddFix"
5393: profile4.Relations2d.AddFix(circle5)
5394: stepName = "profile4.Dimensions.Constraint"
5395: profile4.Dimensions.Constraint = False
5396: stepName = "profile4.Dimensions.AddCircularDiameter"
5397: dimension6 = profile4.Dimensions.AddCircularDiameter(circle5)
5398: stepName = "profile4.End"
5399: validation7 = profile4.[End](1)
5400: If CInt(validation7) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation7))
5401: stepName = "profile4.Visible"
5402: profile4.Visible = False
5403: stepName = "helpers.BodyVolume"
5404: volume8 = BodyVolume(doc)
5405: stepName = "helpers.Sweep3D"
5406: model = Sweep3D(doc, path1, profile4)
5407: stepName = "helpers.CheckFeature"
5408: CheckFeature(doc, model, volume8, "add", "doc.Models.AddSweptProtrusion", True)
5409: stepName = "model.SweptProtrusions.Item"
5410: feature9 = model.SweptProtrusions.Item(1)
            Case "P15a"
5412: stepName = "helpers.BasePlane"
5413: plane1 = BasePlane(doc, "XY")
5414: stepName = "doc.ProfileSets.Add"
5415: ps2 = doc.ProfileSets.Add()
5416: stepName = "ps2.Profiles.Add"
5417: profile3 = ps2.Profiles.Add(plane1)
5418: stepName = "profile3.Lines2d.AddBy2Points"
5419: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
5420: stepName = "profile3.Lines2d.AddBy2Points"
5421: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
5422: stepName = "profile3.Lines2d.AddBy2Points"
5423: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
5424: stepName = "profile3.Lines2d.AddBy2Points"
5425: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
5426: stepName = "profile3.Relations2d.AddKeypoint"
5427: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
5428: stepName = "profile3.Relations2d.AddKeypoint"
5429: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
5430: stepName = "profile3.Relations2d.AddKeypoint"
5431: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
5432: stepName = "profile3.Relations2d.AddKeypoint"
5433: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
5434: stepName = "profile3.Relations2d.AddFix"
5435: profile3.Relations2d.AddFix(line4)
5436: stepName = "profile3.Relations2d.AddFix"
5437: profile3.Relations2d.AddFix(line6)
5438: stepName = "profile3.Dimensions.Constraint"
5439: profile3.Dimensions.Constraint = False
5440: stepName = "profile3.Dimensions.AddLength"
5441: dimension8 = profile3.Dimensions.AddLength(line4)
5442: stepName = "profile3.Dimensions.AddLength"
5443: dimension9 = profile3.Dimensions.AddLength(line5)
5444: stepName = "profile3.End"
5445: validation10 = profile3.[End](12)
5446: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
5447: stepName = "profile3.Visible"
5448: profile3.Visible = False
5449: stepName = "helpers.BodyVolume"
5450: volume11 = BodyVolume(doc)
5451: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
5452: array78 = TypedArray("Profile", New Object() {profile3})
5453: model = doc.Models.AddFiniteExtrudedProtrusion(1, array78, PlaneSide(plane1, 2, 2), 0.01)
5454: stepName = "helpers.CheckFeature"
5455: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
5456: stepName = "model.ExtrudedProtrusions.Item"
5457: feature12 = model.ExtrudedProtrusions.Item(1)
5458: stepName = "helpers.ApplyAppearance"
5459: ApplyAppearance(doc, model, "red", "model")
            Case "P15b"
5461: stepName = "helpers.BasePlane"
5462: plane1 = BasePlane(doc, "XY")
5463: stepName = "doc.ProfileSets.Add"
5464: ps2 = doc.ProfileSets.Add()
5465: stepName = "ps2.Profiles.Add"
5466: profile3 = ps2.Profiles.Add(plane1)
5467: stepName = "profile3.Lines2d.AddBy2Points"
5468: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
5469: stepName = "profile3.Lines2d.AddBy2Points"
5470: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
5471: stepName = "profile3.Lines2d.AddBy2Points"
5472: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
5473: stepName = "profile3.Lines2d.AddBy2Points"
5474: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
5475: stepName = "profile3.Relations2d.AddKeypoint"
5476: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
5477: stepName = "profile3.Relations2d.AddKeypoint"
5478: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
5479: stepName = "profile3.Relations2d.AddKeypoint"
5480: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
5481: stepName = "profile3.Relations2d.AddKeypoint"
5482: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
5483: stepName = "profile3.Relations2d.AddFix"
5484: profile3.Relations2d.AddFix(line4)
5485: stepName = "profile3.Relations2d.AddFix"
5486: profile3.Relations2d.AddFix(line6)
5487: stepName = "profile3.Dimensions.Constraint"
5488: profile3.Dimensions.Constraint = False
5489: stepName = "profile3.Dimensions.AddLength"
5490: dimension8 = profile3.Dimensions.AddLength(line4)
5491: stepName = "profile3.Dimensions.AddLength"
5492: dimension9 = profile3.Dimensions.AddLength(line5)
5493: stepName = "profile3.End"
5494: validation10 = profile3.[End](12)
5495: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
5496: stepName = "profile3.Visible"
5497: profile3.Visible = False
5498: stepName = "helpers.BodyVolume"
5499: volume11 = BodyVolume(doc)
5500: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
5501: array79 = TypedArray("Profile", New Object() {profile3})
5502: model = doc.Models.AddFiniteExtrudedProtrusion(1, array79, PlaneSide(plane1, 2, 2), 0.01)
5503: stepName = "helpers.CheckFeature"
5504: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
5505: stepName = "model.ExtrudedProtrusions.Item"
5506: feature12 = model.ExtrudedProtrusions.Item(1)
5507: stepName = "helpers.ApplyAppearance"
5508: ApplyAppearance(doc, model, "red", "model")
5509: stepName = "helpers.ApplyAppearance"
5510: ApplyAppearance(doc, model, "red", "model")
5511: stepName = "helpers.FaceAt"
5512: face13 = FaceAt(model, 0.0, 0.0, 0.01, 0, 0, 1)
5513: stepName = "helpers.ApplyAppearance"
5514: ApplyAppearance(doc, face13, "blue", "face")
            Case "P16a"
5516: stepName = "helpers.BasePlane"
5517: plane1 = BasePlane(doc, "XY")
5518: stepName = "doc.ProfileSets.Add"
5519: ps2 = doc.ProfileSets.Add()
5520: stepName = "ps2.Profiles.Add"
5521: profile3 = ps2.Profiles.Add(plane1)
5522: stepName = "profile3.Circles2d.AddByCenterRadius"
5523: circle4 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), 0.0025)
5524: stepName = "profile3.Relations2d.AddFix"
5525: profile3.Relations2d.AddFix(circle4)
5526: stepName = "profile3.Dimensions.Constraint"
5527: profile3.Dimensions.Constraint = False
5528: stepName = "profile3.Dimensions.AddCircularDiameter"
5529: dimension5 = profile3.Dimensions.AddCircularDiameter(circle4)
5530: stepName = "profile3.End"
5531: validation6 = profile3.[End](12)
5532: If CInt(validation6) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation6))
5533: stepName = "profile3.Visible"
5534: profile3.Visible = False
5535: stepName = "helpers.BodyVolume"
5536: volume7 = BodyVolume(doc)
5537: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
5538: array80 = TypedArray("Profile", New Object() {profile3})
5539: model = doc.Models.AddFiniteExtrudedProtrusion(1, array80, PlaneSide(plane1, 2, 2), 0.02)
5540: stepName = "helpers.CheckFeature"
5541: CheckFeature(doc, model, volume7, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
5542: stepName = "model.ExtrudedProtrusions.Item"
5543: feature8 = model.ExtrudedProtrusions.Item(1)
            Case "S01a"
5545: stepName = "helpers.BasePlane"
5546: plane1 = BasePlane(doc, "XY")
5547: stepName = "doc.ProfileSets.Add"
5548: ps2 = doc.ProfileSets.Add()
5549: stepName = "ps2.Profiles.Add"
5550: profile3 = ps2.Profiles.Add(plane1)
5551: stepName = "profile3.Lines2d.AddBy2Points"
5552: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
5553: stepName = "profile3.Lines2d.AddBy2Points"
5554: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
5555: stepName = "profile3.Lines2d.AddBy2Points"
5556: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
5557: stepName = "profile3.Lines2d.AddBy2Points"
5558: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
5559: stepName = "profile3.Relations2d.AddKeypoint"
5560: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
5561: stepName = "profile3.Relations2d.AddKeypoint"
5562: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
5563: stepName = "profile3.Relations2d.AddKeypoint"
5564: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
5565: stepName = "profile3.Relations2d.AddKeypoint"
5566: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
5567: stepName = "profile3.Relations2d.AddFix"
5568: profile3.Relations2d.AddFix(line4)
5569: stepName = "profile3.Relations2d.AddFix"
5570: profile3.Relations2d.AddFix(line6)
5571: stepName = "profile3.Dimensions.Constraint"
5572: profile3.Dimensions.Constraint = False
5573: stepName = "profile3.Dimensions.AddLength"
5574: dimension8 = profile3.Dimensions.AddLength(line4)
5575: stepName = "profile3.Dimensions.AddLength"
5576: dimension9 = profile3.Dimensions.AddLength(line5)
5577: stepName = "profile3.End"
5578: validation10 = profile3.[End](12)
5579: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
5580: stepName = "profile3.Visible"
5581: profile3.Visible = False
5582: stepName = "doc.SetGlobalParameter"
5583: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
5584: stepName = "doc.SetGlobalParameter"
5585: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
5586: stepName = "doc.SetGlobalParameter"
5587: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
5588: stepName = "helpers.BodyVolume"
5589: volume11 = BodyVolume(doc)
5590: stepName = "doc.Models.AddBaseTab"
5591: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
5592: stepName = "helpers.CheckFeature"
5593: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
            Case "S01b"
5595: stepName = "helpers.BasePlane"
5596: plane1 = BasePlane(doc, "XY")
5597: stepName = "doc.ProfileSets.Add"
5598: ps2 = doc.ProfileSets.Add()
5599: stepName = "ps2.Profiles.Add"
5600: profile3 = ps2.Profiles.Add(plane1)
5601: stepName = "profile3.Lines2d.AddBy2Points"
5602: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
5603: stepName = "profile3.Lines2d.AddBy2Points"
5604: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
5605: stepName = "profile3.Lines2d.AddBy2Points"
5606: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
5607: stepName = "profile3.Lines2d.AddBy2Points"
5608: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
5609: stepName = "profile3.Relations2d.AddKeypoint"
5610: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
5611: stepName = "profile3.Relations2d.AddKeypoint"
5612: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
5613: stepName = "profile3.Relations2d.AddKeypoint"
5614: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
5615: stepName = "profile3.Relations2d.AddKeypoint"
5616: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
5617: stepName = "profile3.Relations2d.AddFix"
5618: profile3.Relations2d.AddFix(line4)
5619: stepName = "profile3.Relations2d.AddFix"
5620: profile3.Relations2d.AddFix(line6)
5621: stepName = "profile3.Dimensions.Constraint"
5622: profile3.Dimensions.Constraint = False
5623: stepName = "profile3.Dimensions.AddLength"
5624: dimension8 = profile3.Dimensions.AddLength(line4)
5625: stepName = "profile3.Dimensions.AddLength"
5626: dimension9 = profile3.Dimensions.AddLength(line5)
5627: stepName = "profile3.End"
5628: validation10 = profile3.[End](12)
5629: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
5630: stepName = "profile3.Visible"
5631: profile3.Visible = False
5632: stepName = "doc.SetGlobalParameter"
5633: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.0025)
5634: stepName = "doc.SetGlobalParameter"
5635: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
5636: stepName = "doc.SetGlobalParameter"
5637: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
5638: stepName = "helpers.BodyVolume"
5639: volume11 = BodyVolume(doc)
5640: stepName = "doc.Models.AddBaseTab"
5641: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
5642: stepName = "helpers.CheckFeature"
5643: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
            Case "S02a"
5645: stepName = "helpers.BasePlane"
5646: plane1 = BasePlane(doc, "XY")
5647: stepName = "doc.ProfileSets.Add"
5648: ps2 = doc.ProfileSets.Add()
5649: stepName = "ps2.Profiles.Add"
5650: profile3 = ps2.Profiles.Add(plane1)
5651: stepName = "profile3.Lines2d.AddBy2Points"
5652: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
5653: stepName = "profile3.Lines2d.AddBy2Points"
5654: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
5655: stepName = "profile3.Lines2d.AddBy2Points"
5656: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
5657: stepName = "profile3.Lines2d.AddBy2Points"
5658: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
5659: stepName = "profile3.Relations2d.AddKeypoint"
5660: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
5661: stepName = "profile3.Relations2d.AddKeypoint"
5662: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
5663: stepName = "profile3.Relations2d.AddKeypoint"
5664: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
5665: stepName = "profile3.Relations2d.AddKeypoint"
5666: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
5667: stepName = "profile3.Relations2d.AddFix"
5668: profile3.Relations2d.AddFix(line4)
5669: stepName = "profile3.Relations2d.AddFix"
5670: profile3.Relations2d.AddFix(line6)
5671: stepName = "profile3.Dimensions.Constraint"
5672: profile3.Dimensions.Constraint = False
5673: stepName = "profile3.Dimensions.AddLength"
5674: dimension8 = profile3.Dimensions.AddLength(line4)
5675: stepName = "profile3.Dimensions.AddLength"
5676: dimension9 = profile3.Dimensions.AddLength(line5)
5677: stepName = "profile3.End"
5678: validation10 = profile3.[End](12)
5679: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
5680: stepName = "profile3.Visible"
5681: profile3.Visible = False
5682: stepName = "doc.SetGlobalParameter"
5683: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
5684: stepName = "doc.SetGlobalParameter"
5685: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
5686: stepName = "doc.SetGlobalParameter"
5687: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
5688: stepName = "helpers.BodyVolume"
5689: volume11 = BodyVolume(doc)
5690: stepName = "doc.Models.AddBaseTab"
5691: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
5692: stepName = "helpers.CheckFeature"
5693: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
5694: stepName = "helpers.EdgeAt"
5695: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
5696: stepName = "helpers.FlangeDiagnostic"
5697: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
5698: stepName = "helpers.BodyVolume"
5699: volume15 = BodyVolume(doc)
5700: stepName = "model.MultiEdgeFlanges.Add"
5701: array81 = TypedArray("Object", New Object() {edge12})
5702: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array81, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
5703: stepName = "helpers.CheckFeature"
5704: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
            Case "S02b"
5706: stepName = "helpers.BasePlane"
5707: plane1 = BasePlane(doc, "XY")
5708: stepName = "doc.ProfileSets.Add"
5709: ps2 = doc.ProfileSets.Add()
5710: stepName = "ps2.Profiles.Add"
5711: profile3 = ps2.Profiles.Add(plane1)
5712: stepName = "profile3.Lines2d.AddBy2Points"
5713: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
5714: stepName = "profile3.Lines2d.AddBy2Points"
5715: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
5716: stepName = "profile3.Lines2d.AddBy2Points"
5717: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
5718: stepName = "profile3.Lines2d.AddBy2Points"
5719: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
5720: stepName = "profile3.Relations2d.AddKeypoint"
5721: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
5722: stepName = "profile3.Relations2d.AddKeypoint"
5723: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
5724: stepName = "profile3.Relations2d.AddKeypoint"
5725: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
5726: stepName = "profile3.Relations2d.AddKeypoint"
5727: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
5728: stepName = "profile3.Relations2d.AddFix"
5729: profile3.Relations2d.AddFix(line4)
5730: stepName = "profile3.Relations2d.AddFix"
5731: profile3.Relations2d.AddFix(line6)
5732: stepName = "profile3.Dimensions.Constraint"
5733: profile3.Dimensions.Constraint = False
5734: stepName = "profile3.Dimensions.AddLength"
5735: dimension8 = profile3.Dimensions.AddLength(line4)
5736: stepName = "profile3.Dimensions.AddLength"
5737: dimension9 = profile3.Dimensions.AddLength(line5)
5738: stepName = "profile3.End"
5739: validation10 = profile3.[End](12)
5740: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
5741: stepName = "profile3.Visible"
5742: profile3.Visible = False
5743: stepName = "doc.SetGlobalParameter"
5744: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
5745: stepName = "doc.SetGlobalParameter"
5746: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
5747: stepName = "doc.SetGlobalParameter"
5748: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
5749: stepName = "helpers.BodyVolume"
5750: volume11 = BodyVolume(doc)
5751: stepName = "doc.Models.AddBaseTab"
5752: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
5753: stepName = "helpers.CheckFeature"
5754: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
5755: stepName = "helpers.EdgeAt"
5756: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
5757: stepName = "helpers.FlangeDiagnostic"
5758: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.025, 0.001, 0.44, 1.5707963267948966)
5759: stepName = "helpers.BodyVolume"
5760: volume15 = BodyVolume(doc)
5761: stepName = "model.MultiEdgeFlanges.Add"
5762: array82 = TypedArray("Object", New Object() {edge12})
5763: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array82, 2, 0.025, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
5764: stepName = "helpers.CheckFeature"
5765: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
            Case "S02c"
5767: stepName = "helpers.BasePlane"
5768: plane1 = BasePlane(doc, "XY")
5769: stepName = "doc.ProfileSets.Add"
5770: ps2 = doc.ProfileSets.Add()
5771: stepName = "ps2.Profiles.Add"
5772: profile3 = ps2.Profiles.Add(plane1)
5773: stepName = "profile3.Lines2d.AddBy2Points"
5774: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
5775: stepName = "profile3.Lines2d.AddBy2Points"
5776: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
5777: stepName = "profile3.Lines2d.AddBy2Points"
5778: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
5779: stepName = "profile3.Lines2d.AddBy2Points"
5780: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
5781: stepName = "profile3.Relations2d.AddKeypoint"
5782: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
5783: stepName = "profile3.Relations2d.AddKeypoint"
5784: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
5785: stepName = "profile3.Relations2d.AddKeypoint"
5786: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
5787: stepName = "profile3.Relations2d.AddKeypoint"
5788: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
5789: stepName = "profile3.Relations2d.AddFix"
5790: profile3.Relations2d.AddFix(line4)
5791: stepName = "profile3.Relations2d.AddFix"
5792: profile3.Relations2d.AddFix(line6)
5793: stepName = "profile3.Dimensions.Constraint"
5794: profile3.Dimensions.Constraint = False
5795: stepName = "profile3.Dimensions.AddLength"
5796: dimension8 = profile3.Dimensions.AddLength(line4)
5797: stepName = "profile3.Dimensions.AddLength"
5798: dimension9 = profile3.Dimensions.AddLength(line5)
5799: stepName = "profile3.End"
5800: validation10 = profile3.[End](12)
5801: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
5802: stepName = "profile3.Visible"
5803: profile3.Visible = False
5804: stepName = "doc.SetGlobalParameter"
5805: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
5806: stepName = "doc.SetGlobalParameter"
5807: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
5808: stepName = "doc.SetGlobalParameter"
5809: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
5810: stepName = "helpers.BodyVolume"
5811: volume11 = BodyVolume(doc)
5812: stepName = "doc.Models.AddBaseTab"
5813: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
5814: stepName = "helpers.CheckFeature"
5815: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
5816: stepName = "helpers.EdgeAt"
5817: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
5818: stepName = "helpers.FlangeDiagnostic"
5819: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.0471975511965976)
5820: stepName = "helpers.BodyVolume"
5821: volume15 = BodyVolume(doc)
5822: stepName = "model.MultiEdgeFlanges.Add"
5823: array83 = TypedArray("Object", New Object() {edge12})
5824: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array83, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.0471975511965976, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
5825: stepName = "helpers.CheckFeature"
5826: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
            Case "S02d"
5828: stepName = "helpers.BasePlane"
5829: plane1 = BasePlane(doc, "XY")
5830: stepName = "doc.ProfileSets.Add"
5831: ps2 = doc.ProfileSets.Add()
5832: stepName = "ps2.Profiles.Add"
5833: profile3 = ps2.Profiles.Add(plane1)
5834: stepName = "profile3.Lines2d.AddBy2Points"
5835: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
5836: stepName = "profile3.Lines2d.AddBy2Points"
5837: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
5838: stepName = "profile3.Lines2d.AddBy2Points"
5839: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
5840: stepName = "profile3.Lines2d.AddBy2Points"
5841: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
5842: stepName = "profile3.Relations2d.AddKeypoint"
5843: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
5844: stepName = "profile3.Relations2d.AddKeypoint"
5845: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
5846: stepName = "profile3.Relations2d.AddKeypoint"
5847: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
5848: stepName = "profile3.Relations2d.AddKeypoint"
5849: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
5850: stepName = "profile3.Relations2d.AddFix"
5851: profile3.Relations2d.AddFix(line4)
5852: stepName = "profile3.Relations2d.AddFix"
5853: profile3.Relations2d.AddFix(line6)
5854: stepName = "profile3.Dimensions.Constraint"
5855: profile3.Dimensions.Constraint = False
5856: stepName = "profile3.Dimensions.AddLength"
5857: dimension8 = profile3.Dimensions.AddLength(line4)
5858: stepName = "profile3.Dimensions.AddLength"
5859: dimension9 = profile3.Dimensions.AddLength(line5)
5860: stepName = "profile3.End"
5861: validation10 = profile3.[End](12)
5862: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
5863: stepName = "profile3.Visible"
5864: profile3.Visible = False
5865: stepName = "doc.SetGlobalParameter"
5866: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
5867: stepName = "doc.SetGlobalParameter"
5868: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
5869: stepName = "doc.SetGlobalParameter"
5870: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
5871: stepName = "helpers.BodyVolume"
5872: volume11 = BodyVolume(doc)
5873: stepName = "doc.Models.AddBaseTab"
5874: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
5875: stepName = "helpers.CheckFeature"
5876: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
5877: stepName = "helpers.EdgeAt"
5878: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
5879: stepName = "helpers.FlangeDiagnostic"
5880: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
5881: stepName = "helpers.BodyVolume"
5882: volume15 = BodyVolume(doc)
5883: stepName = "model.MultiEdgeFlanges.Add"
5884: array84 = TypedArray("Object", New Object() {edge12})
5885: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array84, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igInsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
5886: stepName = "helpers.CheckFeature"
5887: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
            Case "S02e"
5889: stepName = "helpers.BasePlane"
5890: plane1 = BasePlane(doc, "XY")
5891: stepName = "doc.ProfileSets.Add"
5892: ps2 = doc.ProfileSets.Add()
5893: stepName = "ps2.Profiles.Add"
5894: profile3 = ps2.Profiles.Add(plane1)
5895: stepName = "profile3.Lines2d.AddBy2Points"
5896: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
5897: stepName = "profile3.Lines2d.AddBy2Points"
5898: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
5899: stepName = "profile3.Lines2d.AddBy2Points"
5900: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
5901: stepName = "profile3.Lines2d.AddBy2Points"
5902: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
5903: stepName = "profile3.Relations2d.AddKeypoint"
5904: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
5905: stepName = "profile3.Relations2d.AddKeypoint"
5906: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
5907: stepName = "profile3.Relations2d.AddKeypoint"
5908: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
5909: stepName = "profile3.Relations2d.AddKeypoint"
5910: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
5911: stepName = "profile3.Relations2d.AddFix"
5912: profile3.Relations2d.AddFix(line4)
5913: stepName = "profile3.Relations2d.AddFix"
5914: profile3.Relations2d.AddFix(line6)
5915: stepName = "profile3.Dimensions.Constraint"
5916: profile3.Dimensions.Constraint = False
5917: stepName = "profile3.Dimensions.AddLength"
5918: dimension8 = profile3.Dimensions.AddLength(line4)
5919: stepName = "profile3.Dimensions.AddLength"
5920: dimension9 = profile3.Dimensions.AddLength(line5)
5921: stepName = "profile3.End"
5922: validation10 = profile3.[End](12)
5923: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
5924: stepName = "profile3.Visible"
5925: profile3.Visible = False
5926: stepName = "doc.SetGlobalParameter"
5927: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
5928: stepName = "doc.SetGlobalParameter"
5929: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
5930: stepName = "doc.SetGlobalParameter"
5931: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
5932: stepName = "helpers.BodyVolume"
5933: volume11 = BodyVolume(doc)
5934: stepName = "doc.Models.AddBaseTab"
5935: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
5936: stepName = "helpers.CheckFeature"
5937: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
5938: stepName = "helpers.EdgeAt"
5939: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
5940: stepName = "helpers.FlangeDiagnostic"
5941: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
5942: stepName = "helpers.BodyVolume"
5943: volume15 = BodyVolume(doc)
5944: stepName = "model.MultiEdgeFlanges.Add"
5945: array85 = TypedArray("Object", New Object() {edge12})
5946: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array85, 2, 0.02, ApiConstant("FeaturePropertyConstants", "igOutside"), System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
5947: stepName = "helpers.CheckFeature"
5948: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
            Case "S02f"
5950: stepName = "helpers.BasePlane"
5951: plane1 = BasePlane(doc, "XY")
5952: stepName = "doc.ProfileSets.Add"
5953: ps2 = doc.ProfileSets.Add()
5954: stepName = "ps2.Profiles.Add"
5955: profile3 = ps2.Profiles.Add(plane1)
5956: stepName = "profile3.Lines2d.AddBy2Points"
5957: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
5958: stepName = "profile3.Lines2d.AddBy2Points"
5959: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
5960: stepName = "profile3.Lines2d.AddBy2Points"
5961: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
5962: stepName = "profile3.Lines2d.AddBy2Points"
5963: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
5964: stepName = "profile3.Relations2d.AddKeypoint"
5965: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
5966: stepName = "profile3.Relations2d.AddKeypoint"
5967: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
5968: stepName = "profile3.Relations2d.AddKeypoint"
5969: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
5970: stepName = "profile3.Relations2d.AddKeypoint"
5971: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
5972: stepName = "profile3.Relations2d.AddFix"
5973: profile3.Relations2d.AddFix(line4)
5974: stepName = "profile3.Relations2d.AddFix"
5975: profile3.Relations2d.AddFix(line6)
5976: stepName = "profile3.Dimensions.Constraint"
5977: profile3.Dimensions.Constraint = False
5978: stepName = "profile3.Dimensions.AddLength"
5979: dimension8 = profile3.Dimensions.AddLength(line4)
5980: stepName = "profile3.Dimensions.AddLength"
5981: dimension9 = profile3.Dimensions.AddLength(line5)
5982: stepName = "profile3.End"
5983: validation10 = profile3.[End](12)
5984: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
5985: stepName = "profile3.Visible"
5986: profile3.Visible = False
5987: stepName = "doc.SetGlobalParameter"
5988: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
5989: stepName = "doc.SetGlobalParameter"
5990: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
5991: stepName = "doc.SetGlobalParameter"
5992: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
5993: stepName = "helpers.BodyVolume"
5994: volume11 = BodyVolume(doc)
5995: stepName = "doc.Models.AddBaseTab"
5996: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
5997: stepName = "helpers.CheckFeature"
5998: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
5999: stepName = "helpers.EdgeAt"
6000: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
6001: stepName = "helpers.FlangeExtent"
6002: extent13 = FlangeExtent(edge12, "width")
6003: stepName = "helpers.FlangeWidth1"
6004: width114 = FlangeWidth1(edge12, "width", 0.02, 0.05)
6005: stepName = "helpers.FlangeWidth2"
6006: width215 = FlangeWidth2(edge12, "width", 0.02, 0.05)
6007: stepName = "helpers.FlangeDiagnostic"
6008: diagnostic16 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
6009: stepName = "helpers.BodyVolume"
6010: volume18 = BodyVolume(doc)
6011: stepName = "model.MultiEdgeFlanges.Add"
6012: array86 = TypedArray("Object", New Object() {edge12})
6013: flange17 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array86, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, extent13, width114, width215, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
6014: stepName = "helpers.CheckFeature"
6015: CheckFeature(doc, flange17, volume18, "add", "model.MultiEdgeFlanges.Add", False)
6016: stepName = "helpers.PartialFlange"
6017: PartialFlange(doc, model, 0.02, 0.05, -1.0)
            Case "S02g"
6019: stepName = "helpers.BasePlane"
6020: plane1 = BasePlane(doc, "XY")
6021: stepName = "doc.ProfileSets.Add"
6022: ps2 = doc.ProfileSets.Add()
6023: stepName = "ps2.Profiles.Add"
6024: profile3 = ps2.Profiles.Add(plane1)
6025: stepName = "profile3.Lines2d.AddBy2Points"
6026: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
6027: stepName = "profile3.Lines2d.AddBy2Points"
6028: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
6029: stepName = "profile3.Lines2d.AddBy2Points"
6030: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
6031: stepName = "profile3.Lines2d.AddBy2Points"
6032: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
6033: stepName = "profile3.Relations2d.AddKeypoint"
6034: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
6035: stepName = "profile3.Relations2d.AddKeypoint"
6036: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
6037: stepName = "profile3.Relations2d.AddKeypoint"
6038: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
6039: stepName = "profile3.Relations2d.AddKeypoint"
6040: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
6041: stepName = "profile3.Relations2d.AddFix"
6042: profile3.Relations2d.AddFix(line4)
6043: stepName = "profile3.Relations2d.AddFix"
6044: profile3.Relations2d.AddFix(line6)
6045: stepName = "profile3.Dimensions.Constraint"
6046: profile3.Dimensions.Constraint = False
6047: stepName = "profile3.Dimensions.AddLength"
6048: dimension8 = profile3.Dimensions.AddLength(line4)
6049: stepName = "profile3.Dimensions.AddLength"
6050: dimension9 = profile3.Dimensions.AddLength(line5)
6051: stepName = "profile3.End"
6052: validation10 = profile3.[End](12)
6053: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
6054: stepName = "profile3.Visible"
6055: profile3.Visible = False
6056: stepName = "doc.SetGlobalParameter"
6057: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
6058: stepName = "doc.SetGlobalParameter"
6059: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
6060: stepName = "doc.SetGlobalParameter"
6061: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
6062: stepName = "helpers.BodyVolume"
6063: volume11 = BodyVolume(doc)
6064: stepName = "doc.Models.AddBaseTab"
6065: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
6066: stepName = "helpers.CheckFeature"
6067: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
6068: stepName = "helpers.EdgeAt"
6069: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
6070: stepName = "helpers.FlangeExtent"
6071: extent13 = FlangeExtent(edge12, "offset")
6072: stepName = "helpers.FlangeWidth1"
6073: width114 = FlangeWidth1(edge12, "offset", 0.01, 0.03)
6074: stepName = "helpers.FlangeWidth2"
6075: width215 = FlangeWidth2(edge12, "offset", 0.01, 0.03)
6076: stepName = "helpers.FlangeDiagnostic"
6077: diagnostic16 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
6078: stepName = "helpers.BodyVolume"
6079: volume18 = BodyVolume(doc)
6080: stepName = "model.MultiEdgeFlanges.Add"
6081: array87 = TypedArray("Object", New Object() {edge12})
6082: flange17 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array87, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, extent13, width114, width215, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
6083: stepName = "helpers.CheckFeature"
6084: CheckFeature(doc, flange17, volume18, "add", "model.MultiEdgeFlanges.Add", False)
6085: stepName = "helpers.PartialFlange"
6086: PartialFlange(doc, model, 0.01, -1.0, 0.03)
            Case "S02h"
6088: stepName = "helpers.BasePlane"
6089: plane1 = BasePlane(doc, "XY")
6090: stepName = "doc.ProfileSets.Add"
6091: ps2 = doc.ProfileSets.Add()
6092: stepName = "ps2.Profiles.Add"
6093: profile3 = ps2.Profiles.Add(plane1)
6094: stepName = "profile3.Lines2d.AddBy2Points"
6095: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
6096: stepName = "profile3.Lines2d.AddBy2Points"
6097: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
6098: stepName = "profile3.Lines2d.AddBy2Points"
6099: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
6100: stepName = "profile3.Lines2d.AddBy2Points"
6101: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
6102: stepName = "profile3.Relations2d.AddKeypoint"
6103: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
6104: stepName = "profile3.Relations2d.AddKeypoint"
6105: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
6106: stepName = "profile3.Relations2d.AddKeypoint"
6107: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
6108: stepName = "profile3.Relations2d.AddKeypoint"
6109: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
6110: stepName = "profile3.Relations2d.AddFix"
6111: profile3.Relations2d.AddFix(line4)
6112: stepName = "profile3.Relations2d.AddFix"
6113: profile3.Relations2d.AddFix(line6)
6114: stepName = "profile3.Dimensions.Constraint"
6115: profile3.Dimensions.Constraint = False
6116: stepName = "profile3.Dimensions.AddLength"
6117: dimension8 = profile3.Dimensions.AddLength(line4)
6118: stepName = "profile3.Dimensions.AddLength"
6119: dimension9 = profile3.Dimensions.AddLength(line5)
6120: stepName = "profile3.End"
6121: validation10 = profile3.[End](12)
6122: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
6123: stepName = "profile3.Visible"
6124: profile3.Visible = False
6125: stepName = "doc.SetGlobalParameter"
6126: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
6127: stepName = "doc.SetGlobalParameter"
6128: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
6129: stepName = "doc.SetGlobalParameter"
6130: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
6131: stepName = "helpers.BodyVolume"
6132: volume11 = BodyVolume(doc)
6133: stepName = "doc.Models.AddBaseTab"
6134: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
6135: stepName = "helpers.CheckFeature"
6136: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
6137: stepName = "helpers.EdgeAt"
6138: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
6139: stepName = "helpers.FlangeDiagnostic"
6140: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
6141: stepName = "helpers.BodyVolume"
6142: volume15 = BodyVolume(doc)
6143: stepName = "model.MultiEdgeFlanges.Add"
6144: array88 = TypedArray("Object", New Object() {edge12})
6145: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array88, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
6146: stepName = "helpers.CheckFeature"
6147: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
6148: stepName = "helpers.FlangeRelief"
6149: FlangeRelief(flange14, "default", -1.0, 0.001)
            Case "S03a"
6151: stepName = "helpers.BasePlane"
6152: plane1 = BasePlane(doc, "XY")
6153: stepName = "doc.ProfileSets.Add"
6154: ps2 = doc.ProfileSets.Add()
6155: stepName = "ps2.Profiles.Add"
6156: profile3 = ps2.Profiles.Add(plane1)
6157: stepName = "profile3.Lines2d.AddBy2Points"
6158: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
6159: stepName = "profile3.Lines2d.AddBy2Points"
6160: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
6161: stepName = "profile3.Lines2d.AddBy2Points"
6162: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
6163: stepName = "profile3.Lines2d.AddBy2Points"
6164: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
6165: stepName = "profile3.Relations2d.AddKeypoint"
6166: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
6167: stepName = "profile3.Relations2d.AddKeypoint"
6168: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
6169: stepName = "profile3.Relations2d.AddKeypoint"
6170: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
6171: stepName = "profile3.Relations2d.AddKeypoint"
6172: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
6173: stepName = "profile3.Relations2d.AddFix"
6174: profile3.Relations2d.AddFix(line4)
6175: stepName = "profile3.Relations2d.AddFix"
6176: profile3.Relations2d.AddFix(line6)
6177: stepName = "profile3.Dimensions.Constraint"
6178: profile3.Dimensions.Constraint = False
6179: stepName = "profile3.Dimensions.AddLength"
6180: dimension8 = profile3.Dimensions.AddLength(line4)
6181: stepName = "profile3.Dimensions.AddLength"
6182: dimension9 = profile3.Dimensions.AddLength(line5)
6183: stepName = "profile3.End"
6184: validation10 = profile3.[End](12)
6185: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
6186: stepName = "profile3.Visible"
6187: profile3.Visible = False
6188: stepName = "doc.SetGlobalParameter"
6189: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
6190: stepName = "doc.SetGlobalParameter"
6191: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
6192: stepName = "doc.SetGlobalParameter"
6193: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
6194: stepName = "helpers.BodyVolume"
6195: volume11 = BodyVolume(doc)
6196: stepName = "doc.Models.AddBaseTab"
6197: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
6198: stepName = "helpers.CheckFeature"
6199: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
6200: stepName = "helpers.BodyVolume"
6201: volume12 = BodyVolume(doc)
6202: stepName = "helpers.MultiFlange"
6203: corner13 = MultiFlange(doc, model, "{""edges"":[{""edge"":{""through"":[50,60,2],""dir"":""X""}},{""edge"":{""through"":[100,30,2],""dir"":""Y""}}],""height"":20,""angle"":90,""direction"":""+Z"",""height_datum"":""default"",""bend_position"":""default"",""bend_radius"":1,""corner_relief"":""round"",""corner_relief_size"":4,""corner_gap"":0.5}", 0.002, 0.001, 0.44)
6204: stepName = "helpers.CheckFeature"
6205: CheckFeature(doc, corner13, volume12, "add", "multi-edge flange", False)
            Case "S03b"
6207: stepName = "helpers.BasePlane"
6208: plane1 = BasePlane(doc, "XY")
6209: stepName = "doc.ProfileSets.Add"
6210: ps2 = doc.ProfileSets.Add()
6211: stepName = "ps2.Profiles.Add"
6212: profile3 = ps2.Profiles.Add(plane1)
6213: stepName = "profile3.Lines2d.AddBy2Points"
6214: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
6215: stepName = "profile3.Lines2d.AddBy2Points"
6216: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
6217: stepName = "profile3.Lines2d.AddBy2Points"
6218: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
6219: stepName = "profile3.Lines2d.AddBy2Points"
6220: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
6221: stepName = "profile3.Relations2d.AddKeypoint"
6222: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
6223: stepName = "profile3.Relations2d.AddKeypoint"
6224: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
6225: stepName = "profile3.Relations2d.AddKeypoint"
6226: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
6227: stepName = "profile3.Relations2d.AddKeypoint"
6228: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
6229: stepName = "profile3.Relations2d.AddFix"
6230: profile3.Relations2d.AddFix(line4)
6231: stepName = "profile3.Relations2d.AddFix"
6232: profile3.Relations2d.AddFix(line6)
6233: stepName = "profile3.Dimensions.Constraint"
6234: profile3.Dimensions.Constraint = False
6235: stepName = "profile3.Dimensions.AddLength"
6236: dimension8 = profile3.Dimensions.AddLength(line4)
6237: stepName = "profile3.Dimensions.AddLength"
6238: dimension9 = profile3.Dimensions.AddLength(line5)
6239: stepName = "profile3.End"
6240: validation10 = profile3.[End](12)
6241: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
6242: stepName = "profile3.Visible"
6243: profile3.Visible = False
6244: stepName = "doc.SetGlobalParameter"
6245: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
6246: stepName = "doc.SetGlobalParameter"
6247: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
6248: stepName = "doc.SetGlobalParameter"
6249: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
6250: stepName = "helpers.BodyVolume"
6251: volume11 = BodyVolume(doc)
6252: stepName = "doc.Models.AddBaseTab"
6253: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
6254: stepName = "helpers.CheckFeature"
6255: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
6256: stepName = "helpers.BodyVolume"
6257: volume12 = BodyVolume(doc)
6258: stepName = "helpers.MultiFlange"
6259: corner13 = MultiFlange(doc, model, "{""edges"":[{""edge"":{""through"":[50,60,2],""dir"":""X""}},{""edge"":{""through"":[100,30,2],""dir"":""Y""}}],""height"":20,""angle"":90,""direction"":""+Z"",""height_datum"":""default"",""bend_position"":""default"",""bend_radius"":1,""corner_relief"":""square"",""corner_relief_size"":4,""corner_gap"":0.5}", 0.002, 0.001, 0.44)
6260: stepName = "helpers.CheckFeature"
6261: CheckFeature(doc, corner13, volume12, "add", "multi-edge flange", False)
            Case "S03c"
6263: stepName = "helpers.BasePlane"
6264: plane1 = BasePlane(doc, "XY")
6265: stepName = "doc.ProfileSets.Add"
6266: ps2 = doc.ProfileSets.Add()
6267: stepName = "ps2.Profiles.Add"
6268: profile3 = ps2.Profiles.Add(plane1)
6269: stepName = "profile3.Lines2d.AddBy2Points"
6270: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
6271: stepName = "profile3.Lines2d.AddBy2Points"
6272: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
6273: stepName = "profile3.Lines2d.AddBy2Points"
6274: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
6275: stepName = "profile3.Lines2d.AddBy2Points"
6276: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
6277: stepName = "profile3.Relations2d.AddKeypoint"
6278: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
6279: stepName = "profile3.Relations2d.AddKeypoint"
6280: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
6281: stepName = "profile3.Relations2d.AddKeypoint"
6282: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
6283: stepName = "profile3.Relations2d.AddKeypoint"
6284: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
6285: stepName = "profile3.Relations2d.AddFix"
6286: profile3.Relations2d.AddFix(line4)
6287: stepName = "profile3.Relations2d.AddFix"
6288: profile3.Relations2d.AddFix(line6)
6289: stepName = "profile3.Dimensions.Constraint"
6290: profile3.Dimensions.Constraint = False
6291: stepName = "profile3.Dimensions.AddLength"
6292: dimension8 = profile3.Dimensions.AddLength(line4)
6293: stepName = "profile3.Dimensions.AddLength"
6294: dimension9 = profile3.Dimensions.AddLength(line5)
6295: stepName = "profile3.End"
6296: validation10 = profile3.[End](12)
6297: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
6298: stepName = "profile3.Visible"
6299: profile3.Visible = False
6300: stepName = "doc.SetGlobalParameter"
6301: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
6302: stepName = "doc.SetGlobalParameter"
6303: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
6304: stepName = "doc.SetGlobalParameter"
6305: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
6306: stepName = "helpers.BodyVolume"
6307: volume11 = BodyVolume(doc)
6308: stepName = "doc.Models.AddBaseTab"
6309: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
6310: stepName = "helpers.CheckFeature"
6311: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
6312: stepName = "helpers.BodyVolume"
6313: volume12 = BodyVolume(doc)
6314: stepName = "helpers.MultiFlange"
6315: corner13 = MultiFlange(doc, model, "{""edges"":[{""edge"":{""through"":[50,60,2],""dir"":""X""}},{""edge"":{""through"":[100,30,2],""dir"":""Y""}}],""height"":20,""angle"":90,""direction"":""+Z"",""height_datum"":""default"",""bend_position"":""default"",""bend_radius"":1,""corner_relief"":""tear"",""corner_relief_size"":4,""corner_gap"":0.5}", 0.002, 0.001, 0.44)
6316: stepName = "helpers.CheckFeature"
6317: CheckFeature(doc, corner13, volume12, "add", "multi-edge flange", False)
            Case "S03d"
6319: stepName = "helpers.BasePlane"
6320: plane1 = BasePlane(doc, "XY")
6321: stepName = "doc.ProfileSets.Add"
6322: ps2 = doc.ProfileSets.Add()
6323: stepName = "ps2.Profiles.Add"
6324: profile3 = ps2.Profiles.Add(plane1)
6325: stepName = "profile3.Lines2d.AddBy2Points"
6326: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
6327: stepName = "profile3.Lines2d.AddBy2Points"
6328: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
6329: stepName = "profile3.Lines2d.AddBy2Points"
6330: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
6331: stepName = "profile3.Lines2d.AddBy2Points"
6332: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
6333: stepName = "profile3.Relations2d.AddKeypoint"
6334: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
6335: stepName = "profile3.Relations2d.AddKeypoint"
6336: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
6337: stepName = "profile3.Relations2d.AddKeypoint"
6338: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
6339: stepName = "profile3.Relations2d.AddKeypoint"
6340: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
6341: stepName = "profile3.Relations2d.AddFix"
6342: profile3.Relations2d.AddFix(line4)
6343: stepName = "profile3.Relations2d.AddFix"
6344: profile3.Relations2d.AddFix(line6)
6345: stepName = "profile3.Dimensions.Constraint"
6346: profile3.Dimensions.Constraint = False
6347: stepName = "profile3.Dimensions.AddLength"
6348: dimension8 = profile3.Dimensions.AddLength(line4)
6349: stepName = "profile3.Dimensions.AddLength"
6350: dimension9 = profile3.Dimensions.AddLength(line5)
6351: stepName = "profile3.End"
6352: validation10 = profile3.[End](12)
6353: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
6354: stepName = "profile3.Visible"
6355: profile3.Visible = False
6356: stepName = "doc.SetGlobalParameter"
6357: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
6358: stepName = "doc.SetGlobalParameter"
6359: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
6360: stepName = "doc.SetGlobalParameter"
6361: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
6362: stepName = "helpers.BodyVolume"
6363: volume11 = BodyVolume(doc)
6364: stepName = "doc.Models.AddBaseTab"
6365: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
6366: stepName = "helpers.CheckFeature"
6367: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
6368: stepName = "helpers.BodyVolume"
6369: volume12 = BodyVolume(doc)
6370: stepName = "helpers.MultiFlange"
6371: corner13 = MultiFlange(doc, model, "{""edges"":[{""edge"":{""through"":[50,60,2],""dir"":""X""}},{""edge"":{""through"":[100,30,2],""dir"":""Y""}}],""height"":20,""angle"":90,""direction"":""+Z"",""height_datum"":""default"",""bend_position"":""default"",""bend_radius"":1,""corner_relief"":""round"",""corner_relief_size"":5,""corner_gap"":0.5}", 0.002, 0.001, 0.44)
6372: stepName = "helpers.CheckFeature"
6373: CheckFeature(doc, corner13, volume12, "add", "multi-edge flange", False)
            Case "S03e"
6375: stepName = "helpers.BasePlane"
6376: plane1 = BasePlane(doc, "XY")
6377: stepName = "doc.ProfileSets.Add"
6378: ps2 = doc.ProfileSets.Add()
6379: stepName = "ps2.Profiles.Add"
6380: profile3 = ps2.Profiles.Add(plane1)
6381: stepName = "profile3.Lines2d.AddBy2Points"
6382: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
6383: stepName = "profile3.Lines2d.AddBy2Points"
6384: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
6385: stepName = "profile3.Lines2d.AddBy2Points"
6386: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
6387: stepName = "profile3.Lines2d.AddBy2Points"
6388: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
6389: stepName = "profile3.Relations2d.AddKeypoint"
6390: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
6391: stepName = "profile3.Relations2d.AddKeypoint"
6392: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
6393: stepName = "profile3.Relations2d.AddKeypoint"
6394: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
6395: stepName = "profile3.Relations2d.AddKeypoint"
6396: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
6397: stepName = "profile3.Relations2d.AddFix"
6398: profile3.Relations2d.AddFix(line4)
6399: stepName = "profile3.Relations2d.AddFix"
6400: profile3.Relations2d.AddFix(line6)
6401: stepName = "profile3.Dimensions.Constraint"
6402: profile3.Dimensions.Constraint = False
6403: stepName = "profile3.Dimensions.AddLength"
6404: dimension8 = profile3.Dimensions.AddLength(line4)
6405: stepName = "profile3.Dimensions.AddLength"
6406: dimension9 = profile3.Dimensions.AddLength(line5)
6407: stepName = "profile3.End"
6408: validation10 = profile3.[End](12)
6409: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
6410: stepName = "profile3.Visible"
6411: profile3.Visible = False
6412: stepName = "doc.SetGlobalParameter"
6413: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
6414: stepName = "doc.SetGlobalParameter"
6415: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
6416: stepName = "doc.SetGlobalParameter"
6417: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
6418: stepName = "helpers.BodyVolume"
6419: volume11 = BodyVolume(doc)
6420: stepName = "doc.Models.AddBaseTab"
6421: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
6422: stepName = "helpers.CheckFeature"
6423: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
6424: stepName = "helpers.BodyVolume"
6425: volume12 = BodyVolume(doc)
6426: stepName = "helpers.MultiFlange"
6427: corner13 = MultiFlange(doc, model, "{""edges"":[{""edge"":{""through"":[50,60,2],""dir"":""X""}},{""edge"":{""through"":[100,30,2],""dir"":""Y""}}],""height"":20,""angle"":90,""direction"":""+Z"",""height_datum"":""default"",""bend_position"":""default"",""bend_radius"":1,""corner_relief"":""round"",""corner_relief_size"":4,""corner_gap"":0.8}", 0.002, 0.001, 0.44)
6428: stepName = "helpers.CheckFeature"
6429: CheckFeature(doc, corner13, volume12, "add", "multi-edge flange", False)
            Case "S04a"
6431: stepName = "helpers.BasePlane"
6432: plane1 = BasePlane(doc, "XY")
6433: stepName = "doc.ProfileSets.Add"
6434: ps2 = doc.ProfileSets.Add()
6435: stepName = "ps2.Profiles.Add"
6436: profile3 = ps2.Profiles.Add(plane1)
6437: stepName = "profile3.Lines2d.AddBy2Points"
6438: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
6439: stepName = "profile3.Lines2d.AddBy2Points"
6440: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
6441: stepName = "profile3.Lines2d.AddBy2Points"
6442: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
6443: stepName = "profile3.Lines2d.AddBy2Points"
6444: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
6445: stepName = "profile3.Relations2d.AddKeypoint"
6446: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
6447: stepName = "profile3.Relations2d.AddKeypoint"
6448: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
6449: stepName = "profile3.Relations2d.AddKeypoint"
6450: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
6451: stepName = "profile3.Relations2d.AddKeypoint"
6452: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
6453: stepName = "profile3.Relations2d.AddFix"
6454: profile3.Relations2d.AddFix(line4)
6455: stepName = "profile3.Relations2d.AddFix"
6456: profile3.Relations2d.AddFix(line6)
6457: stepName = "profile3.Dimensions.Constraint"
6458: profile3.Dimensions.Constraint = False
6459: stepName = "profile3.Dimensions.AddLength"
6460: dimension8 = profile3.Dimensions.AddLength(line4)
6461: stepName = "profile3.Dimensions.AddLength"
6462: dimension9 = profile3.Dimensions.AddLength(line5)
6463: stepName = "profile3.End"
6464: validation10 = profile3.[End](12)
6465: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
6466: stepName = "profile3.Visible"
6467: profile3.Visible = False
6468: stepName = "doc.SetGlobalParameter"
6469: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
6470: stepName = "doc.SetGlobalParameter"
6471: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
6472: stepName = "doc.SetGlobalParameter"
6473: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
6474: stepName = "helpers.BodyVolume"
6475: volume11 = BodyVolume(doc)
6476: stepName = "doc.Models.AddBaseTab"
6477: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
6478: stepName = "helpers.CheckFeature"
6479: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
6480: stepName = "helpers.EdgeAt"
6481: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
6482: stepName = "helpers.FlangeDiagnostic"
6483: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
6484: stepName = "helpers.BodyVolume"
6485: volume15 = BodyVolume(doc)
6486: stepName = "model.MultiEdgeFlanges.Add"
6487: array89 = TypedArray("Object", New Object() {edge12})
6488: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array89, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
6489: stepName = "helpers.CheckFeature"
6490: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
6491: stepName = "helpers.BodyVolume"
6492: volume16 = BodyVolume(doc)
6493: stepName = "helpers.MakeHem"
6494: hem17 = MakeHem(doc, model, "single", "-Y", 0.001, 0.008, 0.002, 0.44)
6495: stepName = "helpers.CheckFeature"
6496: CheckFeature(doc, hem17, volume16, "add", "hem", False)
            Case "S04b"
6498: stepName = "helpers.BasePlane"
6499: plane1 = BasePlane(doc, "XY")
6500: stepName = "doc.ProfileSets.Add"
6501: ps2 = doc.ProfileSets.Add()
6502: stepName = "ps2.Profiles.Add"
6503: profile3 = ps2.Profiles.Add(plane1)
6504: stepName = "profile3.Lines2d.AddBy2Points"
6505: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
6506: stepName = "profile3.Lines2d.AddBy2Points"
6507: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
6508: stepName = "profile3.Lines2d.AddBy2Points"
6509: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
6510: stepName = "profile3.Lines2d.AddBy2Points"
6511: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
6512: stepName = "profile3.Relations2d.AddKeypoint"
6513: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
6514: stepName = "profile3.Relations2d.AddKeypoint"
6515: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
6516: stepName = "profile3.Relations2d.AddKeypoint"
6517: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
6518: stepName = "profile3.Relations2d.AddKeypoint"
6519: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
6520: stepName = "profile3.Relations2d.AddFix"
6521: profile3.Relations2d.AddFix(line4)
6522: stepName = "profile3.Relations2d.AddFix"
6523: profile3.Relations2d.AddFix(line6)
6524: stepName = "profile3.Dimensions.Constraint"
6525: profile3.Dimensions.Constraint = False
6526: stepName = "profile3.Dimensions.AddLength"
6527: dimension8 = profile3.Dimensions.AddLength(line4)
6528: stepName = "profile3.Dimensions.AddLength"
6529: dimension9 = profile3.Dimensions.AddLength(line5)
6530: stepName = "profile3.End"
6531: validation10 = profile3.[End](12)
6532: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
6533: stepName = "profile3.Visible"
6534: profile3.Visible = False
6535: stepName = "doc.SetGlobalParameter"
6536: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
6537: stepName = "doc.SetGlobalParameter"
6538: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
6539: stepName = "doc.SetGlobalParameter"
6540: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
6541: stepName = "helpers.BodyVolume"
6542: volume11 = BodyVolume(doc)
6543: stepName = "doc.Models.AddBaseTab"
6544: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
6545: stepName = "helpers.CheckFeature"
6546: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
6547: stepName = "helpers.EdgeAt"
6548: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
6549: stepName = "helpers.FlangeDiagnostic"
6550: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
6551: stepName = "helpers.BodyVolume"
6552: volume15 = BodyVolume(doc)
6553: stepName = "model.MultiEdgeFlanges.Add"
6554: array90 = TypedArray("Object", New Object() {edge12})
6555: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array90, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
6556: stepName = "helpers.CheckFeature"
6557: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
6558: stepName = "helpers.BodyVolume"
6559: volume16 = BodyVolume(doc)
6560: stepName = "helpers.MakeHem"
6561: hem17 = MakeHem(doc, model, "single", "-Y", 0.0015, 0.008, 0.002, 0.44)
6562: stepName = "helpers.CheckFeature"
6563: CheckFeature(doc, hem17, volume16, "add", "hem", False)
            Case "S04c"
6565: stepName = "helpers.BasePlane"
6566: plane1 = BasePlane(doc, "XY")
6567: stepName = "doc.ProfileSets.Add"
6568: ps2 = doc.ProfileSets.Add()
6569: stepName = "ps2.Profiles.Add"
6570: profile3 = ps2.Profiles.Add(plane1)
6571: stepName = "profile3.Lines2d.AddBy2Points"
6572: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
6573: stepName = "profile3.Lines2d.AddBy2Points"
6574: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
6575: stepName = "profile3.Lines2d.AddBy2Points"
6576: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
6577: stepName = "profile3.Lines2d.AddBy2Points"
6578: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
6579: stepName = "profile3.Relations2d.AddKeypoint"
6580: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
6581: stepName = "profile3.Relations2d.AddKeypoint"
6582: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
6583: stepName = "profile3.Relations2d.AddKeypoint"
6584: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
6585: stepName = "profile3.Relations2d.AddKeypoint"
6586: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
6587: stepName = "profile3.Relations2d.AddFix"
6588: profile3.Relations2d.AddFix(line4)
6589: stepName = "profile3.Relations2d.AddFix"
6590: profile3.Relations2d.AddFix(line6)
6591: stepName = "profile3.Dimensions.Constraint"
6592: profile3.Dimensions.Constraint = False
6593: stepName = "profile3.Dimensions.AddLength"
6594: dimension8 = profile3.Dimensions.AddLength(line4)
6595: stepName = "profile3.Dimensions.AddLength"
6596: dimension9 = profile3.Dimensions.AddLength(line5)
6597: stepName = "profile3.End"
6598: validation10 = profile3.[End](12)
6599: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
6600: stepName = "profile3.Visible"
6601: profile3.Visible = False
6602: stepName = "doc.SetGlobalParameter"
6603: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
6604: stepName = "doc.SetGlobalParameter"
6605: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
6606: stepName = "doc.SetGlobalParameter"
6607: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
6608: stepName = "helpers.BodyVolume"
6609: volume11 = BodyVolume(doc)
6610: stepName = "doc.Models.AddBaseTab"
6611: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
6612: stepName = "helpers.CheckFeature"
6613: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
6614: stepName = "helpers.EdgeAt"
6615: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
6616: stepName = "helpers.FlangeDiagnostic"
6617: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
6618: stepName = "helpers.BodyVolume"
6619: volume15 = BodyVolume(doc)
6620: stepName = "model.MultiEdgeFlanges.Add"
6621: array91 = TypedArray("Object", New Object() {edge12})
6622: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array91, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
6623: stepName = "helpers.CheckFeature"
6624: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
6625: stepName = "helpers.BodyVolume"
6626: volume16 = BodyVolume(doc)
6627: stepName = "helpers.MakeHem"
6628: hem17 = MakeHem(doc, model, "double", "-Y", -1.0, -1.0, 0.002, 0.44)
6629: stepName = "helpers.CheckFeature"
6630: CheckFeature(doc, hem17, volume16, "add", "hem", False)
            Case "S04d"
6632: stepName = "helpers.BasePlane"
6633: plane1 = BasePlane(doc, "XY")
6634: stepName = "doc.ProfileSets.Add"
6635: ps2 = doc.ProfileSets.Add()
6636: stepName = "ps2.Profiles.Add"
6637: profile3 = ps2.Profiles.Add(plane1)
6638: stepName = "profile3.Lines2d.AddBy2Points"
6639: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
6640: stepName = "profile3.Lines2d.AddBy2Points"
6641: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
6642: stepName = "profile3.Lines2d.AddBy2Points"
6643: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
6644: stepName = "profile3.Lines2d.AddBy2Points"
6645: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
6646: stepName = "profile3.Relations2d.AddKeypoint"
6647: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
6648: stepName = "profile3.Relations2d.AddKeypoint"
6649: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
6650: stepName = "profile3.Relations2d.AddKeypoint"
6651: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
6652: stepName = "profile3.Relations2d.AddKeypoint"
6653: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
6654: stepName = "profile3.Relations2d.AddFix"
6655: profile3.Relations2d.AddFix(line4)
6656: stepName = "profile3.Relations2d.AddFix"
6657: profile3.Relations2d.AddFix(line6)
6658: stepName = "profile3.Dimensions.Constraint"
6659: profile3.Dimensions.Constraint = False
6660: stepName = "profile3.Dimensions.AddLength"
6661: dimension8 = profile3.Dimensions.AddLength(line4)
6662: stepName = "profile3.Dimensions.AddLength"
6663: dimension9 = profile3.Dimensions.AddLength(line5)
6664: stepName = "profile3.End"
6665: validation10 = profile3.[End](12)
6666: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
6667: stepName = "profile3.Visible"
6668: profile3.Visible = False
6669: stepName = "doc.SetGlobalParameter"
6670: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
6671: stepName = "doc.SetGlobalParameter"
6672: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
6673: stepName = "doc.SetGlobalParameter"
6674: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
6675: stepName = "helpers.BodyVolume"
6676: volume11 = BodyVolume(doc)
6677: stepName = "doc.Models.AddBaseTab"
6678: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
6679: stepName = "helpers.CheckFeature"
6680: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
6681: stepName = "helpers.EdgeAt"
6682: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
6683: stepName = "helpers.FlangeDiagnostic"
6684: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
6685: stepName = "helpers.BodyVolume"
6686: volume15 = BodyVolume(doc)
6687: stepName = "model.MultiEdgeFlanges.Add"
6688: array92 = TypedArray("Object", New Object() {edge12})
6689: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array92, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
6690: stepName = "helpers.CheckFeature"
6691: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
6692: stepName = "helpers.BodyVolume"
6693: volume16 = BodyVolume(doc)
6694: stepName = "helpers.MakeHem"
6695: hem17 = MakeHem(doc, model, "teardrop", "-Y", -1.0, -1.0, 0.002, 0.44)
6696: stepName = "helpers.CheckFeature"
6697: CheckFeature(doc, hem17, volume16, "add", "hem", False)
            Case "S04e"
6699: stepName = "helpers.BasePlane"
6700: plane1 = BasePlane(doc, "XY")
6701: stepName = "doc.ProfileSets.Add"
6702: ps2 = doc.ProfileSets.Add()
6703: stepName = "ps2.Profiles.Add"
6704: profile3 = ps2.Profiles.Add(plane1)
6705: stepName = "profile3.Lines2d.AddBy2Points"
6706: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
6707: stepName = "profile3.Lines2d.AddBy2Points"
6708: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
6709: stepName = "profile3.Lines2d.AddBy2Points"
6710: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
6711: stepName = "profile3.Lines2d.AddBy2Points"
6712: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
6713: stepName = "profile3.Relations2d.AddKeypoint"
6714: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
6715: stepName = "profile3.Relations2d.AddKeypoint"
6716: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
6717: stepName = "profile3.Relations2d.AddKeypoint"
6718: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
6719: stepName = "profile3.Relations2d.AddKeypoint"
6720: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
6721: stepName = "profile3.Relations2d.AddFix"
6722: profile3.Relations2d.AddFix(line4)
6723: stepName = "profile3.Relations2d.AddFix"
6724: profile3.Relations2d.AddFix(line6)
6725: stepName = "profile3.Dimensions.Constraint"
6726: profile3.Dimensions.Constraint = False
6727: stepName = "profile3.Dimensions.AddLength"
6728: dimension8 = profile3.Dimensions.AddLength(line4)
6729: stepName = "profile3.Dimensions.AddLength"
6730: dimension9 = profile3.Dimensions.AddLength(line5)
6731: stepName = "profile3.End"
6732: validation10 = profile3.[End](12)
6733: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
6734: stepName = "profile3.Visible"
6735: profile3.Visible = False
6736: stepName = "doc.SetGlobalParameter"
6737: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
6738: stepName = "doc.SetGlobalParameter"
6739: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
6740: stepName = "doc.SetGlobalParameter"
6741: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
6742: stepName = "helpers.BodyVolume"
6743: volume11 = BodyVolume(doc)
6744: stepName = "doc.Models.AddBaseTab"
6745: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
6746: stepName = "helpers.CheckFeature"
6747: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
6748: stepName = "helpers.EdgeAt"
6749: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
6750: stepName = "helpers.FlangeDiagnostic"
6751: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
6752: stepName = "helpers.BodyVolume"
6753: volume15 = BodyVolume(doc)
6754: stepName = "model.MultiEdgeFlanges.Add"
6755: array93 = TypedArray("Object", New Object() {edge12})
6756: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array93, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
6757: stepName = "helpers.CheckFeature"
6758: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
6759: stepName = "helpers.BodyVolume"
6760: volume16 = BodyVolume(doc)
6761: stepName = "helpers.MakeHem"
6762: hem17 = MakeHem(doc, model, "rolled", "-Y", -1.0, -1.0, 0.002, 0.44)
6763: stepName = "helpers.CheckFeature"
6764: CheckFeature(doc, hem17, volume16, "add", "hem", False)
            Case "S04f"
6766: stepName = "helpers.BasePlane"
6767: plane1 = BasePlane(doc, "XY")
6768: stepName = "doc.ProfileSets.Add"
6769: ps2 = doc.ProfileSets.Add()
6770: stepName = "ps2.Profiles.Add"
6771: profile3 = ps2.Profiles.Add(plane1)
6772: stepName = "profile3.Lines2d.AddBy2Points"
6773: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
6774: stepName = "profile3.Lines2d.AddBy2Points"
6775: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
6776: stepName = "profile3.Lines2d.AddBy2Points"
6777: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
6778: stepName = "profile3.Lines2d.AddBy2Points"
6779: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
6780: stepName = "profile3.Relations2d.AddKeypoint"
6781: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
6782: stepName = "profile3.Relations2d.AddKeypoint"
6783: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
6784: stepName = "profile3.Relations2d.AddKeypoint"
6785: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
6786: stepName = "profile3.Relations2d.AddKeypoint"
6787: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
6788: stepName = "profile3.Relations2d.AddFix"
6789: profile3.Relations2d.AddFix(line4)
6790: stepName = "profile3.Relations2d.AddFix"
6791: profile3.Relations2d.AddFix(line6)
6792: stepName = "profile3.Dimensions.Constraint"
6793: profile3.Dimensions.Constraint = False
6794: stepName = "profile3.Dimensions.AddLength"
6795: dimension8 = profile3.Dimensions.AddLength(line4)
6796: stepName = "profile3.Dimensions.AddLength"
6797: dimension9 = profile3.Dimensions.AddLength(line5)
6798: stepName = "profile3.End"
6799: validation10 = profile3.[End](12)
6800: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
6801: stepName = "profile3.Visible"
6802: profile3.Visible = False
6803: stepName = "doc.SetGlobalParameter"
6804: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
6805: stepName = "doc.SetGlobalParameter"
6806: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
6807: stepName = "doc.SetGlobalParameter"
6808: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
6809: stepName = "helpers.BodyVolume"
6810: volume11 = BodyVolume(doc)
6811: stepName = "doc.Models.AddBaseTab"
6812: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
6813: stepName = "helpers.CheckFeature"
6814: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
6815: stepName = "helpers.EdgeAt"
6816: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
6817: stepName = "helpers.FlangeDiagnostic"
6818: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
6819: stepName = "helpers.BodyVolume"
6820: volume15 = BodyVolume(doc)
6821: stepName = "model.MultiEdgeFlanges.Add"
6822: array94 = TypedArray("Object", New Object() {edge12})
6823: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array94, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
6824: stepName = "helpers.CheckFeature"
6825: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
6826: stepName = "helpers.BodyVolume"
6827: volume16 = BodyVolume(doc)
6828: stepName = "helpers.MakeHem"
6829: hem17 = MakeHem(doc, model, "single", "+Y", 0.001, 0.008, 0.002, 0.44)
6830: stepName = "helpers.CheckFeature"
6831: CheckFeature(doc, hem17, volume16, "add", "hem", False)
            Case "S04g"
6833: stepName = "helpers.BasePlane"
6834: plane1 = BasePlane(doc, "XY")
6835: stepName = "doc.ProfileSets.Add"
6836: ps2 = doc.ProfileSets.Add()
6837: stepName = "ps2.Profiles.Add"
6838: profile3 = ps2.Profiles.Add(plane1)
6839: stepName = "profile3.Lines2d.AddBy2Points"
6840: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
6841: stepName = "profile3.Lines2d.AddBy2Points"
6842: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
6843: stepName = "profile3.Lines2d.AddBy2Points"
6844: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
6845: stepName = "profile3.Lines2d.AddBy2Points"
6846: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
6847: stepName = "profile3.Relations2d.AddKeypoint"
6848: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
6849: stepName = "profile3.Relations2d.AddKeypoint"
6850: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
6851: stepName = "profile3.Relations2d.AddKeypoint"
6852: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
6853: stepName = "profile3.Relations2d.AddKeypoint"
6854: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
6855: stepName = "profile3.Relations2d.AddFix"
6856: profile3.Relations2d.AddFix(line4)
6857: stepName = "profile3.Relations2d.AddFix"
6858: profile3.Relations2d.AddFix(line6)
6859: stepName = "profile3.Dimensions.Constraint"
6860: profile3.Dimensions.Constraint = False
6861: stepName = "profile3.Dimensions.AddLength"
6862: dimension8 = profile3.Dimensions.AddLength(line4)
6863: stepName = "profile3.Dimensions.AddLength"
6864: dimension9 = profile3.Dimensions.AddLength(line5)
6865: stepName = "profile3.End"
6866: validation10 = profile3.[End](12)
6867: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
6868: stepName = "profile3.Visible"
6869: profile3.Visible = False
6870: stepName = "doc.SetGlobalParameter"
6871: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
6872: stepName = "doc.SetGlobalParameter"
6873: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
6874: stepName = "doc.SetGlobalParameter"
6875: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
6876: stepName = "helpers.BodyVolume"
6877: volume11 = BodyVolume(doc)
6878: stepName = "doc.Models.AddBaseTab"
6879: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
6880: stepName = "helpers.CheckFeature"
6881: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
6882: stepName = "helpers.EdgeAt"
6883: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
6884: stepName = "helpers.FlangeDiagnostic"
6885: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
6886: stepName = "helpers.BodyVolume"
6887: volume15 = BodyVolume(doc)
6888: stepName = "model.MultiEdgeFlanges.Add"
6889: array95 = TypedArray("Object", New Object() {edge12})
6890: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array95, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
6891: stepName = "helpers.CheckFeature"
6892: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
6893: stepName = "helpers.BodyVolume"
6894: volume16 = BodyVolume(doc)
6895: stepName = "helpers.MakeHem"
6896: hem17 = MakeHem(doc, model, "single", "-Y", 0.001, 0.012, 0.002, 0.44)
6897: stepName = "helpers.CheckFeature"
6898: CheckFeature(doc, hem17, volume16, "add", "hem", False)
            Case "S05a"
6900: stepName = "helpers.BasePlane"
6901: plane1 = BasePlane(doc, "XY")
6902: stepName = "doc.ProfileSets.Add"
6903: ps2 = doc.ProfileSets.Add()
6904: stepName = "ps2.Profiles.Add"
6905: profile3 = ps2.Profiles.Add(plane1)
6906: stepName = "profile3.Lines2d.AddBy2Points"
6907: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
6908: stepName = "profile3.Lines2d.AddBy2Points"
6909: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
6910: stepName = "profile3.Lines2d.AddBy2Points"
6911: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
6912: stepName = "profile3.Lines2d.AddBy2Points"
6913: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
6914: stepName = "profile3.Relations2d.AddKeypoint"
6915: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
6916: stepName = "profile3.Relations2d.AddKeypoint"
6917: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
6918: stepName = "profile3.Relations2d.AddKeypoint"
6919: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
6920: stepName = "profile3.Relations2d.AddKeypoint"
6921: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
6922: stepName = "profile3.Relations2d.AddFix"
6923: profile3.Relations2d.AddFix(line4)
6924: stepName = "profile3.Relations2d.AddFix"
6925: profile3.Relations2d.AddFix(line6)
6926: stepName = "profile3.Dimensions.Constraint"
6927: profile3.Dimensions.Constraint = False
6928: stepName = "profile3.Dimensions.AddLength"
6929: dimension8 = profile3.Dimensions.AddLength(line4)
6930: stepName = "profile3.Dimensions.AddLength"
6931: dimension9 = profile3.Dimensions.AddLength(line5)
6932: stepName = "profile3.End"
6933: validation10 = profile3.[End](12)
6934: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
6935: stepName = "profile3.Visible"
6936: profile3.Visible = False
6937: stepName = "doc.SetGlobalParameter"
6938: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
6939: stepName = "doc.SetGlobalParameter"
6940: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
6941: stepName = "doc.SetGlobalParameter"
6942: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
6943: stepName = "helpers.BodyVolume"
6944: volume11 = BodyVolume(doc)
6945: stepName = "doc.Models.AddBaseTab"
6946: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
6947: stepName = "helpers.CheckFeature"
6948: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
6949: stepName = "helpers.BodyVolume"
6950: volume12 = BodyVolume(doc)
6951: stepName = "helpers.MultiFlange"
6952: corner13 = MultiFlange(doc, model, "{""edges"":[{""edge"":{""through"":[50,60,2],""dir"":""X""}},{""edge"":{""through"":[100,30,2],""dir"":""Y""}}],""height"":20,""angle"":90,""direction"":""+Z"",""height_datum"":""default"",""bend_position"":""default"",""bend_radius"":1,""corner_relief"":""round"",""corner_relief_size"":4,""corner_gap"":0.5}", 0.002, 0.001, 0.44)
6953: stepName = "helpers.CheckFeature"
6954: CheckFeature(doc, corner13, volume12, "add", "multi-edge flange", False)
6955: stepName = "helpers.MakeFlatPattern"
6956: MakeFlatPattern(doc, model)
            Case "S06a"
6958: stepName = "helpers.BasePlane"
6959: plane1 = BasePlane(doc, "XY")
6960: stepName = "doc.ProfileSets.Add"
6961: ps2 = doc.ProfileSets.Add()
6962: stepName = "ps2.Profiles.Add"
6963: profile3 = ps2.Profiles.Add(plane1)
6964: stepName = "profile3.Lines2d.AddBy2Points"
6965: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
6966: stepName = "profile3.Lines2d.AddBy2Points"
6967: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
6968: stepName = "profile3.Lines2d.AddBy2Points"
6969: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
6970: stepName = "profile3.Lines2d.AddBy2Points"
6971: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
6972: stepName = "profile3.Relations2d.AddKeypoint"
6973: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
6974: stepName = "profile3.Relations2d.AddKeypoint"
6975: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
6976: stepName = "profile3.Relations2d.AddKeypoint"
6977: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
6978: stepName = "profile3.Relations2d.AddKeypoint"
6979: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
6980: stepName = "profile3.Relations2d.AddFix"
6981: profile3.Relations2d.AddFix(line4)
6982: stepName = "profile3.Relations2d.AddFix"
6983: profile3.Relations2d.AddFix(line6)
6984: stepName = "profile3.Dimensions.Constraint"
6985: profile3.Dimensions.Constraint = False
6986: stepName = "profile3.Dimensions.AddLength"
6987: dimension8 = profile3.Dimensions.AddLength(line4)
6988: stepName = "profile3.Dimensions.AddLength"
6989: dimension9 = profile3.Dimensions.AddLength(line5)
6990: stepName = "profile3.End"
6991: validation10 = profile3.[End](12)
6992: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
6993: stepName = "profile3.Visible"
6994: profile3.Visible = False
6995: stepName = "doc.SetGlobalParameter"
6996: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
6997: stepName = "doc.SetGlobalParameter"
6998: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
6999: stepName = "doc.SetGlobalParameter"
7000: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
7001: stepName = "helpers.BodyVolume"
7002: volume11 = BodyVolume(doc)
7003: stepName = "doc.Models.AddBaseTab"
7004: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
7005: stepName = "helpers.CheckFeature"
7006: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
7007: stepName = "helpers.EdgeAt"
7008: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
7009: stepName = "helpers.FlangeDiagnostic"
7010: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
7011: stepName = "helpers.BodyVolume"
7012: volume15 = BodyVolume(doc)
7013: stepName = "model.MultiEdgeFlanges.Add"
7014: array96 = TypedArray("Object", New Object() {edge12})
7015: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array96, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), ApiConstant("FlangeFeatureConstants", "seFlangeBendReliefRound"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
7016: stepName = "helpers.CheckFeature"
7017: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
7018: stepName = "helpers.FlangeRelief"
7019: FlangeRelief(flange14, "round", 0.003, -1.0)
            Case "S06b"
7021: stepName = "helpers.BasePlane"
7022: plane1 = BasePlane(doc, "XY")
7023: stepName = "doc.ProfileSets.Add"
7024: ps2 = doc.ProfileSets.Add()
7025: stepName = "ps2.Profiles.Add"
7026: profile3 = ps2.Profiles.Add(plane1)
7027: stepName = "profile3.Lines2d.AddBy2Points"
7028: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
7029: stepName = "profile3.Lines2d.AddBy2Points"
7030: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
7031: stepName = "profile3.Lines2d.AddBy2Points"
7032: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
7033: stepName = "profile3.Lines2d.AddBy2Points"
7034: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
7035: stepName = "profile3.Relations2d.AddKeypoint"
7036: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
7037: stepName = "profile3.Relations2d.AddKeypoint"
7038: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
7039: stepName = "profile3.Relations2d.AddKeypoint"
7040: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
7041: stepName = "profile3.Relations2d.AddKeypoint"
7042: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
7043: stepName = "profile3.Relations2d.AddFix"
7044: profile3.Relations2d.AddFix(line4)
7045: stepName = "profile3.Relations2d.AddFix"
7046: profile3.Relations2d.AddFix(line6)
7047: stepName = "profile3.Dimensions.Constraint"
7048: profile3.Dimensions.Constraint = False
7049: stepName = "profile3.Dimensions.AddLength"
7050: dimension8 = profile3.Dimensions.AddLength(line4)
7051: stepName = "profile3.Dimensions.AddLength"
7052: dimension9 = profile3.Dimensions.AddLength(line5)
7053: stepName = "profile3.End"
7054: validation10 = profile3.[End](12)
7055: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
7056: stepName = "profile3.Visible"
7057: profile3.Visible = False
7058: stepName = "doc.SetGlobalParameter"
7059: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
7060: stepName = "doc.SetGlobalParameter"
7061: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
7062: stepName = "doc.SetGlobalParameter"
7063: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
7064: stepName = "helpers.BodyVolume"
7065: volume11 = BodyVolume(doc)
7066: stepName = "doc.Models.AddBaseTab"
7067: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
7068: stepName = "helpers.CheckFeature"
7069: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
7070: stepName = "helpers.EdgeAt"
7071: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
7072: stepName = "helpers.FlangeDiagnostic"
7073: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
7074: stepName = "helpers.BodyVolume"
7075: volume15 = BodyVolume(doc)
7076: stepName = "model.MultiEdgeFlanges.Add"
7077: array97 = TypedArray("Object", New Object() {edge12})
7078: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array97, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
7079: stepName = "helpers.CheckFeature"
7080: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
7081: stepName = "helpers.FlangeRelief"
7082: FlangeRelief(flange14, "straight", 0.003, -1.0)
            Case "S06c"
7084: stepName = "helpers.BasePlane"
7085: plane1 = BasePlane(doc, "XY")
7086: stepName = "doc.ProfileSets.Add"
7087: ps2 = doc.ProfileSets.Add()
7088: stepName = "ps2.Profiles.Add"
7089: profile3 = ps2.Profiles.Add(plane1)
7090: stepName = "profile3.Lines2d.AddBy2Points"
7091: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
7092: stepName = "profile3.Lines2d.AddBy2Points"
7093: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
7094: stepName = "profile3.Lines2d.AddBy2Points"
7095: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
7096: stepName = "profile3.Lines2d.AddBy2Points"
7097: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
7098: stepName = "profile3.Relations2d.AddKeypoint"
7099: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
7100: stepName = "profile3.Relations2d.AddKeypoint"
7101: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
7102: stepName = "profile3.Relations2d.AddKeypoint"
7103: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
7104: stepName = "profile3.Relations2d.AddKeypoint"
7105: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
7106: stepName = "profile3.Relations2d.AddFix"
7107: profile3.Relations2d.AddFix(line4)
7108: stepName = "profile3.Relations2d.AddFix"
7109: profile3.Relations2d.AddFix(line6)
7110: stepName = "profile3.Dimensions.Constraint"
7111: profile3.Dimensions.Constraint = False
7112: stepName = "profile3.Dimensions.AddLength"
7113: dimension8 = profile3.Dimensions.AddLength(line4)
7114: stepName = "profile3.Dimensions.AddLength"
7115: dimension9 = profile3.Dimensions.AddLength(line5)
7116: stepName = "profile3.End"
7117: validation10 = profile3.[End](12)
7118: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
7119: stepName = "profile3.Visible"
7120: profile3.Visible = False
7121: stepName = "doc.SetGlobalParameter"
7122: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
7123: stepName = "doc.SetGlobalParameter"
7124: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
7125: stepName = "doc.SetGlobalParameter"
7126: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
7127: stepName = "helpers.BodyVolume"
7128: volume11 = BodyVolume(doc)
7129: stepName = "doc.Models.AddBaseTab"
7130: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
7131: stepName = "helpers.CheckFeature"
7132: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
7133: stepName = "helpers.EdgeAt"
7134: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
7135: stepName = "helpers.FlangeDiagnostic"
7136: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
7137: stepName = "helpers.BodyVolume"
7138: volume15 = BodyVolume(doc)
7139: stepName = "model.MultiEdgeFlanges.Add"
7140: array98 = TypedArray("Object", New Object() {edge12})
7141: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array98, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
7142: stepName = "helpers.CheckFeature"
7143: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
7144: stepName = "helpers.FlangeRelief"
7145: FlangeRelief(flange14, "default", 0.003, -1.0)
            Case "S06d"
7147: stepName = "helpers.BasePlane"
7148: plane1 = BasePlane(doc, "XY")
7149: stepName = "doc.ProfileSets.Add"
7150: ps2 = doc.ProfileSets.Add()
7151: stepName = "ps2.Profiles.Add"
7152: profile3 = ps2.Profiles.Add(plane1)
7153: stepName = "profile3.Lines2d.AddBy2Points"
7154: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
7155: stepName = "profile3.Lines2d.AddBy2Points"
7156: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
7157: stepName = "profile3.Lines2d.AddBy2Points"
7158: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
7159: stepName = "profile3.Lines2d.AddBy2Points"
7160: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
7161: stepName = "profile3.Relations2d.AddKeypoint"
7162: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
7163: stepName = "profile3.Relations2d.AddKeypoint"
7164: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
7165: stepName = "profile3.Relations2d.AddKeypoint"
7166: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
7167: stepName = "profile3.Relations2d.AddKeypoint"
7168: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
7169: stepName = "profile3.Relations2d.AddFix"
7170: profile3.Relations2d.AddFix(line4)
7171: stepName = "profile3.Relations2d.AddFix"
7172: profile3.Relations2d.AddFix(line6)
7173: stepName = "profile3.Dimensions.Constraint"
7174: profile3.Dimensions.Constraint = False
7175: stepName = "profile3.Dimensions.AddLength"
7176: dimension8 = profile3.Dimensions.AddLength(line4)
7177: stepName = "profile3.Dimensions.AddLength"
7178: dimension9 = profile3.Dimensions.AddLength(line5)
7179: stepName = "profile3.End"
7180: validation10 = profile3.[End](12)
7181: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
7182: stepName = "profile3.Visible"
7183: profile3.Visible = False
7184: stepName = "doc.SetGlobalParameter"
7185: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
7186: stepName = "doc.SetGlobalParameter"
7187: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
7188: stepName = "doc.SetGlobalParameter"
7189: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
7190: stepName = "helpers.BodyVolume"
7191: volume11 = BodyVolume(doc)
7192: stepName = "doc.Models.AddBaseTab"
7193: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
7194: stepName = "helpers.CheckFeature"
7195: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
7196: stepName = "helpers.EdgeAt"
7197: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
7198: stepName = "helpers.FlangeDiagnostic"
7199: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
7200: stepName = "helpers.BodyVolume"
7201: volume15 = BodyVolume(doc)
7202: stepName = "model.MultiEdgeFlanges.Add"
7203: array99 = TypedArray("Object", New Object() {edge12})
7204: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array99, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), ApiConstant("FlangeFeatureConstants", "seFlangeBendReliefRound"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
7205: stepName = "helpers.CheckFeature"
7206: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
7207: stepName = "helpers.FlangeRelief"
7208: FlangeRelief(flange14, "round", -1.0, -1.0)
            Case "S07a"
7210: stepName = "helpers.BasePlane"
7211: plane1 = BasePlane(doc, "XY")
7212: stepName = "doc.ProfileSets.Add"
7213: ps2 = doc.ProfileSets.Add()
7214: stepName = "ps2.Profiles.Add"
7215: profile3 = ps2.Profiles.Add(plane1)
7216: stepName = "profile3.Lines2d.AddBy2Points"
7217: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
7218: stepName = "profile3.Lines2d.AddBy2Points"
7219: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
7220: stepName = "profile3.Lines2d.AddBy2Points"
7221: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
7222: stepName = "profile3.Lines2d.AddBy2Points"
7223: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
7224: stepName = "profile3.Relations2d.AddKeypoint"
7225: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
7226: stepName = "profile3.Relations2d.AddKeypoint"
7227: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
7228: stepName = "profile3.Relations2d.AddKeypoint"
7229: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
7230: stepName = "profile3.Relations2d.AddKeypoint"
7231: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
7232: stepName = "profile3.Relations2d.AddFix"
7233: profile3.Relations2d.AddFix(line4)
7234: stepName = "profile3.Relations2d.AddFix"
7235: profile3.Relations2d.AddFix(line6)
7236: stepName = "profile3.Dimensions.Constraint"
7237: profile3.Dimensions.Constraint = False
7238: stepName = "profile3.Dimensions.AddLength"
7239: dimension8 = profile3.Dimensions.AddLength(line4)
7240: stepName = "profile3.Dimensions.AddLength"
7241: dimension9 = profile3.Dimensions.AddLength(line5)
7242: stepName = "profile3.End"
7243: validation10 = profile3.[End](12)
7244: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
7245: stepName = "profile3.Visible"
7246: profile3.Visible = False
7247: stepName = "doc.SetGlobalParameter"
7248: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
7249: stepName = "doc.SetGlobalParameter"
7250: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
7251: stepName = "doc.SetGlobalParameter"
7252: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
7253: stepName = "helpers.BodyVolume"
7254: volume11 = BodyVolume(doc)
7255: stepName = "doc.Models.AddBaseTab"
7256: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
7257: stepName = "helpers.CheckFeature"
7258: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
7259: stepName = "helpers.EdgeAt"
7260: edge12 = EdgeAt(model, 0.1, 0.06, 0.001, 2)
7261: stepName = "helpers.BodyVolume"
7262: volume14 = BodyVolume(doc)
7263: stepName = "model.Rounds.Add"
7264: array100 = TypedArray("Edge", New Object() {edge12})
7265: array101 = TypedArray("Double", New Object() {0.003})
7266: round13 = model.Rounds.Add(1, array100, array101)
7267: stepName = "helpers.CheckFeature"
7268: CheckFeature(doc, round13, volume14, "change", "model.Rounds.Add", False)
            Case "S07b"
7270: stepName = "helpers.BasePlane"
7271: plane1 = BasePlane(doc, "XY")
7272: stepName = "doc.ProfileSets.Add"
7273: ps2 = doc.ProfileSets.Add()
7274: stepName = "ps2.Profiles.Add"
7275: profile3 = ps2.Profiles.Add(plane1)
7276: stepName = "profile3.Lines2d.AddBy2Points"
7277: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
7278: stepName = "profile3.Lines2d.AddBy2Points"
7279: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
7280: stepName = "profile3.Lines2d.AddBy2Points"
7281: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
7282: stepName = "profile3.Lines2d.AddBy2Points"
7283: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
7284: stepName = "profile3.Relations2d.AddKeypoint"
7285: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
7286: stepName = "profile3.Relations2d.AddKeypoint"
7287: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
7288: stepName = "profile3.Relations2d.AddKeypoint"
7289: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
7290: stepName = "profile3.Relations2d.AddKeypoint"
7291: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
7292: stepName = "profile3.Relations2d.AddFix"
7293: profile3.Relations2d.AddFix(line4)
7294: stepName = "profile3.Relations2d.AddFix"
7295: profile3.Relations2d.AddFix(line6)
7296: stepName = "profile3.Dimensions.Constraint"
7297: profile3.Dimensions.Constraint = False
7298: stepName = "profile3.Dimensions.AddLength"
7299: dimension8 = profile3.Dimensions.AddLength(line4)
7300: stepName = "profile3.Dimensions.AddLength"
7301: dimension9 = profile3.Dimensions.AddLength(line5)
7302: stepName = "profile3.End"
7303: validation10 = profile3.[End](12)
7304: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
7305: stepName = "profile3.Visible"
7306: profile3.Visible = False
7307: stepName = "doc.SetGlobalParameter"
7308: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
7309: stepName = "doc.SetGlobalParameter"
7310: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
7311: stepName = "doc.SetGlobalParameter"
7312: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
7313: stepName = "helpers.BodyVolume"
7314: volume11 = BodyVolume(doc)
7315: stepName = "doc.Models.AddBaseTab"
7316: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
7317: stepName = "helpers.CheckFeature"
7318: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
7319: stepName = "helpers.EdgeAt"
7320: edge12 = EdgeAt(model, 0.1, 0.06, 0.001, 2)
7321: stepName = "helpers.BodyVolume"
7322: volume14 = BodyVolume(doc)
7323: stepName = "model.Rounds.Add"
7324: array102 = TypedArray("Edge", New Object() {edge12})
7325: array103 = TypedArray("Double", New Object() {0.005})
7326: round13 = model.Rounds.Add(1, array102, array103)
7327: stepName = "helpers.CheckFeature"
7328: CheckFeature(doc, round13, volume14, "change", "model.Rounds.Add", False)
            Case "S07c"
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
7379: stepName = "helpers.EdgeAt"
7380: edge12 = EdgeAt(model, 0.0, 0.0, 0.001, 2)
7381: stepName = "helpers.EdgeAt"
7382: edge13 = EdgeAt(model, 0.1, 0.0, 0.001, 2)
7383: stepName = "helpers.EdgeAt"
7384: edge14 = EdgeAt(model, 0.1, 0.06, 0.001, 2)
7385: stepName = "helpers.EdgeAt"
7386: edge15 = EdgeAt(model, 0.0, 0.06, 0.001, 2)
7387: stepName = "helpers.BodyVolume"
7388: volume17 = BodyVolume(doc)
7389: stepName = "model.Rounds.Add"
7390: array104 = TypedArray("Edge", New Object() {edge12, edge13, edge14, edge15})
7391: array105 = TypedArray("Double", New Object() {0.003, 0.003, 0.003, 0.003})
7392: round16 = model.Rounds.Add(4, array104, array105)
7393: stepName = "helpers.CheckFeature"
7394: CheckFeature(doc, round16, volume17, "change", "model.Rounds.Add", False)
            Case "S13a"
7396: stepName = "helpers.BasePlane"
7397: plane1 = BasePlane(doc, "XY")
7398: stepName = "doc.ProfileSets.Add"
7399: ps2 = doc.ProfileSets.Add()
7400: stepName = "ps2.Profiles.Add"
7401: profile3 = ps2.Profiles.Add(plane1)
7402: stepName = "profile3.Lines2d.AddBy2Points"
7403: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
7404: stepName = "profile3.Lines2d.AddBy2Points"
7405: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
7406: stepName = "profile3.Lines2d.AddBy2Points"
7407: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
7408: stepName = "profile3.Lines2d.AddBy2Points"
7409: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
7410: stepName = "profile3.Relations2d.AddKeypoint"
7411: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
7412: stepName = "profile3.Relations2d.AddKeypoint"
7413: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
7414: stepName = "profile3.Relations2d.AddKeypoint"
7415: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
7416: stepName = "profile3.Relations2d.AddKeypoint"
7417: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
7418: stepName = "profile3.Relations2d.AddFix"
7419: profile3.Relations2d.AddFix(line4)
7420: stepName = "profile3.Relations2d.AddFix"
7421: profile3.Relations2d.AddFix(line6)
7422: stepName = "profile3.Dimensions.Constraint"
7423: profile3.Dimensions.Constraint = False
7424: stepName = "profile3.Dimensions.AddLength"
7425: dimension8 = profile3.Dimensions.AddLength(line4)
7426: stepName = "profile3.Dimensions.AddLength"
7427: dimension9 = profile3.Dimensions.AddLength(line5)
7428: stepName = "profile3.End"
7429: validation10 = profile3.[End](12)
7430: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
7431: stepName = "profile3.Visible"
7432: profile3.Visible = False
7433: stepName = "doc.SetGlobalParameter"
7434: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
7435: stepName = "doc.SetGlobalParameter"
7436: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
7437: stepName = "doc.SetGlobalParameter"
7438: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
7439: stepName = "helpers.BodyVolume"
7440: volume11 = BodyVolume(doc)
7441: stepName = "doc.Models.AddBaseTab"
7442: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
7443: stepName = "helpers.CheckFeature"
7444: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
7445: stepName = "helpers.FaceAt"
7446: face12 = FaceAt(model, 0.01, 0.01, 0.002, 0, 0, 1)
7447: stepName = "doc.RefPlanes.AddParallelByDistance"
7448: plane13 = doc.RefPlanes.AddParallelByDistance(face12, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
7449: stepName = "doc.ProfileSets.Add"
7450: ps14 = doc.ProfileSets.Add()
7451: stepName = "ps14.Profiles.Add"
7452: profile15 = ps14.Profiles.Add(plane13)
7453: stepName = "profile15.Holes2d.Add"
7454: point16 = profile15.Holes2d.Add(Coordinate(profile15, 0.01, 0.01, 0.002, 0), Coordinate(profile15, 0.01, 0.01, 0.002, 1))
7455: stepName = "profile15.End"
7456: validation17 = profile15.[End](1)
7457: If CInt(validation17) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation17))
7458: stepName = "profile15.Visible"
7459: profile15.Visible = False
7460: stepName = "doc.HoleDataCollection.Add"
7461: holedata18 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.006, 0.0, 0.0, 0.0, 0.0, 0)
7462: stepName = "helpers.BodyVolume"
7463: volume20 = BodyVolume(doc)
7464: stepName = "model.Holes.AddThroughAll"
7465: hole19 = model.Holes.AddThroughAll(profile15, 1, holedata18)
7466: stepName = "helpers.CheckFeature"
7467: CheckFeature(doc, hole19, volume20, "change", "model.Holes.AddThroughAll", False)
            Case "S13b"
7469: stepName = "helpers.BasePlane"
7470: plane1 = BasePlane(doc, "XY")
7471: stepName = "doc.ProfileSets.Add"
7472: ps2 = doc.ProfileSets.Add()
7473: stepName = "ps2.Profiles.Add"
7474: profile3 = ps2.Profiles.Add(plane1)
7475: stepName = "profile3.Lines2d.AddBy2Points"
7476: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
7477: stepName = "profile3.Lines2d.AddBy2Points"
7478: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
7479: stepName = "profile3.Lines2d.AddBy2Points"
7480: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
7481: stepName = "profile3.Lines2d.AddBy2Points"
7482: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
7483: stepName = "profile3.Relations2d.AddKeypoint"
7484: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
7485: stepName = "profile3.Relations2d.AddKeypoint"
7486: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
7487: stepName = "profile3.Relations2d.AddKeypoint"
7488: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
7489: stepName = "profile3.Relations2d.AddKeypoint"
7490: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
7491: stepName = "profile3.Relations2d.AddFix"
7492: profile3.Relations2d.AddFix(line4)
7493: stepName = "profile3.Relations2d.AddFix"
7494: profile3.Relations2d.AddFix(line6)
7495: stepName = "profile3.Dimensions.Constraint"
7496: profile3.Dimensions.Constraint = False
7497: stepName = "profile3.Dimensions.AddLength"
7498: dimension8 = profile3.Dimensions.AddLength(line4)
7499: stepName = "profile3.Dimensions.AddLength"
7500: dimension9 = profile3.Dimensions.AddLength(line5)
7501: stepName = "profile3.End"
7502: validation10 = profile3.[End](12)
7503: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
7504: stepName = "profile3.Visible"
7505: profile3.Visible = False
7506: stepName = "doc.SetGlobalParameter"
7507: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
7508: stepName = "doc.SetGlobalParameter"
7509: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
7510: stepName = "doc.SetGlobalParameter"
7511: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
7512: stepName = "helpers.BodyVolume"
7513: volume11 = BodyVolume(doc)
7514: stepName = "doc.Models.AddBaseTab"
7515: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
7516: stepName = "helpers.CheckFeature"
7517: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
7518: stepName = "helpers.FaceAt"
7519: face12 = FaceAt(model, 0.01, 0.01, 0.002, 0, 0, 1)
7520: stepName = "doc.RefPlanes.AddParallelByDistance"
7521: plane13 = doc.RefPlanes.AddParallelByDistance(face12, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
7522: stepName = "doc.ProfileSets.Add"
7523: ps14 = doc.ProfileSets.Add()
7524: stepName = "ps14.Profiles.Add"
7525: profile15 = ps14.Profiles.Add(plane13)
7526: stepName = "profile15.Holes2d.Add"
7527: point16 = profile15.Holes2d.Add(Coordinate(profile15, 0.01, 0.01, 0.002, 0), Coordinate(profile15, 0.01, 0.01, 0.002, 1))
7528: stepName = "profile15.End"
7529: validation17 = profile15.[End](1)
7530: If CInt(validation17) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation17))
7531: stepName = "profile15.Visible"
7532: profile15.Visible = False
7533: stepName = "doc.HoleDataCollection.Add"
7534: holedata18 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.006, 0.0, 0.0, 0.0, 0.0, 0)
7535: stepName = "helpers.BodyVolume"
7536: volume20 = BodyVolume(doc)
7537: stepName = "model.Holes.AddThroughAll"
7538: hole19 = model.Holes.AddThroughAll(profile15, 1, holedata18)
7539: stepName = "helpers.CheckFeature"
7540: CheckFeature(doc, hole19, volume20, "change", "model.Holes.AddThroughAll", False)
7541: stepName = "helpers.BasePlane"
7542: plane21 = BasePlane(doc, "XY")
7543: stepName = "helpers.BodyVolume"
7544: volume23 = BodyVolume(doc)
7545: stepName = "model.Patterns.AddByRectangular"
7546: array106 = TypedArray("Hole", New Object() {hole19})
7547: pattern22 = model.Patterns.AddByRectangular(1, array106, plane21, 3, 1, 0.015, 0.015, 0, ApiConstant("PatternOffsetTypeConstants", "sePatternFixedOffset"), 0)
7548: stepName = "helpers.CheckFeature"
7549: CheckFeature(doc, pattern22, volume23, "change", "model.Patterns.AddByRectangular", False)
            Case "S13c"
7551: stepName = "helpers.BasePlane"
7552: plane1 = BasePlane(doc, "XY")
7553: stepName = "doc.ProfileSets.Add"
7554: ps2 = doc.ProfileSets.Add()
7555: stepName = "ps2.Profiles.Add"
7556: profile3 = ps2.Profiles.Add(plane1)
7557: stepName = "profile3.Lines2d.AddBy2Points"
7558: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
7559: stepName = "profile3.Lines2d.AddBy2Points"
7560: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
7561: stepName = "profile3.Lines2d.AddBy2Points"
7562: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
7563: stepName = "profile3.Lines2d.AddBy2Points"
7564: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
7565: stepName = "profile3.Relations2d.AddKeypoint"
7566: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
7567: stepName = "profile3.Relations2d.AddKeypoint"
7568: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
7569: stepName = "profile3.Relations2d.AddKeypoint"
7570: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
7571: stepName = "profile3.Relations2d.AddKeypoint"
7572: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
7573: stepName = "profile3.Relations2d.AddFix"
7574: profile3.Relations2d.AddFix(line4)
7575: stepName = "profile3.Relations2d.AddFix"
7576: profile3.Relations2d.AddFix(line6)
7577: stepName = "profile3.Dimensions.Constraint"
7578: profile3.Dimensions.Constraint = False
7579: stepName = "profile3.Dimensions.AddLength"
7580: dimension8 = profile3.Dimensions.AddLength(line4)
7581: stepName = "profile3.Dimensions.AddLength"
7582: dimension9 = profile3.Dimensions.AddLength(line5)
7583: stepName = "profile3.End"
7584: validation10 = profile3.[End](12)
7585: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
7586: stepName = "profile3.Visible"
7587: profile3.Visible = False
7588: stepName = "doc.SetGlobalParameter"
7589: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
7590: stepName = "doc.SetGlobalParameter"
7591: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
7592: stepName = "doc.SetGlobalParameter"
7593: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
7594: stepName = "helpers.BodyVolume"
7595: volume11 = BodyVolume(doc)
7596: stepName = "doc.Models.AddBaseTab"
7597: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
7598: stepName = "helpers.CheckFeature"
7599: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
7600: stepName = "helpers.FaceAt"
7601: face12 = FaceAt(model, 0.01, 0.01, 0.002, 0, 0, 1)
7602: stepName = "doc.RefPlanes.AddParallelByDistance"
7603: plane13 = doc.RefPlanes.AddParallelByDistance(face12, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
7604: stepName = "doc.ProfileSets.Add"
7605: ps14 = doc.ProfileSets.Add()
7606: stepName = "ps14.Profiles.Add"
7607: profile15 = ps14.Profiles.Add(plane13)
7608: stepName = "profile15.Holes2d.Add"
7609: point16 = profile15.Holes2d.Add(Coordinate(profile15, 0.01, 0.01, 0.002, 0), Coordinate(profile15, 0.01, 0.01, 0.002, 1))
7610: stepName = "profile15.End"
7611: validation17 = profile15.[End](1)
7612: If CInt(validation17) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation17))
7613: stepName = "profile15.Visible"
7614: profile15.Visible = False
7615: stepName = "doc.HoleDataCollection.Add"
7616: holedata18 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.006, 0.0, 0.0, 0.0, 0.0, 0)
7617: stepName = "helpers.BodyVolume"
7618: volume20 = BodyVolume(doc)
7619: stepName = "model.Holes.AddThroughAll"
7620: hole19 = model.Holes.AddThroughAll(profile15, 1, holedata18)
7621: stepName = "helpers.CheckFeature"
7622: CheckFeature(doc, hole19, volume20, "change", "model.Holes.AddThroughAll", False)
7623: stepName = "helpers.BasePlane"
7624: plane21 = BasePlane(doc, "XY")
7625: stepName = "helpers.BodyVolume"
7626: volume23 = BodyVolume(doc)
7627: stepName = "model.Patterns.AddByRectangular"
7628: array107 = TypedArray("Hole", New Object() {hole19})
7629: pattern22 = model.Patterns.AddByRectangular(1, array107, plane21, 3, 1, 0.015, 0.015, 0, ApiConstant("PatternOffsetTypeConstants", "sePatternFixedOffset"), 0)
7630: stepName = "helpers.CheckFeature"
7631: CheckFeature(doc, pattern22, volume23, "change", "model.Patterns.AddByRectangular", False)
7632: stepName = "helpers.BasePlane"
7633: plane24 = BasePlane(doc, "YZ")
7634: stepName = "doc.RefPlanes.AddParallelByDistance"
7635: plane25 = doc.RefPlanes.AddParallelByDistance(plane24, 0.05, PlaneSide(plane24, 0, 2))
7636: stepName = "helpers.BasePlane"
7637: plane26 = BasePlane(doc, "YZ")
7638: stepName = "doc.RefPlanes.AddParallelByDistance"
7639: plane27 = doc.RefPlanes.AddParallelByDistance(plane26, 0.05, PlaneSide(plane26, 0, 2))
7640: stepName = "helpers.BodyVolume"
7641: volume29 = BodyVolume(doc)
7642: stepName = "model.MirrorCopies.Add"
7643: array108 = TypedArray("Object", New Object() {hole19, pattern22})
7644: mirror28 = model.MirrorCopies.Add(plane27, 2, array108)
7645: stepName = "helpers.CheckFeature"
7646: CheckFeature(doc, mirror28, volume29, "change", "model.MirrorCopies.Add", False)
            Case "S13d"
7648: stepName = "helpers.BasePlane"
7649: plane1 = BasePlane(doc, "XY")
7650: stepName = "doc.ProfileSets.Add"
7651: ps2 = doc.ProfileSets.Add()
7652: stepName = "ps2.Profiles.Add"
7653: profile3 = ps2.Profiles.Add(plane1)
7654: stepName = "profile3.Lines2d.AddBy2Points"
7655: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
7656: stepName = "profile3.Lines2d.AddBy2Points"
7657: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
7658: stepName = "profile3.Lines2d.AddBy2Points"
7659: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
7660: stepName = "profile3.Lines2d.AddBy2Points"
7661: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
7662: stepName = "profile3.Relations2d.AddKeypoint"
7663: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
7664: stepName = "profile3.Relations2d.AddKeypoint"
7665: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
7666: stepName = "profile3.Relations2d.AddKeypoint"
7667: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
7668: stepName = "profile3.Relations2d.AddKeypoint"
7669: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
7670: stepName = "profile3.Relations2d.AddFix"
7671: profile3.Relations2d.AddFix(line4)
7672: stepName = "profile3.Relations2d.AddFix"
7673: profile3.Relations2d.AddFix(line6)
7674: stepName = "profile3.Dimensions.Constraint"
7675: profile3.Dimensions.Constraint = False
7676: stepName = "profile3.Dimensions.AddLength"
7677: dimension8 = profile3.Dimensions.AddLength(line4)
7678: stepName = "profile3.Dimensions.AddLength"
7679: dimension9 = profile3.Dimensions.AddLength(line5)
7680: stepName = "profile3.End"
7681: validation10 = profile3.[End](12)
7682: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
7683: stepName = "profile3.Visible"
7684: profile3.Visible = False
7685: stepName = "doc.SetGlobalParameter"
7686: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
7687: stepName = "doc.SetGlobalParameter"
7688: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
7689: stepName = "doc.SetGlobalParameter"
7690: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
7691: stepName = "helpers.BodyVolume"
7692: volume11 = BodyVolume(doc)
7693: stepName = "doc.Models.AddBaseTab"
7694: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
7695: stepName = "helpers.CheckFeature"
7696: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
7697: stepName = "helpers.FaceAt"
7698: face12 = FaceAt(model, 0.01, 0.01, 0.002, 0, 0, 1)
7699: stepName = "doc.RefPlanes.AddParallelByDistance"
7700: plane13 = doc.RefPlanes.AddParallelByDistance(face12, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
7701: stepName = "doc.ProfileSets.Add"
7702: ps14 = doc.ProfileSets.Add()
7703: stepName = "ps14.Profiles.Add"
7704: profile15 = ps14.Profiles.Add(plane13)
7705: stepName = "profile15.Holes2d.Add"
7706: point16 = profile15.Holes2d.Add(Coordinate(profile15, 0.01, 0.01, 0.002, 0), Coordinate(profile15, 0.01, 0.01, 0.002, 1))
7707: stepName = "profile15.End"
7708: validation17 = profile15.[End](1)
7709: If CInt(validation17) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation17))
7710: stepName = "profile15.Visible"
7711: profile15.Visible = False
7712: stepName = "doc.HoleDataCollection.Add"
7713: holedata18 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.006, 0.0, 0.0, 0.0, 0.0, 0)
7714: stepName = "helpers.BodyVolume"
7715: volume20 = BodyVolume(doc)
7716: stepName = "model.Holes.AddThroughAll"
7717: hole19 = model.Holes.AddThroughAll(profile15, 1, holedata18)
7718: stepName = "helpers.CheckFeature"
7719: CheckFeature(doc, hole19, volume20, "change", "model.Holes.AddThroughAll", False)
7720: stepName = "helpers.BasePlane"
7721: plane21 = BasePlane(doc, "XY")
7722: stepName = "helpers.BodyVolume"
7723: volume23 = BodyVolume(doc)
7724: stepName = "model.Patterns.AddByRectangular"
7725: array109 = TypedArray("Hole", New Object() {hole19})
7726: pattern22 = model.Patterns.AddByRectangular(1, array109, plane21, 3, 1, 0.015, 0.015, 0, ApiConstant("PatternOffsetTypeConstants", "sePatternFixedOffset"), 0)
7727: stepName = "helpers.CheckFeature"
7728: CheckFeature(doc, pattern22, volume23, "change", "model.Patterns.AddByRectangular", False)
7729: stepName = "helpers.BasePlane"
7730: plane24 = BasePlane(doc, "YZ")
7731: stepName = "doc.RefPlanes.AddParallelByDistance"
7732: plane25 = doc.RefPlanes.AddParallelByDistance(plane24, 0.05, PlaneSide(plane24, 0, 2))
7733: stepName = "helpers.BasePlane"
7734: plane26 = BasePlane(doc, "YZ")
7735: stepName = "doc.RefPlanes.AddParallelByDistance"
7736: plane27 = doc.RefPlanes.AddParallelByDistance(plane26, 0.05, PlaneSide(plane26, 0, 2))
7737: stepName = "helpers.BodyVolume"
7738: volume29 = BodyVolume(doc)
7739: stepName = "model.MirrorCopies.Add"
7740: array110 = TypedArray("Object", New Object() {hole19, pattern22})
7741: mirror28 = model.MirrorCopies.Add(plane27, 2, array110)
7742: stepName = "helpers.CheckFeature"
7743: CheckFeature(doc, mirror28, volume29, "change", "model.MirrorCopies.Add", False)
7744: stepName = "helpers.MakeFlatPattern"
7745: MakeFlatPattern(doc, model)
            Case "A01a"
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
7765: stepName = "helpers.CheckAssembly"
7766: CheckAssembly(doc, 2, 1, 0)
            Case "A01b"
7768: stepName = "helpers.Dependency"
7769: filename1 = Dependency("P01a")
7770: stepName = "doc.Occurrences.AddByFilename"
7771: occurrence2 = doc.Occurrences.AddByFilename(filename1)
7772: stepName = "helpers.ClearInitialRelations"
7773: ClearInitialRelations(occurrence2)
7774: stepName = "occurrence2.PutTransform"
7775: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
7776: stepName = "doc.Relations3d.AddGround"
7777: ground3 = doc.Relations3d.AddGround(occurrence2)
7778: stepName = "helpers.Dependency"
7779: filename4 = Dependency("P02a")
7780: stepName = "doc.Occurrences.AddByFilename"
7781: occurrence5 = doc.Occurrences.AddByFilename(filename4)
7782: stepName = "helpers.ClearInitialRelations"
7783: ClearInitialRelations(occurrence5)
7784: stepName = "occurrence5.PutTransform"
7785: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
7786: stepName = "ground3.Delete"
7787: ground3.Delete()
7788: stepName = "helpers.CheckAssembly"
7789: CheckAssembly(doc, 2, 0, 0)
            Case "A01c"
7791: stepName = "helpers.Dependency"
7792: filename1 = Dependency("P01a")
7793: stepName = "doc.Occurrences.AddByFilename"
7794: occurrence2 = doc.Occurrences.AddByFilename(filename1)
7795: stepName = "helpers.ClearInitialRelations"
7796: ClearInitialRelations(occurrence2)
7797: stepName = "occurrence2.PutTransform"
7798: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
7799: stepName = "doc.Relations3d.AddGround"
7800: ground3 = doc.Relations3d.AddGround(occurrence2)
7801: stepName = "helpers.Dependency"
7802: filename4 = Dependency("P02a")
7803: stepName = "doc.Occurrences.AddByFilename"
7804: occurrence5 = doc.Occurrences.AddByFilename(filename4)
7805: stepName = "helpers.ClearInitialRelations"
7806: ClearInitialRelations(occurrence5)
7807: stepName = "occurrence5.PutTransform"
7808: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
7809: stepName = "doc.Relations3d.AddGround"
7810: ground6 = doc.Relations3d.AddGround(occurrence5)
7811: stepName = "helpers.CheckAssembly"
7812: CheckAssembly(doc, 2, 2, 0)
            Case "A01d"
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
7832: stepName = "occurrence5.Visible"
7833: occurrence5.Visible = False
7834: stepName = "helpers.CheckAssembly"
7835: CheckAssembly(doc, 2, 1, 0)
            Case "A01e"
7837: stepName = "helpers.Dependency"
7838: filename1 = Dependency("P01a")
7839: stepName = "doc.Occurrences.AddByFilename"
7840: occurrence2 = doc.Occurrences.AddByFilename(filename1)
7841: stepName = "helpers.ClearInitialRelations"
7842: ClearInitialRelations(occurrence2)
7843: stepName = "occurrence2.PutTransform"
7844: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
7845: stepName = "doc.Relations3d.AddGround"
7846: ground3 = doc.Relations3d.AddGround(occurrence2)
7847: stepName = "helpers.Dependency"
7848: filename4 = Dependency("P02a")
7849: stepName = "doc.Occurrences.AddByFilename"
7850: occurrence5 = doc.Occurrences.AddByFilename(filename4)
7851: stepName = "helpers.ClearInitialRelations"
7852: ClearInitialRelations(occurrence5)
7853: stepName = "occurrence5.PutTransform"
7854: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
7855: stepName = "helpers.SuppressOccurrence"
7856: SuppressOccurrence(occurrence5, True)
7857: stepName = "helpers.CheckAssembly"
7858: CheckAssembly(doc, 1, 1, 0)
            Case "A02a"
7860: stepName = "helpers.Dependency"
7861: filename1 = Dependency("P01a")
7862: stepName = "doc.Occurrences.AddByFilename"
7863: occurrence2 = doc.Occurrences.AddByFilename(filename1)
7864: stepName = "helpers.ClearInitialRelations"
7865: ClearInitialRelations(occurrence2)
7866: stepName = "occurrence2.PutTransform"
7867: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
7868: stepName = "doc.Relations3d.AddGround"
7869: ground3 = doc.Relations3d.AddGround(occurrence2)
7870: stepName = "helpers.Dependency"
7871: filename4 = Dependency("P02a")
7872: stepName = "doc.Occurrences.AddByFilename"
7873: occurrence5 = doc.Occurrences.AddByFilename(filename4)
7874: stepName = "helpers.ClearInitialRelations"
7875: ClearInitialRelations(occurrence5)
7876: stepName = "occurrence5.PutTransform"
7877: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
7878: stepName = "occurrence5.OccurrenceDocument.Models.Item"
7879: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
7880: stepName = "helpers.FaceAt"
7881: face7 = FaceAt(componentmodel6, 0.025, 0.0, 0.0, 0, 0, -1)
7882: stepName = "doc.CreateReference"
7883: reference8 = doc.CreateReference(occurrence5, face7)
7884: stepName = "occurrence2.OccurrenceDocument.Models.Item"
7885: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
7886: stepName = "helpers.FaceAt"
7887: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.01, 0, 0, 1)
7888: stepName = "doc.CreateReference"
7889: reference11 = doc.CreateReference(occurrence2, face10)
7890: stepName = "doc.Relations3d.AddPlanar"
7891: array111 = TypedArray("Double", New Object() {0.025, 0.0, 0.0})
7892: array112 = TypedArray("Double", New Object() {0.0, 0.0, 0.01})
7893: relation12 = doc.Relations3d.AddPlanar(reference8, reference11, False, array111, array112)
7894: stepName = "relation12.FixedOffset"
7895: relation12.FixedOffset = True
7896: stepName = "relation12.Offset"
7897: relation12.Offset = 0.0
7898: stepName = "relation12.NormalsAligned"
7899: relation12.NormalsAligned = False
7900: stepName = "helpers.CheckJoint"
7901: CheckJoint(relation12, "planar", 0.0, 0.0, False)
7902: stepName = "helpers.CheckAssembly"
7903: CheckAssembly(doc, 2, 2, 1)
            Case "A02b"
7905: stepName = "helpers.Dependency"
7906: filename1 = Dependency("P01a")
7907: stepName = "doc.Occurrences.AddByFilename"
7908: occurrence2 = doc.Occurrences.AddByFilename(filename1)
7909: stepName = "helpers.ClearInitialRelations"
7910: ClearInitialRelations(occurrence2)
7911: stepName = "occurrence2.PutTransform"
7912: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
7913: stepName = "doc.Relations3d.AddGround"
7914: ground3 = doc.Relations3d.AddGround(occurrence2)
7915: stepName = "helpers.Dependency"
7916: filename4 = Dependency("P02a")
7917: stepName = "doc.Occurrences.AddByFilename"
7918: occurrence5 = doc.Occurrences.AddByFilename(filename4)
7919: stepName = "helpers.ClearInitialRelations"
7920: ClearInitialRelations(occurrence5)
7921: stepName = "occurrence5.PutTransform"
7922: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
7923: stepName = "occurrence5.OccurrenceDocument.Models.Item"
7924: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
7925: stepName = "helpers.FaceAt"
7926: face7 = FaceAt(componentmodel6, 0.025, 0.0, 0.0, 0, 0, -1)
7927: stepName = "doc.CreateReference"
7928: reference8 = doc.CreateReference(occurrence5, face7)
7929: stepName = "occurrence2.OccurrenceDocument.Models.Item"
7930: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
7931: stepName = "helpers.FaceAt"
7932: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.01, 0, 0, 1)
7933: stepName = "doc.CreateReference"
7934: reference11 = doc.CreateReference(occurrence2, face10)
7935: stepName = "doc.Relations3d.AddPlanar"
7936: array113 = TypedArray("Double", New Object() {0.025, 0.0, 0.0})
7937: array114 = TypedArray("Double", New Object() {0.0, 0.0, 0.01})
7938: relation12 = doc.Relations3d.AddPlanar(reference8, reference11, False, array113, array114)
7939: stepName = "relation12.FixedOffset"
7940: relation12.FixedOffset = True
7941: stepName = "relation12.Offset"
7942: relation12.Offset = 0.005
7943: stepName = "relation12.NormalsAligned"
7944: relation12.NormalsAligned = False
7945: stepName = "helpers.CheckJoint"
7946: CheckJoint(relation12, "planar", 0.005, 0.0, False)
7947: stepName = "helpers.CheckAssembly"
7948: CheckAssembly(doc, 2, 2, 1)
            Case "A03a"
7950: stepName = "helpers.Dependency"
7951: filename1 = Dependency("P01a")
7952: stepName = "doc.Occurrences.AddByFilename"
7953: occurrence2 = doc.Occurrences.AddByFilename(filename1)
7954: stepName = "helpers.ClearInitialRelations"
7955: ClearInitialRelations(occurrence2)
7956: stepName = "occurrence2.PutTransform"
7957: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
7958: stepName = "doc.Relations3d.AddGround"
7959: ground3 = doc.Relations3d.AddGround(occurrence2)
7960: stepName = "helpers.Dependency"
7961: filename4 = Dependency("P02a")
7962: stepName = "doc.Occurrences.AddByFilename"
7963: occurrence5 = doc.Occurrences.AddByFilename(filename4)
7964: stepName = "helpers.ClearInitialRelations"
7965: ClearInitialRelations(occurrence5)
7966: stepName = "occurrence5.PutTransform"
7967: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
7968: stepName = "occurrence5.OccurrenceDocument.Models.Item"
7969: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
7970: stepName = "helpers.FaceAt"
7971: face7 = FaceAt(componentmodel6, 0.025, 0.0, 0.0, 0, 0, -1)
7972: stepName = "doc.CreateReference"
7973: reference8 = doc.CreateReference(occurrence5, face7)
7974: stepName = "occurrence2.OccurrenceDocument.Models.Item"
7975: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
7976: stepName = "helpers.FaceAt"
7977: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.0, 0, 0, -1)
7978: stepName = "doc.CreateReference"
7979: reference11 = doc.CreateReference(occurrence2, face10)
7980: stepName = "doc.Relations3d.AddPlanar"
7981: array115 = TypedArray("Double", New Object() {0.025, 0.0, 0.0})
7982: array116 = TypedArray("Double", New Object() {0.0, 0.0, 0.0})
7983: relation12 = doc.Relations3d.AddPlanar(reference8, reference11, True, array115, array116)
7984: stepName = "relation12.FixedOffset"
7985: relation12.FixedOffset = True
7986: stepName = "relation12.Offset"
7987: relation12.Offset = 0.0
7988: stepName = "relation12.NormalsAligned"
7989: relation12.NormalsAligned = True
7990: stepName = "helpers.CheckJoint"
7991: CheckJoint(relation12, "planar", 0.0, 0.0, True)
7992: stepName = "helpers.CheckAssembly"
7993: CheckAssembly(doc, 2, 2, 1)
            Case "A03b"
7995: stepName = "helpers.Dependency"
7996: filename1 = Dependency("P01a")
7997: stepName = "doc.Occurrences.AddByFilename"
7998: occurrence2 = doc.Occurrences.AddByFilename(filename1)
7999: stepName = "helpers.ClearInitialRelations"
8000: ClearInitialRelations(occurrence2)
8001: stepName = "occurrence2.PutTransform"
8002: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
8003: stepName = "doc.Relations3d.AddGround"
8004: ground3 = doc.Relations3d.AddGround(occurrence2)
8005: stepName = "helpers.Dependency"
8006: filename4 = Dependency("P02a")
8007: stepName = "doc.Occurrences.AddByFilename"
8008: occurrence5 = doc.Occurrences.AddByFilename(filename4)
8009: stepName = "helpers.ClearInitialRelations"
8010: ClearInitialRelations(occurrence5)
8011: stepName = "occurrence5.PutTransform"
8012: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
8013: stepName = "occurrence5.OccurrenceDocument.Models.Item"
8014: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
8015: stepName = "helpers.FaceAt"
8016: face7 = FaceAt(componentmodel6, 0.025, 0.0, 0.0, 0, 0, -1)
8017: stepName = "doc.CreateReference"
8018: reference8 = doc.CreateReference(occurrence5, face7)
8019: stepName = "occurrence2.OccurrenceDocument.Models.Item"
8020: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
8021: stepName = "helpers.FaceAt"
8022: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.0, 0, 0, -1)
8023: stepName = "doc.CreateReference"
8024: reference11 = doc.CreateReference(occurrence2, face10)
8025: stepName = "doc.Relations3d.AddPlanar"
8026: array117 = TypedArray("Double", New Object() {0.025, 0.0, 0.0})
8027: array118 = TypedArray("Double", New Object() {0.0, 0.0, 0.0})
8028: relation12 = doc.Relations3d.AddPlanar(reference8, reference11, True, array117, array118)
8029: stepName = "relation12.FixedOffset"
8030: relation12.FixedOffset = True
8031: stepName = "relation12.Offset"
8032: relation12.Offset = 0.005
8033: stepName = "relation12.NormalsAligned"
8034: relation12.NormalsAligned = True
8035: stepName = "helpers.CheckJoint"
8036: CheckJoint(relation12, "planar", 0.005, 0.0, True)
8037: stepName = "helpers.CheckAssembly"
8038: CheckAssembly(doc, 2, 2, 1)
            Case "A04a"
8040: stepName = "helpers.Dependency"
8041: filename1 = Dependency("P01a")
8042: stepName = "doc.Occurrences.AddByFilename"
8043: occurrence2 = doc.Occurrences.AddByFilename(filename1)
8044: stepName = "helpers.ClearInitialRelations"
8045: ClearInitialRelations(occurrence2)
8046: stepName = "occurrence2.PutTransform"
8047: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
8048: stepName = "doc.Relations3d.AddGround"
8049: ground3 = doc.Relations3d.AddGround(occurrence2)
8050: stepName = "helpers.Dependency"
8051: filename4 = Dependency("P02a")
8052: stepName = "doc.Occurrences.AddByFilename"
8053: occurrence5 = doc.Occurrences.AddByFilename(filename4)
8054: stepName = "helpers.ClearInitialRelations"
8055: ClearInitialRelations(occurrence5)
8056: stepName = "occurrence5.PutTransform"
8057: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
8058: stepName = "occurrence2.OccurrenceDocument.Models.Item"
8059: componentmodel6 = occurrence2.OccurrenceDocument.Models.Item(1)
8060: stepName = "helpers.FaceAt"
8061: face7 = FaceAt(componentmodel6, 0.0, 0.0, 0.01, 0, 0, 1)
8062: stepName = "doc.CreateReference"
8063: reference8 = doc.CreateReference(occurrence2, face7)
8064: stepName = "occurrence5.OccurrenceDocument.Models.Item"
8065: componentmodel9 = occurrence5.OccurrenceDocument.Models.Item(1)
8066: stepName = "helpers.FaceAt"
8067: face10 = FaceAt(componentmodel9, 0.025, 0.0, 0.04, 0, 0, 1)
8068: stepName = "doc.CreateReference"
8069: reference11 = doc.CreateReference(occurrence5, face10)
8070: stepName = "doc.Relations3d.AddAngular"
8071: relation12 = doc.Relations3d.AddAngular(reference8, reference11, False, False, occurrence2, occurrence5, 0.5235987755982988, True, True, True)
8072: stepName = "helpers.CheckJoint"
8073: CheckJoint(relation12, "angular", 0.0, 0.5235987755982988, False)
8074: stepName = "helpers.CheckAssembly"
8075: CheckAssembly(doc, 2, 2, 1)
            Case "A04b"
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
8108: relation12 = doc.Relations3d.AddAngular(reference8, reference11, False, False, occurrence2, occurrence5, 0.7853981633974483, True, True, True)
8109: stepName = "helpers.CheckJoint"
8110: CheckJoint(relation12, "angular", 0.0, 0.7853981633974483, False)
8111: stepName = "helpers.CheckAssembly"
8112: CheckAssembly(doc, 2, 2, 1)
            Case "A05a"
8114: stepName = "helpers.Dependency"
8115: filename1 = Dependency("P03a")
8116: stepName = "doc.Occurrences.AddByFilename"
8117: occurrence2 = doc.Occurrences.AddByFilename(filename1)
8118: stepName = "helpers.ClearInitialRelations"
8119: ClearInitialRelations(occurrence2)
8120: stepName = "occurrence2.PutTransform"
8121: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
8122: stepName = "doc.Relations3d.AddGround"
8123: ground3 = doc.Relations3d.AddGround(occurrence2)
8124: stepName = "helpers.Dependency"
8125: filename4 = Dependency("P16a")
8126: stepName = "doc.Occurrences.AddByFilename"
8127: occurrence5 = doc.Occurrences.AddByFilename(filename4)
8128: stepName = "helpers.ClearInitialRelations"
8129: ClearInitialRelations(occurrence5)
8130: stepName = "occurrence5.PutTransform"
8131: occurrence5.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
8132: stepName = "occurrence5.OccurrenceDocument.Models.Item"
8133: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
8134: stepName = "helpers.CurvedEdgeAt"
8135: edge7 = CurvedEdgeAt(componentmodel6, 0.0025, 0.0, 0.0, 0, 1, 0)
8136: stepName = "doc.CreateReference"
8137: reference8 = doc.CreateReference(occurrence5, edge7)
8138: stepName = "occurrence2.OccurrenceDocument.Models.Item"
8139: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
8140: stepName = "helpers.CurvedEdgeAt"
8141: edge10 = CurvedEdgeAt(componentmodel9, 0.0025, 0.0, 0.01, 0, 1, 0)
8142: stepName = "doc.CreateReference"
8143: reference11 = doc.CreateReference(occurrence2, edge10)
8144: stepName = "occurrence5.OccurrenceDocument.Models.Item"
8145: componentmodel12 = occurrence5.OccurrenceDocument.Models.Item(1)
8146: stepName = "helpers.FaceAt"
8147: face13 = FaceAt(componentmodel12, 0.0025, 0.0, 0.0, 1, 0, 0)
8148: stepName = "doc.CreateReference"
8149: reference14 = doc.CreateReference(occurrence5, face13)
8150: stepName = "occurrence2.OccurrenceDocument.Models.Item"
8151: componentmodel15 = occurrence2.OccurrenceDocument.Models.Item(1)
8152: stepName = "helpers.FaceAt"
8153: face16 = FaceAt(componentmodel15, 0.0025, 0.0, 0.01, -1, 0, 0)
8154: stepName = "doc.CreateReference"
8155: reference17 = doc.CreateReference(occurrence2, face16)
8156: stepName = "doc.Relations3d.AddAxial"
8157: axial18 = doc.Relations3d.AddAxial(reference14, reference17, False)
8158: stepName = "occurrence5.OccurrenceDocument.Models.Item"
8159: componentmodel19 = occurrence5.OccurrenceDocument.Models.Item(1)
8160: stepName = "helpers.FaceAt"
8161: face20 = FaceAt(componentmodel19, 0.0025, 0.0, 0.0, 0, 0, -1)
8162: stepName = "doc.CreateReference"
8163: reference21 = doc.CreateReference(occurrence5, face20)
8164: stepName = "occurrence2.OccurrenceDocument.Models.Item"
8165: componentmodel22 = occurrence2.OccurrenceDocument.Models.Item(1)
8166: stepName = "helpers.FaceAt"
8167: face23 = FaceAt(componentmodel22, 0.0025, 0.0, 0.01, 0, 0, 1)
8168: stepName = "doc.CreateReference"
8169: reference24 = doc.CreateReference(occurrence2, face23)
8170: stepName = "doc.Relations3d.AddPlanar"
8171: array119 = TypedArray("Double", New Object() {0.0025, 0.0, 0.0})
8172: array120 = TypedArray("Double", New Object() {0.0025, 0.0, 0.01})
8173: relation25 = doc.Relations3d.AddPlanar(reference21, reference24, False, array119, array120)
8174: stepName = "relation25.FixedOffset"
8175: relation25.FixedOffset = True
8176: stepName = "relation25.Offset"
8177: relation25.Offset = 0.0
8178: stepName = "relation25.NormalsAligned"
8179: relation25.NormalsAligned = False
8180: stepName = "helpers.CheckJoint"
8181: CheckJoint(axial18, "axial", 0.0, 0.0, False)
8182: stepName = "helpers.CheckJoint"
8183: CheckJoint(relation25, "planar", 0.0, 0.0, False)
8184: stepName = "helpers.CheckAssembly"
8185: CheckAssembly(doc, 2, 3, 2)
            Case "A05b"
8187: stepName = "helpers.Dependency"
8188: filename1 = Dependency("P03a")
8189: stepName = "doc.Occurrences.AddByFilename"
8190: occurrence2 = doc.Occurrences.AddByFilename(filename1)
8191: stepName = "helpers.ClearInitialRelations"
8192: ClearInitialRelations(occurrence2)
8193: stepName = "occurrence2.PutTransform"
8194: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
8195: stepName = "doc.Relations3d.AddGround"
8196: ground3 = doc.Relations3d.AddGround(occurrence2)
8197: stepName = "helpers.Dependency"
8198: filename4 = Dependency("P16a")
8199: stepName = "doc.Occurrences.AddByFilename"
8200: occurrence5 = doc.Occurrences.AddByFilename(filename4)
8201: stepName = "helpers.ClearInitialRelations"
8202: ClearInitialRelations(occurrence5)
8203: stepName = "occurrence5.PutTransform"
8204: occurrence5.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
8205: stepName = "occurrence5.OccurrenceDocument.Models.Item"
8206: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
8207: stepName = "helpers.CurvedEdgeAt"
8208: edge7 = CurvedEdgeAt(componentmodel6, 0.0025, 0.0, 0.0, 0, 1, 0)
8209: stepName = "doc.CreateReference"
8210: reference8 = doc.CreateReference(occurrence5, edge7)
8211: stepName = "occurrence2.OccurrenceDocument.Models.Item"
8212: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
8213: stepName = "helpers.CurvedEdgeAt"
8214: edge10 = CurvedEdgeAt(componentmodel9, 0.0025, 0.0, 0.01, 0, 1, 0)
8215: stepName = "doc.CreateReference"
8216: reference11 = doc.CreateReference(occurrence2, edge10)
8217: stepName = "occurrence5.OccurrenceDocument.Models.Item"
8218: componentmodel12 = occurrence5.OccurrenceDocument.Models.Item(1)
8219: stepName = "helpers.FaceAt"
8220: face13 = FaceAt(componentmodel12, 0.0025, 0.0, 0.0, 1, 0, 0)
8221: stepName = "doc.CreateReference"
8222: reference14 = doc.CreateReference(occurrence5, face13)
8223: stepName = "occurrence2.OccurrenceDocument.Models.Item"
8224: componentmodel15 = occurrence2.OccurrenceDocument.Models.Item(1)
8225: stepName = "helpers.FaceAt"
8226: face16 = FaceAt(componentmodel15, 0.0025, 0.0, 0.01, -1, 0, 0)
8227: stepName = "doc.CreateReference"
8228: reference17 = doc.CreateReference(occurrence2, face16)
8229: stepName = "doc.Relations3d.AddAxial"
8230: axial18 = doc.Relations3d.AddAxial(reference14, reference17, False)
8231: stepName = "occurrence5.OccurrenceDocument.Models.Item"
8232: componentmodel19 = occurrence5.OccurrenceDocument.Models.Item(1)
8233: stepName = "helpers.FaceAt"
8234: face20 = FaceAt(componentmodel19, 0.0025, 0.0, 0.0, 0, 0, -1)
8235: stepName = "doc.CreateReference"
8236: reference21 = doc.CreateReference(occurrence5, face20)
8237: stepName = "occurrence2.OccurrenceDocument.Models.Item"
8238: componentmodel22 = occurrence2.OccurrenceDocument.Models.Item(1)
8239: stepName = "helpers.FaceAt"
8240: face23 = FaceAt(componentmodel22, 0.0025, 0.0, 0.01, 0, 0, 1)
8241: stepName = "doc.CreateReference"
8242: reference24 = doc.CreateReference(occurrence2, face23)
8243: stepName = "doc.Relations3d.AddPlanar"
8244: array121 = TypedArray("Double", New Object() {0.0025, 0.0, 0.0})
8245: array122 = TypedArray("Double", New Object() {0.0025, 0.0, 0.01})
8246: relation25 = doc.Relations3d.AddPlanar(reference21, reference24, False, array121, array122)
8247: stepName = "relation25.FixedOffset"
8248: relation25.FixedOffset = True
8249: stepName = "relation25.Offset"
8250: relation25.Offset = 0.002
8251: stepName = "relation25.NormalsAligned"
8252: relation25.NormalsAligned = False
8253: stepName = "helpers.CheckJoint"
8254: CheckJoint(axial18, "axial", 0.0, 0.0, False)
8255: stepName = "helpers.CheckJoint"
8256: CheckJoint(relation25, "planar", 0.002, 0.0, False)
8257: stepName = "helpers.CheckAssembly"
8258: CheckAssembly(doc, 2, 3, 2)
            Case "A06a"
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
8271: filename4 = Dependency("P16a")
8272: stepName = "doc.Occurrences.AddByFilename"
8273: occurrence5 = doc.Occurrences.AddByFilename(filename4)
8274: stepName = "helpers.ClearInitialRelations"
8275: ClearInitialRelations(occurrence5)
8276: stepName = "occurrence5.PutTransform"
8277: occurrence5.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
8278: stepName = "occurrence5.OccurrenceDocument.Models.Item"
8279: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
8280: stepName = "helpers.FaceAt"
8281: face7 = FaceAt(componentmodel6, 0.0025, 0.0, 0.01, 1, 0, 0)
8282: stepName = "doc.CreateReference"
8283: reference8 = doc.CreateReference(occurrence5, face7)
8284: stepName = "occurrence2.OccurrenceDocument.Models.Item"
8285: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
8286: stepName = "helpers.FaceAt"
8287: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.01, 0, 0, 1)
8288: stepName = "doc.CreateReference"
8289: reference11 = doc.CreateReference(occurrence2, face10)
8290: stepName = "doc.Relations3d.AddTangent"
8291: array123 = TypedArray("Double", New Object() {0.0025, 0.0, 0.01})
8292: array124 = TypedArray("Double", New Object() {0.0, 0.0, 0.01})
8293: relation12 = doc.Relations3d.AddTangent(reference8, reference11, array123, array124, 0.0, True)
8294: stepName = "helpers.CheckJoint"
8295: CheckJoint(relation12, "tangent", 0.0, 0.0, False)
8296: stepName = "helpers.CheckAssembly"
8297: CheckAssembly(doc, 2, 2, 1)
            Case "A06b"
8299: stepName = "helpers.Dependency"
8300: filename1 = Dependency("P01a")
8301: stepName = "doc.Occurrences.AddByFilename"
8302: occurrence2 = doc.Occurrences.AddByFilename(filename1)
8303: stepName = "helpers.ClearInitialRelations"
8304: ClearInitialRelations(occurrence2)
8305: stepName = "occurrence2.PutTransform"
8306: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
8307: stepName = "doc.Relations3d.AddGround"
8308: ground3 = doc.Relations3d.AddGround(occurrence2)
8309: stepName = "helpers.Dependency"
8310: filename4 = Dependency("P16a")
8311: stepName = "doc.Occurrences.AddByFilename"
8312: occurrence5 = doc.Occurrences.AddByFilename(filename4)
8313: stepName = "helpers.ClearInitialRelations"
8314: ClearInitialRelations(occurrence5)
8315: stepName = "occurrence5.PutTransform"
8316: occurrence5.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
8317: stepName = "occurrence5.OccurrenceDocument.Models.Item"
8318: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
8319: stepName = "helpers.FaceAt"
8320: face7 = FaceAt(componentmodel6, 0.0025, 0.0, 0.01, 1, 0, 0)
8321: stepName = "doc.CreateReference"
8322: reference8 = doc.CreateReference(occurrence5, face7)
8323: stepName = "occurrence2.OccurrenceDocument.Models.Item"
8324: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
8325: stepName = "helpers.FaceAt"
8326: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.01, 0, 0, 1)
8327: stepName = "doc.CreateReference"
8328: reference11 = doc.CreateReference(occurrence2, face10)
8329: stepName = "doc.Relations3d.AddTangent"
8330: array125 = TypedArray("Double", New Object() {0.0025, 0.0, 0.01})
8331: array126 = TypedArray("Double", New Object() {0.0, 0.0, 0.01})
8332: relation12 = doc.Relations3d.AddTangent(reference8, reference11, array125, array126, 0.0, False)
8333: stepName = "helpers.CheckJoint"
8334: CheckJoint(relation12, "tangent", 0.0, 0.0, False)
8335: stepName = "helpers.CheckAssembly"
8336: CheckAssembly(doc, 2, 2, 1)
            Case "A07a"
8338: stepName = "helpers.Dependency"
8339: filename1 = Dependency("P01a")
8340: stepName = "doc.Occurrences.AddByFilename"
8341: occurrence2 = doc.Occurrences.AddByFilename(filename1)
8342: stepName = "helpers.ClearInitialRelations"
8343: ClearInitialRelations(occurrence2)
8344: stepName = "occurrence2.PutTransform"
8345: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
8346: stepName = "doc.Relations3d.AddGround"
8347: ground3 = doc.Relations3d.AddGround(occurrence2)
8348: stepName = "helpers.Dependency"
8349: filename4 = Dependency("P02a")
8350: stepName = "doc.Occurrences.AddByFilename"
8351: occurrence5 = doc.Occurrences.AddByFilename(filename4)
8352: stepName = "helpers.ClearInitialRelations"
8353: ClearInitialRelations(occurrence5)
8354: stepName = "occurrence5.PutTransform"
8355: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
8356: stepName = "helpers.PatternOccurrence"
8357: PatternOccurrence(doc, occurrence5, "linear", 3, 0.07, "X")
8358: stepName = "helpers.CheckPlacements"
8359: array127 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 70.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 140.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 210.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0})
8360: CheckPlacements(doc, array127)
8361: stepName = "helpers.CheckDistinctOccurrences"
8362: CheckDistinctOccurrences(doc, 4)
8363: stepName = "helpers.CheckAssembly"
8364: CheckAssembly(doc, -1, 1, 0)
            Case "A07b"
8366: stepName = "helpers.Dependency"
8367: filename1 = Dependency("P01a")
8368: stepName = "doc.Occurrences.AddByFilename"
8369: occurrence2 = doc.Occurrences.AddByFilename(filename1)
8370: stepName = "helpers.ClearInitialRelations"
8371: ClearInitialRelations(occurrence2)
8372: stepName = "occurrence2.PutTransform"
8373: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
8374: stepName = "doc.Relations3d.AddGround"
8375: ground3 = doc.Relations3d.AddGround(occurrence2)
8376: stepName = "helpers.Dependency"
8377: filename4 = Dependency("P02a")
8378: stepName = "doc.Occurrences.AddByFilename"
8379: occurrence5 = doc.Occurrences.AddByFilename(filename4)
8380: stepName = "helpers.ClearInitialRelations"
8381: ClearInitialRelations(occurrence5)
8382: stepName = "occurrence5.PutTransform"
8383: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
8384: stepName = "helpers.PatternOccurrence"
8385: PatternOccurrence(doc, occurrence5, "linear", 4, 0.07, "X")
8386: stepName = "helpers.CheckPlacements"
8387: array128 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 70.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 140.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 210.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 280.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0})
8388: CheckPlacements(doc, array128)
8389: stepName = "helpers.CheckDistinctOccurrences"
8390: CheckDistinctOccurrences(doc, 5)
8391: stepName = "helpers.CheckAssembly"
8392: CheckAssembly(doc, -1, 1, 0)
            Case "A08a"
8394: stepName = "helpers.Dependency"
8395: filename1 = Dependency("P01a")
8396: stepName = "doc.Occurrences.AddByFilename"
8397: occurrence2 = doc.Occurrences.AddByFilename(filename1)
8398: stepName = "helpers.ClearInitialRelations"
8399: ClearInitialRelations(occurrence2)
8400: stepName = "occurrence2.PutTransform"
8401: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
8402: stepName = "doc.Relations3d.AddGround"
8403: ground3 = doc.Relations3d.AddGround(occurrence2)
8404: stepName = "helpers.Dependency"
8405: filename4 = Dependency("P02a")
8406: stepName = "doc.Occurrences.AddByFilename"
8407: occurrence5 = doc.Occurrences.AddByFilename(filename4)
8408: stepName = "helpers.ClearInitialRelations"
8409: ClearInitialRelations(occurrence5)
8410: stepName = "occurrence5.PutTransform"
8411: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
8412: stepName = "helpers.AssemblyState"
8413: array129 = TypedArray("Occurrence", New Object() {occurrence5})
8414: AssemblyState(doc, array129, "second", "master", True)
8415: stepName = "helpers.CheckAssembly"
8416: CheckAssembly(doc, 2, 1, 0)
            Case "A08b"
8418: stepName = "helpers.Dependency"
8419: filename1 = Dependency("P01a")
8420: stepName = "doc.Occurrences.AddByFilename"
8421: occurrence2 = doc.Occurrences.AddByFilename(filename1)
8422: stepName = "helpers.ClearInitialRelations"
8423: ClearInitialRelations(occurrence2)
8424: stepName = "occurrence2.PutTransform"
8425: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
8426: stepName = "doc.Relations3d.AddGround"
8427: ground3 = doc.Relations3d.AddGround(occurrence2)
8428: stepName = "helpers.Dependency"
8429: filename4 = Dependency("P02a")
8430: stepName = "doc.Occurrences.AddByFilename"
8431: occurrence5 = doc.Occurrences.AddByFilename(filename4)
8432: stepName = "helpers.ClearInitialRelations"
8433: ClearInitialRelations(occurrence5)
8434: stepName = "occurrence5.PutTransform"
8435: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
8436: stepName = "helpers.AssemblyState"
8437: array130 = TypedArray("Occurrence", New Object() {occurrence5})
8438: AssemblyState(doc, array130, "second", "second", True)
8439: stepName = "helpers.CheckAssembly"
8440: CheckAssembly(doc, 1, 1, 0)
            Case "A09a"
8442: stepName = "helpers.Dependency"
8443: filename1 = Dependency("P01a")
8444: stepName = "doc.Occurrences.AddByFilename"
8445: occurrence2 = doc.Occurrences.AddByFilename(filename1)
8446: stepName = "helpers.ClearInitialRelations"
8447: ClearInitialRelations(occurrence2)
8448: stepName = "occurrence2.PutTransform"
8449: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
8450: stepName = "doc.Relations3d.AddGround"
8451: ground3 = doc.Relations3d.AddGround(occurrence2)
8452: stepName = "helpers.Dependency"
8453: filename4 = Dependency("P02a")
8454: stepName = "doc.Occurrences.AddByFilename"
8455: occurrence5 = doc.Occurrences.AddByFilename(filename4)
8456: stepName = "helpers.ClearInitialRelations"
8457: ClearInitialRelations(occurrence5)
8458: stepName = "occurrence5.PutTransform"
8459: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
8460: stepName = "helpers.AssemblyState"
8461: array131 = TypedArray("Occurrence", New Object() {occurrence5})
8462: AssemblyState(doc, array131, "View1", "Default", False)
8463: stepName = "helpers.CheckAssembly"
8464: CheckAssembly(doc, 2, 1, 0)
            Case "A09b"
8466: stepName = "helpers.Dependency"
8467: filename1 = Dependency("P01a")
8468: stepName = "doc.Occurrences.AddByFilename"
8469: occurrence2 = doc.Occurrences.AddByFilename(filename1)
8470: stepName = "helpers.ClearInitialRelations"
8471: ClearInitialRelations(occurrence2)
8472: stepName = "occurrence2.PutTransform"
8473: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
8474: stepName = "doc.Relations3d.AddGround"
8475: ground3 = doc.Relations3d.AddGround(occurrence2)
8476: stepName = "helpers.Dependency"
8477: filename4 = Dependency("P02a")
8478: stepName = "doc.Occurrences.AddByFilename"
8479: occurrence5 = doc.Occurrences.AddByFilename(filename4)
8480: stepName = "helpers.ClearInitialRelations"
8481: ClearInitialRelations(occurrence5)
8482: stepName = "occurrence5.PutTransform"
8483: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
8484: stepName = "helpers.AssemblyState"
8485: array132 = TypedArray("Occurrence", New Object() {occurrence5})
8486: AssemblyState(doc, array132, "View1", "View1", False)
8487: stepName = "helpers.CheckAssembly"
8488: CheckAssembly(doc, 2, 1, 0)
            Case "A10a"
8490: stepName = "helpers.Dependency"
8491: filename1 = Dependency("P01a")
8492: stepName = "doc.Occurrences.AddByFilename"
8493: occurrence2 = doc.Occurrences.AddByFilename(filename1)
8494: stepName = "helpers.ClearInitialRelations"
8495: ClearInitialRelations(occurrence2)
8496: stepName = "occurrence2.PutTransform"
8497: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
8498: stepName = "doc.Relations3d.AddGround"
8499: ground3 = doc.Relations3d.AddGround(occurrence2)
8500: stepName = "helpers.Dependency"
8501: filename4 = Dependency("P02a")
8502: stepName = "doc.Occurrences.AddByFilename"
8503: occurrence5 = doc.Occurrences.AddByFilename(filename4)
8504: stepName = "helpers.ClearInitialRelations"
8505: ClearInitialRelations(occurrence5)
8506: stepName = "occurrence5.PutTransform"
8507: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
8508: stepName = "helpers.ApplyAppearance"
8509: ApplyAppearance(doc, occurrence2, "blue", "occurrence")
8510: stepName = "helpers.CheckAssembly"
8511: CheckAssembly(doc, 2, 1, 0)
            Case "A10b"
8513: stepName = "helpers.Dependency"
8514: filename1 = Dependency("P01a")
8515: stepName = "doc.Occurrences.AddByFilename"
8516: occurrence2 = doc.Occurrences.AddByFilename(filename1)
8517: stepName = "helpers.ClearInitialRelations"
8518: ClearInitialRelations(occurrence2)
8519: stepName = "occurrence2.PutTransform"
8520: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
8521: stepName = "doc.Relations3d.AddGround"
8522: ground3 = doc.Relations3d.AddGround(occurrence2)
8523: stepName = "helpers.Dependency"
8524: filename4 = Dependency("P02a")
8525: stepName = "doc.Occurrences.AddByFilename"
8526: occurrence5 = doc.Occurrences.AddByFilename(filename4)
8527: stepName = "helpers.ClearInitialRelations"
8528: ClearInitialRelations(occurrence5)
8529: stepName = "occurrence5.PutTransform"
8530: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
8531: stepName = "helpers.ApplyAppearance"
8532: ApplyAppearance(doc, occurrence2, "green", "occurrence")
8533: stepName = "helpers.CheckAssembly"
8534: CheckAssembly(doc, 2, 1, 0)
            Case "A11a"
8536: stepName = "helpers.Dependency"
8537: filename1 = Dependency("P01a")
8538: stepName = "doc.Occurrences.AddByFilename"
8539: occurrence2 = doc.Occurrences.AddByFilename(filename1)
8540: stepName = "helpers.ClearInitialRelations"
8541: ClearInitialRelations(occurrence2)
8542: stepName = "occurrence2.PutTransform"
8543: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
8544: stepName = "doc.Relations3d.AddGround"
8545: ground3 = doc.Relations3d.AddGround(occurrence2)
8546: stepName = "helpers.Dependency"
8547: filename4 = Dependency("P01a")
8548: stepName = "doc.Occurrences.AddByFilename"
8549: occurrence5 = doc.Occurrences.AddByFilename(filename4)
8550: stepName = "helpers.ClearInitialRelations"
8551: ClearInitialRelations(occurrence5)
8552: stepName = "occurrence5.PutTransform"
8553: occurrence5.PutTransform(0.04, 0.0, 0.0, 0, 0, 1.5707963267948966)
8554: stepName = "helpers.CheckFree"
8555: CheckFree(occurrence5, "block2", "XYZ", "XYZ")
8556: stepName = "helpers.CheckPlacements"
8557: array133 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 40.0, 0.0, 0.0, 0.0, -1.0, 0.0, 1.0, 0.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0})
8558: CheckPlacements(doc, array133)
8559: stepName = "helpers.CheckAssembly"
8560: CheckAssembly(doc, 2, 1, 0)
            Case "A11b"
8562: stepName = "helpers.Dependency"
8563: filename1 = Dependency("P01a")
8564: stepName = "doc.Occurrences.AddByFilename"
8565: occurrence2 = doc.Occurrences.AddByFilename(filename1)
8566: stepName = "helpers.ClearInitialRelations"
8567: ClearInitialRelations(occurrence2)
8568: stepName = "occurrence2.PutTransform"
8569: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
8570: stepName = "doc.Relations3d.AddGround"
8571: ground3 = doc.Relations3d.AddGround(occurrence2)
8572: stepName = "helpers.Dependency"
8573: filename4 = Dependency("P01a")
8574: stepName = "doc.Occurrences.AddByFilename"
8575: occurrence5 = doc.Occurrences.AddByFilename(filename4)
8576: stepName = "helpers.ClearInitialRelations"
8577: ClearInitialRelations(occurrence5)
8578: stepName = "occurrence5.PutTransform"
8579: occurrence5.PutTransform(0.04, 0.0, 0.02, 3.141592653589793, 0, 0)
8580: stepName = "helpers.CheckFree"
8581: CheckFree(occurrence5, "block2", "XYZ", "XYZ")
8582: stepName = "helpers.CheckPlacements"
8583: array134 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 40.0, 0.0, 20.0, 1.0, 0.0, 0.0, 0.0, -1.0, 0.0, 0.0, 0.0, -1.0, 1.0, 1.0})
8584: CheckPlacements(doc, array134)
8585: stepName = "helpers.CheckAssembly"
8586: CheckAssembly(doc, 2, 1, 0)
            Case "A11c"
8588: stepName = "helpers.Dependency"
8589: filename1 = Dependency("P01a")
8590: stepName = "doc.Occurrences.AddByFilename"
8591: occurrence2 = doc.Occurrences.AddByFilename(filename1)
8592: stepName = "helpers.ClearInitialRelations"
8593: ClearInitialRelations(occurrence2)
8594: stepName = "occurrence2.PutTransform"
8595: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
8596: stepName = "doc.Relations3d.AddGround"
8597: ground3 = doc.Relations3d.AddGround(occurrence2)
8598: stepName = "helpers.Dependency"
8599: filename4 = Dependency("P01a")
8600: stepName = "doc.Occurrences.AddByFilename"
8601: occurrence5 = doc.Occurrences.AddByFilename(filename4)
8602: stepName = "helpers.ClearInitialRelations"
8603: ClearInitialRelations(occurrence5)
8604: stepName = "occurrence5.PutTransform"
8605: occurrence5.PutTransform(0.04, 0.0, 0.0, 0, 1.5707963267948966, 0)
8606: stepName = "helpers.CheckFree"
8607: CheckFree(occurrence5, "block2", "XYZ", "XYZ")
8608: stepName = "helpers.CheckPlacements"
8609: array135 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 40.0, 0.0, 0.0, 0.0, 0.0, 1.0, 0.0, 1.0, 0.0, -1.0, 0.0, 0.0, 1.0, 1.0})
8610: CheckPlacements(doc, array135)
8611: stepName = "helpers.CheckAssembly"
8612: CheckAssembly(doc, 2, 1, 0)
            Case "A12a"
8614: stepName = "helpers.SubAssemblyFile"
8615: filename1 = SubAssemblyFile(doc, "A12a/A12-sub", "A12-sub")
8616: stepName = "helpers.Dependency"
8617: filename2 = Dependency("P02a")
8618: stepName = "doc.Occurrences.AddByFilename"
8619: occurrence3 = doc.Occurrences.AddByFilename(filename2)
8620: stepName = "helpers.ClearInitialRelations"
8621: ClearInitialRelations(occurrence3)
8622: stepName = "occurrence3.PutTransform"
8623: occurrence3.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
8624: stepName = "doc.Relations3d.AddGround"
8625: ground4 = doc.Relations3d.AddGround(occurrence3)
8626: stepName = "doc.Occurrences.AddByFilename"
8627: occurrence5 = doc.Occurrences.AddByFilename(filename1)
8628: stepName = "helpers.ClearInitialRelations"
8629: ClearInitialRelations(occurrence5)
8630: stepName = "occurrence5.PutTransform"
8631: occurrence5.PutTransform(0.06, 0.0, 0.0, 0, 0, 0)
8632: stepName = "helpers.CheckFree"
8633: CheckFree(occurrence5, "sub", "XYZ", "XYZ")
8634: stepName = "helpers.CheckPlacements"
8635: array136 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0, 60.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 60.0, 0.0, 10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0})
8636: CheckPlacements(doc, array136)
8637: stepName = "helpers.CheckAssembly"
8638: CheckAssembly(doc, 2, 1, 0)
            Case "A12b"
8640: stepName = "helpers.SubAssemblyFile"
8641: filename1 = SubAssemblyFile(doc, "A12b/A12-sub", "A12-sub")
8642: stepName = "helpers.Dependency"
8643: filename2 = Dependency("P02a")
8644: stepName = "doc.Occurrences.AddByFilename"
8645: occurrence3 = doc.Occurrences.AddByFilename(filename2)
8646: stepName = "helpers.ClearInitialRelations"
8647: ClearInitialRelations(occurrence3)
8648: stepName = "occurrence3.PutTransform"
8649: occurrence3.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
8650: stepName = "doc.Relations3d.AddGround"
8651: ground4 = doc.Relations3d.AddGround(occurrence3)
8652: stepName = "doc.Occurrences.AddByFilename"
8653: occurrence5 = doc.Occurrences.AddByFilename(filename1)
8654: stepName = "helpers.ClearInitialRelations"
8655: ClearInitialRelations(occurrence5)
8656: stepName = "occurrence5.PutTransform"
8657: occurrence5.PutTransform(0.06, 0.0, 0.0, 0, 0, 0)
8658: stepName = "doc.Relations3d.AddGround"
8659: ground6 = doc.Relations3d.AddGround(occurrence5)
8660: stepName = "helpers.CheckPlacements"
8661: array137 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0, 60.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 60.0, 0.0, 10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0})
8662: CheckPlacements(doc, array137)
8663: stepName = "helpers.CheckAssembly"
8664: CheckAssembly(doc, 2, 2, 0)
            Case "A12c"
8666: stepName = "helpers.SubAssemblyFile"
8667: filename1 = SubAssemblyFile(doc, "A12c/A12-sub", "A12-sub")
8668: stepName = "helpers.Dependency"
8669: filename2 = Dependency("P02a")
8670: stepName = "doc.Occurrences.AddByFilename"
8671: occurrence3 = doc.Occurrences.AddByFilename(filename2)
8672: stepName = "helpers.ClearInitialRelations"
8673: ClearInitialRelations(occurrence3)
8674: stepName = "occurrence3.PutTransform"
8675: occurrence3.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
8676: stepName = "doc.Relations3d.AddGround"
8677: ground4 = doc.Relations3d.AddGround(occurrence3)
8678: stepName = "doc.Occurrences.AddByFilename"
8679: occurrence5 = doc.Occurrences.AddByFilename(filename1)
8680: stepName = "helpers.ClearInitialRelations"
8681: ClearInitialRelations(occurrence5)
8682: stepName = "occurrence5.PutTransform"
8683: occurrence5.PutTransform(0.06, 0.0, 0.0, 0, 0, 1.5707963267948966)
8684: stepName = "helpers.CheckFree"
8685: CheckFree(occurrence5, "sub", "XYZ", "XYZ")
8686: stepName = "helpers.CheckPlacements"
8687: array138 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0, 60.0, 0.0, 0.0, 0.0, -1.0, 0.0, 1.0, 0.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 60.0, 0.0, 10.0, 0.0, -1.0, 0.0, 1.0, 0.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0})
8688: CheckPlacements(doc, array138)
8689: stepName = "helpers.CheckAssembly"
8690: CheckAssembly(doc, 2, 1, 0)
            Case "A13a"
8692: stepName = "helpers.SubAssemblyFile"
8693: filename1 = SubAssemblyFile(doc, "A13a/A13-pair", "A13-pair")
8694: stepName = "helpers.SubAssemblyFile"
8695: filename2 = SubAssemblyFile(doc, "A13a/A13-mid", "A13-mid")
8696: stepName = "doc.Occurrences.AddByFilename"
8697: occurrence3 = doc.Occurrences.AddByFilename(filename2)
8698: stepName = "helpers.ClearInitialRelations"
8699: ClearInitialRelations(occurrence3)
8700: stepName = "occurrence3.PutTransform"
8701: occurrence3.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
8702: stepName = "doc.Relations3d.AddGround"
8703: ground4 = doc.Relations3d.AddGround(occurrence3)
8704: stepName = "helpers.CheckPlacements"
8705: array139 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 0.0, 0.0, 10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0})
8706: CheckPlacements(doc, array139)
8707: stepName = "helpers.CheckAssembly"
8708: CheckAssembly(doc, 1, 1, 0)
            Case "A13b"
8710: stepName = "helpers.SubAssemblyFile"
8711: filename1 = SubAssemblyFile(doc, "A13b/A13-pair", "A13-pair")
8712: stepName = "helpers.SubAssemblyFile"
8713: filename2 = SubAssemblyFile(doc, "A13b/A13-mid", "A13-mid")
8714: stepName = "doc.Occurrences.AddByFilename"
8715: occurrence3 = doc.Occurrences.AddByFilename(filename2)
8716: stepName = "helpers.ClearInitialRelations"
8717: ClearInitialRelations(occurrence3)
8718: stepName = "occurrence3.PutTransform"
8719: occurrence3.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
8720: stepName = "doc.Relations3d.AddGround"
8721: ground4 = doc.Relations3d.AddGround(occurrence3)
8722: stepName = "doc.Occurrences.AddByFilename"
8723: occurrence5 = doc.Occurrences.AddByFilename(filename2)
8724: stepName = "helpers.ClearInitialRelations"
8725: ClearInitialRelations(occurrence5)
8726: stepName = "occurrence5.PutTransform"
8727: occurrence5.PutTransform(0.08, 0.0, 0.0, 0, 0, 1.5707963267948966)
8728: stepName = "helpers.CheckFree"
8729: CheckFree(occurrence5, "mid2", "XYZ", "XYZ")
8730: stepName = "helpers.CheckPlacements"
8731: array140 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 0.0, 0.0, 10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0, 80.0, 0.0, 0.0, 0.0, -1.0, 0.0, 1.0, 0.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0, 80.0, 0.0, 0.0, 0.0, -1.0, 0.0, 1.0, 0.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 80.0, 0.0, 10.0, 0.0, -1.0, 0.0, 1.0, 0.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0})
8732: CheckPlacements(doc, array140)
8733: stepName = "helpers.CheckAssembly"
8734: CheckAssembly(doc, 2, 1, 0)
            Case "A14a"
8736: stepName = "helpers.Dependency"
8737: filename1 = Dependency("P01a")
8738: stepName = "doc.Occurrences.AddByFilename"
8739: occurrence2 = doc.Occurrences.AddByFilename(filename1)
8740: stepName = "helpers.ClearInitialRelations"
8741: ClearInitialRelations(occurrence2)
8742: stepName = "occurrence2.PutTransform"
8743: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
8744: stepName = "doc.Relations3d.AddGround"
8745: ground3 = doc.Relations3d.AddGround(occurrence2)
8746: stepName = "helpers.Dependency"
8747: filename4 = Dependency("P01a")
8748: stepName = "doc.Occurrences.AddByFilename"
8749: occurrence5 = doc.Occurrences.AddByFilename(filename4)
8750: stepName = "helpers.ClearInitialRelations"
8751: ClearInitialRelations(occurrence5)
8752: stepName = "occurrence5.PutTransform"
8753: occurrence5.PutTransform(0.0, 0.0, 0.01, 0, 0, 0)
8754: stepName = "occurrence5.OccurrenceDocument.Models.Item"
8755: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
8756: stepName = "helpers.FaceAt"
8757: face7 = FaceAt(componentmodel6, 0.0, 0.0, 0.0, 0, 0, -1)
8758: stepName = "doc.CreateReference"
8759: reference8 = doc.CreateReference(occurrence5, face7)
8760: stepName = "occurrence2.OccurrenceDocument.Models.Item"
8761: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
8762: stepName = "helpers.FaceAt"
8763: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.01, 0, 0, 1)
8764: stepName = "doc.CreateReference"
8765: reference11 = doc.CreateReference(occurrence2, face10)
8766: stepName = "doc.Relations3d.AddPlanar"
8767: array141 = TypedArray("Double", New Object() {0.0, 0.0, 0.0})
8768: array142 = TypedArray("Double", New Object() {0.0, 0.0, 0.01})
8769: relation12 = doc.Relations3d.AddPlanar(reference8, reference11, False, array141, array142)
8770: stepName = "relation12.FixedOffset"
8771: relation12.FixedOffset = True
8772: stepName = "relation12.Offset"
8773: relation12.Offset = 0.0
8774: stepName = "relation12.NormalsAligned"
8775: relation12.NormalsAligned = False
8776: stepName = "occurrence5.OccurrenceDocument.Models.Item"
8777: componentmodel13 = occurrence5.OccurrenceDocument.Models.Item(1)
8778: stepName = "helpers.FaceAt"
8779: face14 = FaceAt(componentmodel13, 0.01, 0.0, 0.005, 1, 0, 0)
8780: stepName = "doc.CreateReference"
8781: reference15 = doc.CreateReference(occurrence5, face14)
8782: stepName = "occurrence2.OccurrenceDocument.Models.Item"
8783: componentmodel16 = occurrence2.OccurrenceDocument.Models.Item(1)
8784: stepName = "helpers.FaceAt"
8785: face17 = FaceAt(componentmodel16, 0.01, 0.0, 0.005, 1, 0, 0)
8786: stepName = "doc.CreateReference"
8787: reference18 = doc.CreateReference(occurrence2, face17)
8788: stepName = "doc.Relations3d.AddPlanar"
8789: array143 = TypedArray("Double", New Object() {0.01, 0.0, 0.005})
8790: array144 = TypedArray("Double", New Object() {0.01, 0.0, 0.005})
8791: relation19 = doc.Relations3d.AddPlanar(reference15, reference18, True, array143, array144)
8792: stepName = "relation19.FixedOffset"
8793: relation19.FixedOffset = True
8794: stepName = "relation19.Offset"
8795: relation19.Offset = 0.0
8796: stepName = "relation19.NormalsAligned"
8797: relation19.NormalsAligned = True
8798: stepName = "occurrence5.OccurrenceDocument.Models.Item"
8799: componentmodel20 = occurrence5.OccurrenceDocument.Models.Item(1)
8800: stepName = "helpers.FaceAt"
8801: face21 = FaceAt(componentmodel20, 0.0, 0.015, 0.005, 0, 1, 0)
8802: stepName = "doc.CreateReference"
8803: reference22 = doc.CreateReference(occurrence5, face21)
8804: stepName = "occurrence2.OccurrenceDocument.Models.Item"
8805: componentmodel23 = occurrence2.OccurrenceDocument.Models.Item(1)
8806: stepName = "helpers.FaceAt"
8807: face24 = FaceAt(componentmodel23, 0.0, 0.015, 0.005, 0, 1, 0)
8808: stepName = "doc.CreateReference"
8809: reference25 = doc.CreateReference(occurrence2, face24)
8810: stepName = "doc.Relations3d.AddPlanar"
8811: array145 = TypedArray("Double", New Object() {0.0, 0.015, 0.005})
8812: array146 = TypedArray("Double", New Object() {0.0, 0.015, 0.005})
8813: relation26 = doc.Relations3d.AddPlanar(reference22, reference25, True, array145, array146)
8814: stepName = "relation26.FixedOffset"
8815: relation26.FixedOffset = True
8816: stepName = "relation26.Offset"
8817: relation26.Offset = 0.0
8818: stepName = "relation26.NormalsAligned"
8819: relation26.NormalsAligned = True
8820: stepName = "helpers.CheckJoint"
8821: CheckJoint(relation12, "planar", 0.0, 0.0, False)
8822: stepName = "helpers.CheckJoint"
8823: CheckJoint(relation19, "planar", 0.0, 0.0, True)
8824: stepName = "helpers.CheckJoint"
8825: CheckJoint(relation26, "planar", 0.0, 0.0, True)
8826: stepName = "helpers.CheckFree"
8827: CheckFree(occurrence5, "block2", "", "")
8828: stepName = "helpers.CheckPlacements"
8829: array147 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 0.0, 0.0, 10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0})
8830: CheckPlacements(doc, array147)
8831: stepName = "helpers.CheckAssembly"
8832: CheckAssembly(doc, 2, 4, 3)
            Case "A14b"
8834: stepName = "helpers.Dependency"
8835: filename1 = Dependency("P01a")
8836: stepName = "doc.Occurrences.AddByFilename"
8837: occurrence2 = doc.Occurrences.AddByFilename(filename1)
8838: stepName = "helpers.ClearInitialRelations"
8839: ClearInitialRelations(occurrence2)
8840: stepName = "occurrence2.PutTransform"
8841: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
8842: stepName = "doc.Relations3d.AddGround"
8843: ground3 = doc.Relations3d.AddGround(occurrence2)
8844: stepName = "helpers.Dependency"
8845: filename4 = Dependency("P01a")
8846: stepName = "doc.Occurrences.AddByFilename"
8847: occurrence5 = doc.Occurrences.AddByFilename(filename4)
8848: stepName = "helpers.ClearInitialRelations"
8849: ClearInitialRelations(occurrence5)
8850: stepName = "occurrence5.PutTransform"
8851: occurrence5.PutTransform(0.005, 0.0, 0.01, 0, 0, 0)
8852: stepName = "occurrence5.OccurrenceDocument.Models.Item"
8853: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
8854: stepName = "helpers.FaceAt"
8855: face7 = FaceAt(componentmodel6, 0.0, 0.0, 0.0, 0, 0, -1)
8856: stepName = "doc.CreateReference"
8857: reference8 = doc.CreateReference(occurrence5, face7)
8858: stepName = "occurrence2.OccurrenceDocument.Models.Item"
8859: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
8860: stepName = "helpers.FaceAt"
8861: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.01, 0, 0, 1)
8862: stepName = "doc.CreateReference"
8863: reference11 = doc.CreateReference(occurrence2, face10)
8864: stepName = "doc.Relations3d.AddPlanar"
8865: array148 = TypedArray("Double", New Object() {0.0, 0.0, 0.0})
8866: array149 = TypedArray("Double", New Object() {0.0, 0.0, 0.01})
8867: relation12 = doc.Relations3d.AddPlanar(reference8, reference11, False, array148, array149)
8868: stepName = "relation12.FixedOffset"
8869: relation12.FixedOffset = True
8870: stepName = "relation12.Offset"
8871: relation12.Offset = 0.0
8872: stepName = "relation12.NormalsAligned"
8873: relation12.NormalsAligned = False
8874: stepName = "occurrence5.OccurrenceDocument.Models.Item"
8875: componentmodel13 = occurrence5.OccurrenceDocument.Models.Item(1)
8876: stepName = "helpers.FaceAt"
8877: face14 = FaceAt(componentmodel13, 0.01, 0.0, 0.005, 1, 0, 0)
8878: stepName = "doc.CreateReference"
8879: reference15 = doc.CreateReference(occurrence5, face14)
8880: stepName = "occurrence2.OccurrenceDocument.Models.Item"
8881: componentmodel16 = occurrence2.OccurrenceDocument.Models.Item(1)
8882: stepName = "helpers.FaceAt"
8883: face17 = FaceAt(componentmodel16, 0.01, 0.0, 0.005, 1, 0, 0)
8884: stepName = "doc.CreateReference"
8885: reference18 = doc.CreateReference(occurrence2, face17)
8886: stepName = "doc.Relations3d.AddPlanar"
8887: array150 = TypedArray("Double", New Object() {0.01, 0.0, 0.005})
8888: array151 = TypedArray("Double", New Object() {0.01, 0.0, 0.005})
8889: relation19 = doc.Relations3d.AddPlanar(reference15, reference18, True, array150, array151)
8890: stepName = "relation19.FixedOffset"
8891: relation19.FixedOffset = True
8892: stepName = "relation19.Offset"
8893: relation19.Offset = -0.005
8894: stepName = "relation19.NormalsAligned"
8895: relation19.NormalsAligned = True
8896: stepName = "occurrence5.OccurrenceDocument.Models.Item"
8897: componentmodel20 = occurrence5.OccurrenceDocument.Models.Item(1)
8898: stepName = "helpers.FaceAt"
8899: face21 = FaceAt(componentmodel20, 0.0, 0.015, 0.005, 0, 1, 0)
8900: stepName = "doc.CreateReference"
8901: reference22 = doc.CreateReference(occurrence5, face21)
8902: stepName = "occurrence2.OccurrenceDocument.Models.Item"
8903: componentmodel23 = occurrence2.OccurrenceDocument.Models.Item(1)
8904: stepName = "helpers.FaceAt"
8905: face24 = FaceAt(componentmodel23, 0.0, 0.015, 0.005, 0, 1, 0)
8906: stepName = "doc.CreateReference"
8907: reference25 = doc.CreateReference(occurrence2, face24)
8908: stepName = "doc.Relations3d.AddPlanar"
8909: array152 = TypedArray("Double", New Object() {0.0, 0.015, 0.005})
8910: array153 = TypedArray("Double", New Object() {0.0, 0.015, 0.005})
8911: relation26 = doc.Relations3d.AddPlanar(reference22, reference25, True, array152, array153)
8912: stepName = "relation26.FixedOffset"
8913: relation26.FixedOffset = True
8914: stepName = "relation26.Offset"
8915: relation26.Offset = 0.0
8916: stepName = "relation26.NormalsAligned"
8917: relation26.NormalsAligned = True
8918: stepName = "helpers.CheckJoint"
8919: CheckJoint(relation12, "planar", 0.0, 0.0, False)
8920: stepName = "helpers.CheckJoint"
8921: CheckJoint(relation19, "planar", -0.005, 0.0, True)
8922: stepName = "helpers.CheckJoint"
8923: CheckJoint(relation26, "planar", 0.0, 0.0, True)
8924: stepName = "helpers.CheckFree"
8925: CheckFree(occurrence5, "block2", "", "")
8926: stepName = "helpers.CheckPlacements"
8927: array154 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 5.0, 0.0, 10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0})
8928: CheckPlacements(doc, array154)
8929: stepName = "helpers.CheckAssembly"
8930: CheckAssembly(doc, 2, 4, 3)
            Case "A14c"
8932: stepName = "helpers.Dependency"
8933: filename1 = Dependency("P01a")
8934: stepName = "doc.Occurrences.AddByFilename"
8935: occurrence2 = doc.Occurrences.AddByFilename(filename1)
8936: stepName = "helpers.ClearInitialRelations"
8937: ClearInitialRelations(occurrence2)
8938: stepName = "occurrence2.PutTransform"
8939: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
8940: stepName = "doc.Relations3d.AddGround"
8941: ground3 = doc.Relations3d.AddGround(occurrence2)
8942: stepName = "helpers.Dependency"
8943: filename4 = Dependency("P01a")
8944: stepName = "doc.Occurrences.AddByFilename"
8945: occurrence5 = doc.Occurrences.AddByFilename(filename4)
8946: stepName = "helpers.ClearInitialRelations"
8947: ClearInitialRelations(occurrence5)
8948: stepName = "occurrence5.PutTransform"
8949: occurrence5.PutTransform(0.0, 0.0, 0.01, 0, 0, 3.141592653589793)
8950: stepName = "occurrence5.OccurrenceDocument.Models.Item"
8951: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
8952: stepName = "helpers.FaceAt"
8953: face7 = FaceAt(componentmodel6, 0.0, 0.0, 0.0, 0, 0, -1)
8954: stepName = "doc.CreateReference"
8955: reference8 = doc.CreateReference(occurrence5, face7)
8956: stepName = "occurrence2.OccurrenceDocument.Models.Item"
8957: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
8958: stepName = "helpers.FaceAt"
8959: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.01, 0, 0, 1)
8960: stepName = "doc.CreateReference"
8961: reference11 = doc.CreateReference(occurrence2, face10)
8962: stepName = "doc.Relations3d.AddPlanar"
8963: array155 = TypedArray("Double", New Object() {0.0, 0.0, 0.0})
8964: array156 = TypedArray("Double", New Object() {0.0, 0.0, 0.01})
8965: relation12 = doc.Relations3d.AddPlanar(reference8, reference11, False, array155, array156)
8966: stepName = "relation12.FixedOffset"
8967: relation12.FixedOffset = True
8968: stepName = "relation12.Offset"
8969: relation12.Offset = 0.0
8970: stepName = "relation12.NormalsAligned"
8971: relation12.NormalsAligned = False
8972: stepName = "occurrence5.OccurrenceDocument.Models.Item"
8973: componentmodel13 = occurrence5.OccurrenceDocument.Models.Item(1)
8974: stepName = "helpers.FaceAt"
8975: face14 = FaceAt(componentmodel13, -0.01, 0.0, 0.005, -1, 0, 0)
8976: stepName = "doc.CreateReference"
8977: reference15 = doc.CreateReference(occurrence5, face14)
8978: stepName = "occurrence2.OccurrenceDocument.Models.Item"
8979: componentmodel16 = occurrence2.OccurrenceDocument.Models.Item(1)
8980: stepName = "helpers.FaceAt"
8981: face17 = FaceAt(componentmodel16, 0.01, 0.0, 0.005, 1, 0, 0)
8982: stepName = "doc.CreateReference"
8983: reference18 = doc.CreateReference(occurrence2, face17)
8984: stepName = "doc.Relations3d.AddPlanar"
8985: array157 = TypedArray("Double", New Object() {-0.01, 0.0, 0.005})
8986: array158 = TypedArray("Double", New Object() {0.01, 0.0, 0.005})
8987: relation19 = doc.Relations3d.AddPlanar(reference15, reference18, True, array157, array158)
8988: stepName = "relation19.FixedOffset"
8989: relation19.FixedOffset = True
8990: stepName = "relation19.Offset"
8991: relation19.Offset = 0.0
8992: stepName = "relation19.NormalsAligned"
8993: relation19.NormalsAligned = True
8994: stepName = "occurrence5.OccurrenceDocument.Models.Item"
8995: componentmodel20 = occurrence5.OccurrenceDocument.Models.Item(1)
8996: stepName = "helpers.FaceAt"
8997: face21 = FaceAt(componentmodel20, 0.0, -0.015, 0.005, 0, -1, 0)
8998: stepName = "doc.CreateReference"
8999: reference22 = doc.CreateReference(occurrence5, face21)
9000: stepName = "occurrence2.OccurrenceDocument.Models.Item"
9001: componentmodel23 = occurrence2.OccurrenceDocument.Models.Item(1)
9002: stepName = "helpers.FaceAt"
9003: face24 = FaceAt(componentmodel23, 0.0, 0.015, 0.005, 0, 1, 0)
9004: stepName = "doc.CreateReference"
9005: reference25 = doc.CreateReference(occurrence2, face24)
9006: stepName = "doc.Relations3d.AddPlanar"
9007: array159 = TypedArray("Double", New Object() {0.0, -0.015, 0.005})
9008: array160 = TypedArray("Double", New Object() {0.0, 0.015, 0.005})
9009: relation26 = doc.Relations3d.AddPlanar(reference22, reference25, True, array159, array160)
9010: stepName = "relation26.FixedOffset"
9011: relation26.FixedOffset = True
9012: stepName = "relation26.Offset"
9013: relation26.Offset = 0.0
9014: stepName = "relation26.NormalsAligned"
9015: relation26.NormalsAligned = True
9016: stepName = "helpers.CheckJoint"
9017: CheckJoint(relation12, "planar", 0.0, 0.0, False)
9018: stepName = "helpers.CheckJoint"
9019: CheckJoint(relation19, "planar", 0.0, 0.0, True)
9020: stepName = "helpers.CheckJoint"
9021: CheckJoint(relation26, "planar", 0.0, 0.0, True)
9022: stepName = "helpers.CheckFree"
9023: CheckFree(occurrence5, "block2", "", "")
9024: stepName = "helpers.CheckPlacements"
9025: array161 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 0.0, 0.0, 10.0, -1.0, 0.0, 0.0, 0.0, -1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0})
9026: CheckPlacements(doc, array161)
9027: stepName = "helpers.CheckAssembly"
9028: CheckAssembly(doc, 2, 4, 3)
            Case "A15a"
9030: stepName = "helpers.Dependency"
9031: filename1 = Dependency("P02a")
9032: stepName = "doc.Occurrences.AddByFilename"
9033: occurrence2 = doc.Occurrences.AddByFilename(filename1)
9034: stepName = "helpers.ClearInitialRelations"
9035: ClearInitialRelations(occurrence2)
9036: stepName = "occurrence2.PutTransform"
9037: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
9038: stepName = "doc.Relations3d.AddGround"
9039: ground3 = doc.Relations3d.AddGround(occurrence2)
9040: stepName = "helpers.Dependency"
9041: filename4 = Dependency("P01a")
9042: stepName = "doc.Occurrences.AddByFilename"
9043: occurrence5 = doc.Occurrences.AddByFilename(filename4)
9044: stepName = "helpers.ClearInitialRelations"
9045: ClearInitialRelations(occurrence5)
9046: stepName = "occurrence5.PutTransform"
9047: occurrence5.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
9048: stepName = "helpers.AxialZ"
9049: axial6 = AxialZ(doc, occurrence5, occurrence2, True)
9050: stepName = "occurrence5.OccurrenceDocument.Models.Item"
9051: componentmodel7 = occurrence5.OccurrenceDocument.Models.Item(1)
9052: stepName = "helpers.FaceAt"
9053: face8 = FaceAt(componentmodel7, 0.0, 0.0, 0.0, 0, 0, -1)
9054: stepName = "doc.CreateReference"
9055: reference9 = doc.CreateReference(occurrence5, face8)
9056: stepName = "occurrence2.OccurrenceDocument.Models.Item"
9057: componentmodel10 = occurrence2.OccurrenceDocument.Models.Item(1)
9058: stepName = "helpers.FaceAt"
9059: face11 = FaceAt(componentmodel10, 0.025, 0.0, 0.0, 0, 0, -1)
9060: stepName = "doc.CreateReference"
9061: reference12 = doc.CreateReference(occurrence2, face11)
9062: stepName = "doc.Relations3d.AddPlanar"
9063: array162 = TypedArray("Double", New Object() {0.0, 0.0, 0.0})
9064: array163 = TypedArray("Double", New Object() {0.025, 0.0, 0.0})
9065: relation13 = doc.Relations3d.AddPlanar(reference9, reference12, True, array162, array163)
9066: stepName = "relation13.FixedOffset"
9067: relation13.FixedOffset = True
9068: stepName = "relation13.Offset"
9069: relation13.Offset = 0.0
9070: stepName = "relation13.NormalsAligned"
9071: relation13.NormalsAligned = True
9072: stepName = "helpers.CardNote"
9073: CardNote("no limit stored: Solid Edge stores no rotation, cone or in-plane limit through its API")
9074: stepName = "occurrence5.PutTransform"
9075: occurrence5.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
9076: stepName = "helpers.CheckJoint"
9077: CheckJoint(axial6, "axialz", 0.0, 0.0, True)
9078: stepName = "helpers.CheckJoint"
9079: CheckJoint(relation13, "planar", 0.0, 0.0, True)
9080: stepName = "helpers.CheckFree"
9081: CheckFree(occurrence5, "block", "Z", "")
9082: stepName = "helpers.CheckPlacements"
9083: array164 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0})
9084: CheckPlacements(doc, array164)
9085: stepName = "helpers.CheckAssembly"
9086: CheckAssembly(doc, 2, 3, 2)
            Case "A15b"
9088: stepName = "helpers.Dependency"
9089: filename1 = Dependency("P02a")
9090: stepName = "doc.Occurrences.AddByFilename"
9091: occurrence2 = doc.Occurrences.AddByFilename(filename1)
9092: stepName = "helpers.ClearInitialRelations"
9093: ClearInitialRelations(occurrence2)
9094: stepName = "occurrence2.PutTransform"
9095: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
9096: stepName = "doc.Relations3d.AddGround"
9097: ground3 = doc.Relations3d.AddGround(occurrence2)
9098: stepName = "helpers.Dependency"
9099: filename4 = Dependency("P01a")
9100: stepName = "doc.Occurrences.AddByFilename"
9101: occurrence5 = doc.Occurrences.AddByFilename(filename4)
9102: stepName = "helpers.ClearInitialRelations"
9103: ClearInitialRelations(occurrence5)
9104: stepName = "occurrence5.PutTransform"
9105: occurrence5.PutTransform(0.0, 0.0, 0.0, 0, 0, 0.5235987755982988)
9106: stepName = "helpers.AxialZ"
9107: axial6 = AxialZ(doc, occurrence5, occurrence2, True)
9108: stepName = "occurrence5.OccurrenceDocument.Models.Item"
9109: componentmodel7 = occurrence5.OccurrenceDocument.Models.Item(1)
9110: stepName = "helpers.FaceAt"
9111: face8 = FaceAt(componentmodel7, 0.0, 0.0, 0.0, 0, 0, -1)
9112: stepName = "doc.CreateReference"
9113: reference9 = doc.CreateReference(occurrence5, face8)
9114: stepName = "occurrence2.OccurrenceDocument.Models.Item"
9115: componentmodel10 = occurrence2.OccurrenceDocument.Models.Item(1)
9116: stepName = "helpers.FaceAt"
9117: face11 = FaceAt(componentmodel10, 0.025, 0.0, 0.0, 0, 0, -1)
9118: stepName = "doc.CreateReference"
9119: reference12 = doc.CreateReference(occurrence2, face11)
9120: stepName = "doc.Relations3d.AddPlanar"
9121: array165 = TypedArray("Double", New Object() {0.0, 0.0, 0.0})
9122: array166 = TypedArray("Double", New Object() {0.025, 0.0, 0.0})
9123: relation13 = doc.Relations3d.AddPlanar(reference9, reference12, True, array165, array166)
9124: stepName = "relation13.FixedOffset"
9125: relation13.FixedOffset = True
9126: stepName = "relation13.Offset"
9127: relation13.Offset = 0.0
9128: stepName = "relation13.NormalsAligned"
9129: relation13.NormalsAligned = True
9130: stepName = "helpers.CardNote"
9131: CardNote("no limit stored: Solid Edge stores no rotation, cone or in-plane limit through its API")
9132: stepName = "occurrence5.PutTransform"
9133: occurrence5.PutTransform(0.0, 0.0, 0.0, 0, 0, 0.5235987755982988)
9134: stepName = "helpers.CheckJoint"
9135: CheckJoint(axial6, "axialz", 0.0, 0.0, True)
9136: stepName = "helpers.CheckJoint"
9137: CheckJoint(relation13, "planar", 0.0, 0.0, True)
9138: stepName = "helpers.CheckFree"
9139: CheckFree(occurrence5, "block", "Z", "")
9140: stepName = "helpers.CheckPlacements"
9141: array167 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0, 0.0, 0.0, 0.0, 0.866025, -0.5, 0.0, 0.5, 0.866025, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0})
9142: CheckPlacements(doc, array167)
9143: stepName = "helpers.CheckAssembly"
9144: CheckAssembly(doc, 2, 3, 2)
            Case "A15c"
9146: stepName = "helpers.Dependency"
9147: filename1 = Dependency("P02a")
9148: stepName = "doc.Occurrences.AddByFilename"
9149: occurrence2 = doc.Occurrences.AddByFilename(filename1)
9150: stepName = "helpers.ClearInitialRelations"
9151: ClearInitialRelations(occurrence2)
9152: stepName = "occurrence2.PutTransform"
9153: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
9154: stepName = "doc.Relations3d.AddGround"
9155: ground3 = doc.Relations3d.AddGround(occurrence2)
9156: stepName = "helpers.Dependency"
9157: filename4 = Dependency("P01a")
9158: stepName = "doc.Occurrences.AddByFilename"
9159: occurrence5 = doc.Occurrences.AddByFilename(filename4)
9160: stepName = "helpers.ClearInitialRelations"
9161: ClearInitialRelations(occurrence5)
9162: stepName = "occurrence5.PutTransform"
9163: occurrence5.PutTransform(0.0, 0.0, 0.0, 0, 0, 1.5707963267948966)
9164: stepName = "helpers.AxialZ"
9165: axial6 = AxialZ(doc, occurrence5, occurrence2, True)
9166: stepName = "occurrence5.OccurrenceDocument.Models.Item"
9167: componentmodel7 = occurrence5.OccurrenceDocument.Models.Item(1)
9168: stepName = "helpers.FaceAt"
9169: face8 = FaceAt(componentmodel7, 0.0, 0.0, 0.0, 0, 0, -1)
9170: stepName = "doc.CreateReference"
9171: reference9 = doc.CreateReference(occurrence5, face8)
9172: stepName = "occurrence2.OccurrenceDocument.Models.Item"
9173: componentmodel10 = occurrence2.OccurrenceDocument.Models.Item(1)
9174: stepName = "helpers.FaceAt"
9175: face11 = FaceAt(componentmodel10, 0.025, 0.0, 0.0, 0, 0, -1)
9176: stepName = "doc.CreateReference"
9177: reference12 = doc.CreateReference(occurrence2, face11)
9178: stepName = "doc.Relations3d.AddPlanar"
9179: array168 = TypedArray("Double", New Object() {0.0, 0.0, 0.0})
9180: array169 = TypedArray("Double", New Object() {0.025, 0.0, 0.0})
9181: relation13 = doc.Relations3d.AddPlanar(reference9, reference12, True, array168, array169)
9182: stepName = "relation13.FixedOffset"
9183: relation13.FixedOffset = True
9184: stepName = "relation13.Offset"
9185: relation13.Offset = 0.0
9186: stepName = "relation13.NormalsAligned"
9187: relation13.NormalsAligned = True
9188: stepName = "helpers.CardNote"
9189: CardNote("no limit stored: Solid Edge stores no rotation, cone or in-plane limit through its API")
9190: stepName = "occurrence5.PutTransform"
9191: occurrence5.PutTransform(0.0, 0.0, 0.0, 0, 0, 1.5707963267948966)
9192: stepName = "helpers.CheckJoint"
9193: CheckJoint(axial6, "axialz", 0.0, 0.0, True)
9194: stepName = "helpers.CheckJoint"
9195: CheckJoint(relation13, "planar", 0.0, 0.0, True)
9196: stepName = "helpers.CheckFree"
9197: CheckFree(occurrence5, "block", "Z", "")
9198: stepName = "helpers.CheckPlacements"
9199: array170 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0, 0.0, 0.0, 0.0, 0.0, -1.0, 0.0, 1.0, 0.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0})
9200: CheckPlacements(doc, array170)
9201: stepName = "helpers.CheckAssembly"
9202: CheckAssembly(doc, 2, 3, 2)
            Case "A16a"
9204: stepName = "helpers.Dependency"
9205: filename1 = Dependency("P01a")
9206: stepName = "doc.Occurrences.AddByFilename"
9207: occurrence2 = doc.Occurrences.AddByFilename(filename1)
9208: stepName = "helpers.ClearInitialRelations"
9209: ClearInitialRelations(occurrence2)
9210: stepName = "occurrence2.PutTransform"
9211: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
9212: stepName = "doc.Relations3d.AddGround"
9213: ground3 = doc.Relations3d.AddGround(occurrence2)
9214: stepName = "helpers.Dependency"
9215: filename4 = Dependency("P01a")
9216: stepName = "doc.Occurrences.AddByFilename"
9217: occurrence5 = doc.Occurrences.AddByFilename(filename4)
9218: stepName = "helpers.ClearInitialRelations"
9219: ClearInitialRelations(occurrence5)
9220: stepName = "occurrence5.PutTransform"
9221: occurrence5.PutTransform(0.0, 0.0, 0.01, 0, 0, 0)
9222: stepName = "occurrence5.OccurrenceDocument.Models.Item"
9223: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
9224: stepName = "helpers.FaceAt"
9225: face7 = FaceAt(componentmodel6, 0.0, 0.0, 0.0, 0, 0, -1)
9226: stepName = "doc.CreateReference"
9227: reference8 = doc.CreateReference(occurrence5, face7)
9228: stepName = "occurrence2.OccurrenceDocument.Models.Item"
9229: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
9230: stepName = "helpers.FaceAt"
9231: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.01, 0, 0, 1)
9232: stepName = "doc.CreateReference"
9233: reference11 = doc.CreateReference(occurrence2, face10)
9234: stepName = "doc.Relations3d.AddPlanar"
9235: array171 = TypedArray("Double", New Object() {0.0, 0.0, 0.0})
9236: array172 = TypedArray("Double", New Object() {0.0, 0.0, 0.01})
9237: relation12 = doc.Relations3d.AddPlanar(reference8, reference11, False, array171, array172)
9238: stepName = "relation12.FixedOffset"
9239: relation12.FixedOffset = True
9240: stepName = "relation12.Offset"
9241: relation12.Offset = 0.0
9242: stepName = "relation12.NormalsAligned"
9243: relation12.NormalsAligned = False
9244: stepName = "helpers.PlaneAlign"
9245: relation13 = PlaneAlign(doc, occurrence5, "XZ", occurrence2, "XZ", True, 0.0, 0.0, 0.0, False)
9246: stepName = "helpers.PlaneAlign"
9247: relation14 = PlaneAlign(doc, occurrence5, "YZ", occurrence2, "YZ", True, 0.0, -0.02, 0.02, True)
9248: stepName = "occurrence5.PutTransform"
9249: occurrence5.PutTransform(0.0, 0.0, 0.01, 0, 0, 0)
9250: stepName = "helpers.CheckJoint"
9251: CheckJoint(relation12, "planar", 0.0, 0.0, False)
9252: stepName = "helpers.CheckJoint"
9253: CheckJoint(relation13, "planar", 0.0, 0.0, True)
9254: stepName = "helpers.CheckJoint"
9255: CheckJoint(relation14, "ranged", -0.02, 0.02, True)
9256: stepName = "helpers.CheckFree"
9257: CheckFree(occurrence5, "block2", "", "X")
9258: stepName = "helpers.CheckPlacements"
9259: array173 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 0.0, 0.0, 10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0})
9260: CheckPlacements(doc, array173)
9261: stepName = "helpers.CheckAssembly"
9262: CheckAssembly(doc, 2, 4, 3)
            Case "A16b"
9264: stepName = "helpers.Dependency"
9265: filename1 = Dependency("P01a")
9266: stepName = "doc.Occurrences.AddByFilename"
9267: occurrence2 = doc.Occurrences.AddByFilename(filename1)
9268: stepName = "helpers.ClearInitialRelations"
9269: ClearInitialRelations(occurrence2)
9270: stepName = "occurrence2.PutTransform"
9271: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
9272: stepName = "doc.Relations3d.AddGround"
9273: ground3 = doc.Relations3d.AddGround(occurrence2)
9274: stepName = "helpers.Dependency"
9275: filename4 = Dependency("P01a")
9276: stepName = "doc.Occurrences.AddByFilename"
9277: occurrence5 = doc.Occurrences.AddByFilename(filename4)
9278: stepName = "helpers.ClearInitialRelations"
9279: ClearInitialRelations(occurrence5)
9280: stepName = "occurrence5.PutTransform"
9281: occurrence5.PutTransform(0.02, 0.0, 0.01, 0, 0, 0)
9282: stepName = "occurrence5.OccurrenceDocument.Models.Item"
9283: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
9284: stepName = "helpers.FaceAt"
9285: face7 = FaceAt(componentmodel6, 0.0, 0.0, 0.0, 0, 0, -1)
9286: stepName = "doc.CreateReference"
9287: reference8 = doc.CreateReference(occurrence5, face7)
9288: stepName = "occurrence2.OccurrenceDocument.Models.Item"
9289: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
9290: stepName = "helpers.FaceAt"
9291: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.01, 0, 0, 1)
9292: stepName = "doc.CreateReference"
9293: reference11 = doc.CreateReference(occurrence2, face10)
9294: stepName = "doc.Relations3d.AddPlanar"
9295: array174 = TypedArray("Double", New Object() {0.0, 0.0, 0.0})
9296: array175 = TypedArray("Double", New Object() {0.0, 0.0, 0.01})
9297: relation12 = doc.Relations3d.AddPlanar(reference8, reference11, False, array174, array175)
9298: stepName = "relation12.FixedOffset"
9299: relation12.FixedOffset = True
9300: stepName = "relation12.Offset"
9301: relation12.Offset = 0.0
9302: stepName = "relation12.NormalsAligned"
9303: relation12.NormalsAligned = False
9304: stepName = "helpers.PlaneAlign"
9305: relation13 = PlaneAlign(doc, occurrence5, "XZ", occurrence2, "XZ", True, 0.0, 0.0, 0.0, False)
9306: stepName = "helpers.PlaneAlign"
9307: relation14 = PlaneAlign(doc, occurrence5, "YZ", occurrence2, "YZ", True, 0.02, -0.02, 0.02, True)
9308: stepName = "occurrence5.PutTransform"
9309: occurrence5.PutTransform(0.02, 0.0, 0.01, 0, 0, 0)
9310: stepName = "helpers.CheckJoint"
9311: CheckJoint(relation12, "planar", 0.0, 0.0, False)
9312: stepName = "helpers.CheckJoint"
9313: CheckJoint(relation13, "planar", 0.0, 0.0, True)
9314: stepName = "helpers.CheckJoint"
9315: CheckJoint(relation14, "ranged", -0.02, 0.02, True)
9316: stepName = "helpers.CheckFree"
9317: CheckFree(occurrence5, "block2", "", "X")
9318: stepName = "helpers.CheckPlacements"
9319: array176 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 20.0, 0.0, 10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0})
9320: CheckPlacements(doc, array176)
9321: stepName = "helpers.CheckAssembly"
9322: CheckAssembly(doc, 2, 4, 3)
            Case "A16c"
9324: stepName = "helpers.Dependency"
9325: filename1 = Dependency("P01a")
9326: stepName = "doc.Occurrences.AddByFilename"
9327: occurrence2 = doc.Occurrences.AddByFilename(filename1)
9328: stepName = "helpers.ClearInitialRelations"
9329: ClearInitialRelations(occurrence2)
9330: stepName = "occurrence2.PutTransform"
9331: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
9332: stepName = "doc.Relations3d.AddGround"
9333: ground3 = doc.Relations3d.AddGround(occurrence2)
9334: stepName = "helpers.Dependency"
9335: filename4 = Dependency("P01a")
9336: stepName = "doc.Occurrences.AddByFilename"
9337: occurrence5 = doc.Occurrences.AddByFilename(filename4)
9338: stepName = "helpers.ClearInitialRelations"
9339: ClearInitialRelations(occurrence5)
9340: stepName = "occurrence5.PutTransform"
9341: occurrence5.PutTransform(0.04, 0.0, 0.01, 0, 0, 0)
9342: stepName = "occurrence5.OccurrenceDocument.Models.Item"
9343: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
9344: stepName = "helpers.FaceAt"
9345: face7 = FaceAt(componentmodel6, 0.0, 0.0, 0.0, 0, 0, -1)
9346: stepName = "doc.CreateReference"
9347: reference8 = doc.CreateReference(occurrence5, face7)
9348: stepName = "occurrence2.OccurrenceDocument.Models.Item"
9349: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
9350: stepName = "helpers.FaceAt"
9351: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.01, 0, 0, 1)
9352: stepName = "doc.CreateReference"
9353: reference11 = doc.CreateReference(occurrence2, face10)
9354: stepName = "doc.Relations3d.AddPlanar"
9355: array177 = TypedArray("Double", New Object() {0.0, 0.0, 0.0})
9356: array178 = TypedArray("Double", New Object() {0.0, 0.0, 0.01})
9357: relation12 = doc.Relations3d.AddPlanar(reference8, reference11, False, array177, array178)
9358: stepName = "relation12.FixedOffset"
9359: relation12.FixedOffset = True
9360: stepName = "relation12.Offset"
9361: relation12.Offset = 0.0
9362: stepName = "relation12.NormalsAligned"
9363: relation12.NormalsAligned = False
9364: stepName = "helpers.PlaneAlign"
9365: relation13 = PlaneAlign(doc, occurrence5, "XZ", occurrence2, "XZ", True, 0.0, 0.0, 0.0, False)
9366: stepName = "helpers.PlaneAlign"
9367: relation14 = PlaneAlign(doc, occurrence5, "YZ", occurrence2, "YZ", True, 0.04, -0.04, 0.0, True)
9368: stepName = "occurrence5.PutTransform"
9369: occurrence5.PutTransform(0.04, 0.0, 0.01, 0, 0, 0)
9370: stepName = "helpers.CheckJoint"
9371: CheckJoint(relation12, "planar", 0.0, 0.0, False)
9372: stepName = "helpers.CheckJoint"
9373: CheckJoint(relation13, "planar", 0.0, 0.0, True)
9374: stepName = "helpers.CheckJoint"
9375: CheckJoint(relation14, "ranged", -0.04, 0.0, True)
9376: stepName = "helpers.CheckFree"
9377: CheckFree(occurrence5, "block2", "", "X")
9378: stepName = "helpers.CheckPlacements"
9379: array179 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 40.0, 0.0, 10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0})
9380: CheckPlacements(doc, array179)
9381: stepName = "helpers.CheckAssembly"
9382: CheckAssembly(doc, 2, 4, 3)
            Case "A17a"
9384: stepName = "helpers.Dependency"
9385: filename1 = Dependency("P02a")
9386: stepName = "doc.Occurrences.AddByFilename"
9387: occurrence2 = doc.Occurrences.AddByFilename(filename1)
9388: stepName = "helpers.ClearInitialRelations"
9389: ClearInitialRelations(occurrence2)
9390: stepName = "occurrence2.PutTransform"
9391: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
9392: stepName = "doc.Relations3d.AddGround"
9393: ground3 = doc.Relations3d.AddGround(occurrence2)
9394: stepName = "helpers.Dependency"
9395: filename4 = Dependency("P01a")
9396: stepName = "doc.Occurrences.AddByFilename"
9397: occurrence5 = doc.Occurrences.AddByFilename(filename4)
9398: stepName = "helpers.ClearInitialRelations"
9399: ClearInitialRelations(occurrence5)
9400: stepName = "occurrence5.PutTransform"
9401: occurrence5.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
9402: stepName = "helpers.AxialZ"
9403: axial6 = AxialZ(doc, occurrence5, occurrence2, True)
9404: stepName = "helpers.PlaneAlign"
9405: relation7 = PlaneAlign(doc, occurrence5, "XY", occurrence2, "XY", True, 0.0, -0.04, 0.0, True)
9406: stepName = "occurrence5.PutTransform"
9407: occurrence5.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
9408: stepName = "helpers.CheckJoint"
9409: CheckJoint(axial6, "axialz", 0.0, 0.0, True)
9410: stepName = "helpers.CheckJoint"
9411: CheckJoint(relation7, "ranged", -0.04, 0.0, True)
9412: stepName = "helpers.CheckFree"
9413: CheckFree(occurrence5, "block", "Z", "Z")
9414: stepName = "helpers.CheckPlacements"
9415: array180 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0})
9416: CheckPlacements(doc, array180)
9417: stepName = "helpers.CheckAssembly"
9418: CheckAssembly(doc, 2, 3, 2)
            Case "A17b"
9420: stepName = "helpers.Dependency"
9421: filename1 = Dependency("P02a")
9422: stepName = "doc.Occurrences.AddByFilename"
9423: occurrence2 = doc.Occurrences.AddByFilename(filename1)
9424: stepName = "helpers.ClearInitialRelations"
9425: ClearInitialRelations(occurrence2)
9426: stepName = "occurrence2.PutTransform"
9427: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
9428: stepName = "doc.Relations3d.AddGround"
9429: ground3 = doc.Relations3d.AddGround(occurrence2)
9430: stepName = "helpers.Dependency"
9431: filename4 = Dependency("P01a")
9432: stepName = "doc.Occurrences.AddByFilename"
9433: occurrence5 = doc.Occurrences.AddByFilename(filename4)
9434: stepName = "helpers.ClearInitialRelations"
9435: ClearInitialRelations(occurrence5)
9436: stepName = "occurrence5.PutTransform"
9437: occurrence5.PutTransform(0.0, 0.0, 0.035, 0, 0, 0.7853981633974483)
9438: stepName = "helpers.AxialZ"
9439: axial6 = AxialZ(doc, occurrence5, occurrence2, True)
9440: stepName = "helpers.PlaneAlign"
9441: relation7 = PlaneAlign(doc, occurrence5, "XY", occurrence2, "XY", True, 0.035, -0.04, 0.0, True)
9442: stepName = "occurrence5.PutTransform"
9443: occurrence5.PutTransform(0.0, 0.0, 0.035, 0, 0, 0.7853981633974483)
9444: stepName = "helpers.CheckJoint"
9445: CheckJoint(axial6, "axialz", 0.0, 0.0, True)
9446: stepName = "helpers.CheckJoint"
9447: CheckJoint(relation7, "ranged", -0.04, 0.0, True)
9448: stepName = "helpers.CheckFree"
9449: CheckFree(occurrence5, "block", "Z", "Z")
9450: stepName = "helpers.CheckPlacements"
9451: array181 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0, 0.0, 0.0, 35.0, 0.707107, -0.707107, 0.0, 0.707107, 0.707107, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0})
9452: CheckPlacements(doc, array181)
9453: stepName = "helpers.CheckAssembly"
9454: CheckAssembly(doc, 2, 3, 2)
            Case "A18a"
9456: stepName = "helpers.Dependency"
9457: filename1 = Dependency("P01a")
9458: stepName = "doc.Occurrences.AddByFilename"
9459: occurrence2 = doc.Occurrences.AddByFilename(filename1)
9460: stepName = "helpers.ClearInitialRelations"
9461: ClearInitialRelations(occurrence2)
9462: stepName = "occurrence2.PutTransform"
9463: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
9464: stepName = "doc.Relations3d.AddGround"
9465: ground3 = doc.Relations3d.AddGround(occurrence2)
9466: stepName = "helpers.Dependency"
9467: filename4 = Dependency("P01a")
9468: stepName = "doc.Occurrences.AddByFilename"
9469: occurrence5 = doc.Occurrences.AddByFilename(filename4)
9470: stepName = "helpers.ClearInitialRelations"
9471: ClearInitialRelations(occurrence5)
9472: stepName = "occurrence5.PutTransform"
9473: occurrence5.PutTransform(0.0, 0.0, 0.01, 0, 0, 0)
9474: stepName = "occurrence5.OccurrenceDocument.Models.Item"
9475: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
9476: stepName = "helpers.FaceAt"
9477: face7 = FaceAt(componentmodel6, 0.0, 0.0, 0.0, 0, 0, -1)
9478: stepName = "doc.CreateReference"
9479: reference8 = doc.CreateReference(occurrence5, face7)
9480: stepName = "occurrence2.OccurrenceDocument.Models.Item"
9481: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
9482: stepName = "helpers.FaceAt"
9483: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.01, 0, 0, 1)
9484: stepName = "doc.CreateReference"
9485: reference11 = doc.CreateReference(occurrence2, face10)
9486: stepName = "doc.Relations3d.AddPlanar"
9487: array182 = TypedArray("Double", New Object() {0.0, 0.0, 0.0})
9488: array183 = TypedArray("Double", New Object() {0.0, 0.0, 0.01})
9489: relation12 = doc.Relations3d.AddPlanar(reference8, reference11, False, array182, array183)
9490: stepName = "relation12.FixedOffset"
9491: relation12.FixedOffset = True
9492: stepName = "relation12.Offset"
9493: relation12.Offset = 0.0
9494: stepName = "relation12.NormalsAligned"
9495: relation12.NormalsAligned = False
9496: stepName = "helpers.CardNote"
9497: CardNote("no limit stored: Solid Edge stores no rotation, cone or in-plane limit through its API")
9498: stepName = "occurrence5.PutTransform"
9499: occurrence5.PutTransform(0.0, 0.0, 0.01, 0, 0, 0)
9500: stepName = "helpers.CheckJoint"
9501: CheckJoint(relation12, "planar", 0.0, 0.0, False)
9502: stepName = "helpers.CheckFree"
9503: CheckFree(occurrence5, "block2", "Z", "XY")
9504: stepName = "helpers.CheckPlacements"
9505: array184 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 0.0, 0.0, 10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0})
9506: CheckPlacements(doc, array184)
9507: stepName = "helpers.CheckAssembly"
9508: CheckAssembly(doc, 2, 2, 1)
            Case "A18b"
9510: stepName = "helpers.Dependency"
9511: filename1 = Dependency("P01a")
9512: stepName = "doc.Occurrences.AddByFilename"
9513: occurrence2 = doc.Occurrences.AddByFilename(filename1)
9514: stepName = "helpers.ClearInitialRelations"
9515: ClearInitialRelations(occurrence2)
9516: stepName = "occurrence2.PutTransform"
9517: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
9518: stepName = "doc.Relations3d.AddGround"
9519: ground3 = doc.Relations3d.AddGround(occurrence2)
9520: stepName = "helpers.Dependency"
9521: filename4 = Dependency("P01a")
9522: stepName = "doc.Occurrences.AddByFilename"
9523: occurrence5 = doc.Occurrences.AddByFilename(filename4)
9524: stepName = "helpers.ClearInitialRelations"
9525: ClearInitialRelations(occurrence5)
9526: stepName = "occurrence5.PutTransform"
9527: occurrence5.PutTransform(0.015, 0.005, 0.01, 0, 0, 0.5235987755982988)
9528: stepName = "occurrence5.OccurrenceDocument.Models.Item"
9529: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
9530: stepName = "helpers.FaceAt"
9531: face7 = FaceAt(componentmodel6, 0.0, 0.0, 0.0, 0, 0, -1)
9532: stepName = "doc.CreateReference"
9533: reference8 = doc.CreateReference(occurrence5, face7)
9534: stepName = "occurrence2.OccurrenceDocument.Models.Item"
9535: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
9536: stepName = "helpers.FaceAt"
9537: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.01, 0, 0, 1)
9538: stepName = "doc.CreateReference"
9539: reference11 = doc.CreateReference(occurrence2, face10)
9540: stepName = "doc.Relations3d.AddPlanar"
9541: array185 = TypedArray("Double", New Object() {0.0, 0.0, 0.0})
9542: array186 = TypedArray("Double", New Object() {0.0, 0.0, 0.01})
9543: relation12 = doc.Relations3d.AddPlanar(reference8, reference11, False, array185, array186)
9544: stepName = "relation12.FixedOffset"
9545: relation12.FixedOffset = True
9546: stepName = "relation12.Offset"
9547: relation12.Offset = 0.0
9548: stepName = "relation12.NormalsAligned"
9549: relation12.NormalsAligned = False
9550: stepName = "helpers.CardNote"
9551: CardNote("no limit stored: Solid Edge stores no rotation, cone or in-plane limit through its API")
9552: stepName = "occurrence5.PutTransform"
9553: occurrence5.PutTransform(0.015, 0.005, 0.01, 0, 0, 0.5235987755982988)
9554: stepName = "helpers.CheckJoint"
9555: CheckJoint(relation12, "planar", 0.0, 0.0, False)
9556: stepName = "helpers.CheckFree"
9557: CheckFree(occurrence5, "block2", "Z", "XY")
9558: stepName = "helpers.CheckPlacements"
9559: array187 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 15.0, 5.0, 10.0, 0.866025, -0.5, 0.0, 0.5, 0.866025, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0})
9560: CheckPlacements(doc, array187)
9561: stepName = "helpers.CheckAssembly"
9562: CheckAssembly(doc, 2, 2, 1)
            Case "A18c"
9564: stepName = "helpers.Dependency"
9565: filename1 = Dependency("P01a")
9566: stepName = "doc.Occurrences.AddByFilename"
9567: occurrence2 = doc.Occurrences.AddByFilename(filename1)
9568: stepName = "helpers.ClearInitialRelations"
9569: ClearInitialRelations(occurrence2)
9570: stepName = "occurrence2.PutTransform"
9571: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
9572: stepName = "doc.Relations3d.AddGround"
9573: ground3 = doc.Relations3d.AddGround(occurrence2)
9574: stepName = "helpers.Dependency"
9575: filename4 = Dependency("P01a")
9576: stepName = "doc.Occurrences.AddByFilename"
9577: occurrence5 = doc.Occurrences.AddByFilename(filename4)
9578: stepName = "helpers.ClearInitialRelations"
9579: ClearInitialRelations(occurrence5)
9580: stepName = "occurrence5.PutTransform"
9581: occurrence5.PutTransform(0.02, -0.02, 0.01, 0, 0, 1.5707963267948966)
9582: stepName = "occurrence5.OccurrenceDocument.Models.Item"
9583: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
9584: stepName = "helpers.FaceAt"
9585: face7 = FaceAt(componentmodel6, 0.0, 0.0, 0.0, 0, 0, -1)
9586: stepName = "doc.CreateReference"
9587: reference8 = doc.CreateReference(occurrence5, face7)
9588: stepName = "occurrence2.OccurrenceDocument.Models.Item"
9589: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
9590: stepName = "helpers.FaceAt"
9591: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.01, 0, 0, 1)
9592: stepName = "doc.CreateReference"
9593: reference11 = doc.CreateReference(occurrence2, face10)
9594: stepName = "doc.Relations3d.AddPlanar"
9595: array188 = TypedArray("Double", New Object() {0.0, 0.0, 0.0})
9596: array189 = TypedArray("Double", New Object() {0.0, 0.0, 0.01})
9597: relation12 = doc.Relations3d.AddPlanar(reference8, reference11, False, array188, array189)
9598: stepName = "relation12.FixedOffset"
9599: relation12.FixedOffset = True
9600: stepName = "relation12.Offset"
9601: relation12.Offset = 0.0
9602: stepName = "relation12.NormalsAligned"
9603: relation12.NormalsAligned = False
9604: stepName = "helpers.CardNote"
9605: CardNote("no limit stored: Solid Edge stores no rotation, cone or in-plane limit through its API")
9606: stepName = "occurrence5.PutTransform"
9607: occurrence5.PutTransform(0.02, -0.02, 0.01, 0, 0, 1.5707963267948966)
9608: stepName = "helpers.CheckJoint"
9609: CheckJoint(relation12, "planar", 0.0, 0.0, False)
9610: stepName = "helpers.CheckFree"
9611: CheckFree(occurrence5, "block2", "Z", "XY")
9612: stepName = "helpers.CheckPlacements"
9613: array190 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 20.0, -20.0, 10.0, 0.0, -1.0, 0.0, 1.0, 0.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0})
9614: CheckPlacements(doc, array190)
9615: stepName = "helpers.CheckAssembly"
9616: CheckAssembly(doc, 2, 2, 1)
            Case "A19a"
9618: stepName = "helpers.Dependency"
9619: filename1 = Dependency("P01a")
9620: stepName = "doc.Occurrences.AddByFilename"
9621: occurrence2 = doc.Occurrences.AddByFilename(filename1)
9622: stepName = "helpers.ClearInitialRelations"
9623: ClearInitialRelations(occurrence2)
9624: stepName = "occurrence2.PutTransform"
9625: occurrence2.PutTransform(0.0, 0.0, -0.01, 0, 0, 0)
9626: stepName = "doc.Relations3d.AddGround"
9627: ground3 = doc.Relations3d.AddGround(occurrence2)
9628: stepName = "helpers.Dependency"
9629: filename4 = Dependency("P16a")
9630: stepName = "doc.Occurrences.AddByFilename"
9631: occurrence5 = doc.Occurrences.AddByFilename(filename4)
9632: stepName = "helpers.ClearInitialRelations"
9633: ClearInitialRelations(occurrence5)
9634: stepName = "occurrence5.PutTransform"
9635: occurrence5.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
9636: stepName = "helpers.BallJoint"
9637: BallJoint(doc, occurrence5, occurrence2, 0.0025, 0.0, 0.0, 0.0, 0.0, 0.01)
9638: stepName = "occurrence5.PutTransform"
9639: occurrence5.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
9640: stepName = "helpers.CheckFree"
9641: CheckFree(occurrence5, "pin", "XYZ", "")
9642: stepName = "helpers.CheckPlacements"
9643: array191 = TypedArray("Double", New Object() {0.0, 0.0, -10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0})
9644: CheckPlacements(doc, array191)
9645: stepName = "helpers.CheckAssembly"
9646: CheckAssembly(doc, 2, 4, 3)
            Case "A19b"
9648: stepName = "helpers.Dependency"
9649: filename1 = Dependency("P01a")
9650: stepName = "doc.Occurrences.AddByFilename"
9651: occurrence2 = doc.Occurrences.AddByFilename(filename1)
9652: stepName = "helpers.ClearInitialRelations"
9653: ClearInitialRelations(occurrence2)
9654: stepName = "occurrence2.PutTransform"
9655: occurrence2.PutTransform(0.0, 0.0, -0.01, 0, 0, 0)
9656: stepName = "doc.Relations3d.AddGround"
9657: ground3 = doc.Relations3d.AddGround(occurrence2)
9658: stepName = "helpers.Dependency"
9659: filename4 = Dependency("P16a")
9660: stepName = "doc.Occurrences.AddByFilename"
9661: occurrence5 = doc.Occurrences.AddByFilename(filename4)
9662: stepName = "helpers.ClearInitialRelations"
9663: ClearInitialRelations(occurrence5)
9664: stepName = "occurrence5.PutTransform"
9665: occurrence5.PutTransform(0.0, 0.0, 0.0, 0.5235987755982988, 0, 0)
9666: stepName = "helpers.BallJoint"
9667: BallJoint(doc, occurrence5, occurrence2, 0.0025, 0.0, 0.0, 0.0, 0.0, 0.01)
9668: stepName = "occurrence5.PutTransform"
9669: occurrence5.PutTransform(0.0, 0.0, 0.0, 0.5235987755982988, 0, 0)
9670: stepName = "helpers.CheckFree"
9671: CheckFree(occurrence5, "pin", "XYZ", "")
9672: stepName = "helpers.CheckPlacements"
9673: array192 = TypedArray("Double", New Object() {0.0, 0.0, -10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 0.866025, -0.5, 0.0, 0.5, 0.866025, 1.0, 0.0})
9674: CheckPlacements(doc, array192)
9675: stepName = "helpers.CheckAssembly"
9676: CheckAssembly(doc, 2, 4, 3)
            Case "A19c"
9678: stepName = "helpers.Dependency"
9679: filename1 = Dependency("P01a")
9680: stepName = "doc.Occurrences.AddByFilename"
9681: occurrence2 = doc.Occurrences.AddByFilename(filename1)
9682: stepName = "helpers.ClearInitialRelations"
9683: ClearInitialRelations(occurrence2)
9684: stepName = "occurrence2.PutTransform"
9685: occurrence2.PutTransform(0.0, 0.0, -0.01, 0, 0, 0)
9686: stepName = "doc.Relations3d.AddGround"
9687: ground3 = doc.Relations3d.AddGround(occurrence2)
9688: stepName = "helpers.Dependency"
9689: filename4 = Dependency("P16a")
9690: stepName = "doc.Occurrences.AddByFilename"
9691: occurrence5 = doc.Occurrences.AddByFilename(filename4)
9692: stepName = "helpers.ClearInitialRelations"
9693: ClearInitialRelations(occurrence5)
9694: stepName = "occurrence5.PutTransform"
9695: occurrence5.PutTransform(0.0, 0.0, 0.0, 0, 0.7853981633974483, 0)
9696: stepName = "helpers.BallJoint"
9697: BallJoint(doc, occurrence5, occurrence2, 0.0025, 0.0, 0.0, 0.0, 0.0, 0.01)
9698: stepName = "helpers.CardNote"
9699: CardNote("no limit stored: Solid Edge stores no rotation, cone or in-plane limit through its API")
9700: stepName = "occurrence5.PutTransform"
9701: occurrence5.PutTransform(0.0, 0.0, 0.0, 0, 0.7853981633974483, 0)
9702: stepName = "helpers.CheckFree"
9703: CheckFree(occurrence5, "pin", "XYZ", "")
9704: stepName = "helpers.CheckPlacements"
9705: array193 = TypedArray("Double", New Object() {0.0, 0.0, -10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 0.0, 0.0, 0.0, 0.707107, 0.0, 0.707107, 0.0, 1.0, 0.0, -0.707107, 0.0, 0.707107, 1.0, 0.0})
9706: CheckPlacements(doc, array193)
9707: stepName = "helpers.CheckAssembly"
9708: CheckAssembly(doc, 2, 4, 3)
            Case "A20a"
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
9721: occurrence4 = MirrorOccurrence(doc, occurrence2, "X", 0.02)
9722: stepName = "helpers.CheckPlacements"
9723: array194 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 40.0, 0.0, 0.0, -1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0})
9724: CheckPlacements(doc, array194)
9725: stepName = "helpers.CheckProbes"
9726: array195 = TypedArray("Double", New Object() {9.9, 14.9, 5.0, 0.0, 30.1, 14.9, 5.0, 0.0, 49.9, 14.9, 5.0, 1.0})
9727: CheckProbes(doc, array195)
9728: stepName = "helpers.CheckAssembly"
9729: CheckAssembly(doc, 2, 1, 0)
            Case "A20b"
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
9741: stepName = "helpers.MirrorOccurrence"
9742: occurrence4 = MirrorOccurrence(doc, occurrence2, "Y", 0.04)
9743: stepName = "helpers.CheckPlacements"
9744: array196 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 80.0, 0.0, 1.0, 0.0, 0.0, 0.0, -1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0})
9745: CheckPlacements(doc, array196)
9746: stepName = "helpers.CheckProbes"
9747: array197 = TypedArray("Double", New Object() {9.9, 14.9, 5.0, 0.0, 9.9, 65.1, 5.0, 0.0, 9.9, 94.9, 5.0, 1.0})
9748: CheckProbes(doc, array197)
9749: stepName = "helpers.CheckAssembly"
9750: CheckAssembly(doc, 2, 1, 0)
            Case "A20c"
9752: stepName = "helpers.Dependency"
9753: filename1 = Dependency("P04a")
9754: stepName = "doc.Occurrences.AddByFilename"
9755: occurrence2 = doc.Occurrences.AddByFilename(filename1)
9756: stepName = "helpers.ClearInitialRelations"
9757: ClearInitialRelations(occurrence2)
9758: stepName = "occurrence2.PutTransform"
9759: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
9760: stepName = "doc.Relations3d.AddGround"
9761: ground3 = doc.Relations3d.AddGround(occurrence2)
9762: stepName = "helpers.MirroredPartFile"
9763: filename4 = MirroredPartFile(doc, "P04a", "P04a-mirrored", "YZ")
9764: stepName = "doc.Occurrences.AddByFilename"
9765: occurrence5 = doc.Occurrences.AddByFilename(filename4)
9766: stepName = "helpers.ClearInitialRelations"
9767: ClearInitialRelations(occurrence5)
9768: stepName = "occurrence5.PutTransform"
9769: occurrence5.PutTransform(0.04, 0.0, 0.0, 0, 0, 0)
9770: stepName = "helpers.CheckPlacements"
9771: array198 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 40.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0})
9772: CheckPlacements(doc, array198)
9773: stepName = "helpers.CheckProbes"
9774: array199 = TypedArray("Double", New Object() {9.9, 14.9, 5.0, 0.0, 30.1, 14.9, 5.0, 0.0, 49.9, 14.9, 5.0, 1.0})
9775: CheckProbes(doc, array199)
9776: stepName = "helpers.CheckAssembly"
9777: CheckAssembly(doc, 2, 1, 0)
            Case "A21a"
9779: stepName = "helpers.SubAssemblyFile"
9780: filename1 = SubAssemblyFile(doc, "A21a/A21-pair", "A21-pair")
9781: stepName = "doc.Occurrences.AddByFilename"
9782: occurrence2 = doc.Occurrences.AddByFilename(filename1)
9783: stepName = "helpers.ClearInitialRelations"
9784: ClearInitialRelations(occurrence2)
9785: stepName = "occurrence2.PutTransform"
9786: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
9787: stepName = "doc.Relations3d.AddGround"
9788: ground3 = doc.Relations3d.AddGround(occurrence2)
9789: stepName = "helpers.PatternOccurrence"
9790: PatternOccurrence(doc, occurrence2, "linear", 3, 0.04, "X")
9791: stepName = "helpers.CheckPlacements"
9792: array200 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 0.0, 0.0, 10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0, 40.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 40.0, 0.0, 10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0, 80.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 80.0, 0.0, 10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0})
9793: CheckPlacements(doc, array200)
9794: stepName = "helpers.CheckDistinctOccurrences"
9795: CheckDistinctOccurrences(doc, 3)
9796: stepName = "helpers.CheckAssembly"
9797: CheckAssembly(doc, -1, 1, 0)
            Case "A21b"
9799: stepName = "helpers.SubAssemblyFile"
9800: filename1 = SubAssemblyFile(doc, "A21b/A21-pair", "A21-pair")
9801: stepName = "doc.Occurrences.AddByFilename"
9802: occurrence2 = doc.Occurrences.AddByFilename(filename1)
9803: stepName = "helpers.ClearInitialRelations"
9804: ClearInitialRelations(occurrence2)
9805: stepName = "occurrence2.PutTransform"
9806: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
9807: stepName = "doc.Relations3d.AddGround"
9808: ground3 = doc.Relations3d.AddGround(occurrence2)
9809: stepName = "helpers.PatternOccurrence"
9810: PatternOccurrence(doc, occurrence2, "linear", 2, 0.025, "X")
9811: stepName = "helpers.CheckPlacements"
9812: array201 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 0.0, 0.0, 10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0, 25.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 25.0, 0.0, 10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0})
9813: CheckPlacements(doc, array201)
9814: stepName = "helpers.CheckDistinctOccurrences"
9815: CheckDistinctOccurrences(doc, 2)
9816: stepName = "helpers.CheckAssembly"
9817: CheckAssembly(doc, -1, 1, 0)
            Case "A21c"
9819: stepName = "helpers.SubAssemblyFile"
9820: filename1 = SubAssemblyFile(doc, "A21c/A21-pair", "A21-pair")
9821: stepName = "doc.Occurrences.AddByFilename"
9822: occurrence2 = doc.Occurrences.AddByFilename(filename1)
9823: stepName = "helpers.ClearInitialRelations"
9824: ClearInitialRelations(occurrence2)
9825: stepName = "occurrence2.PutTransform"
9826: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
9827: stepName = "doc.Relations3d.AddGround"
9828: ground3 = doc.Relations3d.AddGround(occurrence2)
9829: stepName = "helpers.PatternOccurrence"
9830: PatternOccurrence(doc, occurrence2, "linear", 3, 0.04, "Y")
9831: stepName = "helpers.CheckPlacements"
9832: array202 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 0.0, 0.0, 10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0, 0.0, 40.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 0.0, 40.0, 10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0, 0.0, 80.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 0.0, 80.0, 10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0})
9833: CheckPlacements(doc, array202)
9834: stepName = "helpers.CheckDistinctOccurrences"
9835: CheckDistinctOccurrences(doc, 3)
9836: stepName = "helpers.CheckAssembly"
9837: CheckAssembly(doc, -1, 1, 0)
            Case "A22a"
9839: stepName = "helpers.SubAssemblyFile"
9840: filename1 = SubAssemblyFile(doc, "A22a/A21-pair", "A21-pair")
9841: stepName = "doc.Occurrences.AddByFilename"
9842: occurrence2 = doc.Occurrences.AddByFilename(filename1)
9843: stepName = "helpers.ClearInitialRelations"
9844: ClearInitialRelations(occurrence2)
9845: stepName = "occurrence2.PutTransform"
9846: occurrence2.PutTransform(0.04, 0.0, 0.0, 0, 0, 0)
9847: stepName = "doc.Relations3d.AddGround"
9848: ground3 = doc.Relations3d.AddGround(occurrence2)
9849: stepName = "helpers.PatternOccurrence"
9850: PatternOccurrence(doc, occurrence2, "circular", 3, 2.0943951023931953, "Z")
9851: stepName = "helpers.CheckPlacements"
9852: array203 = TypedArray("Double", New Object() {40.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 40.0, 0.0, 10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0, -20.0, 34.641016, 0.0, -0.5, -0.866025, 0.0, 0.866025, -0.5, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, -20.0, 34.641016, 10.0, -0.5, -0.866025, 0.0, 0.866025, -0.5, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0, -20.0, -34.641016, 0.0, -0.5, 0.866025, 0.0, -0.866025, -0.5, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, -20.0, -34.641016, 10.0, -0.5, 0.866025, 0.0, -0.866025, -0.5, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0})
9853: CheckPlacements(doc, array203)
9854: stepName = "helpers.CheckDistinctOccurrences"
9855: CheckDistinctOccurrences(doc, 3)
9856: stepName = "helpers.CheckAssembly"
9857: CheckAssembly(doc, -1, 1, 0)
            Case "A22b"
9859: stepName = "helpers.SubAssemblyFile"
9860: filename1 = SubAssemblyFile(doc, "A22b/A21-pair", "A21-pair")
9861: stepName = "doc.Occurrences.AddByFilename"
9862: occurrence2 = doc.Occurrences.AddByFilename(filename1)
9863: stepName = "helpers.ClearInitialRelations"
9864: ClearInitialRelations(occurrence2)
9865: stepName = "occurrence2.PutTransform"
9866: occurrence2.PutTransform(0.04, 0.0, 0.0, 0, 0, 0)
9867: stepName = "doc.Relations3d.AddGround"
9868: ground3 = doc.Relations3d.AddGround(occurrence2)
9869: stepName = "helpers.PatternOccurrence"
9870: PatternOccurrence(doc, occurrence2, "circular", 2, 3.141592653589793, "Z")
9871: stepName = "helpers.CheckPlacements"
9872: array204 = TypedArray("Double", New Object() {40.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 40.0, 0.0, 10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0, -40.0, 0.0, 0.0, -1.0, 0.0, 0.0, 0.0, -1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, -40.0, 0.0, 10.0, -1.0, 0.0, 0.0, 0.0, -1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0})
9873: CheckPlacements(doc, array204)
9874: stepName = "helpers.CheckDistinctOccurrences"
9875: CheckDistinctOccurrences(doc, 2)
9876: stepName = "helpers.CheckAssembly"
9877: CheckAssembly(doc, -1, 1, 0)
            Case "A23a"
9879: stepName = "helpers.Dependency"
9880: filename1 = Dependency("P01a")
9881: stepName = "doc.Occurrences.AddByFilename"
9882: occurrence2 = doc.Occurrences.AddByFilename(filename1)
9883: stepName = "helpers.ClearInitialRelations"
9884: ClearInitialRelations(occurrence2)
9885: stepName = "occurrence2.PutTransform"
9886: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
9887: stepName = "doc.Relations3d.AddGround"
9888: ground3 = doc.Relations3d.AddGround(occurrence2)
9889: stepName = "helpers.Dependency"
9890: filename4 = Dependency("P16a")
9891: stepName = "doc.Occurrences.AddByFilename"
9892: occurrence5 = doc.Occurrences.AddByFilename(filename4)
9893: stepName = "helpers.ClearInitialRelations"
9894: ClearInitialRelations(occurrence5)
9895: stepName = "occurrence5.PutTransform"
9896: occurrence5.PutTransform(0.04, 0.0, 0.0, 0, 0, 0)
9897: stepName = "helpers.CardNote"
9898: CardNote("every part is already its own file link: placed from P01a.par and P16a.par")
9899: stepName = "helpers.CheckFree"
9900: CheckFree(occurrence5, "pin", "XYZ", "XYZ")
9901: stepName = "helpers.CheckPlacements"
9902: array205 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 40.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0})
9903: CheckPlacements(doc, array205)
9904: stepName = "helpers.CheckAssembly"
9905: CheckAssembly(doc, 2, 1, 0)
            Case "A23c"
9907: stepName = "helpers.Dependency"
9908: filename2 = Dependency("P01a")
9909: stepName = "helpers.CopyPartFile"
9910: filename1 = CopyPartFile(filename2, "A23c-P01a")
9911: stepName = "doc.Occurrences.AddByFilename"
9912: occurrence3 = doc.Occurrences.AddByFilename(filename1)
9913: stepName = "helpers.ClearInitialRelations"
9914: ClearInitialRelations(occurrence3)
9915: stepName = "occurrence3.PutTransform"
9916: occurrence3.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
9917: stepName = "doc.Relations3d.AddGround"
9918: ground4 = doc.Relations3d.AddGround(occurrence3)
9919: stepName = "helpers.Dependency"
9920: filename5 = Dependency("P16a")
9921: stepName = "doc.Occurrences.AddByFilename"
9922: occurrence6 = doc.Occurrences.AddByFilename(filename5)
9923: stepName = "helpers.ClearInitialRelations"
9924: ClearInitialRelations(occurrence6)
9925: stepName = "occurrence6.PutTransform"
9926: occurrence6.PutTransform(0.04, 0.0, 0.0, 0, 0, 0)
9927: stepName = "helpers.EditPartHeight"
9928: EditPartHeight(doc, occurrence3, 0.012)
9929: stepName = "helpers.CardNote"
9930: CardNote("every part is already its own file link: placed from A23c-P01a.par and P16a.par")
9931: stepName = "helpers.CheckFree"
9932: CheckFree(occurrence6, "pin", "XYZ", "XYZ")
9933: stepName = "helpers.CheckPlacements"
9934: array206 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 40.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0})
9935: CheckPlacements(doc, array206)
9936: stepName = "helpers.CheckProbes"
9937: array207 = TypedArray("Double", New Object() {0.0, 0.0, 11.0, 1.0, 0.0, 0.0, 13.0, 0.0})
9938: CheckProbes(doc, array207)
9939: stepName = "helpers.CheckAssembly"
9940: CheckAssembly(doc, 2, 1, 0)
            Case "A24a"
9942: stepName = "helpers.SubAssemblyFile"
9943: filename1 = SubAssemblyFile(doc, "A24a/A24-pair", "A24-pair")
9944: stepName = "doc.Occurrences.AddByFilename"
9945: occurrence2 = doc.Occurrences.AddByFilename(filename1)
9946: stepName = "helpers.ClearInitialRelations"
9947: ClearInitialRelations(occurrence2)
9948: stepName = "occurrence2.PutTransform"
9949: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
9950: stepName = "doc.Relations3d.AddGround"
9951: ground3 = doc.Relations3d.AddGround(occurrence2)
9952: stepName = "doc.Occurrences.AddByFilename"
9953: occurrence4 = doc.Occurrences.AddByFilename(filename1)
9954: stepName = "helpers.ClearInitialRelations"
9955: ClearInitialRelations(occurrence4)
9956: stepName = "occurrence4.PutTransform"
9957: occurrence4.PutTransform(0.05, 0.0, 0.0, 0, 0, 0)
9958: stepName = "doc.Relations3d.AddGround"
9959: ground5 = doc.Relations3d.AddGround(occurrence4)
9960: stepName = "helpers.SetFlexible"
9961: SetFlexible(doc, occurrence4)
9962: stepName = "helpers.MoveSubOccurrence"
9963: MoveSubOccurrence(occurrence4, 2, 0.006, 0.0, 0.0)
9964: stepName = "helpers.CardNote"
9965: CardNote("flexible subassembly: Solid Edge does not solve its relations for a part moved through the API, so the free moves are checked and the locked ones are not (the rigid copy refuses every move)")
9966: stepName = "helpers.CheckFreeInSub"
9967: CheckFreeInSub(occurrence2, 2, "pair1/pin", "", "", False)
9968: stepName = "helpers.CheckFreeInSub"
9969: CheckFreeInSub(occurrence4, 2, "pair2/pin", "Z", "XY", True)
9970: stepName = "helpers.CheckPlacements"
9971: array208 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 0.0, 0.0, 10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0, 50.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 56.0, 0.0, 10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0})
9972: CheckPlacements(doc, array208)
9973: stepName = "helpers.CheckAssembly"
9974: CheckAssembly(doc, 2, 2, 0)
            Case "A24b"
9976: stepName = "helpers.SubAssemblyFile"
9977: filename1 = SubAssemblyFile(doc, "A24b/A24-pair", "A24-pair")
9978: stepName = "doc.Occurrences.AddByFilename"
9979: occurrence2 = doc.Occurrences.AddByFilename(filename1)
9980: stepName = "helpers.ClearInitialRelations"
9981: ClearInitialRelations(occurrence2)
9982: stepName = "occurrence2.PutTransform"
9983: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
9984: stepName = "doc.Relations3d.AddGround"
9985: ground3 = doc.Relations3d.AddGround(occurrence2)
9986: stepName = "doc.Occurrences.AddByFilename"
9987: occurrence4 = doc.Occurrences.AddByFilename(filename1)
9988: stepName = "helpers.ClearInitialRelations"
9989: ClearInitialRelations(occurrence4)
9990: stepName = "occurrence4.PutTransform"
9991: occurrence4.PutTransform(0.05, 0.0, 0.0, 0, 0, 0)
9992: stepName = "doc.Relations3d.AddGround"
9993: ground5 = doc.Relations3d.AddGround(occurrence4)
9994: stepName = "helpers.SetFlexible"
9995: SetFlexible(doc, occurrence2)
9996: stepName = "helpers.MoveSubOccurrence"
9997: MoveSubOccurrence(occurrence2, 2, -0.006, 0.0, 0.0)
9998: stepName = "helpers.SetFlexible"
9999: SetFlexible(doc, occurrence4)
10000: stepName = "helpers.MoveSubOccurrence"
10001: MoveSubOccurrence(occurrence4, 2, 0.006, 0.0, 0.0)
10002: stepName = "helpers.CardNote"
10003: CardNote("flexible subassembly: Solid Edge does not solve its relations for a part moved through the API, so the free moves are checked and the locked ones are not (the rigid copy refuses every move)")
10004: stepName = "helpers.CheckFreeInSub"
10005: CheckFreeInSub(occurrence2, 2, "pair1/pin", "Z", "XY", True)
10006: stepName = "helpers.CheckFreeInSub"
10007: CheckFreeInSub(occurrence4, 2, "pair2/pin", "Z", "XY", True)
10008: stepName = "helpers.CheckPlacements"
10009: array209 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, -6.0, 0.0, 10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0, 50.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 56.0, 0.0, 10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0})
10010: CheckPlacements(doc, array209)
10011: stepName = "helpers.CheckAssembly"
10012: CheckAssembly(doc, 2, 2, 0)
            Case "A25a"
10014: stepName = "helpers.Dependency"
10015: filename1 = Dependency("P01a")
10016: stepName = "doc.Occurrences.AddByFilename"
10017: occurrence2 = doc.Occurrences.AddByFilename(filename1)
10018: stepName = "helpers.ClearInitialRelations"
10019: ClearInitialRelations(occurrence2)
10020: stepName = "occurrence2.PutTransform"
10021: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
10022: stepName = "doc.Relations3d.AddGround"
10023: ground3 = doc.Relations3d.AddGround(occurrence2)
10024: stepName = "helpers.Dependency"
10025: filename4 = Dependency("P16a")
10026: stepName = "doc.Occurrences.AddByFilename"
10027: occurrence5 = doc.Occurrences.AddByFilename(filename4)
10028: stepName = "helpers.ClearInitialRelations"
10029: ClearInitialRelations(occurrence5)
10030: stepName = "occurrence5.PutTransform"
10031: occurrence5.PutTransform(0.0, 0.0, 0.01, 0, 0, 0)
10032: stepName = "occurrence5.OccurrenceDocument.Models.Item"
10033: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
10034: stepName = "helpers.FaceAt"
10035: face7 = FaceAt(componentmodel6, 0.0, 0.0, 0.0, 0, 0, -1)
10036: stepName = "doc.CreateReference"
10037: reference8 = doc.CreateReference(occurrence5, face7)
10038: stepName = "occurrence2.OccurrenceDocument.Models.Item"
10039: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
10040: stepName = "helpers.FaceAt"
10041: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.01, 0, 0, 1)
10042: stepName = "doc.CreateReference"
10043: reference11 = doc.CreateReference(occurrence2, face10)
10044: stepName = "doc.Relations3d.AddPlanar"
10045: array210 = TypedArray("Double", New Object() {0.0, 0.0, 0.0})
10046: array211 = TypedArray("Double", New Object() {0.0, 0.0, 0.01})
10047: relation12 = doc.Relations3d.AddPlanar(reference8, reference11, False, array210, array211)
10048: stepName = "relation12.FixedOffset"
10049: relation12.FixedOffset = True
10050: stepName = "relation12.Offset"
10051: relation12.Offset = 0.0
10052: stepName = "relation12.NormalsAligned"
10053: relation12.NormalsAligned = False
10054: stepName = "helpers.Dependency"
10055: filename13 = Dependency("P02a")
10056: stepName = "doc.Occurrences.AddByFilename"
10057: occurrence14 = doc.Occurrences.AddByFilename(filename13)
10058: stepName = "helpers.ClearInitialRelations"
10059: ClearInitialRelations(occurrence14)
10060: stepName = "occurrence14.PutTransform"
10061: occurrence14.PutTransform(0.06, 0.0, 0.0, 0, 0, 0)
10062: stepName = "doc.Relations3d.AddGround"
10063: ground15 = doc.Relations3d.AddGround(occurrence14)
10064: stepName = "helpers.CheckJoint"
10065: CheckJoint(relation12, "planar", 0.0, 0.0, False)
10066: stepName = "helpers.CheckFree"
10067: CheckFree(occurrence5, "pin", "Z", "XY")
10068: stepName = "helpers.CheckPlacements"
10069: array212 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 0.0, 0.0, 10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0, 60.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0})
10070: CheckPlacements(doc, array212)
10071: stepName = "helpers.CheckAssembly"
10072: CheckAssembly(doc, 3, 3, 1)
            Case "A25b"
10074: stepName = "helpers.Dependency"
10075: filename1 = Dependency("P01a")
10076: stepName = "doc.Occurrences.AddByFilename"
10077: occurrence2 = doc.Occurrences.AddByFilename(filename1)
10078: stepName = "helpers.ClearInitialRelations"
10079: ClearInitialRelations(occurrence2)
10080: stepName = "occurrence2.PutTransform"
10081: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
10082: stepName = "doc.Relations3d.AddGround"
10083: ground3 = doc.Relations3d.AddGround(occurrence2)
10084: stepName = "helpers.Dependency"
10085: filename4 = Dependency("P16a")
10086: stepName = "doc.Occurrences.AddByFilename"
10087: occurrence5 = doc.Occurrences.AddByFilename(filename4)
10088: stepName = "helpers.ClearInitialRelations"
10089: ClearInitialRelations(occurrence5)
10090: stepName = "occurrence5.PutTransform"
10091: occurrence5.PutTransform(0.0, 0.0, 0.01, 0, 0, 0)
10092: stepName = "occurrence5.OccurrenceDocument.Models.Item"
10093: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
10094: stepName = "helpers.FaceAt"
10095: face7 = FaceAt(componentmodel6, 0.0, 0.0, 0.0, 0, 0, -1)
10096: stepName = "doc.CreateReference"
10097: reference8 = doc.CreateReference(occurrence5, face7)
10098: stepName = "occurrence2.OccurrenceDocument.Models.Item"
10099: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
10100: stepName = "helpers.FaceAt"
10101: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.01, 0, 0, 1)
10102: stepName = "doc.CreateReference"
10103: reference11 = doc.CreateReference(occurrence2, face10)
10104: stepName = "doc.Relations3d.AddPlanar"
10105: array213 = TypedArray("Double", New Object() {0.0, 0.0, 0.0})
10106: array214 = TypedArray("Double", New Object() {0.0, 0.0, 0.01})
10107: relation12 = doc.Relations3d.AddPlanar(reference8, reference11, False, array213, array214)
10108: stepName = "relation12.FixedOffset"
10109: relation12.FixedOffset = True
10110: stepName = "relation12.Offset"
10111: relation12.Offset = 0.0
10112: stepName = "relation12.NormalsAligned"
10113: relation12.NormalsAligned = False
10114: stepName = "helpers.Dependency"
10115: filename13 = Dependency("P02a")
10116: stepName = "doc.Occurrences.AddByFilename"
10117: occurrence14 = doc.Occurrences.AddByFilename(filename13)
10118: stepName = "helpers.ClearInitialRelations"
10119: ClearInitialRelations(occurrence14)
10120: stepName = "occurrence14.PutTransform"
10121: occurrence14.PutTransform(0.06, 0.0, 0.0, 0, 0, 0)
10122: stepName = "doc.Relations3d.AddGround"
10123: ground15 = doc.Relations3d.AddGround(occurrence14)
10124: stepName = "helpers.SuppressOccurrence"
10125: SuppressOccurrence(occurrence5, True)
10126: stepName = "helpers.CheckPlacements"
10127: array215 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 60.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0})
10128: CheckPlacements(doc, array215)
10129: stepName = "helpers.CheckAssembly"
10130: CheckAssembly(doc, 2, 3, 0)
            Case "A25c"
10132: stepName = "helpers.Dependency"
10133: filename1 = Dependency("P01a")
10134: stepName = "doc.Occurrences.AddByFilename"
10135: occurrence2 = doc.Occurrences.AddByFilename(filename1)
10136: stepName = "helpers.ClearInitialRelations"
10137: ClearInitialRelations(occurrence2)
10138: stepName = "occurrence2.PutTransform"
10139: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
10140: stepName = "doc.Relations3d.AddGround"
10141: ground3 = doc.Relations3d.AddGround(occurrence2)
10142: stepName = "helpers.Dependency"
10143: filename4 = Dependency("P16a")
10144: stepName = "doc.Occurrences.AddByFilename"
10145: occurrence5 = doc.Occurrences.AddByFilename(filename4)
10146: stepName = "helpers.ClearInitialRelations"
10147: ClearInitialRelations(occurrence5)
10148: stepName = "occurrence5.PutTransform"
10149: occurrence5.PutTransform(0.0, 0.0, 0.01, 0, 0, 0)
10150: stepName = "occurrence5.OccurrenceDocument.Models.Item"
10151: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
10152: stepName = "helpers.FaceAt"
10153: face7 = FaceAt(componentmodel6, 0.0, 0.0, 0.0, 0, 0, -1)
10154: stepName = "doc.CreateReference"
10155: reference8 = doc.CreateReference(occurrence5, face7)
10156: stepName = "occurrence2.OccurrenceDocument.Models.Item"
10157: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
10158: stepName = "helpers.FaceAt"
10159: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.01, 0, 0, 1)
10160: stepName = "doc.CreateReference"
10161: reference11 = doc.CreateReference(occurrence2, face10)
10162: stepName = "doc.Relations3d.AddPlanar"
10163: array216 = TypedArray("Double", New Object() {0.0, 0.0, 0.0})
10164: array217 = TypedArray("Double", New Object() {0.0, 0.0, 0.01})
10165: relation12 = doc.Relations3d.AddPlanar(reference8, reference11, False, array216, array217)
10166: stepName = "relation12.FixedOffset"
10167: relation12.FixedOffset = True
10168: stepName = "relation12.Offset"
10169: relation12.Offset = 0.0
10170: stepName = "relation12.NormalsAligned"
10171: relation12.NormalsAligned = False
10172: stepName = "helpers.Dependency"
10173: filename13 = Dependency("P02a")
10174: stepName = "doc.Occurrences.AddByFilename"
10175: occurrence14 = doc.Occurrences.AddByFilename(filename13)
10176: stepName = "helpers.ClearInitialRelations"
10177: ClearInitialRelations(occurrence14)
10178: stepName = "occurrence14.PutTransform"
10179: occurrence14.PutTransform(0.06, 0.0, 0.0, 0, 0, 0)
10180: stepName = "doc.Relations3d.AddGround"
10181: ground15 = doc.Relations3d.AddGround(occurrence14)
10182: stepName = "helpers.SuppressOccurrence"
10183: SuppressOccurrence(occurrence14, True)
10184: stepName = "helpers.CheckJoint"
10185: CheckJoint(relation12, "planar", 0.0, 0.0, False)
10186: stepName = "helpers.CheckFree"
10187: CheckFree(occurrence5, "pin", "Z", "XY")
10188: stepName = "helpers.CheckPlacements"
10189: array218 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 0.0, 0.0, 10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0})
10190: CheckPlacements(doc, array218)
10191: stepName = "helpers.CheckAssembly"
10192: CheckAssembly(doc, 2, 3, 1)
            Case "A25d"
10194: stepName = "helpers.Dependency"
10195: filename1 = Dependency("P01a")
10196: stepName = "doc.Occurrences.AddByFilename"
10197: occurrence2 = doc.Occurrences.AddByFilename(filename1)
10198: stepName = "helpers.ClearInitialRelations"
10199: ClearInitialRelations(occurrence2)
10200: stepName = "occurrence2.PutTransform"
10201: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
10202: stepName = "doc.Relations3d.AddGround"
10203: ground3 = doc.Relations3d.AddGround(occurrence2)
10204: stepName = "helpers.Dependency"
10205: filename4 = Dependency("P16a")
10206: stepName = "doc.Occurrences.AddByFilename"
10207: occurrence5 = doc.Occurrences.AddByFilename(filename4)
10208: stepName = "helpers.ClearInitialRelations"
10209: ClearInitialRelations(occurrence5)
10210: stepName = "occurrence5.PutTransform"
10211: occurrence5.PutTransform(0.0, 0.0, 0.01, 0, 0, 0)
10212: stepName = "occurrence5.OccurrenceDocument.Models.Item"
10213: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
10214: stepName = "helpers.FaceAt"
10215: face7 = FaceAt(componentmodel6, 0.0, 0.0, 0.0, 0, 0, -1)
10216: stepName = "doc.CreateReference"
10217: reference8 = doc.CreateReference(occurrence5, face7)
10218: stepName = "occurrence2.OccurrenceDocument.Models.Item"
10219: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
10220: stepName = "helpers.FaceAt"
10221: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.01, 0, 0, 1)
10222: stepName = "doc.CreateReference"
10223: reference11 = doc.CreateReference(occurrence2, face10)
10224: stepName = "doc.Relations3d.AddPlanar"
10225: array219 = TypedArray("Double", New Object() {0.0, 0.0, 0.0})
10226: array220 = TypedArray("Double", New Object() {0.0, 0.0, 0.01})
10227: relation12 = doc.Relations3d.AddPlanar(reference8, reference11, False, array219, array220)
10228: stepName = "relation12.FixedOffset"
10229: relation12.FixedOffset = True
10230: stepName = "relation12.Offset"
10231: relation12.Offset = 0.0
10232: stepName = "relation12.NormalsAligned"
10233: relation12.NormalsAligned = False
10234: stepName = "helpers.Dependency"
10235: filename13 = Dependency("P02a")
10236: stepName = "doc.Occurrences.AddByFilename"
10237: occurrence14 = doc.Occurrences.AddByFilename(filename13)
10238: stepName = "helpers.ClearInitialRelations"
10239: ClearInitialRelations(occurrence14)
10240: stepName = "occurrence14.PutTransform"
10241: occurrence14.PutTransform(0.06, 0.0, 0.0, 0, 0, 0)
10242: stepName = "doc.Relations3d.AddGround"
10243: ground15 = doc.Relations3d.AddGround(occurrence14)
10244: stepName = "helpers.SuppressRelation"
10245: SuppressRelation(relation12)
10246: stepName = "helpers.CheckFree"
10247: CheckFree(occurrence5, "pin", "XYZ", "XYZ")
10248: stepName = "helpers.CheckPlacements"
10249: array221 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 0.0, 0.0, 10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0, 60.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0})
10250: CheckPlacements(doc, array221)
10251: stepName = "helpers.CheckAssembly"
10252: CheckAssembly(doc, 3, 3, 0)
            Case "A26a"
10254: stepName = "helpers.FamilyPartFile"
10255: filename1 = FamilyPartFile(doc, "A26-block", 0.02, 0.03, 0.01, 0.002)
10256: stepName = "helpers.PlaceFamilyMember"
10257: occurrence2 = PlaceFamilyMember(doc, filename1, "Tall")
10258: stepName = "helpers.ClearInitialRelations"
10259: ClearInitialRelations(occurrence2)
10260: stepName = "occurrence2.PutTransform"
10261: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
10262: stepName = "doc.Relations3d.AddGround"
10263: ground3 = doc.Relations3d.AddGround(occurrence2)
10264: stepName = "helpers.Dependency"
10265: filename4 = Dependency("P16a")
10266: stepName = "doc.Occurrences.AddByFilename"
10267: occurrence5 = doc.Occurrences.AddByFilename(filename4)
10268: stepName = "helpers.ClearInitialRelations"
10269: ClearInitialRelations(occurrence5)
10270: stepName = "occurrence5.PutTransform"
10271: occurrence5.PutTransform(0.0, 0.0, 0.012, 0, 0, 0)
10272: stepName = "occurrence5.OccurrenceDocument.Models.Item"
10273: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
10274: stepName = "helpers.FaceAt"
10275: face7 = FaceAt(componentmodel6, 0.0, 0.0, 0.0, 0, 0, -1)
10276: stepName = "doc.CreateReference"
10277: reference8 = doc.CreateReference(occurrence5, face7)
10278: stepName = "occurrence2.OccurrenceDocument.Models.Item"
10279: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
10280: stepName = "helpers.FaceAt"
10281: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.012, 0, 0, 1)
10282: stepName = "doc.CreateReference"
10283: reference11 = doc.CreateReference(occurrence2, face10)
10284: stepName = "doc.Relations3d.AddPlanar"
10285: array222 = TypedArray("Double", New Object() {0.0, 0.0, 0.0})
10286: array223 = TypedArray("Double", New Object() {0.0, 0.0, 0.012})
10287: relation12 = doc.Relations3d.AddPlanar(reference8, reference11, False, array222, array223)
10288: stepName = "relation12.FixedOffset"
10289: relation12.FixedOffset = True
10290: stepName = "relation12.Offset"
10291: relation12.Offset = 0.0
10292: stepName = "relation12.NormalsAligned"
10293: relation12.NormalsAligned = False
10294: stepName = "helpers.CheckJoint"
10295: CheckJoint(relation12, "planar", 0.0, 0.0, False)
10296: stepName = "helpers.CheckFree"
10297: CheckFree(occurrence5, "pin", "Z", "XY")
10298: stepName = "helpers.CheckPlacements"
10299: array224 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 0.0, 0.0, 12.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0})
10300: CheckPlacements(doc, array224)
10301: stepName = "helpers.CheckAssembly"
10302: CheckAssembly(doc, 2, 2, 1)
            Case "A26b"
10304: stepName = "helpers.FamilyPartFile"
10305: filename1 = FamilyPartFile(doc, "A26-block", 0.02, 0.03, 0.01, 0.002)
10306: stepName = "helpers.PlaceFamilyMember"
10307: occurrence2 = PlaceFamilyMember(doc, filename1, "Default")
10308: stepName = "helpers.ClearInitialRelations"
10309: ClearInitialRelations(occurrence2)
10310: stepName = "occurrence2.PutTransform"
10311: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
10312: stepName = "doc.Relations3d.AddGround"
10313: ground3 = doc.Relations3d.AddGround(occurrence2)
10314: stepName = "helpers.Dependency"
10315: filename4 = Dependency("P16a")
10316: stepName = "doc.Occurrences.AddByFilename"
10317: occurrence5 = doc.Occurrences.AddByFilename(filename4)
10318: stepName = "helpers.ClearInitialRelations"
10319: ClearInitialRelations(occurrence5)
10320: stepName = "occurrence5.PutTransform"
10321: occurrence5.PutTransform(0.0, 0.0, 0.01, 0, 0, 0)
10322: stepName = "occurrence5.OccurrenceDocument.Models.Item"
10323: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
10324: stepName = "helpers.FaceAt"
10325: face7 = FaceAt(componentmodel6, 0.0, 0.0, 0.0, 0, 0, -1)
10326: stepName = "doc.CreateReference"
10327: reference8 = doc.CreateReference(occurrence5, face7)
10328: stepName = "occurrence2.OccurrenceDocument.Models.Item"
10329: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
10330: stepName = "helpers.FaceAt"
10331: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.01, 0, 0, 1)
10332: stepName = "doc.CreateReference"
10333: reference11 = doc.CreateReference(occurrence2, face10)
10334: stepName = "doc.Relations3d.AddPlanar"
10335: array225 = TypedArray("Double", New Object() {0.0, 0.0, 0.0})
10336: array226 = TypedArray("Double", New Object() {0.0, 0.0, 0.01})
10337: relation12 = doc.Relations3d.AddPlanar(reference8, reference11, False, array225, array226)
10338: stepName = "relation12.FixedOffset"
10339: relation12.FixedOffset = True
10340: stepName = "relation12.Offset"
10341: relation12.Offset = 0.0
10342: stepName = "relation12.NormalsAligned"
10343: relation12.NormalsAligned = False
10344: stepName = "helpers.CheckJoint"
10345: CheckJoint(relation12, "planar", 0.0, 0.0, False)
10346: stepName = "helpers.CheckFree"
10347: CheckFree(occurrence5, "pin", "Z", "XY")
10348: stepName = "helpers.CheckPlacements"
10349: array227 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 0.0, 0.0, 10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0})
10350: CheckPlacements(doc, array227)
10351: stepName = "helpers.CheckAssembly"
10352: CheckAssembly(doc, 2, 2, 1)
            Case "S08a"
10354: stepName = "helpers.BasePlane"
10355: plane1 = BasePlane(doc, "XZ")
10356: stepName = "doc.ProfileSets.Add"
10357: ps2 = doc.ProfileSets.Add()
10358: stepName = "ps2.Profiles.Add"
10359: profile3 = ps2.Profiles.Add(plane1)
10360: stepName = "profile3.Lines2d.AddBy2Points"
10361: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.05, 0.0, 0.0, 0), Coordinate(profile3, 0.05, 0.0, 0.0, 1))
10362: stepName = "profile3.Dimensions.Constraint"
10363: profile3.Dimensions.Constraint = False
10364: stepName = "profile3.Dimensions.AddLength"
10365: dimension5 = profile3.Dimensions.AddLength(line4)
10366: stepName = "profile3.Lines2d.AddBy2Points"
10367: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.05, 0.0, 0.0, 0), Coordinate(profile3, 0.05, 0.0, 0.0, 1), Coordinate(profile3, 0.05, 0.0, 0.03, 0), Coordinate(profile3, 0.05, 0.0, 0.03, 1))
10368: stepName = "profile3.Dimensions.Constraint"
10369: profile3.Dimensions.Constraint = False
10370: stepName = "profile3.Dimensions.AddLength"
10371: dimension7 = profile3.Dimensions.AddLength(line6)
10372: stepName = "profile3.Relations2d.AddKeypoint"
10373: profile3.Relations2d.AddKeypoint(line4, 1, line6, 0)
10374: stepName = "profile3.Relations2d.AddFix"
10375: profile3.Relations2d.AddFix(line4)
10376: stepName = "profile3.End"
10377: validation8 = profile3.[End](12)
10378: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
10379: stepName = "profile3.Visible"
10380: profile3.Visible = False
10381: stepName = "doc.SetGlobalParameter"
10382: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
10383: stepName = "doc.SetGlobalParameter"
10384: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
10385: stepName = "doc.SetGlobalParameter"
10386: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
10387: stepName = "helpers.BodyVolume"
10388: volume9 = BodyVolume(doc)
10389: stepName = "doc.Models.AddBaseContourFlange"
10390: model = InvokeTyped(doc.Models, "Models", "AddBaseContourFlange", New Object() {profile3, ApiConstant("FeaturePropertyConstants", "igLeft"), ApiConstant("FeaturePropertyConstants", "igFinite"), ApiConstant("FeaturePropertyConstants", "igLeft"), 0.04, 0.001, 0.44, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
10391: stepName = "helpers.CheckFeature"
10392: CheckFeature(doc, model, volume9, "add", "doc.Models.AddBaseContourFlange", True)
10393: stepName = "doc.Models.Item"
10394: model = doc.Models.Item(1)
10395: stepName = "helpers.CheckContourBase"
10396: CheckContourBase(doc, model, 0.05, 0.03, 0.04, 0.002, 0.001)
            Case "S08b"
10398: stepName = "helpers.BasePlane"
10399: plane1 = BasePlane(doc, "XZ")
10400: stepName = "doc.ProfileSets.Add"
10401: ps2 = doc.ProfileSets.Add()
10402: stepName = "ps2.Profiles.Add"
10403: profile3 = ps2.Profiles.Add(plane1)
10404: stepName = "profile3.Lines2d.AddBy2Points"
10405: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.05, 0.0, 0.0, 0), Coordinate(profile3, 0.05, 0.0, 0.0, 1))
10406: stepName = "profile3.Dimensions.Constraint"
10407: profile3.Dimensions.Constraint = False
10408: stepName = "profile3.Dimensions.AddLength"
10409: dimension5 = profile3.Dimensions.AddLength(line4)
10410: stepName = "profile3.Lines2d.AddBy2Points"
10411: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.05, 0.0, 0.0, 0), Coordinate(profile3, 0.05, 0.0, 0.0, 1), Coordinate(profile3, 0.05, 0.0, 0.03, 0), Coordinate(profile3, 0.05, 0.0, 0.03, 1))
10412: stepName = "profile3.Dimensions.Constraint"
10413: profile3.Dimensions.Constraint = False
10414: stepName = "profile3.Dimensions.AddLength"
10415: dimension7 = profile3.Dimensions.AddLength(line6)
10416: stepName = "profile3.Relations2d.AddKeypoint"
10417: profile3.Relations2d.AddKeypoint(line4, 1, line6, 0)
10418: stepName = "profile3.Relations2d.AddFix"
10419: profile3.Relations2d.AddFix(line4)
10420: stepName = "profile3.End"
10421: validation8 = profile3.[End](12)
10422: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
10423: stepName = "profile3.Visible"
10424: profile3.Visible = False
10425: stepName = "doc.SetGlobalParameter"
10426: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
10427: stepName = "doc.SetGlobalParameter"
10428: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
10429: stepName = "doc.SetGlobalParameter"
10430: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
10431: stepName = "helpers.BodyVolume"
10432: volume9 = BodyVolume(doc)
10433: stepName = "doc.Models.AddBaseContourFlange"
10434: model = InvokeTyped(doc.Models, "Models", "AddBaseContourFlange", New Object() {profile3, ApiConstant("FeaturePropertyConstants", "igLeft"), ApiConstant("FeaturePropertyConstants", "igFinite"), ApiConstant("FeaturePropertyConstants", "igLeft"), 0.05, 0.001, 0.44, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
10435: stepName = "helpers.CheckFeature"
10436: CheckFeature(doc, model, volume9, "add", "doc.Models.AddBaseContourFlange", True)
10437: stepName = "doc.Models.Item"
10438: model = doc.Models.Item(1)
10439: stepName = "helpers.CheckContourBase"
10440: CheckContourBase(doc, model, 0.05, 0.03, 0.05, 0.002, 0.001)
            Case "S11a"
10442: stepName = "helpers.BasePlane"
10443: plane1 = BasePlane(doc, "XY")
10444: stepName = "doc.ProfileSets.Add"
10445: ps2 = doc.ProfileSets.Add()
10446: stepName = "ps2.Profiles.Add"
10447: profile3 = ps2.Profiles.Add(plane1)
10448: stepName = "profile3.Lines2d.AddBy2Points"
10449: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
10450: stepName = "profile3.Lines2d.AddBy2Points"
10451: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
10452: stepName = "profile3.Lines2d.AddBy2Points"
10453: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
10454: stepName = "profile3.Lines2d.AddBy2Points"
10455: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
10456: stepName = "profile3.Relations2d.AddKeypoint"
10457: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
10458: stepName = "profile3.Relations2d.AddKeypoint"
10459: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
10460: stepName = "profile3.Relations2d.AddKeypoint"
10461: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
10462: stepName = "profile3.Relations2d.AddKeypoint"
10463: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
10464: stepName = "profile3.Relations2d.AddFix"
10465: profile3.Relations2d.AddFix(line4)
10466: stepName = "profile3.Relations2d.AddFix"
10467: profile3.Relations2d.AddFix(line6)
10468: stepName = "profile3.Dimensions.Constraint"
10469: profile3.Dimensions.Constraint = False
10470: stepName = "profile3.Dimensions.AddLength"
10471: dimension8 = profile3.Dimensions.AddLength(line4)
10472: stepName = "profile3.Dimensions.AddLength"
10473: dimension9 = profile3.Dimensions.AddLength(line5)
10474: stepName = "profile3.End"
10475: validation10 = profile3.[End](12)
10476: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
10477: stepName = "profile3.Visible"
10478: profile3.Visible = False
10479: stepName = "doc.SetGlobalParameter"
10480: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
10481: stepName = "doc.SetGlobalParameter"
10482: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
10483: stepName = "doc.SetGlobalParameter"
10484: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
10485: stepName = "helpers.BodyVolume"
10486: volume11 = BodyVolume(doc)
10487: stepName = "doc.Models.AddBaseTab"
10488: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
10489: stepName = "helpers.CheckFeature"
10490: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
10491: stepName = "helpers.EdgeAt"
10492: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
10493: stepName = "helpers.FlangeDiagnostic"
10494: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
10495: stepName = "helpers.BodyVolume"
10496: volume15 = BodyVolume(doc)
10497: stepName = "model.MultiEdgeFlanges.Add"
10498: array228 = TypedArray("Object", New Object() {edge12})
10499: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array228, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
10500: stepName = "helpers.CheckFeature"
10501: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
10502: stepName = "helpers.FaceAt"
10503: face17 = FaceAt(model, 0.05, 0.03, 0.002, 0, 0, 1)
10504: stepName = "helpers.BendFace"
10505: bend18 = BendFace(model)
10506: stepName = "helpers.BodyVolume"
10507: volume19 = BodyVolume(doc)
10508: stepName = "model.Unbends.Add"
10509: unbend16 = InvokeTyped(model.Unbends, "Unbends", "Add", New Object() {face17, bend18})
10510: stepName = "helpers.CheckFeature"
10511: CheckFeature(doc, unbend16, volume19, "change", "model.Unbends.Add", False)
            Case "S11b"
10513: stepName = "helpers.BasePlane"
10514: plane1 = BasePlane(doc, "XY")
10515: stepName = "doc.ProfileSets.Add"
10516: ps2 = doc.ProfileSets.Add()
10517: stepName = "ps2.Profiles.Add"
10518: profile3 = ps2.Profiles.Add(plane1)
10519: stepName = "profile3.Lines2d.AddBy2Points"
10520: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
10521: stepName = "profile3.Lines2d.AddBy2Points"
10522: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
10523: stepName = "profile3.Lines2d.AddBy2Points"
10524: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
10525: stepName = "profile3.Lines2d.AddBy2Points"
10526: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
10527: stepName = "profile3.Relations2d.AddKeypoint"
10528: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
10529: stepName = "profile3.Relations2d.AddKeypoint"
10530: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
10531: stepName = "profile3.Relations2d.AddKeypoint"
10532: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
10533: stepName = "profile3.Relations2d.AddKeypoint"
10534: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
10535: stepName = "profile3.Relations2d.AddFix"
10536: profile3.Relations2d.AddFix(line4)
10537: stepName = "profile3.Relations2d.AddFix"
10538: profile3.Relations2d.AddFix(line6)
10539: stepName = "profile3.Dimensions.Constraint"
10540: profile3.Dimensions.Constraint = False
10541: stepName = "profile3.Dimensions.AddLength"
10542: dimension8 = profile3.Dimensions.AddLength(line4)
10543: stepName = "profile3.Dimensions.AddLength"
10544: dimension9 = profile3.Dimensions.AddLength(line5)
10545: stepName = "profile3.End"
10546: validation10 = profile3.[End](12)
10547: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
10548: stepName = "profile3.Visible"
10549: profile3.Visible = False
10550: stepName = "doc.SetGlobalParameter"
10551: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
10552: stepName = "doc.SetGlobalParameter"
10553: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
10554: stepName = "doc.SetGlobalParameter"
10555: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
10556: stepName = "helpers.BodyVolume"
10557: volume11 = BodyVolume(doc)
10558: stepName = "doc.Models.AddBaseTab"
10559: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
10560: stepName = "helpers.CheckFeature"
10561: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
10562: stepName = "helpers.EdgeAt"
10563: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
10564: stepName = "helpers.FlangeDiagnostic"
10565: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
10566: stepName = "helpers.BodyVolume"
10567: volume15 = BodyVolume(doc)
10568: stepName = "model.MultiEdgeFlanges.Add"
10569: array229 = TypedArray("Object", New Object() {edge12})
10570: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array229, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
10571: stepName = "helpers.CheckFeature"
10572: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
10573: stepName = "helpers.FaceAt"
10574: face17 = FaceAt(model, 0.05, 0.03, 0.002, 0, 0, 1)
10575: stepName = "helpers.BendFace"
10576: bend18 = BendFace(model)
10577: stepName = "helpers.BodyVolume"
10578: volume19 = BodyVolume(doc)
10579: stepName = "model.Unbends.Add"
10580: unbend16 = InvokeTyped(model.Unbends, "Unbends", "Add", New Object() {face17, bend18})
10581: stepName = "helpers.CheckFeature"
10582: CheckFeature(doc, unbend16, volume19, "change", "model.Unbends.Add", False)
10583: stepName = "helpers.FlatBendFace"
10584: bend21 = FlatBendFace(model, 0.002)
10585: stepName = "helpers.BodyVolume"
10586: volume22 = BodyVolume(doc)
10587: stepName = "model.Rebends.Add"
10588: rebend20 = InvokeTyped(model.Rebends, "Rebends", "Add", New Object() {bend21})
10589: stepName = "helpers.CheckFeature"
10590: CheckFeature(doc, rebend20, volume22, "change", "model.Rebends.Add", False)
            Case "S12a"
10592: stepName = "helpers.BasePlane"
10593: plane1 = BasePlane(doc, "XY")
10594: stepName = "doc.ProfileSets.Add"
10595: ps2 = doc.ProfileSets.Add()
10596: stepName = "ps2.Profiles.Add"
10597: profile3 = ps2.Profiles.Add(plane1)
10598: stepName = "profile3.Lines2d.AddBy2Points"
10599: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
10600: stepName = "profile3.Lines2d.AddBy2Points"
10601: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
10602: stepName = "profile3.Lines2d.AddBy2Points"
10603: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
10604: stepName = "profile3.Lines2d.AddBy2Points"
10605: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
10606: stepName = "profile3.Relations2d.AddKeypoint"
10607: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
10608: stepName = "profile3.Relations2d.AddKeypoint"
10609: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
10610: stepName = "profile3.Relations2d.AddKeypoint"
10611: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
10612: stepName = "profile3.Relations2d.AddKeypoint"
10613: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
10614: stepName = "profile3.Relations2d.AddFix"
10615: profile3.Relations2d.AddFix(line4)
10616: stepName = "profile3.Relations2d.AddFix"
10617: profile3.Relations2d.AddFix(line6)
10618: stepName = "profile3.Dimensions.Constraint"
10619: profile3.Dimensions.Constraint = False
10620: stepName = "profile3.Dimensions.AddLength"
10621: dimension8 = profile3.Dimensions.AddLength(line4)
10622: stepName = "profile3.Dimensions.AddLength"
10623: dimension9 = profile3.Dimensions.AddLength(line5)
10624: stepName = "profile3.End"
10625: validation10 = profile3.[End](12)
10626: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
10627: stepName = "profile3.Visible"
10628: profile3.Visible = False
10629: stepName = "doc.SetGlobalParameter"
10630: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
10631: stepName = "doc.SetGlobalParameter"
10632: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
10633: stepName = "doc.SetGlobalParameter"
10634: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
10635: stepName = "helpers.BodyVolume"
10636: volume11 = BodyVolume(doc)
10637: stepName = "doc.Models.AddBaseTab"
10638: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
10639: stepName = "helpers.CheckFeature"
10640: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
10641: stepName = "helpers.EdgeAt"
10642: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
10643: stepName = "helpers.FlangeDiagnostic"
10644: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
10645: stepName = "helpers.BodyVolume"
10646: volume15 = BodyVolume(doc)
10647: stepName = "model.MultiEdgeFlanges.Add"
10648: array230 = TypedArray("Object", New Object() {edge12})
10649: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array230, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
10650: stepName = "helpers.CheckFeature"
10651: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
10652: stepName = "helpers.FaceAt"
10653: face17 = FaceAt(model, 0.05, 0.03, 0.002, 0, 0, 1)
10654: stepName = "helpers.BendFace"
10655: bend18 = BendFace(model)
10656: stepName = "helpers.BodyVolume"
10657: volume19 = BodyVolume(doc)
10658: stepName = "model.Unbends.Add"
10659: unbend16 = InvokeTyped(model.Unbends, "Unbends", "Add", New Object() {face17, bend18})
10660: stepName = "helpers.CheckFeature"
10661: CheckFeature(doc, unbend16, volume19, "change", "model.Unbends.Add", False)
10662: stepName = "helpers.FaceAt"
10663: face20 = FaceAt(model, 0.05, 0.055, 0.002, 0, 0, 1)
10664: stepName = "doc.RefPlanes.AddParallelByDistance"
10665: plane21 = doc.RefPlanes.AddParallelByDistance(face20, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
10666: stepName = "doc.ProfileSets.Add"
10667: ps22 = doc.ProfileSets.Add()
10668: stepName = "ps22.Profiles.Add"
10669: profile23 = ps22.Profiles.Add(plane21)
10670: stepName = "profile23.Lines2d.AddBy2Points"
10671: line24 = profile23.Lines2d.AddBy2Points(Coordinate(profile23, 0.04, 0.05, 0.002, 0), Coordinate(profile23, 0.04, 0.05, 0.002, 1), Coordinate(profile23, 0.06, 0.05, 0.002, 0), Coordinate(profile23, 0.06, 0.05, 0.002, 1))
10672: stepName = "profile23.Lines2d.AddBy2Points"
10673: line25 = profile23.Lines2d.AddBy2Points(Coordinate(profile23, 0.06, 0.05, 0.002, 0), Coordinate(profile23, 0.06, 0.05, 0.002, 1), Coordinate(profile23, 0.06, 0.066, 0.002, 0), Coordinate(profile23, 0.06, 0.066, 0.002, 1))
10674: stepName = "profile23.Lines2d.AddBy2Points"
10675: line26 = profile23.Lines2d.AddBy2Points(Coordinate(profile23, 0.06, 0.066, 0.002, 0), Coordinate(profile23, 0.06, 0.066, 0.002, 1), Coordinate(profile23, 0.04, 0.066, 0.002, 0), Coordinate(profile23, 0.04, 0.066, 0.002, 1))
10676: stepName = "profile23.Lines2d.AddBy2Points"
10677: line27 = profile23.Lines2d.AddBy2Points(Coordinate(profile23, 0.04, 0.066, 0.002, 0), Coordinate(profile23, 0.04, 0.066, 0.002, 1), Coordinate(profile23, 0.04, 0.05, 0.002, 0), Coordinate(profile23, 0.04, 0.05, 0.002, 1))
10678: stepName = "profile23.Relations2d.AddKeypoint"
10679: profile23.Relations2d.AddKeypoint(line24, 1, line25, 0)
10680: stepName = "profile23.Relations2d.AddKeypoint"
10681: profile23.Relations2d.AddKeypoint(line25, 1, line26, 0)
10682: stepName = "profile23.Relations2d.AddKeypoint"
10683: profile23.Relations2d.AddKeypoint(line26, 1, line27, 0)
10684: stepName = "profile23.Relations2d.AddKeypoint"
10685: profile23.Relations2d.AddKeypoint(line27, 1, line24, 0)
10686: stepName = "profile23.Relations2d.AddFix"
10687: profile23.Relations2d.AddFix(line24)
10688: stepName = "profile23.Relations2d.AddFix"
10689: profile23.Relations2d.AddFix(line26)
10690: stepName = "profile23.Dimensions.Constraint"
10691: profile23.Dimensions.Constraint = False
10692: stepName = "profile23.Dimensions.AddLength"
10693: dimension28 = profile23.Dimensions.AddLength(line24)
10694: stepName = "profile23.Dimensions.AddLength"
10695: dimension29 = profile23.Dimensions.AddLength(line25)
10696: stepName = "profile23.End"
10697: validation30 = profile23.[End](12)
10698: If CInt(validation30) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation30))
10699: stepName = "profile23.Visible"
10700: profile23.Visible = False
10701: stepName = "helpers.BodyVolume"
10702: volume32 = BodyVolume(doc)
10703: stepName = "model.ExtrudedCutouts.AddThroughAll"
10704: feature31 = model.ExtrudedCutouts.AddThroughAll(profile23, 1, PlaneSide(plane21, 2, 1))
10705: stepName = "helpers.CheckFeature"
10706: CheckFeature(doc, feature31, volume32, "change", "model.ExtrudedCutouts.AddThroughAll", False)
10707: stepName = "helpers.FlatBendFace"
10708: bend34 = FlatBendFace(model, 0.002)
10709: stepName = "helpers.BodyVolume"
10710: volume35 = BodyVolume(doc)
10711: stepName = "model.Rebends.Add"
10712: rebend33 = InvokeTyped(model.Rebends, "Rebends", "Add", New Object() {bend34})
10713: stepName = "helpers.CheckFeature"
10714: CheckFeature(doc, rebend33, volume35, "change", "model.Rebends.Add", False)
            Case "S14a"
10716: stepName = "helpers.BasePlane"
10717: plane1 = BasePlane(doc, "XY")
10718: stepName = "doc.ProfileSets.Add"
10719: ps2 = doc.ProfileSets.Add()
10720: stepName = "ps2.Profiles.Add"
10721: profile3 = ps2.Profiles.Add(plane1)
10722: stepName = "profile3.Lines2d.AddBy2Points"
10723: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
10724: stepName = "profile3.Lines2d.AddBy2Points"
10725: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
10726: stepName = "profile3.Lines2d.AddBy2Points"
10727: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
10728: stepName = "profile3.Lines2d.AddBy2Points"
10729: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
10730: stepName = "profile3.Relations2d.AddKeypoint"
10731: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
10732: stepName = "profile3.Relations2d.AddKeypoint"
10733: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
10734: stepName = "profile3.Relations2d.AddKeypoint"
10735: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
10736: stepName = "profile3.Relations2d.AddKeypoint"
10737: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
10738: stepName = "profile3.Relations2d.AddFix"
10739: profile3.Relations2d.AddFix(line4)
10740: stepName = "profile3.Relations2d.AddFix"
10741: profile3.Relations2d.AddFix(line6)
10742: stepName = "profile3.Dimensions.Constraint"
10743: profile3.Dimensions.Constraint = False
10744: stepName = "profile3.Dimensions.AddLength"
10745: dimension8 = profile3.Dimensions.AddLength(line4)
10746: stepName = "profile3.Dimensions.AddLength"
10747: dimension9 = profile3.Dimensions.AddLength(line5)
10748: stepName = "profile3.End"
10749: validation10 = profile3.[End](12)
10750: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
10751: stepName = "profile3.Visible"
10752: profile3.Visible = False
10753: stepName = "doc.SetGlobalParameter"
10754: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
10755: stepName = "doc.SetGlobalParameter"
10756: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
10757: stepName = "doc.SetGlobalParameter"
10758: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
10759: stepName = "helpers.BodyVolume"
10760: volume11 = BodyVolume(doc)
10761: stepName = "doc.Models.AddBaseTab"
10762: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
10763: stepName = "helpers.CheckFeature"
10764: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
10765: stepName = "helpers.EdgeAt"
10766: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
10767: stepName = "helpers.FlangeDiagnostic"
10768: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
10769: stepName = "helpers.BodyVolume"
10770: volume15 = BodyVolume(doc)
10771: stepName = "model.MultiEdgeFlanges.Add"
10772: array231 = TypedArray("Object", New Object() {edge12})
10773: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array231, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
10774: stepName = "helpers.CheckFeature"
10775: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
10776: stepName = "helpers.BasePlane"
10777: plane16 = BasePlane(doc, "XZ")
10778: stepName = "doc.RefPlanes.AddParallelByDistance"
10779: plane17 = doc.RefPlanes.AddParallelByDistance(plane16, 0.03, PlaneSide(plane16, 1, 2))
10780: stepName = "helpers.BasePlane"
10781: plane18 = BasePlane(doc, "XZ")
10782: stepName = "doc.RefPlanes.AddParallelByDistance"
10783: plane19 = doc.RefPlanes.AddParallelByDistance(plane18, 0.03, PlaneSide(plane18, 1, 2))
10784: stepName = "helpers.BodyVolume"
10785: volume21 = BodyVolume(doc)
10786: stepName = "model.MirrorCopies.Add"
10787: array232 = TypedArray("MultiEdgeFlange", New Object() {flange14})
10788: mirror20 = model.MirrorCopies.Add(plane19, 1, array232)
10789: stepName = "helpers.CheckFeature"
10790: CheckFeature(doc, mirror20, volume21, "change", "model.MirrorCopies.Add", False)
            Case "S15a"
10792: stepName = "helpers.BasePlane"
10793: plane1 = BasePlane(doc, "XY")
10794: stepName = "doc.ProfileSets.Add"
10795: ps2 = doc.ProfileSets.Add()
10796: stepName = "ps2.Profiles.Add"
10797: profile3 = ps2.Profiles.Add(plane1)
10798: stepName = "profile3.Lines2d.AddBy2Points"
10799: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
10800: stepName = "profile3.Lines2d.AddBy2Points"
10801: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
10802: stepName = "profile3.Lines2d.AddBy2Points"
10803: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
10804: stepName = "profile3.Lines2d.AddBy2Points"
10805: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
10806: stepName = "profile3.Relations2d.AddKeypoint"
10807: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
10808: stepName = "profile3.Relations2d.AddKeypoint"
10809: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
10810: stepName = "profile3.Relations2d.AddKeypoint"
10811: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
10812: stepName = "profile3.Relations2d.AddKeypoint"
10813: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
10814: stepName = "profile3.Relations2d.AddFix"
10815: profile3.Relations2d.AddFix(line4)
10816: stepName = "profile3.Relations2d.AddFix"
10817: profile3.Relations2d.AddFix(line6)
10818: stepName = "profile3.Dimensions.Constraint"
10819: profile3.Dimensions.Constraint = False
10820: stepName = "profile3.Dimensions.AddLength"
10821: dimension8 = profile3.Dimensions.AddLength(line4)
10822: stepName = "profile3.Dimensions.AddLength"
10823: dimension9 = profile3.Dimensions.AddLength(line5)
10824: stepName = "profile3.End"
10825: validation10 = profile3.[End](12)
10826: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
10827: stepName = "profile3.Visible"
10828: profile3.Visible = False
10829: stepName = "doc.SetGlobalParameter"
10830: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
10831: stepName = "doc.SetGlobalParameter"
10832: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
10833: stepName = "doc.SetGlobalParameter"
10834: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
10835: stepName = "helpers.BodyVolume"
10836: volume11 = BodyVolume(doc)
10837: stepName = "doc.Models.AddBaseTab"
10838: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
10839: stepName = "helpers.CheckFeature"
10840: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
10841: stepName = "helpers.EdgeAt"
10842: edge12 = EdgeAt(model, 0.1, 0.06, 0.001, 2)
10843: stepName = "helpers.EdgeAt"
10844: edge13 = EdgeAt(model, 0.0, 0.06, 0.001, 2)
10845: stepName = "helpers.BodyVolume"
10846: volume15 = BodyVolume(doc)
10847: stepName = "model.Rounds.Add"
10848: array233 = TypedArray("Edge", New Object() {edge12, edge13})
10849: array234 = TypedArray("Double", New Object() {0.003, 0.003})
10850: round14 = model.Rounds.Add(2, array233, array234)
10851: stepName = "helpers.CheckFeature"
10852: CheckFeature(doc, round14, volume15, "change", "model.Rounds.Add", False)
            Case "S15b"
10854: stepName = "helpers.BasePlane"
10855: plane1 = BasePlane(doc, "XY")
10856: stepName = "doc.ProfileSets.Add"
10857: ps2 = doc.ProfileSets.Add()
10858: stepName = "ps2.Profiles.Add"
10859: profile3 = ps2.Profiles.Add(plane1)
10860: stepName = "profile3.Lines2d.AddBy2Points"
10861: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
10862: stepName = "profile3.Lines2d.AddBy2Points"
10863: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
10864: stepName = "profile3.Lines2d.AddBy2Points"
10865: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
10866: stepName = "profile3.Lines2d.AddBy2Points"
10867: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
10868: stepName = "profile3.Relations2d.AddKeypoint"
10869: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
10870: stepName = "profile3.Relations2d.AddKeypoint"
10871: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
10872: stepName = "profile3.Relations2d.AddKeypoint"
10873: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
10874: stepName = "profile3.Relations2d.AddKeypoint"
10875: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
10876: stepName = "profile3.Relations2d.AddFix"
10877: profile3.Relations2d.AddFix(line4)
10878: stepName = "profile3.Relations2d.AddFix"
10879: profile3.Relations2d.AddFix(line6)
10880: stepName = "profile3.Dimensions.Constraint"
10881: profile3.Dimensions.Constraint = False
10882: stepName = "profile3.Dimensions.AddLength"
10883: dimension8 = profile3.Dimensions.AddLength(line4)
10884: stepName = "profile3.Dimensions.AddLength"
10885: dimension9 = profile3.Dimensions.AddLength(line5)
10886: stepName = "profile3.End"
10887: validation10 = profile3.[End](12)
10888: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
10889: stepName = "profile3.Visible"
10890: profile3.Visible = False
10891: stepName = "doc.SetGlobalParameter"
10892: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
10893: stepName = "doc.SetGlobalParameter"
10894: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
10895: stepName = "doc.SetGlobalParameter"
10896: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
10897: stepName = "helpers.BodyVolume"
10898: volume11 = BodyVolume(doc)
10899: stepName = "doc.Models.AddBaseTab"
10900: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
10901: stepName = "helpers.CheckFeature"
10902: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
10903: stepName = "helpers.EdgeAt"
10904: edge12 = EdgeAt(model, 0.1, 0.06, 0.001, 2)
10905: stepName = "helpers.EdgeAt"
10906: edge13 = EdgeAt(model, 0.0, 0.06, 0.001, 2)
10907: stepName = "helpers.BodyVolume"
10908: volume15 = BodyVolume(doc)
10909: stepName = "model.Rounds.Add"
10910: array235 = TypedArray("Edge", New Object() {edge12, edge13})
10911: array236 = TypedArray("Double", New Object() {0.003, 0.003})
10912: round14 = model.Rounds.Add(2, array235, array236)
10913: stepName = "helpers.CheckFeature"
10914: CheckFeature(doc, round14, volume15, "change", "model.Rounds.Add", False)
10915: stepName = "helpers.FaceAt"
10916: face16 = FaceAt(model, 0.05, 0.03, 0.002, 0, 0, 1)
10917: stepName = "doc.RefPlanes.AddParallelByDistance"
10918: plane17 = doc.RefPlanes.AddParallelByDistance(face16, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
10919: stepName = "doc.ProfileSets.Add"
10920: ps18 = doc.ProfileSets.Add()
10921: stepName = "ps18.Profiles.Add"
10922: profile19 = ps18.Profiles.Add(plane17)
10923: stepName = "profile19.Lines2d.AddBy2Points"
10924: line20 = profile19.Lines2d.AddBy2Points(Coordinate(profile19, -0.005, 0.05, 0.002, 0), Coordinate(profile19, -0.005, 0.05, 0.002, 1), Coordinate(profile19, 0.01, 0.05, 0.002, 0), Coordinate(profile19, 0.01, 0.05, 0.002, 1))
10925: stepName = "profile19.Lines2d.AddBy2Points"
10926: line21 = profile19.Lines2d.AddBy2Points(Coordinate(profile19, 0.01, 0.05, 0.002, 0), Coordinate(profile19, 0.01, 0.05, 0.002, 1), Coordinate(profile19, 0.01, 0.065, 0.002, 0), Coordinate(profile19, 0.01, 0.065, 0.002, 1))
10927: stepName = "profile19.Lines2d.AddBy2Points"
10928: line22 = profile19.Lines2d.AddBy2Points(Coordinate(profile19, 0.01, 0.065, 0.002, 0), Coordinate(profile19, 0.01, 0.065, 0.002, 1), Coordinate(profile19, -0.005, 0.065, 0.002, 0), Coordinate(profile19, -0.005, 0.065, 0.002, 1))
10929: stepName = "profile19.Lines2d.AddBy2Points"
10930: line23 = profile19.Lines2d.AddBy2Points(Coordinate(profile19, -0.005, 0.065, 0.002, 0), Coordinate(profile19, -0.005, 0.065, 0.002, 1), Coordinate(profile19, -0.005, 0.05, 0.002, 0), Coordinate(profile19, -0.005, 0.05, 0.002, 1))
10931: stepName = "profile19.Relations2d.AddKeypoint"
10932: profile19.Relations2d.AddKeypoint(line20, 1, line21, 0)
10933: stepName = "profile19.Relations2d.AddKeypoint"
10934: profile19.Relations2d.AddKeypoint(line21, 1, line22, 0)
10935: stepName = "profile19.Relations2d.AddKeypoint"
10936: profile19.Relations2d.AddKeypoint(line22, 1, line23, 0)
10937: stepName = "profile19.Relations2d.AddKeypoint"
10938: profile19.Relations2d.AddKeypoint(line23, 1, line20, 0)
10939: stepName = "profile19.Relations2d.AddFix"
10940: profile19.Relations2d.AddFix(line20)
10941: stepName = "profile19.Relations2d.AddFix"
10942: profile19.Relations2d.AddFix(line22)
10943: stepName = "profile19.Dimensions.Constraint"
10944: profile19.Dimensions.Constraint = False
10945: stepName = "profile19.Dimensions.AddLength"
10946: dimension24 = profile19.Dimensions.AddLength(line20)
10947: stepName = "profile19.Dimensions.AddLength"
10948: dimension25 = profile19.Dimensions.AddLength(line21)
10949: stepName = "profile19.End"
10950: validation26 = profile19.[End](12)
10951: If CInt(validation26) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation26))
10952: stepName = "profile19.Visible"
10953: profile19.Visible = False
10954: stepName = "helpers.BodyVolume"
10955: volume28 = BodyVolume(doc)
10956: stepName = "model.ExtrudedCutouts.AddThroughAll"
10957: feature27 = model.ExtrudedCutouts.AddThroughAll(profile19, 1, PlaneSide(plane17, 2, 1))
10958: stepName = "helpers.CheckFeature"
10959: CheckFeature(doc, feature27, volume28, "change", "model.ExtrudedCutouts.AddThroughAll", False)
            Case "X01a"
10961: stepName = "helpers.BasePlane"
10962: plane1 = BasePlane(doc, "XY")
10963: stepName = "doc.ProfileSets.Add"
10964: ps2 = doc.ProfileSets.Add()
10965: stepName = "ps2.Profiles.Add"
10966: profile3 = ps2.Profiles.Add(plane1)
10967: stepName = "profile3.Lines2d.AddBy2Points"
10968: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1))
10969: stepName = "profile3.Lines2d.AddBy2Points"
10970: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1), Coordinate(profile3, 0.02, 0.01, 0.0, 0), Coordinate(profile3, 0.02, 0.01, 0.0, 1))
10971: stepName = "profile3.Lines2d.AddBy2Points"
10972: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.01, 0.0, 0), Coordinate(profile3, 0.02, 0.01, 0.0, 1), Coordinate(profile3, 0.0, 0.01, 0.0, 0), Coordinate(profile3, 0.0, 0.01, 0.0, 1))
10973: stepName = "profile3.Lines2d.AddBy2Points"
10974: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.01, 0.0, 0), Coordinate(profile3, 0.0, 0.01, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
10975: stepName = "profile3.Relations2d.AddKeypoint"
10976: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
10977: stepName = "profile3.Relations2d.AddKeypoint"
10978: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
10979: stepName = "profile3.Relations2d.AddKeypoint"
10980: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
10981: stepName = "profile3.Relations2d.AddKeypoint"
10982: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
10983: stepName = "profile3.Relations2d.AddFix"
10984: profile3.Relations2d.AddFix(line4)
10985: stepName = "profile3.Relations2d.AddFix"
10986: profile3.Relations2d.AddFix(line6)
10987: stepName = "profile3.Dimensions.Constraint"
10988: profile3.Dimensions.Constraint = False
10989: stepName = "profile3.Dimensions.AddLength"
10990: dimension8 = profile3.Dimensions.AddLength(line4)
10991: stepName = "profile3.Dimensions.AddLength"
10992: dimension9 = profile3.Dimensions.AddLength(line5)
10993: stepName = "profile3.Lines2d.AddBy2Points"
10994: line10 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1), Coordinate(profile3, 0.05, 0.0, 0.0, 0), Coordinate(profile3, 0.05, 0.0, 0.0, 1))
10995: stepName = "profile3.Lines2d.AddBy2Points"
10996: line11 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.05, 0.0, 0.0, 0), Coordinate(profile3, 0.05, 0.0, 0.0, 1), Coordinate(profile3, 0.05, 0.01, 0.0, 0), Coordinate(profile3, 0.05, 0.01, 0.0, 1))
10997: stepName = "profile3.Lines2d.AddBy2Points"
10998: line12 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.05, 0.01, 0.0, 0), Coordinate(profile3, 0.05, 0.01, 0.0, 1), Coordinate(profile3, 0.03, 0.01, 0.0, 0), Coordinate(profile3, 0.03, 0.01, 0.0, 1))
10999: stepName = "profile3.Lines2d.AddBy2Points"
11000: line13 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.01, 0.0, 0), Coordinate(profile3, 0.03, 0.01, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1))
11001: stepName = "profile3.Relations2d.AddKeypoint"
11002: profile3.Relations2d.AddKeypoint(line10, 1, line11, 0)
11003: stepName = "profile3.Relations2d.AddKeypoint"
11004: profile3.Relations2d.AddKeypoint(line11, 1, line12, 0)
11005: stepName = "profile3.Relations2d.AddKeypoint"
11006: profile3.Relations2d.AddKeypoint(line12, 1, line13, 0)
11007: stepName = "profile3.Relations2d.AddKeypoint"
11008: profile3.Relations2d.AddKeypoint(line13, 1, line10, 0)
11009: stepName = "profile3.Relations2d.AddFix"
11010: profile3.Relations2d.AddFix(line10)
11011: stepName = "profile3.Relations2d.AddFix"
11012: profile3.Relations2d.AddFix(line12)
11013: stepName = "profile3.Dimensions.Constraint"
11014: profile3.Dimensions.Constraint = False
11015: stepName = "profile3.Dimensions.AddLength"
11016: dimension14 = profile3.Dimensions.AddLength(line10)
11017: stepName = "profile3.Dimensions.AddLength"
11018: dimension15 = profile3.Dimensions.AddLength(line11)
11019: stepName = "profile3.End"
11020: validation16 = profile3.[End](1)
11021: If CInt(validation16) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation16))
11022: stepName = "profile3.Visible"
11023: profile3.Visible = False
11024: stepName = "helpers.BodyVolume"
11025: volume17 = BodyVolume(doc)
11026: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
11027: array237 = TypedArray("Profile", New Object() {profile3})
11028: model = doc.Models.AddFiniteExtrudedProtrusion(1, array237, PlaneSide(plane1, 2, 2), 0.005)
11029: stepName = "helpers.CheckFeature"
11030: CheckFeature(doc, model, volume17, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
11031: stepName = "model.ExtrudedProtrusions.Item"
11032: feature18 = model.ExtrudedProtrusions.Item(1)
            Case "X01b"
11034: stepName = "helpers.BasePlane"
11035: plane1 = BasePlane(doc, "XY")
11036: stepName = "doc.ProfileSets.Add"
11037: ps2 = doc.ProfileSets.Add()
11038: stepName = "ps2.Profiles.Add"
11039: profile3 = ps2.Profiles.Add(plane1)
11040: stepName = "profile3.Lines2d.AddBy2Points"
11041: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1))
11042: stepName = "profile3.Lines2d.AddBy2Points"
11043: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1), Coordinate(profile3, 0.02, 0.01, 0.0, 0), Coordinate(profile3, 0.02, 0.01, 0.0, 1))
11044: stepName = "profile3.Lines2d.AddBy2Points"
11045: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.01, 0.0, 0), Coordinate(profile3, 0.02, 0.01, 0.0, 1), Coordinate(profile3, 0.0, 0.01, 0.0, 0), Coordinate(profile3, 0.0, 0.01, 0.0, 1))
11046: stepName = "profile3.Lines2d.AddBy2Points"
11047: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.01, 0.0, 0), Coordinate(profile3, 0.0, 0.01, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
11048: stepName = "profile3.Relations2d.AddKeypoint"
11049: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
11050: stepName = "profile3.Relations2d.AddKeypoint"
11051: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
11052: stepName = "profile3.Relations2d.AddKeypoint"
11053: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
11054: stepName = "profile3.Relations2d.AddKeypoint"
11055: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
11056: stepName = "profile3.Relations2d.AddFix"
11057: profile3.Relations2d.AddFix(line4)
11058: stepName = "profile3.Relations2d.AddFix"
11059: profile3.Relations2d.AddFix(line6)
11060: stepName = "profile3.Dimensions.Constraint"
11061: profile3.Dimensions.Constraint = False
11062: stepName = "profile3.Dimensions.AddLength"
11063: dimension8 = profile3.Dimensions.AddLength(line4)
11064: stepName = "profile3.Dimensions.AddLength"
11065: dimension9 = profile3.Dimensions.AddLength(line5)
11066: stepName = "profile3.Lines2d.AddBy2Points"
11067: line10 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1), Coordinate(profile3, 0.05, 0.0, 0.0, 0), Coordinate(profile3, 0.05, 0.0, 0.0, 1))
11068: stepName = "profile3.Lines2d.AddBy2Points"
11069: line11 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.05, 0.0, 0.0, 0), Coordinate(profile3, 0.05, 0.0, 0.0, 1), Coordinate(profile3, 0.05, 0.01, 0.0, 0), Coordinate(profile3, 0.05, 0.01, 0.0, 1))
11070: stepName = "profile3.Lines2d.AddBy2Points"
11071: line12 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.05, 0.01, 0.0, 0), Coordinate(profile3, 0.05, 0.01, 0.0, 1), Coordinate(profile3, 0.03, 0.01, 0.0, 0), Coordinate(profile3, 0.03, 0.01, 0.0, 1))
11072: stepName = "profile3.Lines2d.AddBy2Points"
11073: line13 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.01, 0.0, 0), Coordinate(profile3, 0.03, 0.01, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1))
11074: stepName = "profile3.Relations2d.AddKeypoint"
11075: profile3.Relations2d.AddKeypoint(line10, 1, line11, 0)
11076: stepName = "profile3.Relations2d.AddKeypoint"
11077: profile3.Relations2d.AddKeypoint(line11, 1, line12, 0)
11078: stepName = "profile3.Relations2d.AddKeypoint"
11079: profile3.Relations2d.AddKeypoint(line12, 1, line13, 0)
11080: stepName = "profile3.Relations2d.AddKeypoint"
11081: profile3.Relations2d.AddKeypoint(line13, 1, line10, 0)
11082: stepName = "profile3.Relations2d.AddFix"
11083: profile3.Relations2d.AddFix(line10)
11084: stepName = "profile3.Relations2d.AddFix"
11085: profile3.Relations2d.AddFix(line12)
11086: stepName = "profile3.Dimensions.Constraint"
11087: profile3.Dimensions.Constraint = False
11088: stepName = "profile3.Dimensions.AddLength"
11089: dimension14 = profile3.Dimensions.AddLength(line10)
11090: stepName = "profile3.Dimensions.AddLength"
11091: dimension15 = profile3.Dimensions.AddLength(line11)
11092: stepName = "profile3.End"
11093: validation16 = profile3.[End](1)
11094: If CInt(validation16) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation16))
11095: stepName = "profile3.Visible"
11096: profile3.Visible = False
11097: stepName = "helpers.BodyVolume"
11098: volume17 = BodyVolume(doc)
11099: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
11100: array238 = TypedArray("Profile", New Object() {profile3})
11101: model = doc.Models.AddFiniteExtrudedProtrusion(1, array238, PlaneSide(plane1, 2, 2), 0.005)
11102: stepName = "helpers.CheckFeature"
11103: CheckFeature(doc, model, volume17, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
11104: stepName = "model.ExtrudedProtrusions.Item"
11105: feature18 = model.ExtrudedProtrusions.Item(1)
            Case "X01c"
11107: stepName = "helpers.BasePlane"
11108: plane1 = BasePlane(doc, "XY")
11109: stepName = "doc.ProfileSets.Add"
11110: ps2 = doc.ProfileSets.Add()
11111: stepName = "ps2.Profiles.Add"
11112: profile3 = ps2.Profiles.Add(plane1)
11113: stepName = "profile3.Lines2d.AddBy2Points"
11114: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1), Coordinate(profile3, 0.05, 0.0, 0.0, 0), Coordinate(profile3, 0.05, 0.0, 0.0, 1))
11115: stepName = "profile3.Lines2d.AddBy2Points"
11116: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.05, 0.0, 0.0, 0), Coordinate(profile3, 0.05, 0.0, 0.0, 1), Coordinate(profile3, 0.05, 0.01, 0.0, 0), Coordinate(profile3, 0.05, 0.01, 0.0, 1))
11117: stepName = "profile3.Lines2d.AddBy2Points"
11118: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.05, 0.01, 0.0, 0), Coordinate(profile3, 0.05, 0.01, 0.0, 1), Coordinate(profile3, 0.03, 0.01, 0.0, 0), Coordinate(profile3, 0.03, 0.01, 0.0, 1))
11119: stepName = "profile3.Lines2d.AddBy2Points"
11120: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.01, 0.0, 0), Coordinate(profile3, 0.03, 0.01, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1))
11121: stepName = "profile3.Relations2d.AddKeypoint"
11122: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
11123: stepName = "profile3.Relations2d.AddKeypoint"
11124: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
11125: stepName = "profile3.Relations2d.AddKeypoint"
11126: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
11127: stepName = "profile3.Relations2d.AddKeypoint"
11128: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
11129: stepName = "profile3.Relations2d.AddFix"
11130: profile3.Relations2d.AddFix(line4)
11131: stepName = "profile3.Relations2d.AddFix"
11132: profile3.Relations2d.AddFix(line6)
11133: stepName = "profile3.End"
11134: validation8 = profile3.[End](1)
11135: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
11136: stepName = "profile3.Visible"
11137: profile3.Visible = False
11138: stepName = "helpers.BodyVolume"
11139: volume9 = BodyVolume(doc)
11140: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
11141: array239 = TypedArray("Profile", New Object() {profile3})
11142: model = doc.Models.AddFiniteExtrudedProtrusion(1, array239, PlaneSide(plane1, 2, 2), 0.005)
11143: stepName = "helpers.CheckFeature"
11144: CheckFeature(doc, model, volume9, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
11145: stepName = "model.ExtrudedProtrusions.Item"
11146: feature10 = model.ExtrudedProtrusions.Item(1)
            Case "X02a"
11148: stepName = "helpers.BasePlane"
11149: plane1 = BasePlane(doc, "XY")
11150: stepName = "doc.ProfileSets.Add"
11151: ps2 = doc.ProfileSets.Add()
11152: stepName = "ps2.Profiles.Add"
11153: profile3 = ps2.Profiles.Add(plane1)
11154: stepName = "profile3.Lines2d.AddBy2Points"
11155: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.02, -0.015, 0.0, 0), Coordinate(profile3, -0.02, -0.015, 0.0, 1), Coordinate(profile3, 0.02, -0.015, 0.0, 0), Coordinate(profile3, 0.02, -0.015, 0.0, 1))
11156: stepName = "profile3.Lines2d.AddBy2Points"
11157: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, -0.015, 0.0, 0), Coordinate(profile3, 0.02, -0.015, 0.0, 1), Coordinate(profile3, 0.02, 0.015, 0.0, 0), Coordinate(profile3, 0.02, 0.015, 0.0, 1))
11158: stepName = "profile3.Lines2d.AddBy2Points"
11159: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.015, 0.0, 0), Coordinate(profile3, 0.02, 0.015, 0.0, 1), Coordinate(profile3, -0.02, 0.015, 0.0, 0), Coordinate(profile3, -0.02, 0.015, 0.0, 1))
11160: stepName = "profile3.Lines2d.AddBy2Points"
11161: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.02, 0.015, 0.0, 0), Coordinate(profile3, -0.02, 0.015, 0.0, 1), Coordinate(profile3, -0.02, -0.015, 0.0, 0), Coordinate(profile3, -0.02, -0.015, 0.0, 1))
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
11180: stepName = "profile3.Circles2d.AddByCenterRadius"
11181: circle10 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), 0.005)
11182: stepName = "profile3.Relations2d.AddFix"
11183: profile3.Relations2d.AddFix(circle10)
11184: stepName = "profile3.Dimensions.Constraint"
11185: profile3.Dimensions.Constraint = False
11186: stepName = "profile3.Dimensions.AddCircularDiameter"
11187: dimension11 = profile3.Dimensions.AddCircularDiameter(circle10)
11188: stepName = "profile3.End"
11189: validation12 = profile3.[End](8193)
11190: If CInt(validation12) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation12))
11191: stepName = "profile3.Visible"
11192: profile3.Visible = False
11193: stepName = "helpers.BodyVolume"
11194: volume13 = BodyVolume(doc)
11195: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
11196: array240 = TypedArray("Profile", New Object() {profile3})
11197: model = doc.Models.AddFiniteExtrudedProtrusion(1, array240, PlaneSide(plane1, 2, 2), 0.005)
11198: stepName = "helpers.CheckFeature"
11199: CheckFeature(doc, model, volume13, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
11200: stepName = "model.ExtrudedProtrusions.Item"
11201: feature14 = model.ExtrudedProtrusions.Item(1)
            Case "X02b"
11203: stepName = "helpers.BasePlane"
11204: plane1 = BasePlane(doc, "XY")
11205: stepName = "doc.ProfileSets.Add"
11206: ps2 = doc.ProfileSets.Add()
11207: stepName = "ps2.Profiles.Add"
11208: profile3 = ps2.Profiles.Add(plane1)
11209: stepName = "profile3.Circles2d.AddByCenterRadius"
11210: circle4 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), 0.005)
11211: stepName = "profile3.Relations2d.AddFix"
11212: profile3.Relations2d.AddFix(circle4)
11213: stepName = "profile3.End"
11214: validation5 = profile3.[End](1)
11215: If CInt(validation5) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation5))
11216: stepName = "profile3.Visible"
11217: profile3.Visible = False
11218: stepName = "helpers.BodyVolume"
11219: volume6 = BodyVolume(doc)
11220: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
11221: array241 = TypedArray("Profile", New Object() {profile3})
11222: model = doc.Models.AddFiniteExtrudedProtrusion(1, array241, PlaneSide(plane1, 2, 2), 0.005)
11223: stepName = "helpers.CheckFeature"
11224: CheckFeature(doc, model, volume6, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
11225: stepName = "model.ExtrudedProtrusions.Item"
11226: feature7 = model.ExtrudedProtrusions.Item(1)
            Case "X02c"
11228: stepName = "helpers.BasePlane"
11229: plane1 = BasePlane(doc, "XY")
11230: stepName = "doc.ProfileSets.Add"
11231: ps2 = doc.ProfileSets.Add()
11232: stepName = "ps2.Profiles.Add"
11233: profile3 = ps2.Profiles.Add(plane1)
11234: stepName = "profile3.Lines2d.AddBy2Points"
11235: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.02, -0.015, 0.0, 0), Coordinate(profile3, -0.02, -0.015, 0.0, 1), Coordinate(profile3, 0.02, -0.015, 0.0, 0), Coordinate(profile3, 0.02, -0.015, 0.0, 1))
11236: stepName = "profile3.Lines2d.AddBy2Points"
11237: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, -0.015, 0.0, 0), Coordinate(profile3, 0.02, -0.015, 0.0, 1), Coordinate(profile3, 0.02, 0.015, 0.0, 0), Coordinate(profile3, 0.02, 0.015, 0.0, 1))
11238: stepName = "profile3.Lines2d.AddBy2Points"
11239: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.015, 0.0, 0), Coordinate(profile3, 0.02, 0.015, 0.0, 1), Coordinate(profile3, -0.02, 0.015, 0.0, 0), Coordinate(profile3, -0.02, 0.015, 0.0, 1))
11240: stepName = "profile3.Lines2d.AddBy2Points"
11241: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.02, 0.015, 0.0, 0), Coordinate(profile3, -0.02, 0.015, 0.0, 1), Coordinate(profile3, -0.02, -0.015, 0.0, 0), Coordinate(profile3, -0.02, -0.015, 0.0, 1))
11242: stepName = "profile3.Relations2d.AddKeypoint"
11243: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
11244: stepName = "profile3.Relations2d.AddKeypoint"
11245: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
11246: stepName = "profile3.Relations2d.AddKeypoint"
11247: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
11248: stepName = "profile3.Relations2d.AddKeypoint"
11249: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
11250: stepName = "profile3.Relations2d.AddFix"
11251: profile3.Relations2d.AddFix(line4)
11252: stepName = "profile3.Relations2d.AddFix"
11253: profile3.Relations2d.AddFix(line6)
11254: stepName = "profile3.End"
11255: validation8 = profile3.[End](1)
11256: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
11257: stepName = "profile3.Visible"
11258: profile3.Visible = False
11259: stepName = "helpers.BodyVolume"
11260: volume9 = BodyVolume(doc)
11261: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
11262: array242 = TypedArray("Profile", New Object() {profile3})
11263: model = doc.Models.AddFiniteExtrudedProtrusion(1, array242, PlaneSide(plane1, 2, 2), 0.005)
11264: stepName = "helpers.CheckFeature"
11265: CheckFeature(doc, model, volume9, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
11266: stepName = "model.ExtrudedProtrusions.Item"
11267: feature10 = model.ExtrudedProtrusions.Item(1)
            Case "X03a"
11269: stepName = "helpers.BasePlane"
11270: plane1 = BasePlane(doc, "XY")
11271: stepName = "doc.ProfileSets.Add"
11272: ps2 = doc.ProfileSets.Add()
11273: stepName = "ps2.Profiles.Add"
11274: profile3 = ps2.Profiles.Add(plane1)
11275: stepName = "profile3.Lines2d.AddBy2Points"
11276: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.01, 0.0, 0), Coordinate(profile3, 0.02, 0.01, 0.0, 1), Coordinate(profile3, 0.03, 0.01, 0.0, 0), Coordinate(profile3, 0.03, 0.01, 0.0, 1))
11277: stepName = "profile3.Lines2d.AddBy2Points"
11278: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.01, 0.0, 0), Coordinate(profile3, 0.03, 0.01, 0.0, 1), Coordinate(profile3, 0.03, 0.02, 0.0, 0), Coordinate(profile3, 0.03, 0.02, 0.0, 1))
11279: stepName = "profile3.Lines2d.AddBy2Points"
11280: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.02, 0.0, 0), Coordinate(profile3, 0.03, 0.02, 0.0, 1), Coordinate(profile3, 0.02, 0.02, 0.0, 0), Coordinate(profile3, 0.02, 0.02, 0.0, 1))
11281: stepName = "profile3.Lines2d.AddBy2Points"
11282: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.02, 0.0, 0), Coordinate(profile3, 0.02, 0.02, 0.0, 1), Coordinate(profile3, 0.02, 0.01, 0.0, 0), Coordinate(profile3, 0.02, 0.01, 0.0, 1))
11283: stepName = "profile3.Relations2d.AddKeypoint"
11284: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
11285: stepName = "profile3.Relations2d.AddKeypoint"
11286: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
11287: stepName = "profile3.Relations2d.AddKeypoint"
11288: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
11289: stepName = "profile3.Relations2d.AddKeypoint"
11290: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
11291: stepName = "profile3.Relations2d.AddFix"
11292: profile3.Relations2d.AddFix(line4)
11293: stepName = "profile3.Relations2d.AddFix"
11294: profile3.Relations2d.AddFix(line6)
11295: stepName = "profile3.End"
11296: validation8 = profile3.[End](1)
11297: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
11298: stepName = "profile3.Visible"
11299: profile3.Visible = False
11300: stepName = "helpers.BodyVolume"
11301: volume9 = BodyVolume(doc)
11302: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
11303: array243 = TypedArray("Profile", New Object() {profile3})
11304: model = doc.Models.AddFiniteExtrudedProtrusion(1, array243, PlaneSide(plane1, 2, 2), 0.005)
11305: stepName = "helpers.CheckFeature"
11306: CheckFeature(doc, model, volume9, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
11307: stepName = "model.ExtrudedProtrusions.Item"
11308: feature10 = model.ExtrudedProtrusions.Item(1)
            Case "X03b"
11310: stepName = "helpers.BasePlane"
11311: plane1 = BasePlane(doc, "XY")
11312: stepName = "doc.ProfileSets.Add"
11313: ps2 = doc.ProfileSets.Add()
11314: stepName = "ps2.Profiles.Add"
11315: profile3 = ps2.Profiles.Add(plane1)
11316: stepName = "profile3.Lines2d.AddBy2Points"
11317: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.02, 0.0, 0), Coordinate(profile3, 0.0, 0.02, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
11318: stepName = "profile3.Lines2d.AddBy2Points"
11319: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1))
11320: stepName = "profile3.Lines2d.AddBy2Points"
11321: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.02, 0.0, 0), Coordinate(profile3, 0.03, 0.02, 0.0, 1))
11322: stepName = "profile3.Lines2d.AddBy2Points"
11323: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.02, 0.0, 0), Coordinate(profile3, 0.03, 0.02, 0.0, 1), Coordinate(profile3, 0.0, 0.02, 0.0, 0), Coordinate(profile3, 0.0, 0.02, 0.0, 1))
11324: stepName = "profile3.Relations2d.AddKeypoint"
11325: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
11326: stepName = "profile3.Relations2d.AddKeypoint"
11327: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
11328: stepName = "profile3.Relations2d.AddKeypoint"
11329: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
11330: stepName = "profile3.Relations2d.AddKeypoint"
11331: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
11332: stepName = "profile3.Relations2d.AddFix"
11333: profile3.Relations2d.AddFix(line4)
11334: stepName = "profile3.Relations2d.AddFix"
11335: profile3.Relations2d.AddFix(line6)
11336: stepName = "profile3.End"
11337: validation8 = profile3.[End](1)
11338: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
11339: stepName = "profile3.Visible"
11340: profile3.Visible = False
11341: stepName = "helpers.BodyVolume"
11342: volume9 = BodyVolume(doc)
11343: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
11344: array244 = TypedArray("Profile", New Object() {profile3})
11345: model = doc.Models.AddFiniteExtrudedProtrusion(1, array244, PlaneSide(plane1, 2, 2), 0.005)
11346: stepName = "helpers.CheckFeature"
11347: CheckFeature(doc, model, volume9, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
11348: stepName = "model.ExtrudedProtrusions.Item"
11349: feature10 = model.ExtrudedProtrusions.Item(1)
            Case "X03c"
11351: stepName = "helpers.BasePlane"
11352: plane1 = BasePlane(doc, "XY")
11353: stepName = "doc.ProfileSets.Add"
11354: ps2 = doc.ProfileSets.Add()
11355: stepName = "ps2.Profiles.Add"
11356: profile3 = ps2.Profiles.Add(plane1)
11357: stepName = "profile3.Lines2d.AddBy2Points"
11358: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.02, 0.0, 0), Coordinate(profile3, 0.02, 0.02, 0.0, 1), Coordinate(profile3, 0.0, 0.02, 0.0, 0), Coordinate(profile3, 0.0, 0.02, 0.0, 1))
11359: stepName = "profile3.Lines2d.AddBy2Points"
11360: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.02, 0.0, 0), Coordinate(profile3, 0.0, 0.02, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
11361: stepName = "profile3.Lines2d.AddBy2Points"
11362: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1))
11363: stepName = "profile3.Lines2d.AddBy2Points"
11364: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.01, 0.0, 0), Coordinate(profile3, 0.03, 0.01, 0.0, 1))
11365: stepName = "profile3.Lines2d.AddBy2Points"
11366: line8 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.01, 0.0, 0), Coordinate(profile3, 0.03, 0.01, 0.0, 1), Coordinate(profile3, 0.05, 0.01, 0.0, 0), Coordinate(profile3, 0.05, 0.01, 0.0, 1))
11367: stepName = "profile3.Lines2d.AddBy2Points"
11368: line9 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.05, 0.01, 0.0, 0), Coordinate(profile3, 0.05, 0.01, 0.0, 1), Coordinate(profile3, 0.05, 0.03, 0.0, 0), Coordinate(profile3, 0.05, 0.03, 0.0, 1))
11369: stepName = "profile3.Lines2d.AddBy2Points"
11370: line10 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.05, 0.03, 0.0, 0), Coordinate(profile3, 0.05, 0.03, 0.0, 1), Coordinate(profile3, 0.02, 0.03, 0.0, 0), Coordinate(profile3, 0.02, 0.03, 0.0, 1))
11371: stepName = "profile3.Lines2d.AddBy2Points"
11372: line11 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.03, 0.0, 0), Coordinate(profile3, 0.02, 0.03, 0.0, 1), Coordinate(profile3, 0.02, 0.02, 0.0, 0), Coordinate(profile3, 0.02, 0.02, 0.0, 1))
11373: stepName = "profile3.Relations2d.AddKeypoint"
11374: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
11375: stepName = "profile3.Relations2d.AddKeypoint"
11376: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
11377: stepName = "profile3.Relations2d.AddKeypoint"
11378: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
11379: stepName = "profile3.Relations2d.AddKeypoint"
11380: profile3.Relations2d.AddKeypoint(line7, 1, line8, 0)
11381: stepName = "profile3.Relations2d.AddKeypoint"
11382: profile3.Relations2d.AddKeypoint(line8, 1, line9, 0)
11383: stepName = "profile3.Relations2d.AddKeypoint"
11384: profile3.Relations2d.AddKeypoint(line9, 1, line10, 0)
11385: stepName = "profile3.Relations2d.AddKeypoint"
11386: profile3.Relations2d.AddKeypoint(line10, 1, line11, 0)
11387: stepName = "profile3.Relations2d.AddKeypoint"
11388: profile3.Relations2d.AddKeypoint(line11, 1, line4, 0)
11389: stepName = "profile3.Relations2d.AddFix"
11390: profile3.Relations2d.AddFix(line4)
11391: stepName = "profile3.Relations2d.AddFix"
11392: profile3.Relations2d.AddFix(line6)
11393: stepName = "profile3.Relations2d.AddFix"
11394: profile3.Relations2d.AddFix(line8)
11395: stepName = "profile3.Relations2d.AddFix"
11396: profile3.Relations2d.AddFix(line10)
11397: stepName = "profile3.End"
11398: validation12 = profile3.[End](1)
11399: If CInt(validation12) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation12))
11400: stepName = "profile3.Visible"
11401: profile3.Visible = False
11402: stepName = "helpers.BodyVolume"
11403: volume13 = BodyVolume(doc)
11404: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
11405: array245 = TypedArray("Profile", New Object() {profile3})
11406: model = doc.Models.AddFiniteExtrudedProtrusion(1, array245, PlaneSide(plane1, 2, 2), 0.005)
11407: stepName = "helpers.CheckFeature"
11408: CheckFeature(doc, model, volume13, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
11409: stepName = "model.ExtrudedProtrusions.Item"
11410: feature14 = model.ExtrudedProtrusions.Item(1)
            Case "X04a"
11412: stepName = "helpers.BasePlane"
11413: plane1 = BasePlane(doc, "XY")
11414: stepName = "doc.ProfileSets.Add"
11415: ps2 = doc.ProfileSets.Add()
11416: stepName = "ps2.Profiles.Add"
11417: profile3 = ps2.Profiles.Add(plane1)
11418: stepName = "profile3.Lines2d.AddBy2Points"
11419: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
11420: stepName = "profile3.Lines2d.AddBy2Points"
11421: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
11422: stepName = "profile3.Lines2d.AddBy2Points"
11423: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
11424: stepName = "profile3.Lines2d.AddBy2Points"
11425: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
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
11438: stepName = "profile3.Dimensions.Constraint"
11439: profile3.Dimensions.Constraint = False
11440: stepName = "profile3.Dimensions.AddLength"
11441: dimension8 = profile3.Dimensions.AddLength(line4)
11442: stepName = "profile3.Dimensions.AddLength"
11443: dimension9 = profile3.Dimensions.AddLength(line5)
11444: stepName = "profile3.End"
11445: validation10 = profile3.[End](12)
11446: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
11447: stepName = "profile3.Visible"
11448: profile3.Visible = False
11449: stepName = "helpers.BodyVolume"
11450: volume11 = BodyVolume(doc)
11451: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
11452: array246 = TypedArray("Profile", New Object() {profile3})
11453: model = doc.Models.AddFiniteExtrudedProtrusion(1, array246, PlaneSide(plane1, 2, 2), 0.01)
11454: stepName = "helpers.CheckFeature"
11455: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
11456: stepName = "model.ExtrudedProtrusions.Item"
11457: feature12 = model.ExtrudedProtrusions.Item(1)
11458: stepName = "helpers.FaceAt"
11459: face13 = FaceAt(model, 0.0, 0.0, 0.01, 0, 0, 1)
11460: stepName = "doc.RefPlanes.AddParallelByDistance"
11461: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
11462: stepName = "doc.ProfileSets.Add"
11463: ps15 = doc.ProfileSets.Add()
11464: stepName = "ps15.Profiles.Add"
11465: profile16 = ps15.Profiles.Add(plane14)
11466: stepName = "profile16.Lines2d.AddBy2Points"
11467: line17 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, -0.005, 0.015, 0.01, 0), Coordinate(profile16, -0.005, 0.015, 0.01, 1), Coordinate(profile16, -0.005, 0.005, 0.01, 0), Coordinate(profile16, -0.005, 0.005, 0.01, 1))
11468: stepName = "profile16.Dimensions.Constraint"
11469: profile16.Dimensions.Constraint = False
11470: stepName = "profile16.Dimensions.AddLength"
11471: dimension18 = profile16.Dimensions.AddLength(line17)
11472: stepName = "profile16.Lines2d.AddBy2Points"
11473: line19 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, -0.005, 0.005, 0.01, 0), Coordinate(profile16, -0.005, 0.005, 0.01, 1), Coordinate(profile16, 0.005, 0.005, 0.01, 0), Coordinate(profile16, 0.005, 0.005, 0.01, 1))
11474: stepName = "profile16.Dimensions.Constraint"
11475: profile16.Dimensions.Constraint = False
11476: stepName = "profile16.Dimensions.AddLength"
11477: dimension20 = profile16.Dimensions.AddLength(line19)
11478: stepName = "profile16.Lines2d.AddBy2Points"
11479: line21 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, 0.005, 0.005, 0.01, 0), Coordinate(profile16, 0.005, 0.005, 0.01, 1), Coordinate(profile16, 0.005, 0.015, 0.01, 0), Coordinate(profile16, 0.005, 0.015, 0.01, 1))
11480: stepName = "profile16.Dimensions.Constraint"
11481: profile16.Dimensions.Constraint = False
11482: stepName = "profile16.Dimensions.AddLength"
11483: dimension22 = profile16.Dimensions.AddLength(line21)
11484: stepName = "profile16.Relations2d.AddKeypoint"
11485: profile16.Relations2d.AddKeypoint(line17, 1, line19, 0)
11486: stepName = "profile16.Relations2d.AddKeypoint"
11487: profile16.Relations2d.AddKeypoint(line19, 1, line21, 0)
11488: stepName = "profile16.Relations2d.AddFix"
11489: profile16.Relations2d.AddFix(line17)
11490: stepName = "helpers.EdgeAt"
11491: edge23 = EdgeAt(model, 0.0, 0.015, 0.01, 0)
11492: stepName = "profile16.ProjectEdge"
11493: profile16.ProjectEdge(edge23)
11494: stepName = "profile16.End"
11495: validation24 = profile16.[End](1)
11496: stepName = "profile16.Visible"
11497: profile16.Visible = False
11498: stepName = "helpers.BodyVolume"
11499: volume26 = BodyVolume(doc)
11500: stepName = "model.ExtrudedProtrusions.AddFinite"
11501: feature25 = model.ExtrudedProtrusions.AddFinite(profile16, 1, PlaneSide(plane14, 2, 2), 0.005)
11502: stepName = "helpers.CheckFeature"
11503: CheckFeature(doc, feature25, volume26, "add", "model.ExtrudedProtrusions.AddFinite", False)
            Case "X04b"
11505: stepName = "helpers.BasePlane"
11506: plane1 = BasePlane(doc, "XY")
11507: stepName = "doc.ProfileSets.Add"
11508: ps2 = doc.ProfileSets.Add()
11509: stepName = "ps2.Profiles.Add"
11510: profile3 = ps2.Profiles.Add(plane1)
11511: stepName = "profile3.Lines2d.AddBy2Points"
11512: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
11513: stepName = "profile3.Lines2d.AddBy2Points"
11514: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
11515: stepName = "profile3.Lines2d.AddBy2Points"
11516: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
11517: stepName = "profile3.Lines2d.AddBy2Points"
11518: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
11519: stepName = "profile3.Relations2d.AddKeypoint"
11520: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
11521: stepName = "profile3.Relations2d.AddKeypoint"
11522: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
11523: stepName = "profile3.Relations2d.AddKeypoint"
11524: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
11525: stepName = "profile3.Relations2d.AddKeypoint"
11526: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
11527: stepName = "profile3.Relations2d.AddFix"
11528: profile3.Relations2d.AddFix(line4)
11529: stepName = "profile3.Relations2d.AddFix"
11530: profile3.Relations2d.AddFix(line6)
11531: stepName = "profile3.Dimensions.Constraint"
11532: profile3.Dimensions.Constraint = False
11533: stepName = "profile3.Dimensions.AddLength"
11534: dimension8 = profile3.Dimensions.AddLength(line4)
11535: stepName = "profile3.Dimensions.AddLength"
11536: dimension9 = profile3.Dimensions.AddLength(line5)
11537: stepName = "profile3.End"
11538: validation10 = profile3.[End](12)
11539: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
11540: stepName = "profile3.Visible"
11541: profile3.Visible = False
11542: stepName = "helpers.BodyVolume"
11543: volume11 = BodyVolume(doc)
11544: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
11545: array247 = TypedArray("Profile", New Object() {profile3})
11546: model = doc.Models.AddFiniteExtrudedProtrusion(1, array247, PlaneSide(plane1, 2, 2), 0.01)
11547: stepName = "helpers.CheckFeature"
11548: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
11549: stepName = "model.ExtrudedProtrusions.Item"
11550: feature12 = model.ExtrudedProtrusions.Item(1)
11551: stepName = "helpers.FaceAt"
11552: face13 = FaceAt(model, 0.0, 0.0, 0.01, 0, 0, 1)
11553: stepName = "doc.RefPlanes.AddParallelByDistance"
11554: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
11555: stepName = "doc.ProfileSets.Add"
11556: ps15 = doc.ProfileSets.Add()
11557: stepName = "ps15.Profiles.Add"
11558: profile16 = ps15.Profiles.Add(plane14)
11559: stepName = "profile16.Lines2d.AddBy2Points"
11560: line17 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, -0.005, 0.015, 0.01, 0), Coordinate(profile16, -0.005, 0.015, 0.01, 1), Coordinate(profile16, -0.005, 0.005, 0.01, 0), Coordinate(profile16, -0.005, 0.005, 0.01, 1))
11561: stepName = "profile16.Dimensions.Constraint"
11562: profile16.Dimensions.Constraint = False
11563: stepName = "profile16.Dimensions.AddLength"
11564: dimension18 = profile16.Dimensions.AddLength(line17)
11565: stepName = "profile16.Lines2d.AddBy2Points"
11566: line19 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, -0.005, 0.005, 0.01, 0), Coordinate(profile16, -0.005, 0.005, 0.01, 1), Coordinate(profile16, 0.005, 0.005, 0.01, 0), Coordinate(profile16, 0.005, 0.005, 0.01, 1))
11567: stepName = "profile16.Dimensions.Constraint"
11568: profile16.Dimensions.Constraint = False
11569: stepName = "profile16.Dimensions.AddLength"
11570: dimension20 = profile16.Dimensions.AddLength(line19)
11571: stepName = "profile16.Lines2d.AddBy2Points"
11572: line21 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, 0.005, 0.005, 0.01, 0), Coordinate(profile16, 0.005, 0.005, 0.01, 1), Coordinate(profile16, 0.005, 0.015, 0.01, 0), Coordinate(profile16, 0.005, 0.015, 0.01, 1))
11573: stepName = "profile16.Dimensions.Constraint"
11574: profile16.Dimensions.Constraint = False
11575: stepName = "profile16.Dimensions.AddLength"
11576: dimension22 = profile16.Dimensions.AddLength(line21)
11577: stepName = "profile16.Relations2d.AddKeypoint"
11578: profile16.Relations2d.AddKeypoint(line17, 1, line19, 0)
11579: stepName = "profile16.Relations2d.AddKeypoint"
11580: profile16.Relations2d.AddKeypoint(line19, 1, line21, 0)
11581: stepName = "profile16.Relations2d.AddFix"
11582: profile16.Relations2d.AddFix(line17)
11583: stepName = "helpers.EdgeAt"
11584: edge23 = EdgeAt(model, 0.0, 0.015, 0.01, 0)
11585: stepName = "profile16.ProjectEdge"
11586: profile16.ProjectEdge(edge23)
11587: stepName = "profile16.End"
11588: validation24 = profile16.[End](1)
11589: stepName = "profile16.Visible"
11590: profile16.Visible = False
11591: stepName = "helpers.BodyVolume"
11592: volume26 = BodyVolume(doc)
11593: stepName = "model.ExtrudedCutouts.AddFinite"
11594: feature25 = model.ExtrudedCutouts.AddFinite(profile16, 1, PlaneSide(plane14, 2, 1), 0.003)
11595: stepName = "helpers.CheckFeature"
11596: CheckFeature(doc, feature25, volume26, "change", "model.ExtrudedCutouts.AddFinite", False)
            Case "X05a"
11598: stepName = "helpers.BasePlane"
11599: plane1 = BasePlane(doc, "XY")
11600: stepName = "doc.ProfileSets.Add"
11601: ps2 = doc.ProfileSets.Add()
11602: stepName = "ps2.Profiles.Add"
11603: profile3 = ps2.Profiles.Add(plane1)
11604: stepName = "profile3.Lines2d.AddBy2Points"
11605: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1))
11606: stepName = "profile3.Lines2d.AddBy2Points"
11607: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1), Coordinate(profile3, 0.02, 0.02, 0.0, 0), Coordinate(profile3, 0.02, 0.02, 0.0, 1))
11608: stepName = "profile3.Lines2d.AddBy2Points"
11609: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.02, 0.0, 0), Coordinate(profile3, 0.02, 0.02, 0.0, 1), Coordinate(profile3, 0.0, 0.02, 0.0, 0), Coordinate(profile3, 0.0, 0.02, 0.0, 1))
11610: stepName = "profile3.Lines2d.AddBy2Points"
11611: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.02, 0.0, 0), Coordinate(profile3, 0.0, 0.02, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
11612: stepName = "profile3.Relations2d.AddKeypoint"
11613: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
11614: stepName = "profile3.Relations2d.AddKeypoint"
11615: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
11616: stepName = "profile3.Relations2d.AddKeypoint"
11617: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
11618: stepName = "profile3.Relations2d.AddKeypoint"
11619: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
11620: stepName = "profile3.Relations2d.AddFix"
11621: profile3.Relations2d.AddFix(line4)
11622: stepName = "profile3.Relations2d.AddFix"
11623: profile3.Relations2d.AddFix(line6)
11624: stepName = "profile3.End"
11625: validation8 = profile3.[End](1)
11626: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
11627: stepName = "profile3.Visible"
11628: profile3.Visible = False
11629: stepName = "helpers.BodyVolume"
11630: volume9 = BodyVolume(doc)
11631: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
11632: array248 = TypedArray("Profile", New Object() {profile3})
11633: model = doc.Models.AddFiniteExtrudedProtrusion(1, array248, PlaneSide(plane1, 2, 2), 0.005)
11634: stepName = "helpers.CheckFeature"
11635: CheckFeature(doc, model, volume9, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
11636: stepName = "model.ExtrudedProtrusions.Item"
11637: feature10 = model.ExtrudedProtrusions.Item(1)
11638: stepName = "helpers.BasePlane"
11639: plane11 = BasePlane(doc, "XY")
11640: stepName = "doc.ProfileSets.Add"
11641: ps12 = doc.ProfileSets.Add()
11642: stepName = "ps12.Profiles.Add"
11643: profile13 = ps12.Profiles.Add(plane11)
11644: stepName = "profile13.Lines2d.AddBy2Points"
11645: line14 = profile13.Lines2d.AddBy2Points(Coordinate(profile13, 0.03, 0.0, 0.0, 0), Coordinate(profile13, 0.03, 0.0, 0.0, 1), Coordinate(profile13, 0.05, 0.0, 0.0, 0), Coordinate(profile13, 0.05, 0.0, 0.0, 1))
11646: stepName = "profile13.Lines2d.AddBy2Points"
11647: line15 = profile13.Lines2d.AddBy2Points(Coordinate(profile13, 0.05, 0.0, 0.0, 0), Coordinate(profile13, 0.05, 0.0, 0.0, 1), Coordinate(profile13, 0.05, 0.02, 0.0, 0), Coordinate(profile13, 0.05, 0.02, 0.0, 1))
11648: stepName = "profile13.Lines2d.AddBy2Points"
11649: line16 = profile13.Lines2d.AddBy2Points(Coordinate(profile13, 0.05, 0.02, 0.0, 0), Coordinate(profile13, 0.05, 0.02, 0.0, 1), Coordinate(profile13, 0.03, 0.02, 0.0, 0), Coordinate(profile13, 0.03, 0.02, 0.0, 1))
11650: stepName = "profile13.Lines2d.AddBy2Points"
11651: line17 = profile13.Lines2d.AddBy2Points(Coordinate(profile13, 0.03, 0.02, 0.0, 0), Coordinate(profile13, 0.03, 0.02, 0.0, 1), Coordinate(profile13, 0.03, 0.0, 0.0, 0), Coordinate(profile13, 0.03, 0.0, 0.0, 1))
11652: stepName = "profile13.Relations2d.AddKeypoint"
11653: profile13.Relations2d.AddKeypoint(line14, 1, line15, 0)
11654: stepName = "profile13.Relations2d.AddKeypoint"
11655: profile13.Relations2d.AddKeypoint(line15, 1, line16, 0)
11656: stepName = "profile13.Relations2d.AddKeypoint"
11657: profile13.Relations2d.AddKeypoint(line16, 1, line17, 0)
11658: stepName = "profile13.Relations2d.AddKeypoint"
11659: profile13.Relations2d.AddKeypoint(line17, 1, line14, 0)
11660: stepName = "profile13.Relations2d.AddFix"
11661: profile13.Relations2d.AddFix(line14)
11662: stepName = "profile13.Relations2d.AddFix"
11663: profile13.Relations2d.AddFix(line16)
11664: stepName = "profile13.End"
11665: validation18 = profile13.[End](1)
11666: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
11667: stepName = "profile13.Visible"
11668: profile13.Visible = False
11669: stepName = "helpers.BodyVolume"
11670: volume20 = BodyVolume(doc)
11671: stepName = "model.ExtrudedProtrusions.AddFinite"
11672: feature19 = model.ExtrudedProtrusions.AddFinite(profile13, 1, PlaneSide(plane11, 2, 2), 0.01)
11673: stepName = "helpers.CheckFeature"
11674: CheckFeature(doc, feature19, volume20, "add", "model.ExtrudedProtrusions.AddFinite", False)
            Case "X05b"
11676: stepName = "helpers.BasePlane"
11677: plane1 = BasePlane(doc, "XY")
11678: stepName = "doc.ProfileSets.Add"
11679: ps2 = doc.ProfileSets.Add()
11680: stepName = "ps2.Profiles.Add"
11681: profile3 = ps2.Profiles.Add(plane1)
11682: stepName = "profile3.Lines2d.AddBy2Points"
11683: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1))
11684: stepName = "profile3.Lines2d.AddBy2Points"
11685: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1), Coordinate(profile3, 0.02, 0.02, 0.0, 0), Coordinate(profile3, 0.02, 0.02, 0.0, 1))
11686: stepName = "profile3.Lines2d.AddBy2Points"
11687: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.02, 0.0, 0), Coordinate(profile3, 0.02, 0.02, 0.0, 1), Coordinate(profile3, 0.0, 0.02, 0.0, 0), Coordinate(profile3, 0.0, 0.02, 0.0, 1))
11688: stepName = "profile3.Lines2d.AddBy2Points"
11689: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.02, 0.0, 0), Coordinate(profile3, 0.0, 0.02, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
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
11710: array249 = TypedArray("Profile", New Object() {profile3})
11711: model = doc.Models.AddFiniteExtrudedProtrusion(1, array249, PlaneSide(plane1, 2, 2), 0.005)
11712: stepName = "helpers.CheckFeature"
11713: CheckFeature(doc, model, volume9, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
11714: stepName = "model.ExtrudedProtrusions.Item"
11715: feature10 = model.ExtrudedProtrusions.Item(1)
11716: stepName = "helpers.BasePlane"
11717: plane11 = BasePlane(doc, "XY")
11718: stepName = "doc.ProfileSets.Add"
11719: ps12 = doc.ProfileSets.Add()
11720: stepName = "ps12.Profiles.Add"
11721: profile13 = ps12.Profiles.Add(plane11)
11722: stepName = "profile13.Lines2d.AddBy2Points"
11723: line14 = profile13.Lines2d.AddBy2Points(Coordinate(profile13, 0.03, 0.0, 0.0, 0), Coordinate(profile13, 0.03, 0.0, 0.0, 1), Coordinate(profile13, 0.05, 0.0, 0.0, 0), Coordinate(profile13, 0.05, 0.0, 0.0, 1))
11724: stepName = "profile13.Lines2d.AddBy2Points"
11725: line15 = profile13.Lines2d.AddBy2Points(Coordinate(profile13, 0.05, 0.0, 0.0, 0), Coordinate(profile13, 0.05, 0.0, 0.0, 1), Coordinate(profile13, 0.05, 0.02, 0.0, 0), Coordinate(profile13, 0.05, 0.02, 0.0, 1))
11726: stepName = "profile13.Lines2d.AddBy2Points"
11727: line16 = profile13.Lines2d.AddBy2Points(Coordinate(profile13, 0.05, 0.02, 0.0, 0), Coordinate(profile13, 0.05, 0.02, 0.0, 1), Coordinate(profile13, 0.03, 0.02, 0.0, 0), Coordinate(profile13, 0.03, 0.02, 0.0, 1))
11728: stepName = "profile13.Lines2d.AddBy2Points"
11729: line17 = profile13.Lines2d.AddBy2Points(Coordinate(profile13, 0.03, 0.02, 0.0, 0), Coordinate(profile13, 0.03, 0.02, 0.0, 1), Coordinate(profile13, 0.03, 0.0, 0.0, 0), Coordinate(profile13, 0.03, 0.0, 0.0, 1))
11730: stepName = "profile13.Relations2d.AddKeypoint"
11731: profile13.Relations2d.AddKeypoint(line14, 1, line15, 0)
11732: stepName = "profile13.Relations2d.AddKeypoint"
11733: profile13.Relations2d.AddKeypoint(line15, 1, line16, 0)
11734: stepName = "profile13.Relations2d.AddKeypoint"
11735: profile13.Relations2d.AddKeypoint(line16, 1, line17, 0)
11736: stepName = "profile13.Relations2d.AddKeypoint"
11737: profile13.Relations2d.AddKeypoint(line17, 1, line14, 0)
11738: stepName = "profile13.Relations2d.AddFix"
11739: profile13.Relations2d.AddFix(line14)
11740: stepName = "profile13.Relations2d.AddFix"
11741: profile13.Relations2d.AddFix(line16)
11742: stepName = "profile13.End"
11743: validation18 = profile13.[End](1)
11744: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
11745: stepName = "profile13.Visible"
11746: profile13.Visible = False
11747: stepName = "helpers.BodyVolume"
11748: volume20 = BodyVolume(doc)
11749: stepName = "model.ExtrudedProtrusions.AddFinite"
11750: feature19 = model.ExtrudedProtrusions.AddFinite(profile13, 1, PlaneSide(plane11, 2, 2), 0.015)
11751: stepName = "helpers.CheckFeature"
11752: CheckFeature(doc, feature19, volume20, "add", "model.ExtrudedProtrusions.AddFinite", False)
            Case "X06a"
11754: stepName = "helpers.BasePlane"
11755: plane1 = BasePlane(doc, "XY")
11756: stepName = "doc.ProfileSets.Add"
11757: ps2 = doc.ProfileSets.Add()
11758: stepName = "ps2.Profiles.Add"
11759: profile3 = ps2.Profiles.Add(plane1)
11760: stepName = "profile3.Lines2d.AddBy2Points"
11761: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.0, 0.0, 0), Coordinate(profile3, -0.01, 0.0, 0.0, 1), Coordinate(profile3, 0.01, 0.0, 0.0, 0), Coordinate(profile3, 0.01, 0.0, 0.0, 1))
11762: stepName = "profile3.Dimensions.Constraint"
11763: profile3.Dimensions.Constraint = False
11764: stepName = "profile3.Dimensions.AddLength"
11765: dimension5 = profile3.Dimensions.AddLength(line4)
11766: stepName = "profile3.Arcs2d.AddByCenterStartEnd"
11767: arc6 = profile3.Arcs2d.AddByCenterStartEnd(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.01, 0.0, 0.0, 0), Coordinate(profile3, 0.01, 0.0, 0.0, 1), Coordinate(profile3, -0.01, 0.0, 0.0, 0), Coordinate(profile3, -0.01, 0.0, 0.0, 1))
11768: stepName = "profile3.Dimensions.Constraint"
11769: profile3.Dimensions.Constraint = False
11770: stepName = "profile3.Dimensions.AddCircularDiameter"
11771: dimension7 = profile3.Dimensions.AddCircularDiameter(arc6)
11772: stepName = "profile3.Relations2d.AddKeypoint"
11773: profile3.Relations2d.AddKeypoint(line4, 1, arc6, 1)
11774: stepName = "profile3.Relations2d.AddFix"
11775: profile3.Relations2d.AddFix(line4)
11776: stepName = "profile3.End"
11777: validation8 = profile3.[End](12)
11778: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
11779: stepName = "profile3.Visible"
11780: profile3.Visible = False
11781: stepName = "helpers.BodyVolume"
11782: volume9 = BodyVolume(doc)
11783: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
11784: array250 = TypedArray("Profile", New Object() {profile3})
11785: model = doc.Models.AddFiniteExtrudedProtrusion(1, array250, PlaneSide(plane1, 2, 2), 0.005)
11786: stepName = "helpers.CheckFeature"
11787: CheckFeature(doc, model, volume9, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
11788: stepName = "model.ExtrudedProtrusions.Item"
11789: feature10 = model.ExtrudedProtrusions.Item(1)
            Case "X06b"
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
11804: arc6 = profile3.Arcs2d.AddByCenterStartEnd(Coordinate(profile3, -0.0, -0.0, 0.0, 0), Coordinate(profile3, -0.0, -0.0, 0.0, 1), Coordinate(profile3, 0.01, 0.0, 0.0, 0), Coordinate(profile3, 0.01, 0.0, 0.0, 1), Coordinate(profile3, -0.01, 0.0, 0.0, 0), Coordinate(profile3, -0.01, 0.0, 0.0, 1))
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
11821: array251 = TypedArray("Profile", New Object() {profile3})
11822: model = doc.Models.AddFiniteExtrudedProtrusion(1, array251, PlaneSide(plane1, 2, 2), 0.005)
11823: stepName = "helpers.CheckFeature"
11824: CheckFeature(doc, model, volume9, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
11825: stepName = "model.ExtrudedProtrusions.Item"
11826: feature10 = model.ExtrudedProtrusions.Item(1)
            Case "X06c"
11828: stepName = "helpers.BasePlane"
11829: plane1 = BasePlane(doc, "XY")
11830: stepName = "doc.ProfileSets.Add"
11831: ps2 = doc.ProfileSets.Add()
11832: stepName = "ps2.Profiles.Add"
11833: profile3 = ps2.Profiles.Add(plane1)
11834: stepName = "profile3.Lines2d.AddBy2Points"
11835: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.005, 0.0, 0), Coordinate(profile3, -0.01, -0.005, 0.0, 1), Coordinate(profile3, 0.01, -0.005, 0.0, 0), Coordinate(profile3, 0.01, -0.005, 0.0, 1))
11836: stepName = "profile3.Dimensions.Constraint"
11837: profile3.Dimensions.Constraint = False
11838: stepName = "profile3.Dimensions.AddLength"
11839: dimension5 = profile3.Dimensions.AddLength(line4)
11840: stepName = "profile3.Arcs2d.AddByCenterStartEnd"
11841: arc6 = profile3.Arcs2d.AddByCenterStartEnd(Coordinate(profile3, 0.01, 0.0, 0.0, 0), Coordinate(profile3, 0.01, 0.0, 0.0, 1), Coordinate(profile3, 0.01, -0.005, 0.0, 0), Coordinate(profile3, 0.01, -0.005, 0.0, 1), Coordinate(profile3, 0.01, 0.005, 0.0, 0), Coordinate(profile3, 0.01, 0.005, 0.0, 1))
11842: stepName = "profile3.Dimensions.Constraint"
11843: profile3.Dimensions.Constraint = False
11844: stepName = "profile3.Dimensions.AddCircularDiameter"
11845: dimension7 = profile3.Dimensions.AddCircularDiameter(arc6)
11846: stepName = "profile3.Lines2d.AddBy2Points"
11847: line8 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.005, 0.0, 0), Coordinate(profile3, 0.01, 0.005, 0.0, 1), Coordinate(profile3, -0.01, 0.005, 0.0, 0), Coordinate(profile3, -0.01, 0.005, 0.0, 1))
11848: stepName = "profile3.Dimensions.Constraint"
11849: profile3.Dimensions.Constraint = False
11850: stepName = "profile3.Dimensions.AddLength"
11851: dimension9 = profile3.Dimensions.AddLength(line8)
11852: stepName = "profile3.Arcs2d.AddByCenterStartEnd"
11853: arc10 = profile3.Arcs2d.AddByCenterStartEnd(Coordinate(profile3, -0.01, 0.0, 0.0, 0), Coordinate(profile3, -0.01, 0.0, 0.0, 1), Coordinate(profile3, -0.01, 0.005, 0.0, 0), Coordinate(profile3, -0.01, 0.005, 0.0, 1), Coordinate(profile3, -0.01, -0.005, 0.0, 0), Coordinate(profile3, -0.01, -0.005, 0.0, 1))
11854: stepName = "profile3.Dimensions.Constraint"
11855: profile3.Dimensions.Constraint = False
11856: stepName = "profile3.Dimensions.AddCircularDiameter"
11857: dimension11 = profile3.Dimensions.AddCircularDiameter(arc10)
11858: stepName = "profile3.Relations2d.AddKeypoint"
11859: profile3.Relations2d.AddKeypoint(line4, 1, arc6, 1)
11860: stepName = "profile3.Relations2d.AddKeypoint"
11861: profile3.Relations2d.AddKeypoint(arc6, 2, line8, 0)
11862: stepName = "profile3.Relations2d.AddKeypoint"
11863: profile3.Relations2d.AddKeypoint(line8, 1, arc10, 1)
11864: stepName = "profile3.Relations2d.AddFix"
11865: profile3.Relations2d.AddFix(line4)
11866: stepName = "profile3.End"
11867: validation12 = profile3.[End](12)
11868: If CInt(validation12) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation12))
11869: stepName = "profile3.Visible"
11870: profile3.Visible = False
11871: stepName = "helpers.BodyVolume"
11872: volume13 = BodyVolume(doc)
11873: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
11874: array252 = TypedArray("Profile", New Object() {profile3})
11875: model = doc.Models.AddFiniteExtrudedProtrusion(1, array252, PlaneSide(plane1, 2, 2), 0.005)
11876: stepName = "helpers.CheckFeature"
11877: CheckFeature(doc, model, volume13, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
11878: stepName = "model.ExtrudedProtrusions.Item"
11879: feature14 = model.ExtrudedProtrusions.Item(1)
            Case "X07a"
11881: stepName = "helpers.BasePlane"
11882: plane1 = BasePlane(doc, "XY")
11883: stepName = "doc.ProfileSets.Add"
11884: ps2 = doc.ProfileSets.Add()
11885: stepName = "ps2.Profiles.Add"
11886: profile3 = ps2.Profiles.Add(plane1)
11887: stepName = "profile3.Lines2d.AddBy2Points"
11888: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
11889: stepName = "profile3.Lines2d.AddBy2Points"
11890: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
11891: stepName = "profile3.Lines2d.AddBy2Points"
11892: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
11893: stepName = "profile3.Lines2d.AddBy2Points"
11894: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
11895: stepName = "profile3.Relations2d.AddKeypoint"
11896: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
11897: stepName = "profile3.Relations2d.AddKeypoint"
11898: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
11899: stepName = "profile3.Relations2d.AddKeypoint"
11900: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
11901: stepName = "profile3.Relations2d.AddKeypoint"
11902: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
11903: stepName = "profile3.Relations2d.AddFix"
11904: profile3.Relations2d.AddFix(line4)
11905: stepName = "profile3.Relations2d.AddFix"
11906: profile3.Relations2d.AddFix(line6)
11907: stepName = "profile3.Dimensions.Constraint"
11908: profile3.Dimensions.Constraint = False
11909: stepName = "profile3.Dimensions.AddLength"
11910: dimension8 = profile3.Dimensions.AddLength(line4)
11911: stepName = "profile3.Dimensions.AddLength"
11912: dimension9 = profile3.Dimensions.AddLength(line5)
11913: stepName = "profile3.Lines2d.AddBy2Points"
11914: line10 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
11915: stepName = "profile3.ToggleConstruction"
11916: profile3.ToggleConstruction(line10)
11917: stepName = "profile3.Relations2d.AddFix"
11918: profile3.Relations2d.AddFix(line10)
11919: stepName = "profile3.Lines2d.AddBy2Points"
11920: line11 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
11921: stepName = "profile3.ToggleConstruction"
11922: profile3.ToggleConstruction(line11)
11923: stepName = "profile3.Relations2d.AddFix"
11924: profile3.Relations2d.AddFix(line11)
11925: stepName = "profile3.End"
11926: validation12 = profile3.[End](1)
11927: If CInt(validation12) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation12))
11928: stepName = "profile3.Visible"
11929: profile3.Visible = False
11930: stepName = "helpers.BodyVolume"
11931: volume13 = BodyVolume(doc)
11932: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
11933: array253 = TypedArray("Profile", New Object() {profile3})
11934: model = doc.Models.AddFiniteExtrudedProtrusion(1, array253, PlaneSide(plane1, 2, 2), 0.01)
11935: stepName = "helpers.CheckFeature"
11936: CheckFeature(doc, model, volume13, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
11937: stepName = "model.ExtrudedProtrusions.Item"
11938: feature14 = model.ExtrudedProtrusions.Item(1)
            Case "X07b"
11940: stepName = "helpers.BasePlane"
11941: plane1 = BasePlane(doc, "XY")
11942: stepName = "doc.ProfileSets.Add"
11943: ps2 = doc.ProfileSets.Add()
11944: stepName = "ps2.Profiles.Add"
11945: profile3 = ps2.Profiles.Add(plane1)
11946: stepName = "profile3.Lines2d.AddBy2Points"
11947: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
11948: stepName = "profile3.Lines2d.AddBy2Points"
11949: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
11950: stepName = "profile3.Lines2d.AddBy2Points"
11951: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
11952: stepName = "profile3.Lines2d.AddBy2Points"
11953: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
11954: stepName = "profile3.Relations2d.AddKeypoint"
11955: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
11956: stepName = "profile3.Relations2d.AddKeypoint"
11957: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
11958: stepName = "profile3.Relations2d.AddKeypoint"
11959: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
11960: stepName = "profile3.Relations2d.AddKeypoint"
11961: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
11962: stepName = "profile3.Relations2d.AddFix"
11963: profile3.Relations2d.AddFix(line4)
11964: stepName = "profile3.Relations2d.AddFix"
11965: profile3.Relations2d.AddFix(line6)
11966: stepName = "profile3.End"
11967: validation8 = profile3.[End](1)
11968: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
11969: stepName = "profile3.Visible"
11970: profile3.Visible = False
11971: stepName = "helpers.BodyVolume"
11972: volume9 = BodyVolume(doc)
11973: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
11974: array254 = TypedArray("Profile", New Object() {profile3})
11975: model = doc.Models.AddFiniteExtrudedProtrusion(1, array254, PlaneSide(plane1, 2, 2), 0.01)
11976: stepName = "helpers.CheckFeature"
11977: CheckFeature(doc, model, volume9, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
11978: stepName = "model.ExtrudedProtrusions.Item"
11979: feature10 = model.ExtrudedProtrusions.Item(1)
            Case "X08a"
11981: stepName = "helpers.BasePlane"
11982: plane1 = BasePlane(doc, "XY")
11983: stepName = "doc.ProfileSets.Add"
11984: ps2 = doc.ProfileSets.Add()
11985: stepName = "ps2.Profiles.Add"
11986: profile3 = ps2.Profiles.Add(plane1)
11987: stepName = "profile3.Lines2d.AddBy2Points"
11988: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
11989: stepName = "profile3.Dimensions.Constraint"
11990: profile3.Dimensions.Constraint = False
11991: stepName = "profile3.Dimensions.AddLength"
11992: dimension5 = profile3.Dimensions.AddLength(line4)
11993: stepName = "profile3.Lines2d.AddBy2Points"
11994: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.012, 0.0, 0), Coordinate(profile3, 0.01, 0.012, 0.0, 1))
11995: stepName = "profile3.Dimensions.Constraint"
11996: profile3.Dimensions.Constraint = False
11997: stepName = "profile3.Dimensions.AddLength"
11998: dimension7 = profile3.Dimensions.AddLength(line6)
11999: stepName = "profile3.Arcs2d.AddByCenterStartEnd"
12000: arc8 = profile3.Arcs2d.AddByCenterStartEnd(Coordinate(profile3, 0.007, 0.012, 0.0, 0), Coordinate(profile3, 0.007, 0.012, 0.0, 1), Coordinate(profile3, 0.01, 0.012, 0.0, 0), Coordinate(profile3, 0.01, 0.012, 0.0, 1), Coordinate(profile3, 0.007, 0.015, 0.0, 0), Coordinate(profile3, 0.007, 0.015, 0.0, 1))
12001: stepName = "profile3.Dimensions.Constraint"
12002: profile3.Dimensions.Constraint = False
12003: stepName = "profile3.Dimensions.AddCircularDiameter"
12004: dimension9 = profile3.Dimensions.AddCircularDiameter(arc8)
12005: stepName = "profile3.Lines2d.AddBy2Points"
12006: line10 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.007, 0.015, 0.0, 0), Coordinate(profile3, 0.007, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
12007: stepName = "profile3.Dimensions.Constraint"
12008: profile3.Dimensions.Constraint = False
12009: stepName = "profile3.Dimensions.AddLength"
12010: dimension11 = profile3.Dimensions.AddLength(line10)
12011: stepName = "profile3.Lines2d.AddBy2Points"
12012: line12 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
12013: stepName = "profile3.Dimensions.Constraint"
12014: profile3.Dimensions.Constraint = False
12015: stepName = "profile3.Dimensions.AddLength"
12016: dimension13 = profile3.Dimensions.AddLength(line12)
12017: stepName = "profile3.Relations2d.AddKeypoint"
12018: profile3.Relations2d.AddKeypoint(line4, 1, line6, 0)
12019: stepName = "profile3.Relations2d.AddKeypoint"
12020: profile3.Relations2d.AddKeypoint(line6, 1, arc8, 1)
12021: stepName = "profile3.Relations2d.AddKeypoint"
12022: profile3.Relations2d.AddKeypoint(arc8, 2, line10, 0)
12023: stepName = "profile3.Relations2d.AddKeypoint"
12024: profile3.Relations2d.AddKeypoint(line10, 1, line12, 0)
12025: stepName = "profile3.Relations2d.AddFix"
12026: profile3.Relations2d.AddFix(line4)
12027: stepName = "profile3.End"
12028: validation14 = profile3.[End](12)
12029: If CInt(validation14) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation14))
12030: stepName = "profile3.Visible"
12031: profile3.Visible = False
12032: stepName = "helpers.BodyVolume"
12033: volume15 = BodyVolume(doc)
12034: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
12035: array255 = TypedArray("Profile", New Object() {profile3})
12036: model = doc.Models.AddFiniteExtrudedProtrusion(1, array255, PlaneSide(plane1, 2, 2), 0.01)
12037: stepName = "helpers.CheckFeature"
12038: CheckFeature(doc, model, volume15, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
12039: stepName = "model.ExtrudedProtrusions.Item"
12040: feature16 = model.ExtrudedProtrusions.Item(1)
            Case "X08b"
12042: stepName = "helpers.BasePlane"
12043: plane1 = BasePlane(doc, "XY")
12044: stepName = "doc.ProfileSets.Add"
12045: ps2 = doc.ProfileSets.Add()
12046: stepName = "ps2.Profiles.Add"
12047: profile3 = ps2.Profiles.Add(plane1)
12048: stepName = "profile3.Lines2d.AddBy2Points"
12049: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
12050: stepName = "profile3.Dimensions.Constraint"
12051: profile3.Dimensions.Constraint = False
12052: stepName = "profile3.Dimensions.AddLength"
12053: dimension5 = profile3.Dimensions.AddLength(line4)
12054: stepName = "profile3.Lines2d.AddBy2Points"
12055: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.01, 0.0, 0), Coordinate(profile3, 0.01, 0.01, 0.0, 1))
12056: stepName = "profile3.Dimensions.Constraint"
12057: profile3.Dimensions.Constraint = False
12058: stepName = "profile3.Dimensions.AddLength"
12059: dimension7 = profile3.Dimensions.AddLength(line6)
12060: stepName = "profile3.Arcs2d.AddByCenterStartEnd"
12061: arc8 = profile3.Arcs2d.AddByCenterStartEnd(Coordinate(profile3, 0.005, 0.01, 0.0, 0), Coordinate(profile3, 0.005, 0.01, 0.0, 1), Coordinate(profile3, 0.01, 0.01, 0.0, 0), Coordinate(profile3, 0.01, 0.01, 0.0, 1), Coordinate(profile3, 0.005, 0.015, 0.0, 0), Coordinate(profile3, 0.005, 0.015, 0.0, 1))
12062: stepName = "profile3.Dimensions.Constraint"
12063: profile3.Dimensions.Constraint = False
12064: stepName = "profile3.Dimensions.AddCircularDiameter"
12065: dimension9 = profile3.Dimensions.AddCircularDiameter(arc8)
12066: stepName = "profile3.Lines2d.AddBy2Points"
12067: line10 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.005, 0.015, 0.0, 0), Coordinate(profile3, 0.005, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
12068: stepName = "profile3.Dimensions.Constraint"
12069: profile3.Dimensions.Constraint = False
12070: stepName = "profile3.Dimensions.AddLength"
12071: dimension11 = profile3.Dimensions.AddLength(line10)
12072: stepName = "profile3.Lines2d.AddBy2Points"
12073: line12 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
12074: stepName = "profile3.Dimensions.Constraint"
12075: profile3.Dimensions.Constraint = False
12076: stepName = "profile3.Dimensions.AddLength"
12077: dimension13 = profile3.Dimensions.AddLength(line12)
12078: stepName = "profile3.Relations2d.AddKeypoint"
12079: profile3.Relations2d.AddKeypoint(line4, 1, line6, 0)
12080: stepName = "profile3.Relations2d.AddKeypoint"
12081: profile3.Relations2d.AddKeypoint(line6, 1, arc8, 1)
12082: stepName = "profile3.Relations2d.AddKeypoint"
12083: profile3.Relations2d.AddKeypoint(arc8, 2, line10, 0)
12084: stepName = "profile3.Relations2d.AddKeypoint"
12085: profile3.Relations2d.AddKeypoint(line10, 1, line12, 0)
12086: stepName = "profile3.Relations2d.AddFix"
12087: profile3.Relations2d.AddFix(line4)
12088: stepName = "profile3.End"
12089: validation14 = profile3.[End](12)
12090: If CInt(validation14) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation14))
12091: stepName = "profile3.Visible"
12092: profile3.Visible = False
12093: stepName = "helpers.BodyVolume"
12094: volume15 = BodyVolume(doc)
12095: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
12096: array256 = TypedArray("Profile", New Object() {profile3})
12097: model = doc.Models.AddFiniteExtrudedProtrusion(1, array256, PlaneSide(plane1, 2, 2), 0.01)
12098: stepName = "helpers.CheckFeature"
12099: CheckFeature(doc, model, volume15, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
12100: stepName = "model.ExtrudedProtrusions.Item"
12101: feature16 = model.ExtrudedProtrusions.Item(1)
            Case "X09a"
12103: stepName = "helpers.BasePlane"
12104: plane1 = BasePlane(doc, "XY")
12105: stepName = "doc.ProfileSets.Add"
12106: ps2 = doc.ProfileSets.Add()
12107: stepName = "ps2.Profiles.Add"
12108: profile3 = ps2.Profiles.Add(plane1)
12109: stepName = "profile3.BSplineCurves2d.AddByPointsWithCloseOption"
12110: array257 = TypedArray("Double", New Object() {Coordinate(profile3, -0.02, 0.0, 0.0, 0), Coordinate(profile3, -0.02, 0.0, 0.0, 1), Coordinate(profile3, 0.0, -0.01, 0.0, 0), Coordinate(profile3, 0.0, -0.01, 0.0, 1), Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1), Coordinate(profile3, 0.0, 0.01, 0.0, 0), Coordinate(profile3, 0.0, 0.01, 0.0, 1)})
12111: spline4 = profile3.BSplineCurves2d.AddByPointsWithCloseOption(4, 4, array257, True)
12112: stepName = "profile3.End"
12113: validation5 = profile3.[End](12)
12114: If CInt(validation5) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation5))
12115: stepName = "profile3.Visible"
12116: profile3.Visible = False
12117: stepName = "helpers.BodyVolume"
12118: volume6 = BodyVolume(doc)
12119: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
12120: array258 = TypedArray("Profile", New Object() {profile3})
12121: model = doc.Models.AddFiniteExtrudedProtrusion(1, array258, PlaneSide(plane1, 2, 2), 0.005)
12122: stepName = "helpers.CheckFeature"
12123: CheckFeature(doc, model, volume6, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
12124: stepName = "model.ExtrudedProtrusions.Item"
12125: feature7 = model.ExtrudedProtrusions.Item(1)
            Case "X10a"
12127: stepName = "helpers.BasePlane"
12128: plane1 = BasePlane(doc, "XY")
12129: stepName = "doc.ProfileSets.Add"
12130: ps2 = doc.ProfileSets.Add()
12131: stepName = "ps2.Profiles.Add"
12132: profile3 = ps2.Profiles.Add(plane1)
12133: stepName = "profile3.Circles2d.AddByCenterRadius"
12134: circle4 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.01, 0.0, 0.0, 0), Coordinate(profile3, 0.01, 0.0, 0.0, 1), 0.001)
12135: stepName = "profile3.Relations2d.AddFix"
12136: profile3.Relations2d.AddFix(circle4)
12137: stepName = "profile3.Dimensions.Constraint"
12138: profile3.Dimensions.Constraint = False
12139: stepName = "profile3.Dimensions.AddCircularDiameter"
12140: dimension5 = profile3.Dimensions.AddCircularDiameter(circle4)
12141: stepName = "profile3.Lines2d.AddBy2Points"
12142: axisline6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.0, 0.1, 0.0, 0), Coordinate(profile3, 0.0, 0.1, 0.0, 1))
12143: stepName = "profile3.SetAxisOfRevolution"
12144: axis7 = profile3.SetAxisOfRevolution(axisline6)
12145: stepName = "profile3.End"
12146: validation8 = profile3.[End](12)
12147: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
12148: stepName = "profile3.Visible"
12149: profile3.Visible = False
12150: stepName = "helpers.BodyVolume"
12151: volume9 = BodyVolume(doc)
12152: stepName = "doc.Models.AddFiniteBaseHelix"
12153: array259 = TypedArray("Profile", New Object() {profile3})
12154: model = doc.Models.AddFiniteBaseHelix(axis7, ApiConstant("FeaturePropertyConstants", "igStart"), 1, array259, ApiConstant("FeaturePropertyConstants", "igLeft"), 0.02, 0.005, 4, ApiConstant("FeaturePropertyConstants", "igRight"))
12155: stepName = "helpers.CheckFeature"
12156: CheckFeature(doc, model, volume9, "add", "doc.Models.AddFiniteBaseHelix", True)
            Case "X10b"
12158: stepName = "helpers.BasePlane"
12159: plane1 = BasePlane(doc, "XY")
12160: stepName = "doc.ProfileSets.Add"
12161: ps2 = doc.ProfileSets.Add()
12162: stepName = "ps2.Profiles.Add"
12163: profile3 = ps2.Profiles.Add(plane1)
12164: stepName = "profile3.Circles2d.AddByCenterRadius"
12165: circle4 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.01, 0.0, 0.0, 0), Coordinate(profile3, 0.01, 0.0, 0.0, 1), 0.001)
12166: stepName = "profile3.Relations2d.AddFix"
12167: profile3.Relations2d.AddFix(circle4)
12168: stepName = "profile3.Dimensions.Constraint"
12169: profile3.Dimensions.Constraint = False
12170: stepName = "profile3.Dimensions.AddCircularDiameter"
12171: dimension5 = profile3.Dimensions.AddCircularDiameter(circle4)
12172: stepName = "profile3.Lines2d.AddBy2Points"
12173: axisline6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.0, 0.1, 0.0, 0), Coordinate(profile3, 0.0, 0.1, 0.0, 1))
12174: stepName = "profile3.SetAxisOfRevolution"
12175: axis7 = profile3.SetAxisOfRevolution(axisline6)
12176: stepName = "profile3.End"
12177: validation8 = profile3.[End](12)
12178: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
12179: stepName = "profile3.Visible"
12180: profile3.Visible = False
12181: stepName = "helpers.BodyVolume"
12182: volume9 = BodyVolume(doc)
12183: stepName = "doc.Models.AddFiniteBaseHelix"
12184: array260 = TypedArray("Profile", New Object() {profile3})
12185: model = doc.Models.AddFiniteBaseHelix(axis7, ApiConstant("FeaturePropertyConstants", "igEnd"), 1, array260, ApiConstant("FeaturePropertyConstants", "igLeft"), 0.02, 0.005, 4, ApiConstant("FeaturePropertyConstants", "igRight"))
12186: stepName = "helpers.CheckFeature"
12187: CheckFeature(doc, model, volume9, "add", "doc.Models.AddFiniteBaseHelix", True)
            Case "X10c"
12189: stepName = "helpers.BasePlane"
12190: plane1 = BasePlane(doc, "XY")
12191: stepName = "doc.ProfileSets.Add"
12192: ps2 = doc.ProfileSets.Add()
12193: stepName = "ps2.Profiles.Add"
12194: profile3 = ps2.Profiles.Add(plane1)
12195: stepName = "profile3.Circles2d.AddByCenterRadius"
12196: circle4 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.01, 0.0, 0.0, 0), Coordinate(profile3, 0.01, 0.0, 0.0, 1), 0.001)
12197: stepName = "profile3.Relations2d.AddFix"
12198: profile3.Relations2d.AddFix(circle4)
12199: stepName = "profile3.Dimensions.Constraint"
12200: profile3.Dimensions.Constraint = False
12201: stepName = "profile3.Dimensions.AddCircularDiameter"
12202: dimension5 = profile3.Dimensions.AddCircularDiameter(circle4)
12203: stepName = "profile3.Lines2d.AddBy2Points"
12204: axisline6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.0, 0.1, 0.0, 0), Coordinate(profile3, 0.0, 0.1, 0.0, 1))
12205: stepName = "profile3.SetAxisOfRevolution"
12206: axis7 = profile3.SetAxisOfRevolution(axisline6)
12207: stepName = "profile3.End"
12208: validation8 = profile3.[End](12)
12209: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
12210: stepName = "profile3.Visible"
12211: profile3.Visible = False
12212: stepName = "helpers.BodyVolume"
12213: volume9 = BodyVolume(doc)
12214: stepName = "doc.Models.AddFiniteBaseHelix"
12215: array261 = TypedArray("Profile", New Object() {profile3})
12216: model = doc.Models.AddFiniteBaseHelix(axis7, ApiConstant("FeaturePropertyConstants", "igStart"), 1, array261, ApiConstant("FeaturePropertyConstants", "igLeft"), 0.02, 0.005, 4, ApiConstant("FeaturePropertyConstants", "igLeft"))
12217: stepName = "helpers.CheckFeature"
12218: CheckFeature(doc, model, volume9, "add", "doc.Models.AddFiniteBaseHelix", True)
            Case "X10d"
12220: stepName = "helpers.BasePlane"
12221: plane1 = BasePlane(doc, "XY")
12222: stepName = "doc.ProfileSets.Add"
12223: ps2 = doc.ProfileSets.Add()
12224: stepName = "ps2.Profiles.Add"
12225: profile3 = ps2.Profiles.Add(plane1)
12226: stepName = "profile3.Circles2d.AddByCenterRadius"
12227: circle4 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.01, 0.0, 0.0, 0), Coordinate(profile3, 0.01, 0.0, 0.0, 1), 0.001)
12228: stepName = "profile3.Relations2d.AddFix"
12229: profile3.Relations2d.AddFix(circle4)
12230: stepName = "profile3.Dimensions.Constraint"
12231: profile3.Dimensions.Constraint = False
12232: stepName = "profile3.Dimensions.AddCircularDiameter"
12233: dimension5 = profile3.Dimensions.AddCircularDiameter(circle4)
12234: stepName = "profile3.Lines2d.AddBy2Points"
12235: axisline6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.0, 0.1, 0.0, 0), Coordinate(profile3, 0.0, 0.1, 0.0, 1))
12236: stepName = "profile3.SetAxisOfRevolution"
12237: axis7 = profile3.SetAxisOfRevolution(axisline6)
12238: stepName = "profile3.End"
12239: validation8 = profile3.[End](12)
12240: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
12241: stepName = "profile3.Visible"
12242: profile3.Visible = False
12243: stepName = "helpers.BodyVolume"
12244: volume9 = BodyVolume(doc)
12245: stepName = "doc.Models.AddFiniteBaseHelix"
12246: array262 = TypedArray("Profile", New Object() {profile3})
12247: model = doc.Models.AddFiniteBaseHelix(axis7, ApiConstant("FeaturePropertyConstants", "igStart"), 1, array262, ApiConstant("FeaturePropertyConstants", "igLeft"), 0.02, 0.005, 4, ApiConstant("FeaturePropertyConstants", "igRight"))
12248: stepName = "helpers.CheckFeature"
12249: CheckFeature(doc, model, volume9, "add", "doc.Models.AddFiniteBaseHelix", True)
            Case "X10e"
12251: stepName = "helpers.BasePlane"
12252: plane1 = BasePlane(doc, "XY")
12253: stepName = "doc.ProfileSets.Add"
12254: ps2 = doc.ProfileSets.Add()
12255: stepName = "ps2.Profiles.Add"
12256: profile3 = ps2.Profiles.Add(plane1)
12257: stepName = "profile3.Circles2d.AddByCenterRadius"
12258: circle4 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.01, 0.0, 0.0, 0), Coordinate(profile3, 0.01, 0.0, 0.0, 1), 0.001)
12259: stepName = "profile3.Relations2d.AddFix"
12260: profile3.Relations2d.AddFix(circle4)
12261: stepName = "profile3.Dimensions.Constraint"
12262: profile3.Dimensions.Constraint = False
12263: stepName = "profile3.Dimensions.AddCircularDiameter"
12264: dimension5 = profile3.Dimensions.AddCircularDiameter(circle4)
12265: stepName = "profile3.Lines2d.AddBy2Points"
12266: axisline6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.0, 0.1, 0.0, 0), Coordinate(profile3, 0.0, 0.1, 0.0, 1))
12267: stepName = "profile3.SetAxisOfRevolution"
12268: axis7 = profile3.SetAxisOfRevolution(axisline6)
12269: stepName = "profile3.End"
12270: validation8 = profile3.[End](12)
12271: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
12272: stepName = "profile3.Visible"
12273: profile3.Visible = False
12274: stepName = "helpers.BodyVolume"
12275: volume9 = BodyVolume(doc)
12276: stepName = "doc.Models.AddFiniteBaseHelix"
12277: array263 = TypedArray("Profile", New Object() {profile3})
12278: model = doc.Models.AddFiniteBaseHelix(axis7, ApiConstant("FeaturePropertyConstants", "igStart"), 1, array263, ApiConstant("FeaturePropertyConstants", "igLeft"), 0.02, 0.005, 4.0, ApiConstant("FeaturePropertyConstants", "igRight"))
12279: stepName = "helpers.CheckFeature"
12280: CheckFeature(doc, model, volume9, "add", "doc.Models.AddFiniteBaseHelix", True)
            Case "X10f"
12282: stepName = "helpers.BasePlane"
12283: plane1 = BasePlane(doc, "XY")
12284: stepName = "doc.ProfileSets.Add"
12285: ps2 = doc.ProfileSets.Add()
12286: stepName = "ps2.Profiles.Add"
12287: profile3 = ps2.Profiles.Add(plane1)
12288: stepName = "profile3.Circles2d.AddByCenterRadius"
12289: circle4 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.01, 0.0, 0.0, 0), Coordinate(profile3, 0.01, 0.0, 0.0, 1), 0.001)
12290: stepName = "profile3.Relations2d.AddFix"
12291: profile3.Relations2d.AddFix(circle4)
12292: stepName = "profile3.Dimensions.Constraint"
12293: profile3.Dimensions.Constraint = False
12294: stepName = "profile3.Dimensions.AddCircularDiameter"
12295: dimension5 = profile3.Dimensions.AddCircularDiameter(circle4)
12296: stepName = "profile3.End"
12297: validation6 = profile3.[End](12)
12298: If CInt(validation6) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation6))
12299: stepName = "profile3.Visible"
12300: profile3.Visible = False
12301: stepName = "helpers.BodyVolume"
12302: volume7 = BodyVolume(doc)
12303: stepName = "helpers.SpiralCoil"
12304: model = SpiralCoil(doc, profile3, "Y", 0.01, 0.0, 0.0, 0.005, 4.0, True)
12305: stepName = "helpers.CheckFeature"
12306: CheckFeature(doc, model, volume7, "add", "doc.Constructions.HelicalCurves.AddSpiralCurve", True)
            Case "X10g"
12308: stepName = "helpers.BasePlane"
12309: plane1 = BasePlane(doc, "XY")
12310: stepName = "doc.ProfileSets.Add"
12311: ps2 = doc.ProfileSets.Add()
12312: stepName = "ps2.Profiles.Add"
12313: profile3 = ps2.Profiles.Add(plane1)
12314: stepName = "profile3.Circles2d.AddByCenterRadius"
12315: circle4 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.008, -0.006, 0.0, 0), Coordinate(profile3, 0.008, -0.006, 0.0, 1), 0.001)
12316: stepName = "profile3.Relations2d.AddFix"
12317: profile3.Relations2d.AddFix(circle4)
12318: stepName = "profile3.Dimensions.Constraint"
12319: profile3.Dimensions.Constraint = False
12320: stepName = "profile3.Dimensions.AddCircularDiameter"
12321: dimension5 = profile3.Dimensions.AddCircularDiameter(circle4)
12322: stepName = "profile3.Lines2d.AddBy2Points"
12323: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.04, 0.0, 0), Coordinate(profile3, 0.03, 0.04, 0.0, 1))
12324: stepName = "profile3.ToggleConstruction"
12325: profile3.ToggleConstruction(line6)
12326: stepName = "profile3.Relations2d.AddFix"
12327: profile3.Relations2d.AddFix(line6)
12328: stepName = "profile3.SetAxisOfRevolution"
12329: axis7 = profile3.SetAxisOfRevolution(line6)
12330: stepName = "profile3.End"
12331: validation8 = profile3.[End](1)
12332: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
12333: stepName = "profile3.Visible"
12334: profile3.Visible = False
12335: stepName = "helpers.BodyVolume"
12336: volume9 = BodyVolume(doc)
12337: stepName = "doc.Models.AddFiniteBaseHelix"
12338: array264 = TypedArray("Profile", New Object() {profile3})
12339: model = doc.Models.AddFiniteBaseHelix(axis7, ApiConstant("FeaturePropertyConstants", "igStart"), 1, array264, ApiConstant("FeaturePropertyConstants", "igLeft"), 0.02, 0.005, 4, ApiConstant("FeaturePropertyConstants", "igRight"))
12340: stepName = "helpers.CheckFeature"
12341: CheckFeature(doc, model, volume9, "add", "doc.Models.AddFiniteBaseHelix", True)
            Case "X11a"
12343: stepName = "helpers.BasePlane"
12344: plane1 = BasePlane(doc, "XY")
12345: stepName = "doc.ProfileSets.Add"
12346: ps2 = doc.ProfileSets.Add()
12347: stepName = "ps2.Profiles.Add"
12348: profile3 = ps2.Profiles.Add(plane1)
12349: stepName = "profile3.Lines2d.AddBy2Points"
12350: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.0, 0.0, 0), Coordinate(profile3, -0.01, 0.0, 0.0, 1), Coordinate(profile3, 0.01, 0.0, 0.0, 0), Coordinate(profile3, 0.01, 0.0, 0.0, 1))
12351: stepName = "profile3.Dimensions.Constraint"
12352: profile3.Dimensions.Constraint = False
12353: stepName = "profile3.Dimensions.AddLength"
12354: dimension5 = profile3.Dimensions.AddLength(line4)
12355: stepName = "profile3.Arcs2d.AddByCenterStartEnd"
12356: arc6 = profile3.Arcs2d.AddByCenterStartEnd(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.01, 0.0, 0.0, 0), Coordinate(profile3, 0.01, 0.0, 0.0, 1), Coordinate(profile3, -0.01, 0.0, 0.0, 0), Coordinate(profile3, -0.01, 0.0, 0.0, 1))
12357: stepName = "profile3.Dimensions.Constraint"
12358: profile3.Dimensions.Constraint = False
12359: stepName = "profile3.Dimensions.AddCircularDiameter"
12360: dimension7 = profile3.Dimensions.AddCircularDiameter(arc6)
12361: stepName = "profile3.Relations2d.AddKeypoint"
12362: profile3.Relations2d.AddKeypoint(line4, 1, arc6, 1)
12363: stepName = "profile3.Relations2d.AddFix"
12364: profile3.Relations2d.AddFix(line4)
12365: stepName = "profile3.End"
12366: validation8 = profile3.[End](12)
12367: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
12368: stepName = "profile3.Visible"
12369: profile3.Visible = False
12370: stepName = "helpers.BodyVolume"
12371: volume9 = BodyVolume(doc)
12372: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
12373: array265 = TypedArray("Profile", New Object() {profile3})
12374: model = doc.Models.AddFiniteExtrudedProtrusion(1, array265, PlaneSide(plane1, 2, 2), 0.03)
12375: stepName = "helpers.CheckFeature"
12376: CheckFeature(doc, model, volume9, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
12377: stepName = "model.ExtrudedProtrusions.Item"
12378: feature10 = model.ExtrudedProtrusions.Item(1)
12379: stepName = "helpers.BasePlane"
12380: plane11 = BasePlane(doc, "XZ")
12381: stepName = "doc.RefPlanes.AddParallelByDistance"
12382: plane12 = doc.RefPlanes.AddParallelByDistance(plane11, 0.03, PlaneSide(plane11, 1, 2))
12383: stepName = "doc.ProfileSets.Add"
12384: ps13 = doc.ProfileSets.Add()
12385: stepName = "ps13.Profiles.Add"
12386: profile14 = ps13.Profiles.Add(plane12)
12387: stepName = "profile14.Lines2d.AddBy2Points"
12388: line15 = profile14.Lines2d.AddBy2Points(Coordinate(profile14, -0.003, 0.03, 0.012, 0), Coordinate(profile14, -0.003, 0.03, 0.012, 1), Coordinate(profile14, 0.003, 0.03, 0.012, 0), Coordinate(profile14, 0.003, 0.03, 0.012, 1))
12389: stepName = "profile14.Lines2d.AddBy2Points"
12390: line16 = profile14.Lines2d.AddBy2Points(Coordinate(profile14, 0.003, 0.03, 0.012, 0), Coordinate(profile14, 0.003, 0.03, 0.012, 1), Coordinate(profile14, 0.003, 0.03, 0.018, 0), Coordinate(profile14, 0.003, 0.03, 0.018, 1))
12391: stepName = "profile14.Lines2d.AddBy2Points"
12392: line17 = profile14.Lines2d.AddBy2Points(Coordinate(profile14, 0.003, 0.03, 0.018, 0), Coordinate(profile14, 0.003, 0.03, 0.018, 1), Coordinate(profile14, -0.003, 0.03, 0.018, 0), Coordinate(profile14, -0.003, 0.03, 0.018, 1))
12393: stepName = "profile14.Lines2d.AddBy2Points"
12394: line18 = profile14.Lines2d.AddBy2Points(Coordinate(profile14, -0.003, 0.03, 0.018, 0), Coordinate(profile14, -0.003, 0.03, 0.018, 1), Coordinate(profile14, -0.003, 0.03, 0.012, 0), Coordinate(profile14, -0.003, 0.03, 0.012, 1))
12395: stepName = "profile14.Relations2d.AddKeypoint"
12396: profile14.Relations2d.AddKeypoint(line15, 1, line16, 0)
12397: stepName = "profile14.Relations2d.AddKeypoint"
12398: profile14.Relations2d.AddKeypoint(line16, 1, line17, 0)
12399: stepName = "profile14.Relations2d.AddKeypoint"
12400: profile14.Relations2d.AddKeypoint(line17, 1, line18, 0)
12401: stepName = "profile14.Relations2d.AddKeypoint"
12402: profile14.Relations2d.AddKeypoint(line18, 1, line15, 0)
12403: stepName = "profile14.Relations2d.AddFix"
12404: profile14.Relations2d.AddFix(line15)
12405: stepName = "profile14.Relations2d.AddFix"
12406: profile14.Relations2d.AddFix(line17)
12407: stepName = "profile14.Dimensions.Constraint"
12408: profile14.Dimensions.Constraint = False
12409: stepName = "profile14.Dimensions.AddLength"
12410: dimension19 = profile14.Dimensions.AddLength(line15)
12411: stepName = "profile14.Dimensions.AddLength"
12412: dimension20 = profile14.Dimensions.AddLength(line16)
12413: stepName = "profile14.End"
12414: validation21 = profile14.[End](12)
12415: If CInt(validation21) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation21))
12416: stepName = "profile14.Visible"
12417: profile14.Visible = False
12418: stepName = "helpers.FaceAt"
12419: face23 = FaceAt(model, 0.0, 0.01, 0.015, 0, 1, 0)
12420: stepName = "helpers.FromToFace"
12421: feature22 = FromToFace(model, "ExtrudedProtrusions", profile14, plane12, face23, PlaneSide(plane12, 1, 1))
            Case "X11b"
12423: stepName = "helpers.BasePlane"
12424: plane1 = BasePlane(doc, "XY")
12425: stepName = "doc.ProfileSets.Add"
12426: ps2 = doc.ProfileSets.Add()
12427: stepName = "ps2.Profiles.Add"
12428: profile3 = ps2.Profiles.Add(plane1)
12429: stepName = "profile3.Lines2d.AddBy2Points"
12430: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.0, 0.0, 0), Coordinate(profile3, -0.01, 0.0, 0.0, 1), Coordinate(profile3, 0.01, 0.0, 0.0, 0), Coordinate(profile3, 0.01, 0.0, 0.0, 1))
12431: stepName = "profile3.Dimensions.Constraint"
12432: profile3.Dimensions.Constraint = False
12433: stepName = "profile3.Dimensions.AddLength"
12434: dimension5 = profile3.Dimensions.AddLength(line4)
12435: stepName = "profile3.Arcs2d.AddByCenterStartEnd"
12436: arc6 = profile3.Arcs2d.AddByCenterStartEnd(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.01, 0.0, 0.0, 0), Coordinate(profile3, 0.01, 0.0, 0.0, 1), Coordinate(profile3, -0.01, 0.0, 0.0, 0), Coordinate(profile3, -0.01, 0.0, 0.0, 1))
12437: stepName = "profile3.Dimensions.Constraint"
12438: profile3.Dimensions.Constraint = False
12439: stepName = "profile3.Dimensions.AddCircularDiameter"
12440: dimension7 = profile3.Dimensions.AddCircularDiameter(arc6)
12441: stepName = "profile3.Relations2d.AddKeypoint"
12442: profile3.Relations2d.AddKeypoint(line4, 1, arc6, 1)
12443: stepName = "profile3.Relations2d.AddFix"
12444: profile3.Relations2d.AddFix(line4)
12445: stepName = "profile3.End"
12446: validation8 = profile3.[End](12)
12447: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
12448: stepName = "profile3.Visible"
12449: profile3.Visible = False
12450: stepName = "helpers.BodyVolume"
12451: volume9 = BodyVolume(doc)
12452: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
12453: array266 = TypedArray("Profile", New Object() {profile3})
12454: model = doc.Models.AddFiniteExtrudedProtrusion(1, array266, PlaneSide(plane1, 2, 2), 0.03)
12455: stepName = "helpers.CheckFeature"
12456: CheckFeature(doc, model, volume9, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
12457: stepName = "model.ExtrudedProtrusions.Item"
12458: feature10 = model.ExtrudedProtrusions.Item(1)
12459: stepName = "helpers.BasePlane"
12460: plane11 = BasePlane(doc, "XZ")
12461: stepName = "doc.RefPlanes.AddParallelByDistance"
12462: plane12 = doc.RefPlanes.AddParallelByDistance(plane11, 0.03, PlaneSide(plane11, 1, 2))
12463: stepName = "doc.ProfileSets.Add"
12464: ps13 = doc.ProfileSets.Add()
12465: stepName = "ps13.Profiles.Add"
12466: profile14 = ps13.Profiles.Add(plane12)
12467: stepName = "profile14.Lines2d.AddBy2Points"
12468: line15 = profile14.Lines2d.AddBy2Points(Coordinate(profile14, -0.003, 0.03, 0.012, 0), Coordinate(profile14, -0.003, 0.03, 0.012, 1), Coordinate(profile14, 0.003, 0.03, 0.012, 0), Coordinate(profile14, 0.003, 0.03, 0.012, 1))
12469: stepName = "profile14.Lines2d.AddBy2Points"
12470: line16 = profile14.Lines2d.AddBy2Points(Coordinate(profile14, 0.003, 0.03, 0.012, 0), Coordinate(profile14, 0.003, 0.03, 0.012, 1), Coordinate(profile14, 0.003, 0.03, 0.018, 0), Coordinate(profile14, 0.003, 0.03, 0.018, 1))
12471: stepName = "profile14.Lines2d.AddBy2Points"
12472: line17 = profile14.Lines2d.AddBy2Points(Coordinate(profile14, 0.003, 0.03, 0.018, 0), Coordinate(profile14, 0.003, 0.03, 0.018, 1), Coordinate(profile14, -0.003, 0.03, 0.018, 0), Coordinate(profile14, -0.003, 0.03, 0.018, 1))
12473: stepName = "profile14.Lines2d.AddBy2Points"
12474: line18 = profile14.Lines2d.AddBy2Points(Coordinate(profile14, -0.003, 0.03, 0.018, 0), Coordinate(profile14, -0.003, 0.03, 0.018, 1), Coordinate(profile14, -0.003, 0.03, 0.012, 0), Coordinate(profile14, -0.003, 0.03, 0.012, 1))
12475: stepName = "profile14.Relations2d.AddKeypoint"
12476: profile14.Relations2d.AddKeypoint(line15, 1, line16, 0)
12477: stepName = "profile14.Relations2d.AddKeypoint"
12478: profile14.Relations2d.AddKeypoint(line16, 1, line17, 0)
12479: stepName = "profile14.Relations2d.AddKeypoint"
12480: profile14.Relations2d.AddKeypoint(line17, 1, line18, 0)
12481: stepName = "profile14.Relations2d.AddKeypoint"
12482: profile14.Relations2d.AddKeypoint(line18, 1, line15, 0)
12483: stepName = "profile14.Relations2d.AddFix"
12484: profile14.Relations2d.AddFix(line15)
12485: stepName = "profile14.Relations2d.AddFix"
12486: profile14.Relations2d.AddFix(line17)
12487: stepName = "profile14.Dimensions.Constraint"
12488: profile14.Dimensions.Constraint = False
12489: stepName = "profile14.Dimensions.AddLength"
12490: dimension19 = profile14.Dimensions.AddLength(line15)
12491: stepName = "profile14.Dimensions.AddLength"
12492: dimension20 = profile14.Dimensions.AddLength(line16)
12493: stepName = "profile14.End"
12494: validation21 = profile14.[End](12)
12495: If CInt(validation21) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation21))
12496: stepName = "profile14.Visible"
12497: profile14.Visible = False
12498: stepName = "helpers.FaceAt"
12499: face23 = FaceAt(model, 0.0, 0.0, 0.015, 0, -1, 0)
12500: stepName = "helpers.FromToFace"
12501: feature22 = FromToFace(model, "ExtrudedProtrusions", profile14, plane12, face23, PlaneSide(plane12, 1, 1))
            Case "X12a"
12503: stepName = "helpers.BasePlane"
12504: plane1 = BasePlane(doc, "XY")
12505: stepName = "doc.ProfileSets.Add"
12506: ps2 = doc.ProfileSets.Add()
12507: stepName = "ps2.Profiles.Add"
12508: profile3 = ps2.Profiles.Add(plane1)
12509: stepName = "profile3.Lines2d.AddBy2Points"
12510: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.03, -0.02, 0.0, 0), Coordinate(profile3, -0.03, -0.02, 0.0, 1), Coordinate(profile3, 0.03, -0.02, 0.0, 0), Coordinate(profile3, 0.03, -0.02, 0.0, 1))
12511: stepName = "profile3.Lines2d.AddBy2Points"
12512: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, -0.02, 0.0, 0), Coordinate(profile3, 0.03, -0.02, 0.0, 1), Coordinate(profile3, 0.03, 0.02, 0.0, 0), Coordinate(profile3, 0.03, 0.02, 0.0, 1))
12513: stepName = "profile3.Lines2d.AddBy2Points"
12514: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.02, 0.0, 0), Coordinate(profile3, 0.03, 0.02, 0.0, 1), Coordinate(profile3, -0.03, 0.02, 0.0, 0), Coordinate(profile3, -0.03, 0.02, 0.0, 1))
12515: stepName = "profile3.Lines2d.AddBy2Points"
12516: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.03, 0.02, 0.0, 0), Coordinate(profile3, -0.03, 0.02, 0.0, 1), Coordinate(profile3, -0.03, -0.02, 0.0, 0), Coordinate(profile3, -0.03, -0.02, 0.0, 1))
12517: stepName = "profile3.Relations2d.AddKeypoint"
12518: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
12519: stepName = "profile3.Relations2d.AddKeypoint"
12520: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
12521: stepName = "profile3.Relations2d.AddKeypoint"
12522: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
12523: stepName = "profile3.Relations2d.AddKeypoint"
12524: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
12525: stepName = "profile3.Relations2d.AddFix"
12526: profile3.Relations2d.AddFix(line4)
12527: stepName = "profile3.Relations2d.AddFix"
12528: profile3.Relations2d.AddFix(line6)
12529: stepName = "profile3.Dimensions.Constraint"
12530: profile3.Dimensions.Constraint = False
12531: stepName = "profile3.Dimensions.AddLength"
12532: dimension8 = profile3.Dimensions.AddLength(line4)
12533: stepName = "profile3.Dimensions.AddLength"
12534: dimension9 = profile3.Dimensions.AddLength(line5)
12535: stepName = "profile3.End"
12536: validation10 = profile3.[End](12)
12537: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
12538: stepName = "profile3.Visible"
12539: profile3.Visible = False
12540: stepName = "helpers.BodyVolume"
12541: volume11 = BodyVolume(doc)
12542: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
12543: array267 = TypedArray("Profile", New Object() {profile3})
12544: model = doc.Models.AddFiniteExtrudedProtrusion(1, array267, PlaneSide(plane1, 2, 2), 0.005)
12545: stepName = "helpers.CheckFeature"
12546: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
12547: stepName = "model.ExtrudedProtrusions.Item"
12548: feature12 = model.ExtrudedProtrusions.Item(1)
12549: stepName = "helpers.FaceAt"
12550: face13 = FaceAt(model, 0.0, 0.0, 0.005, 0, 0, 1)
12551: stepName = "doc.RefPlanes.AddParallelByDistance"
12552: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
12553: stepName = "doc.ProfileSets.Add"
12554: ps15 = doc.ProfileSets.Add()
12555: stepName = "ps15.Profiles.Add"
12556: profile16 = ps15.Profiles.Add(plane14)
12557: stepName = "profile16.Holes2d.Add"
12558: point17 = profile16.Holes2d.Add(Coordinate(profile16, 0.0, 0.0, 0.005, 0), Coordinate(profile16, 0.0, 0.0, 0.005, 1))
12559: stepName = "profile16.End"
12560: validation18 = profile16.[End](1)
12561: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
12562: stepName = "profile16.Visible"
12563: profile16.Visible = False
12564: stepName = "doc.HoleDataCollection.Add"
12565: holedata19 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.004, 0.0, 0.0, 0.0, 0.0, 0)
12566: stepName = "helpers.BodyVolume"
12567: volume21 = BodyVolume(doc)
12568: stepName = "model.Holes.AddThroughAll"
12569: hole20 = model.Holes.AddThroughAll(profile16, 1, holedata19)
12570: stepName = "helpers.CheckFeature"
12571: CheckFeature(doc, hole20, volume21, "change", "model.Holes.AddThroughAll", False)
12572: stepName = "helpers.BasePlane"
12573: plane22 = BasePlane(doc, "XY")
12574: stepName = "helpers.BodyVolume"
12575: volume24 = BodyVolume(doc)
12576: stepName = "model.Patterns.AddByRectangular"
12577: array268 = TypedArray("Hole", New Object() {hole20})
12578: pattern23 = model.Patterns.AddByRectangular(1, array268, plane22, 3, 2, 0.01, 0.01, 0, ApiConstant("PatternOffsetTypeConstants", "sePatternFixedOffset"), 0)
12579: stepName = "helpers.CheckFeature"
12580: CheckFeature(doc, pattern23, volume24, "change", "model.Patterns.AddByRectangular", False)
            Case "X12b"
12582: stepName = "helpers.BasePlane"
12583: plane1 = BasePlane(doc, "XY")
12584: stepName = "doc.ProfileSets.Add"
12585: ps2 = doc.ProfileSets.Add()
12586: stepName = "ps2.Profiles.Add"
12587: profile3 = ps2.Profiles.Add(plane1)
12588: stepName = "profile3.Lines2d.AddBy2Points"
12589: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.03, -0.02, 0.0, 0), Coordinate(profile3, -0.03, -0.02, 0.0, 1), Coordinate(profile3, 0.03, -0.02, 0.0, 0), Coordinate(profile3, 0.03, -0.02, 0.0, 1))
12590: stepName = "profile3.Lines2d.AddBy2Points"
12591: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, -0.02, 0.0, 0), Coordinate(profile3, 0.03, -0.02, 0.0, 1), Coordinate(profile3, 0.03, 0.02, 0.0, 0), Coordinate(profile3, 0.03, 0.02, 0.0, 1))
12592: stepName = "profile3.Lines2d.AddBy2Points"
12593: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.02, 0.0, 0), Coordinate(profile3, 0.03, 0.02, 0.0, 1), Coordinate(profile3, -0.03, 0.02, 0.0, 0), Coordinate(profile3, -0.03, 0.02, 0.0, 1))
12594: stepName = "profile3.Lines2d.AddBy2Points"
12595: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.03, 0.02, 0.0, 0), Coordinate(profile3, -0.03, 0.02, 0.0, 1), Coordinate(profile3, -0.03, -0.02, 0.0, 0), Coordinate(profile3, -0.03, -0.02, 0.0, 1))
12596: stepName = "profile3.Relations2d.AddKeypoint"
12597: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
12598: stepName = "profile3.Relations2d.AddKeypoint"
12599: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
12600: stepName = "profile3.Relations2d.AddKeypoint"
12601: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
12602: stepName = "profile3.Relations2d.AddKeypoint"
12603: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
12604: stepName = "profile3.Relations2d.AddFix"
12605: profile3.Relations2d.AddFix(line4)
12606: stepName = "profile3.Relations2d.AddFix"
12607: profile3.Relations2d.AddFix(line6)
12608: stepName = "profile3.Dimensions.Constraint"
12609: profile3.Dimensions.Constraint = False
12610: stepName = "profile3.Dimensions.AddLength"
12611: dimension8 = profile3.Dimensions.AddLength(line4)
12612: stepName = "profile3.Dimensions.AddLength"
12613: dimension9 = profile3.Dimensions.AddLength(line5)
12614: stepName = "profile3.End"
12615: validation10 = profile3.[End](12)
12616: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
12617: stepName = "profile3.Visible"
12618: profile3.Visible = False
12619: stepName = "helpers.BodyVolume"
12620: volume11 = BodyVolume(doc)
12621: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
12622: array269 = TypedArray("Profile", New Object() {profile3})
12623: model = doc.Models.AddFiniteExtrudedProtrusion(1, array269, PlaneSide(plane1, 2, 2), 0.005)
12624: stepName = "helpers.CheckFeature"
12625: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
12626: stepName = "model.ExtrudedProtrusions.Item"
12627: feature12 = model.ExtrudedProtrusions.Item(1)
12628: stepName = "helpers.FaceAt"
12629: face13 = FaceAt(model, 0.0, 0.0, 0.005, 0, 0, 1)
12630: stepName = "doc.RefPlanes.AddParallelByDistance"
12631: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
12632: stepName = "doc.ProfileSets.Add"
12633: ps15 = doc.ProfileSets.Add()
12634: stepName = "ps15.Profiles.Add"
12635: profile16 = ps15.Profiles.Add(plane14)
12636: stepName = "profile16.Holes2d.Add"
12637: point17 = profile16.Holes2d.Add(Coordinate(profile16, 0.0, 0.0, 0.005, 0), Coordinate(profile16, 0.0, 0.0, 0.005, 1))
12638: stepName = "profile16.End"
12639: validation18 = profile16.[End](1)
12640: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
12641: stepName = "profile16.Visible"
12642: profile16.Visible = False
12643: stepName = "doc.HoleDataCollection.Add"
12644: holedata19 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.004, 0.0, 0.0, 0.0, 0.0, 0)
12645: stepName = "helpers.BodyVolume"
12646: volume21 = BodyVolume(doc)
12647: stepName = "model.Holes.AddThroughAll"
12648: hole20 = model.Holes.AddThroughAll(profile16, 1, holedata19)
12649: stepName = "helpers.CheckFeature"
12650: CheckFeature(doc, hole20, volume21, "change", "model.Holes.AddThroughAll", False)
12651: stepName = "helpers.BasePlane"
12652: plane22 = BasePlane(doc, "XY")
12653: stepName = "helpers.BodyVolume"
12654: volume24 = BodyVolume(doc)
12655: stepName = "model.Patterns.AddByRectangular"
12656: array270 = TypedArray("Hole", New Object() {hole20})
12657: pattern23 = model.Patterns.AddByRectangular(1, array270, plane22, 3, 2, 0.01, 0.01, 0, ApiConstant("PatternOffsetTypeConstants", "sePatternFixedOffset"), 5)
12658: stepName = "helpers.CheckFeature"
12659: CheckFeature(doc, pattern23, volume24, "change", "model.Patterns.AddByRectangular", False)
12660: stepName = "helpers.CheckHolePattern"
12661: CheckHolePattern(model, 0.004, -0.02, 0.0, 0.0, 0.01)
            Case "X12c"
12663: stepName = "helpers.BasePlane"
12664: plane1 = BasePlane(doc, "XY")
12665: stepName = "doc.ProfileSets.Add"
12666: ps2 = doc.ProfileSets.Add()
12667: stepName = "ps2.Profiles.Add"
12668: profile3 = ps2.Profiles.Add(plane1)
12669: stepName = "profile3.Lines2d.AddBy2Points"
12670: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.03, -0.02, 0.0, 0), Coordinate(profile3, -0.03, -0.02, 0.0, 1), Coordinate(profile3, 0.03, -0.02, 0.0, 0), Coordinate(profile3, 0.03, -0.02, 0.0, 1))
12671: stepName = "profile3.Lines2d.AddBy2Points"
12672: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, -0.02, 0.0, 0), Coordinate(profile3, 0.03, -0.02, 0.0, 1), Coordinate(profile3, 0.03, 0.02, 0.0, 0), Coordinate(profile3, 0.03, 0.02, 0.0, 1))
12673: stepName = "profile3.Lines2d.AddBy2Points"
12674: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.02, 0.0, 0), Coordinate(profile3, 0.03, 0.02, 0.0, 1), Coordinate(profile3, -0.03, 0.02, 0.0, 0), Coordinate(profile3, -0.03, 0.02, 0.0, 1))
12675: stepName = "profile3.Lines2d.AddBy2Points"
12676: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.03, 0.02, 0.0, 0), Coordinate(profile3, -0.03, 0.02, 0.0, 1), Coordinate(profile3, -0.03, -0.02, 0.0, 0), Coordinate(profile3, -0.03, -0.02, 0.0, 1))
12677: stepName = "profile3.Relations2d.AddKeypoint"
12678: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
12679: stepName = "profile3.Relations2d.AddKeypoint"
12680: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
12681: stepName = "profile3.Relations2d.AddKeypoint"
12682: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
12683: stepName = "profile3.Relations2d.AddKeypoint"
12684: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
12685: stepName = "profile3.Relations2d.AddFix"
12686: profile3.Relations2d.AddFix(line4)
12687: stepName = "profile3.Relations2d.AddFix"
12688: profile3.Relations2d.AddFix(line6)
12689: stepName = "profile3.Dimensions.Constraint"
12690: profile3.Dimensions.Constraint = False
12691: stepName = "profile3.Dimensions.AddLength"
12692: dimension8 = profile3.Dimensions.AddLength(line4)
12693: stepName = "profile3.Dimensions.AddLength"
12694: dimension9 = profile3.Dimensions.AddLength(line5)
12695: stepName = "profile3.End"
12696: validation10 = profile3.[End](12)
12697: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
12698: stepName = "profile3.Visible"
12699: profile3.Visible = False
12700: stepName = "helpers.BodyVolume"
12701: volume11 = BodyVolume(doc)
12702: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
12703: array271 = TypedArray("Profile", New Object() {profile3})
12704: model = doc.Models.AddFiniteExtrudedProtrusion(1, array271, PlaneSide(plane1, 2, 2), 0.005)
12705: stepName = "helpers.CheckFeature"
12706: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
12707: stepName = "model.ExtrudedProtrusions.Item"
12708: feature12 = model.ExtrudedProtrusions.Item(1)
12709: stepName = "helpers.FaceAt"
12710: face13 = FaceAt(model, 0.0, 0.0, 0.005, 0, 0, 1)
12711: stepName = "doc.RefPlanes.AddParallelByDistance"
12712: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
12713: stepName = "doc.ProfileSets.Add"
12714: ps15 = doc.ProfileSets.Add()
12715: stepName = "ps15.Profiles.Add"
12716: profile16 = ps15.Profiles.Add(plane14)
12717: stepName = "profile16.Holes2d.Add"
12718: point17 = profile16.Holes2d.Add(Coordinate(profile16, 0.0, 0.0, 0.005, 0), Coordinate(profile16, 0.0, 0.0, 0.005, 1))
12719: stepName = "profile16.End"
12720: validation18 = profile16.[End](1)
12721: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
12722: stepName = "profile16.Visible"
12723: profile16.Visible = False
12724: stepName = "doc.HoleDataCollection.Add"
12725: holedata19 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.004, 0.0, 0.0, 0.0, 0.0, 0)
12726: stepName = "helpers.BodyVolume"
12727: volume21 = BodyVolume(doc)
12728: stepName = "model.Holes.AddThroughAll"
12729: hole20 = model.Holes.AddThroughAll(profile16, 1, holedata19)
12730: stepName = "helpers.CheckFeature"
12731: CheckFeature(doc, hole20, volume21, "change", "model.Holes.AddThroughAll", False)
12732: stepName = "helpers.BasePlane"
12733: plane22 = BasePlane(doc, "XY")
12734: stepName = "helpers.BodyVolume"
12735: volume24 = BodyVolume(doc)
12736: stepName = "model.Patterns.AddByRectangular"
12737: array272 = TypedArray("Hole", New Object() {hole20})
12738: pattern23 = model.Patterns.AddByRectangular(1, array272, plane22, 3, 2, 0.01, 0.01, 0, ApiConstant("PatternOffsetTypeConstants", "sePatternFixedOffset"), 2)
12739: stepName = "helpers.CheckFeature"
12740: CheckFeature(doc, pattern23, volume24, "change", "model.Patterns.AddByRectangular", False)
12741: stepName = "helpers.CheckHolePattern"
12742: CheckHolePattern(model, 0.004, 0.0, 0.02, -0.01, 0.0)
            Case "X13a"
12744: stepName = "helpers.BasePlane"
12745: plane1 = BasePlane(doc, "XZ")
12746: stepName = "doc.ProfileSets.Add"
12747: ps2 = doc.ProfileSets.Add()
12748: stepName = "ps2.Profiles.Add"
12749: profile3 = ps2.Profiles.Add(plane1)
12750: stepName = "profile3.Lines2d.AddBy2Points"
12751: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1))
12752: stepName = "profile3.Lines2d.AddBy2Points"
12753: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.04, 0), Coordinate(profile3, 0.03, 0.0, 0.04, 1))
12754: stepName = "profile3.Lines2d.AddBy2Points"
12755: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.0, 0.04, 0), Coordinate(profile3, 0.03, 0.0, 0.04, 1), Coordinate(profile3, 0.02, 0.0, 0.04, 0), Coordinate(profile3, 0.02, 0.0, 0.04, 1))
12756: stepName = "profile3.Lines2d.AddBy2Points"
12757: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.0, 0.04, 0), Coordinate(profile3, 0.02, 0.0, 0.04, 1), Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1))
12758: stepName = "profile3.Relations2d.AddKeypoint"
12759: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
12760: stepName = "profile3.Relations2d.AddKeypoint"
12761: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
12762: stepName = "profile3.Relations2d.AddKeypoint"
12763: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
12764: stepName = "profile3.Relations2d.AddKeypoint"
12765: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
12766: stepName = "profile3.Relations2d.AddFix"
12767: profile3.Relations2d.AddFix(line4)
12768: stepName = "profile3.Relations2d.AddFix"
12769: profile3.Relations2d.AddFix(line6)
12770: stepName = "profile3.Dimensions.Constraint"
12771: profile3.Dimensions.Constraint = False
12772: stepName = "profile3.Dimensions.AddLength"
12773: dimension8 = profile3.Dimensions.AddLength(line4)
12774: stepName = "profile3.Dimensions.AddLength"
12775: dimension9 = profile3.Dimensions.AddLength(line5)
12776: stepName = "profile3.End"
12777: validation10 = profile3.[End](12)
12778: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
12779: stepName = "profile3.Visible"
12780: profile3.Visible = False
12781: stepName = "profile3.Lines2d.AddBy2Points"
12782: axisline11 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.1, 0), Coordinate(profile3, 0.0, 0.0, 0.1, 1))
12783: stepName = "profile3.SetAxisOfRevolution"
12784: axis12 = profile3.SetAxisOfRevolution(axisline11)
12785: stepName = "helpers.BodyVolume"
12786: volume13 = BodyVolume(doc)
12787: stepName = "doc.Models.AddFiniteRevolvedProtrusion"
12788: array273 = TypedArray("Profile", New Object() {profile3})
12789: model = doc.Models.AddFiniteRevolvedProtrusion(1, array273, axis12, 2, 4.71238898038469)
12790: stepName = "helpers.CheckFeature"
12791: CheckFeature(doc, model, volume13, "add", "doc.Models.AddFiniteRevolvedProtrusion", True)
12792: stepName = "model.RevolvedProtrusions.Item"
12793: feature14 = model.RevolvedProtrusions.Item(1)
            Case "X13b"
12795: stepName = "helpers.BasePlane"
12796: plane1 = BasePlane(doc, "XZ")
12797: stepName = "doc.ProfileSets.Add"
12798: ps2 = doc.ProfileSets.Add()
12799: stepName = "ps2.Profiles.Add"
12800: profile3 = ps2.Profiles.Add(plane1)
12801: stepName = "profile3.Lines2d.AddBy2Points"
12802: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1))
12803: stepName = "profile3.Lines2d.AddBy2Points"
12804: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.04, 0), Coordinate(profile3, 0.03, 0.0, 0.04, 1))
12805: stepName = "profile3.Lines2d.AddBy2Points"
12806: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.0, 0.04, 0), Coordinate(profile3, 0.03, 0.0, 0.04, 1), Coordinate(profile3, 0.02, 0.0, 0.04, 0), Coordinate(profile3, 0.02, 0.0, 0.04, 1))
12807: stepName = "profile3.Lines2d.AddBy2Points"
12808: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.0, 0.04, 0), Coordinate(profile3, 0.02, 0.0, 0.04, 1), Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1))
12809: stepName = "profile3.Relations2d.AddKeypoint"
12810: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
12811: stepName = "profile3.Relations2d.AddKeypoint"
12812: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
12813: stepName = "profile3.Relations2d.AddKeypoint"
12814: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
12815: stepName = "profile3.Relations2d.AddKeypoint"
12816: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
12817: stepName = "profile3.Relations2d.AddFix"
12818: profile3.Relations2d.AddFix(line4)
12819: stepName = "profile3.Relations2d.AddFix"
12820: profile3.Relations2d.AddFix(line6)
12821: stepName = "profile3.Dimensions.Constraint"
12822: profile3.Dimensions.Constraint = False
12823: stepName = "profile3.Dimensions.AddLength"
12824: dimension8 = profile3.Dimensions.AddLength(line4)
12825: stepName = "profile3.Dimensions.AddLength"
12826: dimension9 = profile3.Dimensions.AddLength(line5)
12827: stepName = "profile3.End"
12828: validation10 = profile3.[End](12)
12829: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
12830: stepName = "profile3.Visible"
12831: profile3.Visible = False
12832: stepName = "profile3.Lines2d.AddBy2Points"
12833: axisline11 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.1, 0), Coordinate(profile3, 0.0, 0.0, 0.1, 1))
12834: stepName = "profile3.SetAxisOfRevolution"
12835: axis12 = profile3.SetAxisOfRevolution(axisline11)
12836: stepName = "helpers.BodyVolume"
12837: volume13 = BodyVolume(doc)
12838: stepName = "doc.Models.AddFiniteRevolvedProtrusion"
12839: array274 = TypedArray("Profile", New Object() {profile3})
12840: model = doc.Models.AddFiniteRevolvedProtrusion(1, array274, axis12, 1, 4.71238898038469)
12841: stepName = "helpers.CheckFeature"
12842: CheckFeature(doc, model, volume13, "add", "doc.Models.AddFiniteRevolvedProtrusion", True)
12843: stepName = "model.RevolvedProtrusions.Item"
12844: feature14 = model.RevolvedProtrusions.Item(1)
            Case "X14a"
12846: stepName = "helpers.BasePlane"
12847: plane1 = BasePlane(doc, "XY")
12848: stepName = "doc.ProfileSets.Add"
12849: ps2 = doc.ProfileSets.Add()
12850: stepName = "ps2.Profiles.Add"
12851: profile3 = ps2.Profiles.Add(plane1)
12852: stepName = "profile3.Lines2d.AddBy2Points"
12853: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
12854: stepName = "profile3.Lines2d.AddBy2Points"
12855: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
12856: stepName = "profile3.Lines2d.AddBy2Points"
12857: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
12858: stepName = "profile3.Lines2d.AddBy2Points"
12859: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
12860: stepName = "profile3.Relations2d.AddKeypoint"
12861: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
12862: stepName = "profile3.Relations2d.AddKeypoint"
12863: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
12864: stepName = "profile3.Relations2d.AddKeypoint"
12865: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
12866: stepName = "profile3.Relations2d.AddKeypoint"
12867: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
12868: stepName = "profile3.Relations2d.AddFix"
12869: profile3.Relations2d.AddFix(line4)
12870: stepName = "profile3.Relations2d.AddFix"
12871: profile3.Relations2d.AddFix(line6)
12872: stepName = "profile3.Dimensions.Constraint"
12873: profile3.Dimensions.Constraint = False
12874: stepName = "profile3.Dimensions.AddLength"
12875: dimension8 = profile3.Dimensions.AddLength(line4)
12876: stepName = "profile3.Dimensions.AddLength"
12877: dimension9 = profile3.Dimensions.AddLength(line5)
12878: stepName = "profile3.End"
12879: validation10 = profile3.[End](12)
12880: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
12881: stepName = "profile3.Visible"
12882: profile3.Visible = False
12883: stepName = "helpers.BodyVolume"
12884: volume11 = BodyVolume(doc)
12885: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
12886: array275 = TypedArray("Profile", New Object() {profile3})
12887: model = doc.Models.AddFiniteExtrudedProtrusion(1, array275, PlaneSide(plane1, 2, 2), 0.01)
12888: stepName = "helpers.CheckFeature"
12889: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
12890: stepName = "model.ExtrudedProtrusions.Item"
12891: feature12 = model.ExtrudedProtrusions.Item(1)
12892: stepName = "helpers.FaceAt"
12893: face13 = FaceAt(model, 0.0, 0.015, 0.005, 0, 1, 0)
12894: stepName = "doc.RefPlanes.AddParallelByDistance"
12895: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
12896: stepName = "doc.ProfileSets.Add"
12897: ps15 = doc.ProfileSets.Add()
12898: stepName = "ps15.Profiles.Add"
12899: profile16 = ps15.Profiles.Add(plane14)
12900: stepName = "profile16.Lines2d.AddBy2Points"
12901: line17 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, -0.0025, 0.015, 0.0025, 0), Coordinate(profile16, -0.0025, 0.015, 0.0025, 1), Coordinate(profile16, 0.0025, 0.015, 0.0025, 0), Coordinate(profile16, 0.0025, 0.015, 0.0025, 1))
12902: stepName = "profile16.Lines2d.AddBy2Points"
12903: line18 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, 0.0025, 0.015, 0.0025, 0), Coordinate(profile16, 0.0025, 0.015, 0.0025, 1), Coordinate(profile16, 0.0025, 0.015, 0.0075, 0), Coordinate(profile16, 0.0025, 0.015, 0.0075, 1))
12904: stepName = "profile16.Lines2d.AddBy2Points"
12905: line19 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, 0.0025, 0.015, 0.0075, 0), Coordinate(profile16, 0.0025, 0.015, 0.0075, 1), Coordinate(profile16, -0.0025, 0.015, 0.0075, 0), Coordinate(profile16, -0.0025, 0.015, 0.0075, 1))
12906: stepName = "profile16.Lines2d.AddBy2Points"
12907: line20 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, -0.0025, 0.015, 0.0075, 0), Coordinate(profile16, -0.0025, 0.015, 0.0075, 1), Coordinate(profile16, -0.0025, 0.015, 0.0025, 0), Coordinate(profile16, -0.0025, 0.015, 0.0025, 1))
12908: stepName = "profile16.Relations2d.AddKeypoint"
12909: profile16.Relations2d.AddKeypoint(line17, 1, line18, 0)
12910: stepName = "profile16.Relations2d.AddKeypoint"
12911: profile16.Relations2d.AddKeypoint(line18, 1, line19, 0)
12912: stepName = "profile16.Relations2d.AddKeypoint"
12913: profile16.Relations2d.AddKeypoint(line19, 1, line20, 0)
12914: stepName = "profile16.Relations2d.AddKeypoint"
12915: profile16.Relations2d.AddKeypoint(line20, 1, line17, 0)
12916: stepName = "profile16.Relations2d.AddFix"
12917: profile16.Relations2d.AddFix(line17)
12918: stepName = "profile16.Relations2d.AddFix"
12919: profile16.Relations2d.AddFix(line19)
12920: stepName = "profile16.Dimensions.Constraint"
12921: profile16.Dimensions.Constraint = False
12922: stepName = "profile16.Dimensions.AddLength"
12923: dimension21 = profile16.Dimensions.AddLength(line17)
12924: stepName = "profile16.Dimensions.AddLength"
12925: dimension22 = profile16.Dimensions.AddLength(line18)
12926: stepName = "profile16.End"
12927: validation23 = profile16.[End](1)
12928: If CInt(validation23) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation23))
12929: stepName = "profile16.Visible"
12930: profile16.Visible = False
12931: stepName = "helpers.BodyVolume"
12932: volume25 = BodyVolume(doc)
12933: stepName = "model.ExtrudedProtrusions.AddFinite"
12934: feature24 = model.ExtrudedProtrusions.AddFinite(profile16, 1, PlaneSide(plane14, 1, 2), 0.005)
12935: stepName = "helpers.CheckFeature"
12936: CheckFeature(doc, feature24, volume25, "add", "model.ExtrudedProtrusions.AddFinite", False)
12937: stepName = "helpers.EdgeAt"
12938: edge26 = EdgeAt(model, -0.0025, 0.0175, 0.0025, 1)
12939: stepName = "helpers.EdgeAt"
12940: edge27 = EdgeAt(model, -0.0025, 0.0175, 0.0075, 1)
12941: stepName = "helpers.EdgeAt"
12942: edge28 = EdgeAt(model, 0.0025, 0.0175, 0.0025, 1)
12943: stepName = "helpers.EdgeAt"
12944: edge29 = EdgeAt(model, 0.0025, 0.0175, 0.0075, 1)
12945: stepName = "helpers.BodyVolume"
12946: volume31 = BodyVolume(doc)
12947: stepName = "model.Rounds.Add"
12948: array276 = TypedArray("Edge", New Object() {edge26, edge27, edge28, edge29})
12949: array277 = TypedArray("Double", New Object() {0.001, 0.001, 0.001, 0.001})
12950: round30 = model.Rounds.Add(4, array276, array277)
12951: stepName = "helpers.CheckFeature"
12952: CheckFeature(doc, round30, volume31, "change", "model.Rounds.Add", False)
12953: stepName = "helpers.BasePlane"
12954: plane32 = BasePlane(doc, "XZ")
12955: stepName = "helpers.BodyVolume"
12956: volume34 = BodyVolume(doc)
12957: stepName = "model.MirrorCopies.Add"
12958: array278 = TypedArray("Object", New Object() {feature24, round30})
12959: mirror33 = model.MirrorCopies.Add(plane32, 2, array278)
12960: stepName = "helpers.CheckFeature"
12961: CheckFeature(doc, mirror33, volume34, "change", "model.MirrorCopies.Add", False)
            Case "X14b"
12963: stepName = "helpers.BasePlane"
12964: plane1 = BasePlane(doc, "XY")
12965: stepName = "doc.ProfileSets.Add"
12966: ps2 = doc.ProfileSets.Add()
12967: stepName = "ps2.Profiles.Add"
12968: profile3 = ps2.Profiles.Add(plane1)
12969: stepName = "profile3.Lines2d.AddBy2Points"
12970: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
12971: stepName = "profile3.Lines2d.AddBy2Points"
12972: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
12973: stepName = "profile3.Lines2d.AddBy2Points"
12974: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
12975: stepName = "profile3.Lines2d.AddBy2Points"
12976: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
12977: stepName = "profile3.Relations2d.AddKeypoint"
12978: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
12979: stepName = "profile3.Relations2d.AddKeypoint"
12980: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
12981: stepName = "profile3.Relations2d.AddKeypoint"
12982: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
12983: stepName = "profile3.Relations2d.AddKeypoint"
12984: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
12985: stepName = "profile3.Relations2d.AddFix"
12986: profile3.Relations2d.AddFix(line4)
12987: stepName = "profile3.Relations2d.AddFix"
12988: profile3.Relations2d.AddFix(line6)
12989: stepName = "profile3.Dimensions.Constraint"
12990: profile3.Dimensions.Constraint = False
12991: stepName = "profile3.Dimensions.AddLength"
12992: dimension8 = profile3.Dimensions.AddLength(line4)
12993: stepName = "profile3.Dimensions.AddLength"
12994: dimension9 = profile3.Dimensions.AddLength(line5)
12995: stepName = "profile3.End"
12996: validation10 = profile3.[End](12)
12997: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
12998: stepName = "profile3.Visible"
12999: profile3.Visible = False
13000: stepName = "helpers.BodyVolume"
13001: volume11 = BodyVolume(doc)
13002: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
13003: array279 = TypedArray("Profile", New Object() {profile3})
13004: model = doc.Models.AddFiniteExtrudedProtrusion(1, array279, PlaneSide(plane1, 2, 2), 0.01)
13005: stepName = "helpers.CheckFeature"
13006: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
13007: stepName = "model.ExtrudedProtrusions.Item"
13008: feature12 = model.ExtrudedProtrusions.Item(1)
13009: stepName = "helpers.FaceAt"
13010: face13 = FaceAt(model, 0.0, 0.015, 0.005, 0, 1, 0)
13011: stepName = "doc.RefPlanes.AddParallelByDistance"
13012: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
13013: stepName = "doc.ProfileSets.Add"
13014: ps15 = doc.ProfileSets.Add()
13015: stepName = "ps15.Profiles.Add"
13016: profile16 = ps15.Profiles.Add(plane14)
13017: stepName = "profile16.Lines2d.AddBy2Points"
13018: line17 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, -0.0025, 0.015, 0.0025, 0), Coordinate(profile16, -0.0025, 0.015, 0.0025, 1), Coordinate(profile16, 0.0025, 0.015, 0.0025, 0), Coordinate(profile16, 0.0025, 0.015, 0.0025, 1))
13019: stepName = "profile16.Lines2d.AddBy2Points"
13020: line18 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, 0.0025, 0.015, 0.0025, 0), Coordinate(profile16, 0.0025, 0.015, 0.0025, 1), Coordinate(profile16, 0.0025, 0.015, 0.0075, 0), Coordinate(profile16, 0.0025, 0.015, 0.0075, 1))
13021: stepName = "profile16.Lines2d.AddBy2Points"
13022: line19 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, 0.0025, 0.015, 0.0075, 0), Coordinate(profile16, 0.0025, 0.015, 0.0075, 1), Coordinate(profile16, -0.0025, 0.015, 0.0075, 0), Coordinate(profile16, -0.0025, 0.015, 0.0075, 1))
13023: stepName = "profile16.Lines2d.AddBy2Points"
13024: line20 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, -0.0025, 0.015, 0.0075, 0), Coordinate(profile16, -0.0025, 0.015, 0.0075, 1), Coordinate(profile16, -0.0025, 0.015, 0.0025, 0), Coordinate(profile16, -0.0025, 0.015, 0.0025, 1))
13025: stepName = "profile16.Relations2d.AddKeypoint"
13026: profile16.Relations2d.AddKeypoint(line17, 1, line18, 0)
13027: stepName = "profile16.Relations2d.AddKeypoint"
13028: profile16.Relations2d.AddKeypoint(line18, 1, line19, 0)
13029: stepName = "profile16.Relations2d.AddKeypoint"
13030: profile16.Relations2d.AddKeypoint(line19, 1, line20, 0)
13031: stepName = "profile16.Relations2d.AddKeypoint"
13032: profile16.Relations2d.AddKeypoint(line20, 1, line17, 0)
13033: stepName = "profile16.Relations2d.AddFix"
13034: profile16.Relations2d.AddFix(line17)
13035: stepName = "profile16.Relations2d.AddFix"
13036: profile16.Relations2d.AddFix(line19)
13037: stepName = "profile16.Dimensions.Constraint"
13038: profile16.Dimensions.Constraint = False
13039: stepName = "profile16.Dimensions.AddLength"
13040: dimension21 = profile16.Dimensions.AddLength(line17)
13041: stepName = "profile16.Dimensions.AddLength"
13042: dimension22 = profile16.Dimensions.AddLength(line18)
13043: stepName = "profile16.End"
13044: validation23 = profile16.[End](1)
13045: If CInt(validation23) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation23))
13046: stepName = "profile16.Visible"
13047: profile16.Visible = False
13048: stepName = "helpers.BodyVolume"
13049: volume25 = BodyVolume(doc)
13050: stepName = "model.ExtrudedProtrusions.AddFinite"
13051: feature24 = model.ExtrudedProtrusions.AddFinite(profile16, 1, PlaneSide(plane14, 1, 2), 0.005)
13052: stepName = "helpers.CheckFeature"
13053: CheckFeature(doc, feature24, volume25, "add", "model.ExtrudedProtrusions.AddFinite", False)
13054: stepName = "helpers.EdgeAt"
13055: edge26 = EdgeAt(model, -0.0025, 0.0175, 0.0025, 1)
13056: stepName = "helpers.EdgeAt"
13057: edge27 = EdgeAt(model, -0.0025, 0.0175, 0.0075, 1)
13058: stepName = "helpers.EdgeAt"
13059: edge28 = EdgeAt(model, 0.0025, 0.0175, 0.0025, 1)
13060: stepName = "helpers.EdgeAt"
13061: edge29 = EdgeAt(model, 0.0025, 0.0175, 0.0075, 1)
13062: stepName = "helpers.BodyVolume"
13063: volume31 = BodyVolume(doc)
13064: stepName = "model.Rounds.Add"
13065: array280 = TypedArray("Edge", New Object() {edge26, edge27, edge28, edge29})
13066: array281 = TypedArray("Double", New Object() {0.001, 0.001, 0.001, 0.001})
13067: round30 = model.Rounds.Add(4, array280, array281)
13068: stepName = "helpers.CheckFeature"
13069: CheckFeature(doc, round30, volume31, "change", "model.Rounds.Add", False)
13070: stepName = "helpers.BasePlane"
13071: plane32 = BasePlane(doc, "XZ")
13072: stepName = "helpers.BodyVolume"
13073: volume34 = BodyVolume(doc)
13074: stepName = "model.MirrorCopies.Add"
13075: array282 = TypedArray("ExtrudedProtrusion", New Object() {feature24})
13076: mirror33 = model.MirrorCopies.Add(plane32, 1, array282)
13077: stepName = "helpers.CheckFeature"
13078: CheckFeature(doc, mirror33, volume34, "add", "model.MirrorCopies.Add", False)
            Case "X15a"
13080: stepName = "helpers.BasePlane"
13081: plane1 = BasePlane(doc, "XY")
13082: stepName = "doc.ProfileSets.Add"
13083: ps2 = doc.ProfileSets.Add()
13084: stepName = "ps2.Profiles.Add"
13085: profile3 = ps2.Profiles.Add(plane1)
13086: stepName = "profile3.Lines2d.AddBy2Points"
13087: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
13088: stepName = "profile3.Lines2d.AddBy2Points"
13089: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
13090: stepName = "profile3.Lines2d.AddBy2Points"
13091: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
13092: stepName = "profile3.Lines2d.AddBy2Points"
13093: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
13094: stepName = "profile3.Relations2d.AddKeypoint"
13095: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
13096: stepName = "profile3.Relations2d.AddKeypoint"
13097: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
13098: stepName = "profile3.Relations2d.AddKeypoint"
13099: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
13100: stepName = "profile3.Relations2d.AddKeypoint"
13101: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
13102: stepName = "profile3.Relations2d.AddFix"
13103: profile3.Relations2d.AddFix(line4)
13104: stepName = "profile3.Relations2d.AddFix"
13105: profile3.Relations2d.AddFix(line6)
13106: stepName = "profile3.Dimensions.Constraint"
13107: profile3.Dimensions.Constraint = False
13108: stepName = "profile3.Dimensions.AddLength"
13109: dimension8 = profile3.Dimensions.AddLength(line4)
13110: stepName = "profile3.Dimensions.AddLength"
13111: dimension9 = profile3.Dimensions.AddLength(line5)
13112: stepName = "profile3.End"
13113: validation10 = profile3.[End](12)
13114: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
13115: stepName = "profile3.Visible"
13116: profile3.Visible = False
13117: stepName = "helpers.BodyVolume"
13118: volume11 = BodyVolume(doc)
13119: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
13120: array283 = TypedArray("Profile", New Object() {profile3})
13121: model = doc.Models.AddFiniteExtrudedProtrusion(1, array283, PlaneSide(plane1, 2, 2), 0.01)
13122: stepName = "helpers.CheckFeature"
13123: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
13124: stepName = "model.ExtrudedProtrusions.Item"
13125: feature12 = model.ExtrudedProtrusions.Item(1)
13126: stepName = "helpers.EdgeAt"
13127: edge13 = EdgeAt(model, 0.01, 0.0, 0.01, 1)
13128: stepName = "helpers.BodyVolume"
13129: volume15 = BodyVolume(doc)
13130: stepName = "model.Chamfers.AddEqualSetback"
13131: array284 = TypedArray("Edge", New Object() {edge13})
13132: chamfer14 = model.Chamfers.AddEqualSetback(1, array284, 0.001)
13133: stepName = "helpers.CheckFeature"
13134: CheckFeature(doc, chamfer14, volume15, "change", "model.Chamfers.AddEqualSetback", False)
13135: stepName = "helpers.EdgeAt"
13136: edge16 = EdgeAt(model, 0.01, 0.015, 0.005, 2)
13137: stepName = "helpers.BodyVolume"
13138: volume18 = BodyVolume(doc)
13139: stepName = "model.Rounds.Add"
13140: array285 = TypedArray("Edge", New Object() {edge16})
13141: array286 = TypedArray("Double", New Object() {0.002})
13142: round17 = model.Rounds.Add(1, array285, array286)
13143: stepName = "helpers.CheckFeature"
13144: CheckFeature(doc, round17, volume18, "change", "model.Rounds.Add", False)
            Case "X15b"
13146: stepName = "helpers.BasePlane"
13147: plane1 = BasePlane(doc, "XY")
13148: stepName = "doc.ProfileSets.Add"
13149: ps2 = doc.ProfileSets.Add()
13150: stepName = "ps2.Profiles.Add"
13151: profile3 = ps2.Profiles.Add(plane1)
13152: stepName = "profile3.Lines2d.AddBy2Points"
13153: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
13154: stepName = "profile3.Lines2d.AddBy2Points"
13155: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
13156: stepName = "profile3.Lines2d.AddBy2Points"
13157: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
13158: stepName = "profile3.Lines2d.AddBy2Points"
13159: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
13160: stepName = "profile3.Relations2d.AddKeypoint"
13161: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
13162: stepName = "profile3.Relations2d.AddKeypoint"
13163: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
13164: stepName = "profile3.Relations2d.AddKeypoint"
13165: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
13166: stepName = "profile3.Relations2d.AddKeypoint"
13167: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
13168: stepName = "profile3.Relations2d.AddFix"
13169: profile3.Relations2d.AddFix(line4)
13170: stepName = "profile3.Relations2d.AddFix"
13171: profile3.Relations2d.AddFix(line6)
13172: stepName = "profile3.Dimensions.Constraint"
13173: profile3.Dimensions.Constraint = False
13174: stepName = "profile3.Dimensions.AddLength"
13175: dimension8 = profile3.Dimensions.AddLength(line4)
13176: stepName = "profile3.Dimensions.AddLength"
13177: dimension9 = profile3.Dimensions.AddLength(line5)
13178: stepName = "profile3.End"
13179: validation10 = profile3.[End](12)
13180: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
13181: stepName = "profile3.Visible"
13182: profile3.Visible = False
13183: stepName = "helpers.BodyVolume"
13184: volume11 = BodyVolume(doc)
13185: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
13186: array287 = TypedArray("Profile", New Object() {profile3})
13187: model = doc.Models.AddFiniteExtrudedProtrusion(1, array287, PlaneSide(plane1, 2, 2), 0.01)
13188: stepName = "helpers.CheckFeature"
13189: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
13190: stepName = "model.ExtrudedProtrusions.Item"
13191: feature12 = model.ExtrudedProtrusions.Item(1)
13192: stepName = "helpers.EdgeAt"
13193: edge13 = EdgeAt(model, 0.01, 0.015, 0.005, 2)
13194: stepName = "helpers.BodyVolume"
13195: volume15 = BodyVolume(doc)
13196: stepName = "model.Rounds.Add"
13197: array288 = TypedArray("Edge", New Object() {edge13})
13198: array289 = TypedArray("Double", New Object() {0.002})
13199: round14 = model.Rounds.Add(1, array288, array289)
13200: stepName = "helpers.CheckFeature"
13201: CheckFeature(doc, round14, volume15, "change", "model.Rounds.Add", False)
            Case "E01a"
13203: stepName = "helpers.BasePlane"
13204: plane1 = BasePlane(doc, "XY")
13205: stepName = "doc.RefPlanes.AddParallelByDistance"
13206: plane2 = doc.RefPlanes.AddParallelByDistance(plane1, 0.012, PlaneSide(plane1, 2, 2))
13207: stepName = "helpers.BasePlane"
13208: plane3 = BasePlane(doc, "XY")
13209: stepName = "doc.RefPlanes.AddParallelByDistance"
13210: plane4 = doc.RefPlanes.AddParallelByDistance(plane3, 0.003, PlaneSide(plane3, 2, 1))
13211: stepName = "helpers.BasePlane"
13212: plane5 = BasePlane(doc, "XY")
13213: stepName = "doc.ProfileSets.Add"
13214: ps6 = doc.ProfileSets.Add()
13215: stepName = "ps6.Profiles.Add"
13216: profile7 = ps6.Profiles.Add(plane5)
13217: stepName = "profile7.Lines2d.AddBy2Points"
13218: line8 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, -0.01, -0.015, 0.0, 0), Coordinate(profile7, -0.01, -0.015, 0.0, 1), Coordinate(profile7, 0.01, -0.015, 0.0, 0), Coordinate(profile7, 0.01, -0.015, 0.0, 1))
13219: stepName = "profile7.Lines2d.AddBy2Points"
13220: line9 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, 0.01, -0.015, 0.0, 0), Coordinate(profile7, 0.01, -0.015, 0.0, 1), Coordinate(profile7, 0.01, 0.015, 0.0, 0), Coordinate(profile7, 0.01, 0.015, 0.0, 1))
13221: stepName = "profile7.Lines2d.AddBy2Points"
13222: line10 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, 0.01, 0.015, 0.0, 0), Coordinate(profile7, 0.01, 0.015, 0.0, 1), Coordinate(profile7, -0.01, 0.015, 0.0, 0), Coordinate(profile7, -0.01, 0.015, 0.0, 1))
13223: stepName = "profile7.Lines2d.AddBy2Points"
13224: line11 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, -0.01, 0.015, 0.0, 0), Coordinate(profile7, -0.01, 0.015, 0.0, 1), Coordinate(profile7, -0.01, -0.015, 0.0, 0), Coordinate(profile7, -0.01, -0.015, 0.0, 1))
13225: stepName = "profile7.Relations2d.AddKeypoint"
13226: profile7.Relations2d.AddKeypoint(line8, 1, line9, 0)
13227: stepName = "profile7.Relations2d.AddKeypoint"
13228: profile7.Relations2d.AddKeypoint(line9, 1, line10, 0)
13229: stepName = "profile7.Relations2d.AddKeypoint"
13230: profile7.Relations2d.AddKeypoint(line10, 1, line11, 0)
13231: stepName = "profile7.Relations2d.AddKeypoint"
13232: profile7.Relations2d.AddKeypoint(line11, 1, line8, 0)
13233: stepName = "profile7.Relations2d.AddFix"
13234: profile7.Relations2d.AddFix(line8)
13235: stepName = "profile7.Relations2d.AddFix"
13236: profile7.Relations2d.AddFix(line10)
13237: stepName = "profile7.Dimensions.Constraint"
13238: profile7.Dimensions.Constraint = False
13239: stepName = "profile7.Dimensions.AddLength"
13240: dimension12 = profile7.Dimensions.AddLength(line8)
13241: stepName = "profile7.Dimensions.AddLength"
13242: dimension13 = profile7.Dimensions.AddLength(line9)
13243: stepName = "profile7.End"
13244: validation14 = profile7.[End](12)
13245: If CInt(validation14) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation14))
13246: stepName = "profile7.Visible"
13247: profile7.Visible = False
13248: stepName = "helpers.BodyVolume"
13249: volume15 = BodyVolume(doc)
13250: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
13251: array290 = TypedArray("Profile", New Object() {profile7})
13252: model = doc.Models.AddFiniteExtrudedProtrusion(1, array290, PlaneSide(plane5, 2, 2), 0.01)
13253: stepName = "helpers.CheckFeature"
13254: CheckFeature(doc, model, volume15, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
13255: stepName = "model.ExtrudedProtrusions.Item"
13256: feature16 = model.ExtrudedProtrusions.Item(1)
            Case "E01b"
13258: stepName = "helpers.BasePlane"
13259: plane1 = BasePlane(doc, "XY")
13260: stepName = "doc.RefPlanes.AddParallelByDistance"
13261: plane2 = doc.RefPlanes.AddParallelByDistance(plane1, 0.012, PlaneSide(plane1, 2, 2))
13262: stepName = "helpers.BasePlane"
13263: plane3 = BasePlane(doc, "XY")
13264: stepName = "doc.RefPlanes.AddParallelByDistance"
13265: plane4 = doc.RefPlanes.AddParallelByDistance(plane3, 0.003, PlaneSide(plane3, 2, 1))
13266: stepName = "helpers.BasePlane"
13267: plane5 = BasePlane(doc, "XY")
13268: stepName = "doc.ProfileSets.Add"
13269: ps6 = doc.ProfileSets.Add()
13270: stepName = "ps6.Profiles.Add"
13271: profile7 = ps6.Profiles.Add(plane5)
13272: stepName = "profile7.Lines2d.AddBy2Points"
13273: line8 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, -0.01, -0.015, 0.0, 0), Coordinate(profile7, -0.01, -0.015, 0.0, 1), Coordinate(profile7, 0.01, -0.015, 0.0, 0), Coordinate(profile7, 0.01, -0.015, 0.0, 1))
13274: stepName = "profile7.Lines2d.AddBy2Points"
13275: line9 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, 0.01, -0.015, 0.0, 0), Coordinate(profile7, 0.01, -0.015, 0.0, 1), Coordinate(profile7, 0.01, 0.015, 0.0, 0), Coordinate(profile7, 0.01, 0.015, 0.0, 1))
13276: stepName = "profile7.Lines2d.AddBy2Points"
13277: line10 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, 0.01, 0.015, 0.0, 0), Coordinate(profile7, 0.01, 0.015, 0.0, 1), Coordinate(profile7, -0.01, 0.015, 0.0, 0), Coordinate(profile7, -0.01, 0.015, 0.0, 1))
13278: stepName = "profile7.Lines2d.AddBy2Points"
13279: line11 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, -0.01, 0.015, 0.0, 0), Coordinate(profile7, -0.01, 0.015, 0.0, 1), Coordinate(profile7, -0.01, -0.015, 0.0, 0), Coordinate(profile7, -0.01, -0.015, 0.0, 1))
13280: stepName = "profile7.Relations2d.AddKeypoint"
13281: profile7.Relations2d.AddKeypoint(line8, 1, line9, 0)
13282: stepName = "profile7.Relations2d.AddKeypoint"
13283: profile7.Relations2d.AddKeypoint(line9, 1, line10, 0)
13284: stepName = "profile7.Relations2d.AddKeypoint"
13285: profile7.Relations2d.AddKeypoint(line10, 1, line11, 0)
13286: stepName = "profile7.Relations2d.AddKeypoint"
13287: profile7.Relations2d.AddKeypoint(line11, 1, line8, 0)
13288: stepName = "profile7.Relations2d.AddFix"
13289: profile7.Relations2d.AddFix(line8)
13290: stepName = "profile7.Relations2d.AddFix"
13291: profile7.Relations2d.AddFix(line10)
13292: stepName = "profile7.Dimensions.Constraint"
13293: profile7.Dimensions.Constraint = False
13294: stepName = "profile7.Dimensions.AddLength"
13295: dimension12 = profile7.Dimensions.AddLength(line8)
13296: stepName = "profile7.Dimensions.AddLength"
13297: dimension13 = profile7.Dimensions.AddLength(line9)
13298: stepName = "profile7.End"
13299: validation14 = profile7.[End](12)
13300: If CInt(validation14) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation14))
13301: stepName = "profile7.Visible"
13302: profile7.Visible = False
13303: stepName = "helpers.BodyVolume"
13304: volume15 = BodyVolume(doc)
13305: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
13306: array291 = TypedArray("Profile", New Object() {profile7})
13307: model = doc.Models.AddFiniteExtrudedProtrusion(1, array291, PlaneSide(plane5, 2, 3), 0.01)
13308: stepName = "helpers.CheckFeature"
13309: CheckFeature(doc, model, volume15, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
13310: stepName = "model.ExtrudedProtrusions.Item"
13311: feature16 = model.ExtrudedProtrusions.Item(1)
            Case "E01c"
13313: stepName = "helpers.BasePlane"
13314: plane1 = BasePlane(doc, "XY")
13315: stepName = "doc.RefPlanes.AddParallelByDistance"
13316: plane2 = doc.RefPlanes.AddParallelByDistance(plane1, 0.012, PlaneSide(plane1, 2, 2))
13317: stepName = "helpers.BasePlane"
13318: plane3 = BasePlane(doc, "XY")
13319: stepName = "doc.RefPlanes.AddParallelByDistance"
13320: plane4 = doc.RefPlanes.AddParallelByDistance(plane3, 0.003, PlaneSide(plane3, 2, 1))
13321: stepName = "helpers.BasePlane"
13322: plane5 = BasePlane(doc, "XY")
13323: stepName = "doc.ProfileSets.Add"
13324: ps6 = doc.ProfileSets.Add()
13325: stepName = "ps6.Profiles.Add"
13326: profile7 = ps6.Profiles.Add(plane5)
13327: stepName = "profile7.Lines2d.AddBy2Points"
13328: line8 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, -0.01, -0.015, 0.0, 0), Coordinate(profile7, -0.01, -0.015, 0.0, 1), Coordinate(profile7, 0.01, -0.015, 0.0, 0), Coordinate(profile7, 0.01, -0.015, 0.0, 1))
13329: stepName = "profile7.Lines2d.AddBy2Points"
13330: line9 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, 0.01, -0.015, 0.0, 0), Coordinate(profile7, 0.01, -0.015, 0.0, 1), Coordinate(profile7, 0.01, 0.015, 0.0, 0), Coordinate(profile7, 0.01, 0.015, 0.0, 1))
13331: stepName = "profile7.Lines2d.AddBy2Points"
13332: line10 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, 0.01, 0.015, 0.0, 0), Coordinate(profile7, 0.01, 0.015, 0.0, 1), Coordinate(profile7, -0.01, 0.015, 0.0, 0), Coordinate(profile7, -0.01, 0.015, 0.0, 1))
13333: stepName = "profile7.Lines2d.AddBy2Points"
13334: line11 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, -0.01, 0.015, 0.0, 0), Coordinate(profile7, -0.01, 0.015, 0.0, 1), Coordinate(profile7, -0.01, -0.015, 0.0, 0), Coordinate(profile7, -0.01, -0.015, 0.0, 1))
13335: stepName = "profile7.Relations2d.AddKeypoint"
13336: profile7.Relations2d.AddKeypoint(line8, 1, line9, 0)
13337: stepName = "profile7.Relations2d.AddKeypoint"
13338: profile7.Relations2d.AddKeypoint(line9, 1, line10, 0)
13339: stepName = "profile7.Relations2d.AddKeypoint"
13340: profile7.Relations2d.AddKeypoint(line10, 1, line11, 0)
13341: stepName = "profile7.Relations2d.AddKeypoint"
13342: profile7.Relations2d.AddKeypoint(line11, 1, line8, 0)
13343: stepName = "profile7.Relations2d.AddFix"
13344: profile7.Relations2d.AddFix(line8)
13345: stepName = "profile7.Relations2d.AddFix"
13346: profile7.Relations2d.AddFix(line10)
13347: stepName = "profile7.Dimensions.Constraint"
13348: profile7.Dimensions.Constraint = False
13349: stepName = "profile7.Dimensions.AddLength"
13350: dimension12 = profile7.Dimensions.AddLength(line8)
13351: stepName = "profile7.Dimensions.AddLength"
13352: dimension13 = profile7.Dimensions.AddLength(line9)
13353: stepName = "profile7.End"
13354: validation14 = profile7.[End](12)
13355: If CInt(validation14) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation14))
13356: stepName = "profile7.Visible"
13357: profile7.Visible = False
13358: stepName = "helpers.BodyVolume"
13359: volume15 = BodyVolume(doc)
13360: stepName = "helpers.ExtrudeTwoSided"
13361: model = ExtrudeTwoSided(doc, profile7, 0.01, 0.004)
13362: stepName = "helpers.CheckFeature"
13363: CheckFeature(doc, model, volume15, "add", "two-sided extrusion", True)
13364: stepName = "model.ExtrudedProtrusions.Item"
13365: feature16 = model.ExtrudedProtrusions.Item(1)
            Case "E01d"
13367: stepName = "helpers.BasePlane"
13368: plane1 = BasePlane(doc, "XY")
13369: stepName = "doc.RefPlanes.AddParallelByDistance"
13370: plane2 = doc.RefPlanes.AddParallelByDistance(plane1, 0.012, PlaneSide(plane1, 2, 2))
13371: stepName = "helpers.BasePlane"
13372: plane3 = BasePlane(doc, "XY")
13373: stepName = "doc.RefPlanes.AddParallelByDistance"
13374: plane4 = doc.RefPlanes.AddParallelByDistance(plane3, 0.003, PlaneSide(plane3, 2, 1))
13375: stepName = "helpers.BasePlane"
13376: plane5 = BasePlane(doc, "XY")
13377: stepName = "doc.ProfileSets.Add"
13378: ps6 = doc.ProfileSets.Add()
13379: stepName = "ps6.Profiles.Add"
13380: profile7 = ps6.Profiles.Add(plane5)
13381: stepName = "profile7.Lines2d.AddBy2Points"
13382: line8 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, -0.01, -0.015, 0.0, 0), Coordinate(profile7, -0.01, -0.015, 0.0, 1), Coordinate(profile7, 0.01, -0.015, 0.0, 0), Coordinate(profile7, 0.01, -0.015, 0.0, 1))
13383: stepName = "profile7.Lines2d.AddBy2Points"
13384: line9 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, 0.01, -0.015, 0.0, 0), Coordinate(profile7, 0.01, -0.015, 0.0, 1), Coordinate(profile7, 0.01, 0.015, 0.0, 0), Coordinate(profile7, 0.01, 0.015, 0.0, 1))
13385: stepName = "profile7.Lines2d.AddBy2Points"
13386: line10 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, 0.01, 0.015, 0.0, 0), Coordinate(profile7, 0.01, 0.015, 0.0, 1), Coordinate(profile7, -0.01, 0.015, 0.0, 0), Coordinate(profile7, -0.01, 0.015, 0.0, 1))
13387: stepName = "profile7.Lines2d.AddBy2Points"
13388: line11 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, -0.01, 0.015, 0.0, 0), Coordinate(profile7, -0.01, 0.015, 0.0, 1), Coordinate(profile7, -0.01, -0.015, 0.0, 0), Coordinate(profile7, -0.01, -0.015, 0.0, 1))
13389: stepName = "profile7.Relations2d.AddKeypoint"
13390: profile7.Relations2d.AddKeypoint(line8, 1, line9, 0)
13391: stepName = "profile7.Relations2d.AddKeypoint"
13392: profile7.Relations2d.AddKeypoint(line9, 1, line10, 0)
13393: stepName = "profile7.Relations2d.AddKeypoint"
13394: profile7.Relations2d.AddKeypoint(line10, 1, line11, 0)
13395: stepName = "profile7.Relations2d.AddKeypoint"
13396: profile7.Relations2d.AddKeypoint(line11, 1, line8, 0)
13397: stepName = "profile7.Relations2d.AddFix"
13398: profile7.Relations2d.AddFix(line8)
13399: stepName = "profile7.Relations2d.AddFix"
13400: profile7.Relations2d.AddFix(line10)
13401: stepName = "profile7.Dimensions.Constraint"
13402: profile7.Dimensions.Constraint = False
13403: stepName = "profile7.Dimensions.AddLength"
13404: dimension12 = profile7.Dimensions.AddLength(line8)
13405: stepName = "profile7.Dimensions.AddLength"
13406: dimension13 = profile7.Dimensions.AddLength(line9)
13407: stepName = "profile7.End"
13408: validation14 = profile7.[End](12)
13409: If CInt(validation14) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation14))
13410: stepName = "profile7.Visible"
13411: profile7.Visible = False
13412: stepName = "helpers.BasePlane"
13413: plane15 = BasePlane(doc, "XY")
13414: stepName = "doc.RefPlanes.AddParallelByDistance"
13415: plane16 = doc.RefPlanes.AddParallelByDistance(plane15, 0.012, PlaneSide(plane15, 2, 2))
13416: stepName = "helpers.BodyVolume"
13417: volume17 = BodyVolume(doc)
13418: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
13419: array292 = TypedArray("Profile", New Object() {profile7})
13420: model = doc.Models.AddFiniteExtrudedProtrusion(1, array292, PlaneSide(plane5, 2, 2), 0.01, System.Reflection.Missing.Value, System.Reflection.Missing.Value, plane5, plane16)
13421: stepName = "helpers.CheckFeature"
13422: CheckFeature(doc, model, volume17, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
13423: stepName = "model.ExtrudedProtrusions.Item"
13424: feature18 = model.ExtrudedProtrusions.Item(1)
            Case "E01e"
13426: stepName = "helpers.BasePlane"
13427: plane1 = BasePlane(doc, "XY")
13428: stepName = "doc.RefPlanes.AddParallelByDistance"
13429: plane2 = doc.RefPlanes.AddParallelByDistance(plane1, 0.012, PlaneSide(plane1, 2, 2))
13430: stepName = "helpers.BasePlane"
13431: plane3 = BasePlane(doc, "XY")
13432: stepName = "doc.RefPlanes.AddParallelByDistance"
13433: plane4 = doc.RefPlanes.AddParallelByDistance(plane3, 0.003, PlaneSide(plane3, 2, 1))
13434: stepName = "helpers.BasePlane"
13435: plane5 = BasePlane(doc, "XY")
13436: stepName = "doc.ProfileSets.Add"
13437: ps6 = doc.ProfileSets.Add()
13438: stepName = "ps6.Profiles.Add"
13439: profile7 = ps6.Profiles.Add(plane5)
13440: stepName = "profile7.Lines2d.AddBy2Points"
13441: line8 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, -0.01, -0.015, 0.0, 0), Coordinate(profile7, -0.01, -0.015, 0.0, 1), Coordinate(profile7, 0.01, -0.015, 0.0, 0), Coordinate(profile7, 0.01, -0.015, 0.0, 1))
13442: stepName = "profile7.Lines2d.AddBy2Points"
13443: line9 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, 0.01, -0.015, 0.0, 0), Coordinate(profile7, 0.01, -0.015, 0.0, 1), Coordinate(profile7, 0.01, 0.015, 0.0, 0), Coordinate(profile7, 0.01, 0.015, 0.0, 1))
13444: stepName = "profile7.Lines2d.AddBy2Points"
13445: line10 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, 0.01, 0.015, 0.0, 0), Coordinate(profile7, 0.01, 0.015, 0.0, 1), Coordinate(profile7, -0.01, 0.015, 0.0, 0), Coordinate(profile7, -0.01, 0.015, 0.0, 1))
13446: stepName = "profile7.Lines2d.AddBy2Points"
13447: line11 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, -0.01, 0.015, 0.0, 0), Coordinate(profile7, -0.01, 0.015, 0.0, 1), Coordinate(profile7, -0.01, -0.015, 0.0, 0), Coordinate(profile7, -0.01, -0.015, 0.0, 1))
13448: stepName = "profile7.Relations2d.AddKeypoint"
13449: profile7.Relations2d.AddKeypoint(line8, 1, line9, 0)
13450: stepName = "profile7.Relations2d.AddKeypoint"
13451: profile7.Relations2d.AddKeypoint(line9, 1, line10, 0)
13452: stepName = "profile7.Relations2d.AddKeypoint"
13453: profile7.Relations2d.AddKeypoint(line10, 1, line11, 0)
13454: stepName = "profile7.Relations2d.AddKeypoint"
13455: profile7.Relations2d.AddKeypoint(line11, 1, line8, 0)
13456: stepName = "profile7.Relations2d.AddFix"
13457: profile7.Relations2d.AddFix(line8)
13458: stepName = "profile7.Relations2d.AddFix"
13459: profile7.Relations2d.AddFix(line10)
13460: stepName = "profile7.Dimensions.Constraint"
13461: profile7.Dimensions.Constraint = False
13462: stepName = "profile7.Dimensions.AddLength"
13463: dimension12 = profile7.Dimensions.AddLength(line8)
13464: stepName = "profile7.Dimensions.AddLength"
13465: dimension13 = profile7.Dimensions.AddLength(line9)
13466: stepName = "profile7.End"
13467: validation14 = profile7.[End](12)
13468: If CInt(validation14) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation14))
13469: stepName = "profile7.Visible"
13470: profile7.Visible = False
13471: stepName = "helpers.BasePlane"
13472: plane15 = BasePlane(doc, "XY")
13473: stepName = "doc.RefPlanes.AddParallelByDistance"
13474: plane16 = doc.RefPlanes.AddParallelByDistance(plane15, 0.012, PlaneSide(plane15, 2, 2))
13475: stepName = "helpers.BasePlane"
13476: plane17 = BasePlane(doc, "XY")
13477: stepName = "doc.RefPlanes.AddParallelByDistance"
13478: plane18 = doc.RefPlanes.AddParallelByDistance(plane17, 0.003, PlaneSide(plane17, 2, 1))
13479: stepName = "helpers.BodyVolume"
13480: volume19 = BodyVolume(doc)
13481: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
13482: array293 = TypedArray("Profile", New Object() {profile7})
13483: model = doc.Models.AddFiniteExtrudedProtrusion(1, array293, PlaneSide(plane5, 2, 2), 0.01, System.Reflection.Missing.Value, System.Reflection.Missing.Value, plane18, plane16)
13484: stepName = "helpers.CheckFeature"
13485: CheckFeature(doc, model, volume19, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
13486: stepName = "model.ExtrudedProtrusions.Item"
13487: feature20 = model.ExtrudedProtrusions.Item(1)
            Case "E01f"
13489: stepName = "helpers.BasePlane"
13490: plane1 = BasePlane(doc, "XY")
13491: stepName = "doc.RefPlanes.AddParallelByDistance"
13492: plane2 = doc.RefPlanes.AddParallelByDistance(plane1, 0.012, PlaneSide(plane1, 2, 2))
13493: stepName = "helpers.BasePlane"
13494: plane3 = BasePlane(doc, "XY")
13495: stepName = "doc.RefPlanes.AddParallelByDistance"
13496: plane4 = doc.RefPlanes.AddParallelByDistance(plane3, 0.003, PlaneSide(plane3, 2, 1))
13497: stepName = "helpers.BasePlane"
13498: plane5 = BasePlane(doc, "XY")
13499: stepName = "doc.ProfileSets.Add"
13500: ps6 = doc.ProfileSets.Add()
13501: stepName = "ps6.Profiles.Add"
13502: profile7 = ps6.Profiles.Add(plane5)
13503: stepName = "profile7.Lines2d.AddBy2Points"
13504: line8 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, -0.01, -0.015, 0.0, 0), Coordinate(profile7, -0.01, -0.015, 0.0, 1), Coordinate(profile7, 0.01, -0.015, 0.0, 0), Coordinate(profile7, 0.01, -0.015, 0.0, 1))
13505: stepName = "profile7.Lines2d.AddBy2Points"
13506: line9 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, 0.01, -0.015, 0.0, 0), Coordinate(profile7, 0.01, -0.015, 0.0, 1), Coordinate(profile7, 0.01, 0.015, 0.0, 0), Coordinate(profile7, 0.01, 0.015, 0.0, 1))
13507: stepName = "profile7.Lines2d.AddBy2Points"
13508: line10 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, 0.01, 0.015, 0.0, 0), Coordinate(profile7, 0.01, 0.015, 0.0, 1), Coordinate(profile7, -0.01, 0.015, 0.0, 0), Coordinate(profile7, -0.01, 0.015, 0.0, 1))
13509: stepName = "profile7.Lines2d.AddBy2Points"
13510: line11 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, -0.01, 0.015, 0.0, 0), Coordinate(profile7, -0.01, 0.015, 0.0, 1), Coordinate(profile7, -0.01, -0.015, 0.0, 0), Coordinate(profile7, -0.01, -0.015, 0.0, 1))
13511: stepName = "profile7.Relations2d.AddKeypoint"
13512: profile7.Relations2d.AddKeypoint(line8, 1, line9, 0)
13513: stepName = "profile7.Relations2d.AddKeypoint"
13514: profile7.Relations2d.AddKeypoint(line9, 1, line10, 0)
13515: stepName = "profile7.Relations2d.AddKeypoint"
13516: profile7.Relations2d.AddKeypoint(line10, 1, line11, 0)
13517: stepName = "profile7.Relations2d.AddKeypoint"
13518: profile7.Relations2d.AddKeypoint(line11, 1, line8, 0)
13519: stepName = "profile7.Relations2d.AddFix"
13520: profile7.Relations2d.AddFix(line8)
13521: stepName = "profile7.Relations2d.AddFix"
13522: profile7.Relations2d.AddFix(line10)
13523: stepName = "profile7.Dimensions.Constraint"
13524: profile7.Dimensions.Constraint = False
13525: stepName = "profile7.Dimensions.AddLength"
13526: dimension12 = profile7.Dimensions.AddLength(line8)
13527: stepName = "profile7.Dimensions.AddLength"
13528: dimension13 = profile7.Dimensions.AddLength(line9)
13529: stepName = "profile7.End"
13530: validation14 = profile7.[End](12)
13531: If CInt(validation14) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation14))
13532: stepName = "profile7.Visible"
13533: profile7.Visible = False
13534: stepName = "helpers.BodyVolume"
13535: volume15 = BodyVolume(doc)
13536: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
13537: array294 = TypedArray("Profile", New Object() {profile7})
13538: model = doc.Models.AddFiniteExtrudedProtrusion(1, array294, PlaneSide(plane5, 2, 2), 0.01)
13539: stepName = "helpers.CheckFeature"
13540: CheckFeature(doc, model, volume15, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
13541: stepName = "model.ExtrudedProtrusions.Item"
13542: feature16 = model.ExtrudedProtrusions.Item(1)
13543: stepName = "helpers.BodyVolume"
13544: volume17 = BodyVolume(doc)
13545: stepName = "helpers.TaperExtrusion"
13546: TaperExtrusion(doc, feature16, 0.08726646259971647, True)
13547: stepName = "helpers.CheckFeature"
13548: CheckFeature(doc, model, volume17, "change", "taper", True)
            Case "E02a"
13550: stepName = "helpers.BasePlane"
13551: plane1 = BasePlane(doc, "XY")
13552: stepName = "doc.ProfileSets.Add"
13553: ps2 = doc.ProfileSets.Add()
13554: stepName = "ps2.Profiles.Add"
13555: profile3 = ps2.Profiles.Add(plane1)
13556: stepName = "profile3.Lines2d.AddBy2Points"
13557: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
13558: stepName = "profile3.Lines2d.AddBy2Points"
13559: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
13560: stepName = "profile3.Lines2d.AddBy2Points"
13561: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
13562: stepName = "profile3.Lines2d.AddBy2Points"
13563: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
13564: stepName = "profile3.Relations2d.AddKeypoint"
13565: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
13566: stepName = "profile3.Relations2d.AddKeypoint"
13567: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
13568: stepName = "profile3.Relations2d.AddKeypoint"
13569: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
13570: stepName = "profile3.Relations2d.AddKeypoint"
13571: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
13572: stepName = "profile3.Relations2d.AddFix"
13573: profile3.Relations2d.AddFix(line4)
13574: stepName = "profile3.Relations2d.AddFix"
13575: profile3.Relations2d.AddFix(line6)
13576: stepName = "profile3.Dimensions.Constraint"
13577: profile3.Dimensions.Constraint = False
13578: stepName = "profile3.Dimensions.AddLength"
13579: dimension8 = profile3.Dimensions.AddLength(line4)
13580: stepName = "profile3.Dimensions.AddLength"
13581: dimension9 = profile3.Dimensions.AddLength(line5)
13582: stepName = "profile3.End"
13583: validation10 = profile3.[End](12)
13584: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
13585: stepName = "profile3.Visible"
13586: profile3.Visible = False
13587: stepName = "helpers.BodyVolume"
13588: volume11 = BodyVolume(doc)
13589: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
13590: array295 = TypedArray("Profile", New Object() {profile3})
13591: model = doc.Models.AddFiniteExtrudedProtrusion(1, array295, PlaneSide(plane1, 2, 2), 0.01)
13592: stepName = "helpers.CheckFeature"
13593: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
13594: stepName = "model.ExtrudedProtrusions.Item"
13595: feature12 = model.ExtrudedProtrusions.Item(1)
13596: stepName = "helpers.BasePlane"
13597: plane13 = BasePlane(doc, "XY")
13598: stepName = "doc.ProfileSets.Add"
13599: ps14 = doc.ProfileSets.Add()
13600: stepName = "ps14.Profiles.Add"
13601: profile15 = ps14.Profiles.Add(plane13)
13602: stepName = "profile15.Circles2d.AddByCenterRadius"
13603: circle16 = profile15.Circles2d.AddByCenterRadius(Coordinate(profile15, 0.0, 0.0, 0.0, 0), Coordinate(profile15, 0.0, 0.0, 0.0, 1), 0.008)
13604: stepName = "profile15.Relations2d.AddFix"
13605: profile15.Relations2d.AddFix(circle16)
13606: stepName = "profile15.Dimensions.Constraint"
13607: profile15.Dimensions.Constraint = False
13608: stepName = "profile15.Dimensions.AddCircularDiameter"
13609: dimension17 = profile15.Dimensions.AddCircularDiameter(circle16)
13610: stepName = "profile15.End"
13611: validation18 = profile15.[End](12)
13612: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
13613: stepName = "profile15.Visible"
13614: profile15.Visible = False
13615: stepName = "helpers.NewBody"
13616: NewBody(doc, "Body3")
13617: stepName = "helpers.BodyVolume"
13618: volume19 = BodyVolume(doc)
13619: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
13620: array296 = TypedArray("Profile", New Object() {profile15})
13621: model = doc.Models.AddFiniteExtrudedProtrusion(1, array296, PlaneSide(plane13, 2, 2), 0.015)
13622: stepName = "helpers.CheckFeature"
13623: CheckFeature(doc, model, volume19, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
            Case "E02b"
13625: stepName = "helpers.BasePlane"
13626: plane1 = BasePlane(doc, "XY")
13627: stepName = "doc.ProfileSets.Add"
13628: ps2 = doc.ProfileSets.Add()
13629: stepName = "ps2.Profiles.Add"
13630: profile3 = ps2.Profiles.Add(plane1)
13631: stepName = "profile3.Lines2d.AddBy2Points"
13632: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
13633: stepName = "profile3.Lines2d.AddBy2Points"
13634: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
13635: stepName = "profile3.Lines2d.AddBy2Points"
13636: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
13637: stepName = "profile3.Lines2d.AddBy2Points"
13638: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
13639: stepName = "profile3.Relations2d.AddKeypoint"
13640: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
13641: stepName = "profile3.Relations2d.AddKeypoint"
13642: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
13643: stepName = "profile3.Relations2d.AddKeypoint"
13644: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
13645: stepName = "profile3.Relations2d.AddKeypoint"
13646: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
13647: stepName = "profile3.Relations2d.AddFix"
13648: profile3.Relations2d.AddFix(line4)
13649: stepName = "profile3.Relations2d.AddFix"
13650: profile3.Relations2d.AddFix(line6)
13651: stepName = "profile3.Dimensions.Constraint"
13652: profile3.Dimensions.Constraint = False
13653: stepName = "profile3.Dimensions.AddLength"
13654: dimension8 = profile3.Dimensions.AddLength(line4)
13655: stepName = "profile3.Dimensions.AddLength"
13656: dimension9 = profile3.Dimensions.AddLength(line5)
13657: stepName = "profile3.End"
13658: validation10 = profile3.[End](12)
13659: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
13660: stepName = "profile3.Visible"
13661: profile3.Visible = False
13662: stepName = "helpers.BodyVolume"
13663: volume11 = BodyVolume(doc)
13664: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
13665: array297 = TypedArray("Profile", New Object() {profile3})
13666: model = doc.Models.AddFiniteExtrudedProtrusion(1, array297, PlaneSide(plane1, 2, 2), 0.01)
13667: stepName = "helpers.CheckFeature"
13668: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
13669: stepName = "model.ExtrudedProtrusions.Item"
13670: feature12 = model.ExtrudedProtrusions.Item(1)
13671: stepName = "helpers.BasePlane"
13672: plane13 = BasePlane(doc, "XY")
13673: stepName = "doc.ProfileSets.Add"
13674: ps14 = doc.ProfileSets.Add()
13675: stepName = "ps14.Profiles.Add"
13676: profile15 = ps14.Profiles.Add(plane13)
13677: stepName = "profile15.Circles2d.AddByCenterRadius"
13678: circle16 = profile15.Circles2d.AddByCenterRadius(Coordinate(profile15, 0.0, 0.0, 0.0, 0), Coordinate(profile15, 0.0, 0.0, 0.0, 1), 0.008)
13679: stepName = "profile15.Relations2d.AddFix"
13680: profile15.Relations2d.AddFix(circle16)
13681: stepName = "profile15.Dimensions.Constraint"
13682: profile15.Dimensions.Constraint = False
13683: stepName = "profile15.Dimensions.AddCircularDiameter"
13684: dimension17 = profile15.Dimensions.AddCircularDiameter(circle16)
13685: stepName = "profile15.End"
13686: validation18 = profile15.[End](12)
13687: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
13688: stepName = "profile15.Visible"
13689: profile15.Visible = False
13690: stepName = "helpers.BodyVolume"
13691: volume20 = BodyVolume(doc)
13692: stepName = "model.ExtrudedProtrusions.AddFinite"
13693: feature19 = model.ExtrudedProtrusions.AddFinite(profile15, 1, PlaneSide(plane13, 2, 2), 0.015)
13694: stepName = "helpers.CheckFeature"
13695: CheckFeature(doc, feature19, volume20, "add", "model.ExtrudedProtrusions.AddFinite", False)
            Case "E02c"
13697: stepName = "helpers.BasePlane"
13698: plane1 = BasePlane(doc, "XY")
13699: stepName = "doc.ProfileSets.Add"
13700: ps2 = doc.ProfileSets.Add()
13701: stepName = "ps2.Profiles.Add"
13702: profile3 = ps2.Profiles.Add(plane1)
13703: stepName = "profile3.Lines2d.AddBy2Points"
13704: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
13705: stepName = "profile3.Lines2d.AddBy2Points"
13706: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
13707: stepName = "profile3.Lines2d.AddBy2Points"
13708: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
13709: stepName = "profile3.Lines2d.AddBy2Points"
13710: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
13711: stepName = "profile3.Relations2d.AddKeypoint"
13712: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
13713: stepName = "profile3.Relations2d.AddKeypoint"
13714: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
13715: stepName = "profile3.Relations2d.AddKeypoint"
13716: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
13717: stepName = "profile3.Relations2d.AddKeypoint"
13718: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
13719: stepName = "profile3.Relations2d.AddFix"
13720: profile3.Relations2d.AddFix(line4)
13721: stepName = "profile3.Relations2d.AddFix"
13722: profile3.Relations2d.AddFix(line6)
13723: stepName = "profile3.Dimensions.Constraint"
13724: profile3.Dimensions.Constraint = False
13725: stepName = "profile3.Dimensions.AddLength"
13726: dimension8 = profile3.Dimensions.AddLength(line4)
13727: stepName = "profile3.Dimensions.AddLength"
13728: dimension9 = profile3.Dimensions.AddLength(line5)
13729: stepName = "profile3.End"
13730: validation10 = profile3.[End](12)
13731: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
13732: stepName = "profile3.Visible"
13733: profile3.Visible = False
13734: stepName = "helpers.BodyVolume"
13735: volume11 = BodyVolume(doc)
13736: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
13737: array298 = TypedArray("Profile", New Object() {profile3})
13738: model = doc.Models.AddFiniteExtrudedProtrusion(1, array298, PlaneSide(plane1, 2, 2), 0.01)
13739: stepName = "helpers.CheckFeature"
13740: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
13741: stepName = "model.ExtrudedProtrusions.Item"
13742: feature12 = model.ExtrudedProtrusions.Item(1)
13743: stepName = "helpers.BasePlane"
13744: plane13 = BasePlane(doc, "XY")
13745: stepName = "doc.ProfileSets.Add"
13746: ps14 = doc.ProfileSets.Add()
13747: stepName = "ps14.Profiles.Add"
13748: profile15 = ps14.Profiles.Add(plane13)
13749: stepName = "profile15.Circles2d.AddByCenterRadius"
13750: circle16 = profile15.Circles2d.AddByCenterRadius(Coordinate(profile15, 0.0, 0.0, 0.0, 0), Coordinate(profile15, 0.0, 0.0, 0.0, 1), 0.008)
13751: stepName = "profile15.Relations2d.AddFix"
13752: profile15.Relations2d.AddFix(circle16)
13753: stepName = "profile15.Dimensions.Constraint"
13754: profile15.Dimensions.Constraint = False
13755: stepName = "profile15.Dimensions.AddCircularDiameter"
13756: dimension17 = profile15.Dimensions.AddCircularDiameter(circle16)
13757: stepName = "profile15.End"
13758: validation18 = profile15.[End](12)
13759: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
13760: stepName = "profile15.Visible"
13761: profile15.Visible = False
13762: stepName = "helpers.BodyVolume"
13763: volume20 = BodyVolume(doc)
13764: stepName = "model.ExtrudedCutouts.AddFinite"
13765: feature19 = model.ExtrudedCutouts.AddFinite(profile15, 1, PlaneSide(plane13, 2, 2), 0.015)
13766: stepName = "helpers.CheckFeature"
13767: CheckFeature(doc, feature19, volume20, "change", "model.ExtrudedCutouts.AddFinite", False)
            Case "E02d"
13769: stepName = "helpers.BasePlane"
13770: plane1 = BasePlane(doc, "XY")
13771: stepName = "doc.ProfileSets.Add"
13772: ps2 = doc.ProfileSets.Add()
13773: stepName = "ps2.Profiles.Add"
13774: profile3 = ps2.Profiles.Add(plane1)
13775: stepName = "profile3.Lines2d.AddBy2Points"
13776: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
13777: stepName = "profile3.Lines2d.AddBy2Points"
13778: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
13779: stepName = "profile3.Lines2d.AddBy2Points"
13780: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
13781: stepName = "profile3.Lines2d.AddBy2Points"
13782: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
13783: stepName = "profile3.Relations2d.AddKeypoint"
13784: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
13785: stepName = "profile3.Relations2d.AddKeypoint"
13786: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
13787: stepName = "profile3.Relations2d.AddKeypoint"
13788: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
13789: stepName = "profile3.Relations2d.AddKeypoint"
13790: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
13791: stepName = "profile3.Relations2d.AddFix"
13792: profile3.Relations2d.AddFix(line4)
13793: stepName = "profile3.Relations2d.AddFix"
13794: profile3.Relations2d.AddFix(line6)
13795: stepName = "profile3.Dimensions.Constraint"
13796: profile3.Dimensions.Constraint = False
13797: stepName = "profile3.Dimensions.AddLength"
13798: dimension8 = profile3.Dimensions.AddLength(line4)
13799: stepName = "profile3.Dimensions.AddLength"
13800: dimension9 = profile3.Dimensions.AddLength(line5)
13801: stepName = "profile3.End"
13802: validation10 = profile3.[End](12)
13803: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
13804: stepName = "profile3.Visible"
13805: profile3.Visible = False
13806: stepName = "helpers.BodyVolume"
13807: volume11 = BodyVolume(doc)
13808: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
13809: array299 = TypedArray("Profile", New Object() {profile3})
13810: model = doc.Models.AddFiniteExtrudedProtrusion(1, array299, PlaneSide(plane1, 2, 2), 0.01)
13811: stepName = "helpers.CheckFeature"
13812: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
13813: stepName = "model.ExtrudedProtrusions.Item"
13814: feature12 = model.ExtrudedProtrusions.Item(1)
13815: stepName = "helpers.BasePlane"
13816: plane13 = BasePlane(doc, "XY")
13817: stepName = "doc.ProfileSets.Add"
13818: ps14 = doc.ProfileSets.Add()
13819: stepName = "ps14.Profiles.Add"
13820: profile15 = ps14.Profiles.Add(plane13)
13821: stepName = "profile15.Circles2d.AddByCenterRadius"
13822: circle16 = profile15.Circles2d.AddByCenterRadius(Coordinate(profile15, 0.0, 0.0, 0.0, 0), Coordinate(profile15, 0.0, 0.0, 0.0, 1), 0.008)
13823: stepName = "profile15.Relations2d.AddFix"
13824: profile15.Relations2d.AddFix(circle16)
13825: stepName = "profile15.Dimensions.Constraint"
13826: profile15.Dimensions.Constraint = False
13827: stepName = "profile15.Dimensions.AddCircularDiameter"
13828: dimension17 = profile15.Dimensions.AddCircularDiameter(circle16)
13829: stepName = "profile15.End"
13830: validation18 = profile15.[End](12)
13831: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
13832: stepName = "profile15.Visible"
13833: profile15.Visible = False
13834: stepName = "helpers.NewBody"
13835: NewBody(doc, "Body3")
13836: stepName = "helpers.BodyVolume"
13837: volume19 = BodyVolume(doc)
13838: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
13839: array300 = TypedArray("Profile", New Object() {profile15})
13840: model = doc.Models.AddFiniteExtrudedProtrusion(1, array300, PlaneSide(plane13, 2, 2), 0.015)
13841: stepName = "helpers.CheckFeature"
13842: CheckFeature(doc, model, volume19, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
13843: stepName = "helpers.BodyVolume"
13844: volume20 = BodyVolume(doc)
13845: stepName = "helpers.IntersectBodies"
13846: IntersectBodies(doc, 1, 2)
13847: stepName = "helpers.CheckFeature"
13848: CheckFeature(doc, model, volume20, "change", "intersect", True)
            Case "E02e"
13850: stepName = "helpers.BasePlane"
13851: plane1 = BasePlane(doc, "XY")
13852: stepName = "doc.ProfileSets.Add"
13853: ps2 = doc.ProfileSets.Add()
13854: stepName = "ps2.Profiles.Add"
13855: profile3 = ps2.Profiles.Add(plane1)
13856: stepName = "profile3.Lines2d.AddBy2Points"
13857: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
13858: stepName = "profile3.Lines2d.AddBy2Points"
13859: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
13860: stepName = "profile3.Lines2d.AddBy2Points"
13861: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
13862: stepName = "profile3.Lines2d.AddBy2Points"
13863: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
13864: stepName = "profile3.Relations2d.AddKeypoint"
13865: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
13866: stepName = "profile3.Relations2d.AddKeypoint"
13867: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
13868: stepName = "profile3.Relations2d.AddKeypoint"
13869: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
13870: stepName = "profile3.Relations2d.AddKeypoint"
13871: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
13872: stepName = "profile3.Relations2d.AddFix"
13873: profile3.Relations2d.AddFix(line4)
13874: stepName = "profile3.Relations2d.AddFix"
13875: profile3.Relations2d.AddFix(line6)
13876: stepName = "profile3.Dimensions.Constraint"
13877: profile3.Dimensions.Constraint = False
13878: stepName = "profile3.Dimensions.AddLength"
13879: dimension8 = profile3.Dimensions.AddLength(line4)
13880: stepName = "profile3.Dimensions.AddLength"
13881: dimension9 = profile3.Dimensions.AddLength(line5)
13882: stepName = "profile3.End"
13883: validation10 = profile3.[End](12)
13884: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
13885: stepName = "profile3.Visible"
13886: profile3.Visible = False
13887: stepName = "helpers.BodyVolume"
13888: volume11 = BodyVolume(doc)
13889: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
13890: array301 = TypedArray("Profile", New Object() {profile3})
13891: model = doc.Models.AddFiniteExtrudedProtrusion(1, array301, PlaneSide(plane1, 2, 2), 0.01)
13892: stepName = "helpers.CheckFeature"
13893: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
13894: stepName = "model.ExtrudedProtrusions.Item"
13895: feature12 = model.ExtrudedProtrusions.Item(1)
13896: stepName = "helpers.BasePlane"
13897: plane13 = BasePlane(doc, "XY")
13898: stepName = "doc.ProfileSets.Add"
13899: ps14 = doc.ProfileSets.Add()
13900: stepName = "ps14.Profiles.Add"
13901: profile15 = ps14.Profiles.Add(plane13)
13902: stepName = "profile15.Circles2d.AddByCenterRadius"
13903: circle16 = profile15.Circles2d.AddByCenterRadius(Coordinate(profile15, 0.0, 0.0, 0.0, 0), Coordinate(profile15, 0.0, 0.0, 0.0, 1), 0.008)
13904: stepName = "profile15.Relations2d.AddFix"
13905: profile15.Relations2d.AddFix(circle16)
13906: stepName = "profile15.Dimensions.Constraint"
13907: profile15.Dimensions.Constraint = False
13908: stepName = "profile15.Dimensions.AddCircularDiameter"
13909: dimension17 = profile15.Dimensions.AddCircularDiameter(circle16)
13910: stepName = "profile15.End"
13911: validation18 = profile15.[End](12)
13912: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
13913: stepName = "profile15.Visible"
13914: profile15.Visible = False
13915: stepName = "helpers.BodyVolume"
13916: volume20 = BodyVolume(doc)
13917: stepName = "model.ExtrudedCutouts.AddThroughAll"
13918: feature19 = model.ExtrudedCutouts.AddThroughAll(profile15, 1, PlaneSide(plane13, 2, 2))
13919: stepName = "helpers.CheckFeature"
13920: CheckFeature(doc, feature19, volume20, "change", "model.ExtrudedCutouts.AddThroughAll", False)
            Case "E03a"
13922: stepName = "helpers.BasePlane"
13923: plane1 = BasePlane(doc, "XY")
13924: stepName = "doc.ProfileSets.Add"
13925: ps2 = doc.ProfileSets.Add()
13926: stepName = "ps2.Profiles.Add"
13927: profile3 = ps2.Profiles.Add(plane1)
13928: stepName = "profile3.Lines2d.AddBy2Points"
13929: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
13930: stepName = "profile3.Lines2d.AddBy2Points"
13931: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
13932: stepName = "profile3.Lines2d.AddBy2Points"
13933: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
13934: stepName = "profile3.Lines2d.AddBy2Points"
13935: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
13936: stepName = "profile3.Relations2d.AddKeypoint"
13937: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
13938: stepName = "profile3.Relations2d.AddKeypoint"
13939: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
13940: stepName = "profile3.Relations2d.AddKeypoint"
13941: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
13942: stepName = "profile3.Relations2d.AddKeypoint"
13943: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
13944: stepName = "profile3.Relations2d.AddFix"
13945: profile3.Relations2d.AddFix(line4)
13946: stepName = "profile3.Relations2d.AddFix"
13947: profile3.Relations2d.AddFix(line6)
13948: stepName = "profile3.Dimensions.Constraint"
13949: profile3.Dimensions.Constraint = False
13950: stepName = "profile3.Dimensions.AddLength"
13951: dimension8 = profile3.Dimensions.AddLength(line4)
13952: stepName = "profile3.Dimensions.AddLength"
13953: dimension9 = profile3.Dimensions.AddLength(line5)
13954: stepName = "profile3.End"
13955: validation10 = profile3.[End](12)
13956: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
13957: stepName = "profile3.Visible"
13958: profile3.Visible = False
13959: stepName = "helpers.BodyVolume"
13960: volume11 = BodyVolume(doc)
13961: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
13962: array302 = TypedArray("Profile", New Object() {profile3})
13963: model = doc.Models.AddFiniteExtrudedProtrusion(1, array302, PlaneSide(plane1, 2, 2), 0.01)
13964: stepName = "helpers.CheckFeature"
13965: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
13966: stepName = "model.ExtrudedProtrusions.Item"
13967: feature12 = model.ExtrudedProtrusions.Item(1)
13968: stepName = "helpers.BasePlane"
13969: plane13 = BasePlane(doc, "YZ")
13970: stepName = "doc.RefPlanes.AddParallelByDistance"
13971: plane14 = doc.RefPlanes.AddParallelByDistance(plane13, 0.03, PlaneSide(plane13, 0, 2))
13972: stepName = "helpers.BasePlane"
13973: plane15 = BasePlane(doc, "YZ")
13974: stepName = "doc.RefPlanes.AddParallelByDistance"
13975: plane16 = doc.RefPlanes.AddParallelByDistance(plane15, 0.03, PlaneSide(plane15, 0, 2))
13976: stepName = "helpers.SplitBody"
13977: SplitBody(doc, model, plane16)
            Case "E03b"
13979: stepName = "helpers.BasePlane"
13980: plane1 = BasePlane(doc, "XY")
13981: stepName = "doc.ProfileSets.Add"
13982: ps2 = doc.ProfileSets.Add()
13983: stepName = "ps2.Profiles.Add"
13984: profile3 = ps2.Profiles.Add(plane1)
13985: stepName = "profile3.Lines2d.AddBy2Points"
13986: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
13987: stepName = "profile3.Lines2d.AddBy2Points"
13988: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
13989: stepName = "profile3.Lines2d.AddBy2Points"
13990: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
13991: stepName = "profile3.Lines2d.AddBy2Points"
13992: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
13993: stepName = "profile3.Relations2d.AddKeypoint"
13994: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
13995: stepName = "profile3.Relations2d.AddKeypoint"
13996: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
13997: stepName = "profile3.Relations2d.AddKeypoint"
13998: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
13999: stepName = "profile3.Relations2d.AddKeypoint"
14000: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
14001: stepName = "profile3.Relations2d.AddFix"
14002: profile3.Relations2d.AddFix(line4)
14003: stepName = "profile3.Relations2d.AddFix"
14004: profile3.Relations2d.AddFix(line6)
14005: stepName = "profile3.Dimensions.Constraint"
14006: profile3.Dimensions.Constraint = False
14007: stepName = "profile3.Dimensions.AddLength"
14008: dimension8 = profile3.Dimensions.AddLength(line4)
14009: stepName = "profile3.Dimensions.AddLength"
14010: dimension9 = profile3.Dimensions.AddLength(line5)
14011: stepName = "profile3.End"
14012: validation10 = profile3.[End](12)
14013: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
14014: stepName = "profile3.Visible"
14015: profile3.Visible = False
14016: stepName = "helpers.BodyVolume"
14017: volume11 = BodyVolume(doc)
14018: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
14019: array303 = TypedArray("Profile", New Object() {profile3})
14020: model = doc.Models.AddFiniteExtrudedProtrusion(1, array303, PlaneSide(plane1, 2, 2), 0.01)
14021: stepName = "helpers.CheckFeature"
14022: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
14023: stepName = "model.ExtrudedProtrusions.Item"
14024: feature12 = model.ExtrudedProtrusions.Item(1)
14025: stepName = "helpers.BasePlane"
14026: plane13 = BasePlane(doc, "YZ")
14027: stepName = "doc.RefPlanes.AddParallelByDistance"
14028: plane14 = doc.RefPlanes.AddParallelByDistance(plane13, 0.03, PlaneSide(plane13, 0, 2))
14029: stepName = "helpers.BodyVolume"
14030: volume15 = BodyVolume(doc)
14031: stepName = "helpers.BasePlane"
14032: plane16 = BasePlane(doc, "YZ")
14033: stepName = "doc.RefPlanes.AddParallelByDistance"
14034: plane17 = doc.RefPlanes.AddParallelByDistance(plane16, 0.03, PlaneSide(plane16, 0, 2))
14035: stepName = "helpers.TrimBody"
14036: TrimBody(model, plane17, 5)
14037: stepName = "helpers.CheckFeature"
14038: CheckFeature(doc, model, volume15, "change", "trim", True)
            Case "E03c"
14040: stepName = "helpers.BasePlane"
14041: plane1 = BasePlane(doc, "XY")
14042: stepName = "doc.ProfileSets.Add"
14043: ps2 = doc.ProfileSets.Add()
14044: stepName = "ps2.Profiles.Add"
14045: profile3 = ps2.Profiles.Add(plane1)
14046: stepName = "profile3.Lines2d.AddBy2Points"
14047: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
14048: stepName = "profile3.Lines2d.AddBy2Points"
14049: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
14050: stepName = "profile3.Lines2d.AddBy2Points"
14051: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
14052: stepName = "profile3.Lines2d.AddBy2Points"
14053: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
14054: stepName = "profile3.Relations2d.AddKeypoint"
14055: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
14056: stepName = "profile3.Relations2d.AddKeypoint"
14057: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
14058: stepName = "profile3.Relations2d.AddKeypoint"
14059: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
14060: stepName = "profile3.Relations2d.AddKeypoint"
14061: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
14062: stepName = "profile3.Relations2d.AddFix"
14063: profile3.Relations2d.AddFix(line4)
14064: stepName = "profile3.Relations2d.AddFix"
14065: profile3.Relations2d.AddFix(line6)
14066: stepName = "profile3.Dimensions.Constraint"
14067: profile3.Dimensions.Constraint = False
14068: stepName = "profile3.Dimensions.AddLength"
14069: dimension8 = profile3.Dimensions.AddLength(line4)
14070: stepName = "profile3.Dimensions.AddLength"
14071: dimension9 = profile3.Dimensions.AddLength(line5)
14072: stepName = "profile3.End"
14073: validation10 = profile3.[End](12)
14074: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
14075: stepName = "profile3.Visible"
14076: profile3.Visible = False
14077: stepName = "helpers.BodyVolume"
14078: volume11 = BodyVolume(doc)
14079: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
14080: array304 = TypedArray("Profile", New Object() {profile3})
14081: model = doc.Models.AddFiniteExtrudedProtrusion(1, array304, PlaneSide(plane1, 2, 2), 0.01)
14082: stepName = "helpers.CheckFeature"
14083: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
14084: stepName = "model.ExtrudedProtrusions.Item"
14085: feature12 = model.ExtrudedProtrusions.Item(1)
14086: stepName = "helpers.BasePlane"
14087: plane13 = BasePlane(doc, "YZ")
14088: stepName = "doc.RefPlanes.AddParallelByDistance"
14089: plane14 = doc.RefPlanes.AddParallelByDistance(plane13, 0.03, PlaneSide(plane13, 0, 2))
14090: stepName = "helpers.BodyVolume"
14091: volume15 = BodyVolume(doc)
14092: stepName = "helpers.BasePlane"
14093: plane16 = BasePlane(doc, "YZ")
14094: stepName = "doc.RefPlanes.AddParallelByDistance"
14095: plane17 = doc.RefPlanes.AddParallelByDistance(plane16, 0.03, PlaneSide(plane16, 0, 2))
14096: stepName = "helpers.TrimBody"
14097: TrimBody(model, plane17, 4)
14098: stepName = "helpers.CheckFeature"
14099: CheckFeature(doc, model, volume15, "change", "trim", True)
            Case "E03d"
14101: stepName = "helpers.BasePlane"
14102: plane1 = BasePlane(doc, "XY")
14103: stepName = "doc.ProfileSets.Add"
14104: ps2 = doc.ProfileSets.Add()
14105: stepName = "ps2.Profiles.Add"
14106: profile3 = ps2.Profiles.Add(plane1)
14107: stepName = "profile3.Lines2d.AddBy2Points"
14108: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
14109: stepName = "profile3.Lines2d.AddBy2Points"
14110: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
14111: stepName = "profile3.Lines2d.AddBy2Points"
14112: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
14113: stepName = "profile3.Lines2d.AddBy2Points"
14114: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
14115: stepName = "profile3.Relations2d.AddKeypoint"
14116: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
14117: stepName = "profile3.Relations2d.AddKeypoint"
14118: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
14119: stepName = "profile3.Relations2d.AddKeypoint"
14120: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
14121: stepName = "profile3.Relations2d.AddKeypoint"
14122: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
14123: stepName = "profile3.Relations2d.AddFix"
14124: profile3.Relations2d.AddFix(line4)
14125: stepName = "profile3.Relations2d.AddFix"
14126: profile3.Relations2d.AddFix(line6)
14127: stepName = "profile3.Dimensions.Constraint"
14128: profile3.Dimensions.Constraint = False
14129: stepName = "profile3.Dimensions.AddLength"
14130: dimension8 = profile3.Dimensions.AddLength(line4)
14131: stepName = "profile3.Dimensions.AddLength"
14132: dimension9 = profile3.Dimensions.AddLength(line5)
14133: stepName = "profile3.End"
14134: validation10 = profile3.[End](12)
14135: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
14136: stepName = "profile3.Visible"
14137: profile3.Visible = False
14138: stepName = "helpers.BodyVolume"
14139: volume11 = BodyVolume(doc)
14140: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
14141: array305 = TypedArray("Profile", New Object() {profile3})
14142: model = doc.Models.AddFiniteExtrudedProtrusion(1, array305, PlaneSide(plane1, 2, 2), 0.01)
14143: stepName = "helpers.CheckFeature"
14144: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
14145: stepName = "model.ExtrudedProtrusions.Item"
14146: feature12 = model.ExtrudedProtrusions.Item(1)
14147: stepName = "helpers.BasePlane"
14148: plane13 = BasePlane(doc, "YZ")
14149: stepName = "doc.RefPlanes.AddParallelByDistance"
14150: plane14 = doc.RefPlanes.AddParallelByDistance(plane13, 0.03, PlaneSide(plane13, 0, 2))
14151: stepName = "helpers.FaceAt"
14152: face15 = FaceAt(model, 0.05, 0.03, 0.01, 0, 0, 1)
14153: stepName = "helpers.BasePlane"
14154: plane16 = BasePlane(doc, "YZ")
14155: stepName = "doc.RefPlanes.AddParallelByDistance"
14156: plane17 = doc.RefPlanes.AddParallelByDistance(plane16, 0.03, PlaneSide(plane16, 0, 2))
14157: stepName = "helpers.SplitFaceBy"
14158: SplitFaceBy(model, face15, plane17)
            Case "E03e"
14160: stepName = "helpers.BasePlane"
14161: plane1 = BasePlane(doc, "XY")
14162: stepName = "doc.ProfileSets.Add"
14163: ps2 = doc.ProfileSets.Add()
14164: stepName = "ps2.Profiles.Add"
14165: profile3 = ps2.Profiles.Add(plane1)
14166: stepName = "profile3.Lines2d.AddBy2Points"
14167: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
14168: stepName = "profile3.Lines2d.AddBy2Points"
14169: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
14170: stepName = "profile3.Lines2d.AddBy2Points"
14171: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
14172: stepName = "profile3.Lines2d.AddBy2Points"
14173: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
14174: stepName = "profile3.Relations2d.AddKeypoint"
14175: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
14176: stepName = "profile3.Relations2d.AddKeypoint"
14177: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
14178: stepName = "profile3.Relations2d.AddKeypoint"
14179: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
14180: stepName = "profile3.Relations2d.AddKeypoint"
14181: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
14182: stepName = "profile3.Relations2d.AddFix"
14183: profile3.Relations2d.AddFix(line4)
14184: stepName = "profile3.Relations2d.AddFix"
14185: profile3.Relations2d.AddFix(line6)
14186: stepName = "profile3.Dimensions.Constraint"
14187: profile3.Dimensions.Constraint = False
14188: stepName = "profile3.Dimensions.AddLength"
14189: dimension8 = profile3.Dimensions.AddLength(line4)
14190: stepName = "profile3.Dimensions.AddLength"
14191: dimension9 = profile3.Dimensions.AddLength(line5)
14192: stepName = "profile3.End"
14193: validation10 = profile3.[End](12)
14194: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
14195: stepName = "profile3.Visible"
14196: profile3.Visible = False
14197: stepName = "helpers.BodyVolume"
14198: volume11 = BodyVolume(doc)
14199: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
14200: array306 = TypedArray("Profile", New Object() {profile3})
14201: model = doc.Models.AddFiniteExtrudedProtrusion(1, array306, PlaneSide(plane1, 2, 2), 0.01)
14202: stepName = "helpers.CheckFeature"
14203: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
14204: stepName = "model.ExtrudedProtrusions.Item"
14205: feature12 = model.ExtrudedProtrusions.Item(1)
14206: stepName = "helpers.BasePlane"
14207: plane13 = BasePlane(doc, "YZ")
14208: stepName = "doc.RefPlanes.AddParallelByDistance"
14209: plane14 = doc.RefPlanes.AddParallelByDistance(plane13, 0.03, PlaneSide(plane13, 0, 2))
14210: stepName = "helpers.BasePlane"
14211: plane15 = BasePlane(doc, "XY")
14212: stepName = "doc.ProfileSets.Add"
14213: ps16 = doc.ProfileSets.Add()
14214: stepName = "ps16.Profiles.Add"
14215: profile17 = ps16.Profiles.Add(plane15)
14216: stepName = "profile17.Lines2d.AddBy2Points"
14217: line18 = profile17.Lines2d.AddBy2Points(Coordinate(profile17, 0.03, -0.01, 0.0, 0), Coordinate(profile17, 0.03, -0.01, 0.0, 1), Coordinate(profile17, 0.03, 0.07, 0.0, 0), Coordinate(profile17, 0.03, 0.07, 0.0, 1))
14218: stepName = "profile17.Dimensions.Constraint"
14219: profile17.Dimensions.Constraint = False
14220: stepName = "profile17.Dimensions.AddLength"
14221: dimension19 = profile17.Dimensions.AddLength(line18)
14222: stepName = "profile17.Relations2d.AddFix"
14223: profile17.Relations2d.AddFix(line18)
14224: stepName = "profile17.End"
14225: validation20 = profile17.[End](12)
14226: If CInt(validation20) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation20))
14227: stepName = "profile17.Visible"
14228: profile17.Visible = False
14229: stepName = "helpers.SurfaceBody"
14230: surface21 = SurfaceBody(doc, profile17, PlaneSide(plane15, 2, 3), 0.03)
14231: stepName = "helpers.SplitBody"
14232: SplitBody(doc, model, surface21)
            Case "F01a"
14234: stepName = "helpers.BasePlane"
14235: plane1 = BasePlane(doc, "XY")
14236: stepName = "doc.ProfileSets.Add"
14237: ps2 = doc.ProfileSets.Add()
14238: stepName = "ps2.Profiles.Add"
14239: profile3 = ps2.Profiles.Add(plane1)
14240: stepName = "profile3.Lines2d.AddBy2Points"
14241: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
14242: stepName = "profile3.Lines2d.AddBy2Points"
14243: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
14244: stepName = "profile3.Lines2d.AddBy2Points"
14245: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
14246: stepName = "profile3.Lines2d.AddBy2Points"
14247: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
14248: stepName = "profile3.Relations2d.AddKeypoint"
14249: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
14250: stepName = "profile3.Relations2d.AddKeypoint"
14251: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
14252: stepName = "profile3.Relations2d.AddKeypoint"
14253: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
14254: stepName = "profile3.Relations2d.AddKeypoint"
14255: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
14256: stepName = "profile3.Relations2d.AddFix"
14257: profile3.Relations2d.AddFix(line4)
14258: stepName = "profile3.Relations2d.AddFix"
14259: profile3.Relations2d.AddFix(line6)
14260: stepName = "profile3.Dimensions.Constraint"
14261: profile3.Dimensions.Constraint = False
14262: stepName = "profile3.Dimensions.AddLength"
14263: dimension8 = profile3.Dimensions.AddLength(line4)
14264: stepName = "profile3.Dimensions.AddLength"
14265: dimension9 = profile3.Dimensions.AddLength(line5)
14266: stepName = "profile3.End"
14267: validation10 = profile3.[End](12)
14268: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
14269: stepName = "profile3.Visible"
14270: profile3.Visible = False
14271: stepName = "helpers.BodyVolume"
14272: volume11 = BodyVolume(doc)
14273: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
14274: array307 = TypedArray("Profile", New Object() {profile3})
14275: model = doc.Models.AddFiniteExtrudedProtrusion(1, array307, PlaneSide(plane1, 2, 2), 0.01)
14276: stepName = "helpers.CheckFeature"
14277: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
14278: stepName = "model.ExtrudedProtrusions.Item"
14279: feature12 = model.ExtrudedProtrusions.Item(1)
            Case "F01b"
14281: stepName = "helpers.BasePlane"
14282: plane1 = BasePlane(doc, "XY")
14283: stepName = "doc.ProfileSets.Add"
14284: ps2 = doc.ProfileSets.Add()
14285: stepName = "ps2.Profiles.Add"
14286: profile3 = ps2.Profiles.Add(plane1)
14287: stepName = "profile3.Lines2d.AddBy2Points"
14288: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
14289: stepName = "profile3.Lines2d.AddBy2Points"
14290: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
14291: stepName = "profile3.Lines2d.AddBy2Points"
14292: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
14293: stepName = "profile3.Lines2d.AddBy2Points"
14294: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
14295: stepName = "profile3.Relations2d.AddKeypoint"
14296: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
14297: stepName = "profile3.Relations2d.AddKeypoint"
14298: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
14299: stepName = "profile3.Relations2d.AddKeypoint"
14300: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
14301: stepName = "profile3.Relations2d.AddKeypoint"
14302: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
14303: stepName = "profile3.Relations2d.AddFix"
14304: profile3.Relations2d.AddFix(line4)
14305: stepName = "profile3.Relations2d.AddFix"
14306: profile3.Relations2d.AddFix(line6)
14307: stepName = "profile3.Dimensions.Constraint"
14308: profile3.Dimensions.Constraint = False
14309: stepName = "profile3.Dimensions.AddLength"
14310: dimension8 = profile3.Dimensions.AddLength(line4)
14311: stepName = "profile3.Dimensions.AddLength"
14312: dimension9 = profile3.Dimensions.AddLength(line5)
14313: stepName = "profile3.End"
14314: validation10 = profile3.[End](12)
14315: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
14316: stepName = "profile3.Visible"
14317: profile3.Visible = False
14318: stepName = "helpers.BodyVolume"
14319: volume11 = BodyVolume(doc)
14320: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
14321: array308 = TypedArray("Profile", New Object() {profile3})
14322: model = doc.Models.AddFiniteExtrudedProtrusion(1, array308, PlaneSide(plane1, 2, 2), 0.012)
14323: stepName = "helpers.CheckFeature"
14324: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
14325: stepName = "model.ExtrudedProtrusions.Item"
14326: feature12 = model.ExtrudedProtrusions.Item(1)
            Case "F04a"
14328: stepName = "helpers.BasePlane"
14329: plane1 = BasePlane(doc, "XY")
14330: stepName = "doc.ProfileSets.Add"
14331: ps2 = doc.ProfileSets.Add()
14332: stepName = "ps2.Profiles.Add"
14333: profile3 = ps2.Profiles.Add(plane1)
14334: stepName = "profile3.Lines2d.AddBy2Points"
14335: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
14336: stepName = "profile3.Lines2d.AddBy2Points"
14337: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
14338: stepName = "profile3.Lines2d.AddBy2Points"
14339: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
14340: stepName = "profile3.Lines2d.AddBy2Points"
14341: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
14342: stepName = "profile3.Relations2d.AddKeypoint"
14343: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
14344: stepName = "profile3.Relations2d.AddKeypoint"
14345: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
14346: stepName = "profile3.Relations2d.AddKeypoint"
14347: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
14348: stepName = "profile3.Relations2d.AddKeypoint"
14349: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
14350: stepName = "profile3.Relations2d.AddFix"
14351: profile3.Relations2d.AddFix(line4)
14352: stepName = "profile3.Relations2d.AddFix"
14353: profile3.Relations2d.AddFix(line6)
14354: stepName = "profile3.Dimensions.Constraint"
14355: profile3.Dimensions.Constraint = False
14356: stepName = "profile3.Dimensions.AddLength"
14357: dimension8 = profile3.Dimensions.AddLength(line4)
14358: stepName = "profile3.Dimensions.AddLength"
14359: dimension9 = profile3.Dimensions.AddLength(line5)
14360: stepName = "profile3.End"
14361: validation10 = profile3.[End](12)
14362: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
14363: stepName = "profile3.Visible"
14364: profile3.Visible = False
14365: stepName = "helpers.BodyVolume"
14366: volume11 = BodyVolume(doc)
14367: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
14368: array309 = TypedArray("Profile", New Object() {profile3})
14369: model = doc.Models.AddFiniteExtrudedProtrusion(1, array309, PlaneSide(plane1, 2, 2), 0.01)
14370: stepName = "helpers.CheckFeature"
14371: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
14372: stepName = "model.ExtrudedProtrusions.Item"
14373: feature12 = model.ExtrudedProtrusions.Item(1)
14374: stepName = "helpers.FaceAt"
14375: face13 = FaceAt(model, 0.0, 0.0, 0.01, 0, 0, 1)
14376: stepName = "doc.RefPlanes.AddParallelByDistance"
14377: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
14378: stepName = "doc.ProfileSets.Add"
14379: ps15 = doc.ProfileSets.Add()
14380: stepName = "ps15.Profiles.Add"
14381: profile16 = ps15.Profiles.Add(plane14)
14382: stepName = "profile16.Holes2d.Add"
14383: point17 = profile16.Holes2d.Add(Coordinate(profile16, 0.0, 0.0, 0.01, 0), Coordinate(profile16, 0.0, 0.0, 0.01, 1))
14384: stepName = "profile16.End"
14385: validation18 = profile16.[End](1)
14386: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
14387: stepName = "profile16.Visible"
14388: profile16.Visible = False
14389: stepName = "doc.HoleDataCollection.Add"
14390: holedata19 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.005, 0.0, 0.0, 0.0, 0.0, 0)
14391: stepName = "helpers.BodyVolume"
14392: volume21 = BodyVolume(doc)
14393: stepName = "model.Holes.AddThroughAll"
14394: hole20 = model.Holes.AddThroughAll(profile16, 1, holedata19)
14395: stepName = "helpers.CheckFeature"
14396: CheckFeature(doc, hole20, volume21, "change", "model.Holes.AddThroughAll", False)
            Case "F04b"
14398: stepName = "helpers.BasePlane"
14399: plane1 = BasePlane(doc, "XY")
14400: stepName = "doc.ProfileSets.Add"
14401: ps2 = doc.ProfileSets.Add()
14402: stepName = "ps2.Profiles.Add"
14403: profile3 = ps2.Profiles.Add(plane1)
14404: stepName = "profile3.Lines2d.AddBy2Points"
14405: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
14406: stepName = "profile3.Lines2d.AddBy2Points"
14407: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
14408: stepName = "profile3.Lines2d.AddBy2Points"
14409: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
14410: stepName = "profile3.Lines2d.AddBy2Points"
14411: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
14412: stepName = "profile3.Relations2d.AddKeypoint"
14413: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
14414: stepName = "profile3.Relations2d.AddKeypoint"
14415: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
14416: stepName = "profile3.Relations2d.AddKeypoint"
14417: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
14418: stepName = "profile3.Relations2d.AddKeypoint"
14419: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
14420: stepName = "profile3.Relations2d.AddFix"
14421: profile3.Relations2d.AddFix(line4)
14422: stepName = "profile3.Relations2d.AddFix"
14423: profile3.Relations2d.AddFix(line6)
14424: stepName = "profile3.Dimensions.Constraint"
14425: profile3.Dimensions.Constraint = False
14426: stepName = "profile3.Dimensions.AddLength"
14427: dimension8 = profile3.Dimensions.AddLength(line4)
14428: stepName = "profile3.Dimensions.AddLength"
14429: dimension9 = profile3.Dimensions.AddLength(line5)
14430: stepName = "profile3.End"
14431: validation10 = profile3.[End](12)
14432: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
14433: stepName = "profile3.Visible"
14434: profile3.Visible = False
14435: stepName = "helpers.BodyVolume"
14436: volume11 = BodyVolume(doc)
14437: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
14438: array310 = TypedArray("Profile", New Object() {profile3})
14439: model = doc.Models.AddFiniteExtrudedProtrusion(1, array310, PlaneSide(plane1, 2, 2), 0.01)
14440: stepName = "helpers.CheckFeature"
14441: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
14442: stepName = "model.ExtrudedProtrusions.Item"
14443: feature12 = model.ExtrudedProtrusions.Item(1)
14444: stepName = "helpers.FaceAt"
14445: face13 = FaceAt(model, 0.0, 0.0, 0.01, 0, 0, 1)
14446: stepName = "doc.RefPlanes.AddParallelByDistance"
14447: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
14448: stepName = "doc.ProfileSets.Add"
14449: ps15 = doc.ProfileSets.Add()
14450: stepName = "ps15.Profiles.Add"
14451: profile16 = ps15.Profiles.Add(plane14)
14452: stepName = "profile16.Holes2d.Add"
14453: point17 = profile16.Holes2d.Add(Coordinate(profile16, 0.0, 0.0, 0.01, 0), Coordinate(profile16, 0.0, 0.0, 0.01, 1))
14454: stepName = "profile16.End"
14455: validation18 = profile16.[End](1)
14456: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
14457: stepName = "profile16.Visible"
14458: profile16.Visible = False
14459: stepName = "doc.HoleDataCollection.Add"
14460: holedata19 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igCounterboreHole"), 0.005, 0.009, 0.003, 0.0, 0.0, 0)
14461: stepName = "helpers.BodyVolume"
14462: volume21 = BodyVolume(doc)
14463: stepName = "model.Holes.AddThroughAll"
14464: hole20 = model.Holes.AddThroughAll(profile16, 1, holedata19)
14465: stepName = "helpers.CheckFeature"
14466: CheckFeature(doc, hole20, volume21, "change", "model.Holes.AddThroughAll", False)
            Case "F04c"
14468: stepName = "helpers.BasePlane"
14469: plane1 = BasePlane(doc, "XY")
14470: stepName = "doc.ProfileSets.Add"
14471: ps2 = doc.ProfileSets.Add()
14472: stepName = "ps2.Profiles.Add"
14473: profile3 = ps2.Profiles.Add(plane1)
14474: stepName = "profile3.Lines2d.AddBy2Points"
14475: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
14476: stepName = "profile3.Lines2d.AddBy2Points"
14477: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
14478: stepName = "profile3.Lines2d.AddBy2Points"
14479: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
14480: stepName = "profile3.Lines2d.AddBy2Points"
14481: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
14482: stepName = "profile3.Relations2d.AddKeypoint"
14483: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
14484: stepName = "profile3.Relations2d.AddKeypoint"
14485: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
14486: stepName = "profile3.Relations2d.AddKeypoint"
14487: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
14488: stepName = "profile3.Relations2d.AddKeypoint"
14489: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
14490: stepName = "profile3.Relations2d.AddFix"
14491: profile3.Relations2d.AddFix(line4)
14492: stepName = "profile3.Relations2d.AddFix"
14493: profile3.Relations2d.AddFix(line6)
14494: stepName = "profile3.Dimensions.Constraint"
14495: profile3.Dimensions.Constraint = False
14496: stepName = "profile3.Dimensions.AddLength"
14497: dimension8 = profile3.Dimensions.AddLength(line4)
14498: stepName = "profile3.Dimensions.AddLength"
14499: dimension9 = profile3.Dimensions.AddLength(line5)
14500: stepName = "profile3.End"
14501: validation10 = profile3.[End](12)
14502: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
14503: stepName = "profile3.Visible"
14504: profile3.Visible = False
14505: stepName = "helpers.BodyVolume"
14506: volume11 = BodyVolume(doc)
14507: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
14508: array311 = TypedArray("Profile", New Object() {profile3})
14509: model = doc.Models.AddFiniteExtrudedProtrusion(1, array311, PlaneSide(plane1, 2, 2), 0.01)
14510: stepName = "helpers.CheckFeature"
14511: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
14512: stepName = "model.ExtrudedProtrusions.Item"
14513: feature12 = model.ExtrudedProtrusions.Item(1)
14514: stepName = "helpers.FaceAt"
14515: face13 = FaceAt(model, 0.0, 0.0, 0.01, 0, 0, 1)
14516: stepName = "doc.RefPlanes.AddParallelByDistance"
14517: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
14518: stepName = "doc.ProfileSets.Add"
14519: ps15 = doc.ProfileSets.Add()
14520: stepName = "ps15.Profiles.Add"
14521: profile16 = ps15.Profiles.Add(plane14)
14522: stepName = "profile16.Holes2d.Add"
14523: point17 = profile16.Holes2d.Add(Coordinate(profile16, 0.0, 0.0, 0.01, 0), Coordinate(profile16, 0.0, 0.0, 0.01, 1))
14524: stepName = "profile16.End"
14525: validation18 = profile16.[End](1)
14526: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
14527: stepName = "profile16.Visible"
14528: profile16.Visible = False
14529: stepName = "doc.HoleDataCollection.Add"
14530: holedata19 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.005, 0.0, 0.0, 0.0, 0.0, 0)
14531: stepName = "helpers.BodyVolume"
14532: volume21 = BodyVolume(doc)
14533: stepName = "model.Holes.AddFinite"
14534: hole20 = model.Holes.AddFinite(profile16, 1, 0.006, holedata19)
14535: stepName = "helpers.CheckFeature"
14536: CheckFeature(doc, hole20, volume21, "change", "model.Holes.AddFinite", False)
            Case "F04d"
14538: stepName = "helpers.BasePlane"
14539: plane1 = BasePlane(doc, "XY")
14540: stepName = "doc.ProfileSets.Add"
14541: ps2 = doc.ProfileSets.Add()
14542: stepName = "ps2.Profiles.Add"
14543: profile3 = ps2.Profiles.Add(plane1)
14544: stepName = "profile3.Lines2d.AddBy2Points"
14545: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
14546: stepName = "profile3.Lines2d.AddBy2Points"
14547: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
14548: stepName = "profile3.Lines2d.AddBy2Points"
14549: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
14550: stepName = "profile3.Lines2d.AddBy2Points"
14551: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
14552: stepName = "profile3.Relations2d.AddKeypoint"
14553: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
14554: stepName = "profile3.Relations2d.AddKeypoint"
14555: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
14556: stepName = "profile3.Relations2d.AddKeypoint"
14557: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
14558: stepName = "profile3.Relations2d.AddKeypoint"
14559: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
14560: stepName = "profile3.Relations2d.AddFix"
14561: profile3.Relations2d.AddFix(line4)
14562: stepName = "profile3.Relations2d.AddFix"
14563: profile3.Relations2d.AddFix(line6)
14564: stepName = "profile3.Dimensions.Constraint"
14565: profile3.Dimensions.Constraint = False
14566: stepName = "profile3.Dimensions.AddLength"
14567: dimension8 = profile3.Dimensions.AddLength(line4)
14568: stepName = "profile3.Dimensions.AddLength"
14569: dimension9 = profile3.Dimensions.AddLength(line5)
14570: stepName = "profile3.End"
14571: validation10 = profile3.[End](12)
14572: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
14573: stepName = "profile3.Visible"
14574: profile3.Visible = False
14575: stepName = "helpers.BodyVolume"
14576: volume11 = BodyVolume(doc)
14577: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
14578: array312 = TypedArray("Profile", New Object() {profile3})
14579: model = doc.Models.AddFiniteExtrudedProtrusion(1, array312, PlaneSide(plane1, 2, 2), 0.01)
14580: stepName = "helpers.CheckFeature"
14581: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
14582: stepName = "model.ExtrudedProtrusions.Item"
14583: feature12 = model.ExtrudedProtrusions.Item(1)
14584: stepName = "helpers.FaceAt"
14585: face13 = FaceAt(model, 0.0, 0.0, 0.01, 0, 0, 1)
14586: stepName = "doc.RefPlanes.AddParallelByDistance"
14587: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
14588: stepName = "doc.ProfileSets.Add"
14589: ps15 = doc.ProfileSets.Add()
14590: stepName = "ps15.Profiles.Add"
14591: profile16 = ps15.Profiles.Add(plane14)
14592: stepName = "profile16.Holes2d.Add"
14593: point17 = profile16.Holes2d.Add(Coordinate(profile16, 0.0, 0.0, 0.01, 0), Coordinate(profile16, 0.0, 0.0, 0.01, 1))
14594: stepName = "profile16.End"
14595: validation18 = profile16.[End](1)
14596: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
14597: stepName = "profile16.Visible"
14598: profile16.Visible = False
14599: stepName = "doc.HoleDataCollection.Add"
14600: holedata19 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.005, 0.0, 0.0, 0.0, 0.0, 0)
14601: stepName = "helpers.FaceAt"
14602: face21 = FaceAt(model, 0.0, 0.0, 0.01, 0, 0, 1)
14603: stepName = "helpers.FaceAt"
14604: face22 = FaceAt(model, 0.0, 0.0, 0.0, 0, 0, -1)
14605: stepName = "helpers.BodyVolume"
14606: volume23 = BodyVolume(doc)
14607: stepName = "model.Holes.AddFromTo"
14608: hole20 = model.Holes.AddFromTo(profile16, face21, face22, holedata19)
14609: stepName = "helpers.CheckFeature"
14610: CheckFeature(doc, hole20, volume23, "change", "model.Holes.AddFromTo", False)
            Case "F04e"
14612: stepName = "helpers.BasePlane"
14613: plane1 = BasePlane(doc, "XY")
14614: stepName = "doc.ProfileSets.Add"
14615: ps2 = doc.ProfileSets.Add()
14616: stepName = "ps2.Profiles.Add"
14617: profile3 = ps2.Profiles.Add(plane1)
14618: stepName = "profile3.Lines2d.AddBy2Points"
14619: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
14620: stepName = "profile3.Lines2d.AddBy2Points"
14621: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
14622: stepName = "profile3.Lines2d.AddBy2Points"
14623: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
14624: stepName = "profile3.Lines2d.AddBy2Points"
14625: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
14626: stepName = "profile3.Relations2d.AddKeypoint"
14627: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
14628: stepName = "profile3.Relations2d.AddKeypoint"
14629: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
14630: stepName = "profile3.Relations2d.AddKeypoint"
14631: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
14632: stepName = "profile3.Relations2d.AddKeypoint"
14633: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
14634: stepName = "profile3.Relations2d.AddFix"
14635: profile3.Relations2d.AddFix(line4)
14636: stepName = "profile3.Relations2d.AddFix"
14637: profile3.Relations2d.AddFix(line6)
14638: stepName = "profile3.Dimensions.Constraint"
14639: profile3.Dimensions.Constraint = False
14640: stepName = "profile3.Dimensions.AddLength"
14641: dimension8 = profile3.Dimensions.AddLength(line4)
14642: stepName = "profile3.Dimensions.AddLength"
14643: dimension9 = profile3.Dimensions.AddLength(line5)
14644: stepName = "profile3.End"
14645: validation10 = profile3.[End](12)
14646: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
14647: stepName = "profile3.Visible"
14648: profile3.Visible = False
14649: stepName = "helpers.BodyVolume"
14650: volume11 = BodyVolume(doc)
14651: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
14652: array313 = TypedArray("Profile", New Object() {profile3})
14653: model = doc.Models.AddFiniteExtrudedProtrusion(1, array313, PlaneSide(plane1, 2, 2), 0.01)
14654: stepName = "helpers.CheckFeature"
14655: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
14656: stepName = "model.ExtrudedProtrusions.Item"
14657: feature12 = model.ExtrudedProtrusions.Item(1)
14658: stepName = "helpers.FaceAt"
14659: face13 = FaceAt(model, 0.0, 0.0, 0.01, 0, 0, 1)
14660: stepName = "doc.RefPlanes.AddParallelByDistance"
14661: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
14662: stepName = "doc.ProfileSets.Add"
14663: ps15 = doc.ProfileSets.Add()
14664: stepName = "ps15.Profiles.Add"
14665: profile16 = ps15.Profiles.Add(plane14)
14666: stepName = "profile16.Holes2d.Add"
14667: point17 = profile16.Holes2d.Add(Coordinate(profile16, 0.0, 0.0, 0.01, 0), Coordinate(profile16, 0.0, 0.0, 0.01, 1))
14668: stepName = "profile16.End"
14669: validation18 = profile16.[End](1)
14670: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
14671: stepName = "profile16.Visible"
14672: profile16.Visible = False
14673: stepName = "doc.HoleDataCollection.Add"
14674: holedata19 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.005, 0.0, 0.0, 0.0, 0.0, 118)
14675: stepName = "helpers.BodyVolume"
14676: volume21 = BodyVolume(doc)
14677: stepName = "model.Holes.AddFinite"
14678: hole20 = model.Holes.AddFinite(profile16, 1, 0.006, holedata19)
14679: stepName = "helpers.CheckFeature"
14680: CheckFeature(doc, hole20, volume21, "change", "model.Holes.AddFinite", False)
            Case "F10a"
14682: stepName = "helpers.ComponentFile"
14683: filename1 = ComponentFile(doc, "F10a-block")
14684: stepName = "doc.Occurrences.AddByFilename"
14685: occurrence2 = doc.Occurrences.AddByFilename(filename1)
14686: stepName = "helpers.ClearInitialRelations"
14687: ClearInitialRelations(occurrence2)
14688: stepName = "occurrence2.PutTransform"
14689: occurrence2.PutTransform(0, 0, 0, 0, 0, 0)
14690: stepName = "doc.Relations3d.AddGround"
14691: ground3 = doc.Relations3d.AddGround(occurrence2)
14692: stepName = "helpers.ComponentFile"
14693: filename4 = ComponentFile(doc, "F10a-pin")
14694: stepName = "doc.Occurrences.AddByFilename"
14695: occurrence5 = doc.Occurrences.AddByFilename(filename4)
14696: stepName = "helpers.ClearInitialRelations"
14697: ClearInitialRelations(occurrence5)
14698: stepName = "occurrence5.PutTransform"
14699: occurrence5.PutTransform(0, 0, 0, 0, 0, 0)
14700: stepName = "helpers.FusionJoint"
14701: FusionJoint(doc, occurrence2, occurrence5, "rigid", 0.0)
14702: stepName = "helpers.CheckAssembly"
14703: CheckAssembly(doc, 2, 4, 3)
            Case "F10b"
14705: stepName = "helpers.ComponentFile"
14706: filename1 = ComponentFile(doc, "F10b-block")
14707: stepName = "doc.Occurrences.AddByFilename"
14708: occurrence2 = doc.Occurrences.AddByFilename(filename1)
14709: stepName = "helpers.ClearInitialRelations"
14710: ClearInitialRelations(occurrence2)
14711: stepName = "occurrence2.PutTransform"
14712: occurrence2.PutTransform(0, 0, 0, 0, 0, 0)
14713: stepName = "doc.Relations3d.AddGround"
14714: ground3 = doc.Relations3d.AddGround(occurrence2)
14715: stepName = "helpers.ComponentFile"
14716: filename4 = ComponentFile(doc, "F10b-pin")
14717: stepName = "doc.Occurrences.AddByFilename"
14718: occurrence5 = doc.Occurrences.AddByFilename(filename4)
14719: stepName = "helpers.ClearInitialRelations"
14720: ClearInitialRelations(occurrence5)
14721: stepName = "occurrence5.PutTransform"
14722: occurrence5.PutTransform(0, 0, 0, 0, 0, 0)
14723: stepName = "helpers.FusionJoint"
14724: FusionJoint(doc, occurrence2, occurrence5, "revolute", 0.0)
14725: stepName = "helpers.CheckAssembly"
14726: CheckAssembly(doc, 2, 3, 2)
            Case "F10c"
14728: stepName = "helpers.ComponentFile"
14729: filename1 = ComponentFile(doc, "F10c-block")
14730: stepName = "doc.Occurrences.AddByFilename"
14731: occurrence2 = doc.Occurrences.AddByFilename(filename1)
14732: stepName = "helpers.ClearInitialRelations"
14733: ClearInitialRelations(occurrence2)
14734: stepName = "occurrence2.PutTransform"
14735: occurrence2.PutTransform(0, 0, 0, 0, 0, 0)
14736: stepName = "doc.Relations3d.AddGround"
14737: ground3 = doc.Relations3d.AddGround(occurrence2)
14738: stepName = "helpers.ComponentFile"
14739: filename4 = ComponentFile(doc, "F10c-pin")
14740: stepName = "doc.Occurrences.AddByFilename"
14741: occurrence5 = doc.Occurrences.AddByFilename(filename4)
14742: stepName = "helpers.ClearInitialRelations"
14743: ClearInitialRelations(occurrence5)
14744: stepName = "occurrence5.PutTransform"
14745: occurrence5.PutTransform(0, 0, 0, 0, 0, 0)
14746: stepName = "helpers.FusionJoint"
14747: FusionJoint(doc, occurrence2, occurrence5, "slider", 0.0)
14748: stepName = "helpers.CheckAssembly"
14749: CheckAssembly(doc, 2, 3, 2)
            Case "F10d"
14751: stepName = "helpers.ComponentFile"
14752: filename1 = ComponentFile(doc, "F10d-block")
14753: stepName = "doc.Occurrences.AddByFilename"
14754: occurrence2 = doc.Occurrences.AddByFilename(filename1)
14755: stepName = "helpers.ClearInitialRelations"
14756: ClearInitialRelations(occurrence2)
14757: stepName = "occurrence2.PutTransform"
14758: occurrence2.PutTransform(0, 0, 0, 0, 0, 0)
14759: stepName = "doc.Relations3d.AddGround"
14760: ground3 = doc.Relations3d.AddGround(occurrence2)
14761: stepName = "helpers.ComponentFile"
14762: filename4 = ComponentFile(doc, "F10d-pin")
14763: stepName = "doc.Occurrences.AddByFilename"
14764: occurrence5 = doc.Occurrences.AddByFilename(filename4)
14765: stepName = "helpers.ClearInitialRelations"
14766: ClearInitialRelations(occurrence5)
14767: stepName = "occurrence5.PutTransform"
14768: occurrence5.PutTransform(0, 0, 0, 0, 0, 0)
14769: stepName = "helpers.FusionJoint"
14770: FusionJoint(doc, occurrence2, occurrence5, "rigid", 0.0)
14771: stepName = "ground3.Delete"
14772: ground3.Delete()
14773: stepName = "helpers.CheckAssembly"
14774: CheckAssembly(doc, 2, 3, 3)
            Case "F10e"
14776: stepName = "helpers.ComponentFile"
14777: filename1 = ComponentFile(doc, "F10e-block")
14778: stepName = "doc.Occurrences.AddByFilename"
14779: occurrence2 = doc.Occurrences.AddByFilename(filename1)
14780: stepName = "helpers.ClearInitialRelations"
14781: ClearInitialRelations(occurrence2)
14782: stepName = "occurrence2.PutTransform"
14783: occurrence2.PutTransform(0, 0, 0, 0, 0, 0)
14784: stepName = "doc.Relations3d.AddGround"
14785: ground3 = doc.Relations3d.AddGround(occurrence2)
14786: stepName = "helpers.ComponentFile"
14787: filename4 = ComponentFile(doc, "F10e-pin")
14788: stepName = "doc.Occurrences.AddByFilename"
14789: occurrence5 = doc.Occurrences.AddByFilename(filename4)
14790: stepName = "helpers.ClearInitialRelations"
14791: ClearInitialRelations(occurrence5)
14792: stepName = "occurrence5.PutTransform"
14793: occurrence5.PutTransform(0, 0, 0, 0, 0, 0)
14794: stepName = "helpers.FusionJoint"
14795: FusionJoint(doc, occurrence2, occurrence5, "rigid", 0.0)
14796: stepName = "occurrence5.Visible"
14797: occurrence5.Visible = False
14798: stepName = "helpers.CheckAssembly"
14799: CheckAssembly(doc, 2, 4, 3)
            Case "F10f"
14801: stepName = "helpers.ComponentFile"
14802: filename1 = ComponentFile(doc, "F10f-block")
14803: stepName = "doc.Occurrences.AddByFilename"
14804: occurrence2 = doc.Occurrences.AddByFilename(filename1)
14805: stepName = "helpers.ClearInitialRelations"
14806: ClearInitialRelations(occurrence2)
14807: stepName = "occurrence2.PutTransform"
14808: occurrence2.PutTransform(0, 0, 0, 0, 0, 0)
14809: stepName = "doc.Relations3d.AddGround"
14810: ground3 = doc.Relations3d.AddGround(occurrence2)
14811: stepName = "helpers.ComponentFile"
14812: filename4 = ComponentFile(doc, "F10f-pin")
14813: stepName = "doc.Occurrences.AddByFilename"
14814: occurrence5 = doc.Occurrences.AddByFilename(filename4)
14815: stepName = "helpers.ClearInitialRelations"
14816: ClearInitialRelations(occurrence5)
14817: stepName = "occurrence5.PutTransform"
14818: occurrence5.PutTransform(0, 0, 0, 0, 0, 0)
14819: stepName = "helpers.FusionJoint"
14820: FusionJoint(doc, occurrence2, occurrence5, "slider", 0.0)
14821: stepName = "helpers.DriveJoint"
14822: DriveJoint(occurrence5, "slider", 0.005, 0)
14823: stepName = "helpers.CheckAssembly"
14824: CheckAssembly(doc, 2, 3, 2)
            Case "F10g"
14826: stepName = "helpers.ComponentFile"
14827: filename1 = ComponentFile(doc, "F10g-block")
14828: stepName = "doc.Occurrences.AddByFilename"
14829: occurrence2 = doc.Occurrences.AddByFilename(filename1)
14830: stepName = "helpers.ClearInitialRelations"
14831: ClearInitialRelations(occurrence2)
14832: stepName = "occurrence2.PutTransform"
14833: occurrence2.PutTransform(0, 0, 0, 0, 0, 0)
14834: stepName = "doc.Relations3d.AddGround"
14835: ground3 = doc.Relations3d.AddGround(occurrence2)
14836: stepName = "helpers.ComponentFile"
14837: filename4 = ComponentFile(doc, "F10g-pin")
14838: stepName = "doc.Occurrences.AddByFilename"
14839: occurrence5 = doc.Occurrences.AddByFilename(filename4)
14840: stepName = "helpers.ClearInitialRelations"
14841: ClearInitialRelations(occurrence5)
14842: stepName = "occurrence5.PutTransform"
14843: occurrence5.PutTransform(0, 0, 0, 0, 0, 0)
14844: stepName = "helpers.FusionJoint"
14845: FusionJoint(doc, occurrence2, occurrence5, "revolute", 0.0)
14846: stepName = "helpers.DriveJoint"
14847: DriveJoint(occurrence5, "revolute", 0.0, 90)
14848: stepName = "helpers.CheckAssembly"
14849: CheckAssembly(doc, 2, 3, 2)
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
14863: stepName = "helpers.BasePlane"
14864: plane1 = BasePlane(doc, "XZ")
14865: stepName = "doc.ProfileSets.Add"
14866: ps2 = doc.ProfileSets.Add()
14867: stepName = "ps2.Profiles.Add"
14868: profile3 = ps2.Profiles.Add(plane1)
14869: stepName = "profile3.Lines2d.AddBy2Points"
14870: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.04, 0.0, 0.0, 0), Coordinate(profile3, 0.04, 0.0, 0.0, 1))
14871: stepName = "profile3.Dimensions.Constraint"
14872: profile3.Dimensions.Constraint = False
14873: stepName = "profile3.Dimensions.AddLength"
14874: dimension5 = profile3.Dimensions.AddLength(line4)
14875: stepName = "profile3.Lines2d.AddBy2Points"
14876: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.04, 0.0, 0.0, 0), Coordinate(profile3, 0.04, 0.0, 0.0, 1), Coordinate(profile3, 0.04, 0.0, 0.005, 0), Coordinate(profile3, 0.04, 0.0, 0.005, 1))
14877: stepName = "profile3.Dimensions.Constraint"
14878: profile3.Dimensions.Constraint = False
14879: stepName = "profile3.Dimensions.AddLength"
14880: dimension7 = profile3.Dimensions.AddLength(line6)
14881: stepName = "profile3.Lines2d.AddBy2Points"
14882: line8 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.04, 0.0, 0.005, 0), Coordinate(profile3, 0.04, 0.0, 0.005, 1), Coordinate(profile3, 0.005, 0.0, 0.005, 0), Coordinate(profile3, 0.005, 0.0, 0.005, 1))
14883: stepName = "profile3.Dimensions.Constraint"
14884: profile3.Dimensions.Constraint = False
14885: stepName = "profile3.Dimensions.AddLength"
14886: dimension9 = profile3.Dimensions.AddLength(line8)
14887: stepName = "profile3.Lines2d.AddBy2Points"
14888: line10 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.005, 0.0, 0.005, 0), Coordinate(profile3, 0.005, 0.0, 0.005, 1), Coordinate(profile3, 0.005, 0.0, 0.03, 0), Coordinate(profile3, 0.005, 0.0, 0.03, 1))
14889: stepName = "profile3.Dimensions.Constraint"
14890: profile3.Dimensions.Constraint = False
14891: stepName = "profile3.Dimensions.AddLength"
14892: dimension11 = profile3.Dimensions.AddLength(line10)
14893: stepName = "profile3.Lines2d.AddBy2Points"
14894: line12 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.005, 0.0, 0.03, 0), Coordinate(profile3, 0.005, 0.0, 0.03, 1), Coordinate(profile3, 0.0, 0.0, 0.03, 0), Coordinate(profile3, 0.0, 0.0, 0.03, 1))
14895: stepName = "profile3.Dimensions.Constraint"
14896: profile3.Dimensions.Constraint = False
14897: stepName = "profile3.Dimensions.AddLength"
14898: dimension13 = profile3.Dimensions.AddLength(line12)
14899: stepName = "profile3.Lines2d.AddBy2Points"
14900: line14 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.03, 0), Coordinate(profile3, 0.0, 0.0, 0.03, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
14901: stepName = "profile3.Dimensions.Constraint"
14902: profile3.Dimensions.Constraint = False
14903: stepName = "profile3.Dimensions.AddLength"
14904: dimension15 = profile3.Dimensions.AddLength(line14)
14905: stepName = "profile3.Relations2d.AddKeypoint"
14906: profile3.Relations2d.AddKeypoint(line4, 1, line6, 0)
14907: stepName = "profile3.Relations2d.AddKeypoint"
14908: profile3.Relations2d.AddKeypoint(line6, 1, line8, 0)
14909: stepName = "profile3.Relations2d.AddKeypoint"
14910: profile3.Relations2d.AddKeypoint(line8, 1, line10, 0)
14911: stepName = "profile3.Relations2d.AddKeypoint"
14912: profile3.Relations2d.AddKeypoint(line10, 1, line12, 0)
14913: stepName = "profile3.Relations2d.AddKeypoint"
14914: profile3.Relations2d.AddKeypoint(line12, 1, line14, 0)
14915: stepName = "profile3.Relations2d.AddFix"
14916: profile3.Relations2d.AddFix(line4)
14917: stepName = "profile3.End"
14918: validation16 = profile3.[End](12)
14919: If CInt(validation16) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation16))
14920: stepName = "profile3.Visible"
14921: profile3.Visible = False
14922: stepName = "helpers.BodyVolume"
14923: volume17 = BodyVolume(doc)
14924: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
14925: array314 = TypedArray("Profile", New Object() {profile3})
14926: model = doc.Models.AddFiniteExtrudedProtrusion(1, array314, PlaneSide(plane1, 1, 2), 0.03)
14927: stepName = "helpers.CheckFeature"
14928: CheckFeature(doc, model, volume17, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
14929: stepName = "model.ExtrudedProtrusions.Item"
14930: feature18 = model.ExtrudedProtrusions.Item(1)
14931: stepName = "helpers.FaceAt"
14932: face19 = FaceAt(model, 0.025, 0.015, 0.005, 0, 0, 1)
14933: stepName = "doc.RefPlanes.AddParallelByDistance"
14934: plane20 = doc.RefPlanes.AddParallelByDistance(face19, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
14935: stepName = "doc.ProfileSets.Add"
14936: ps21 = doc.ProfileSets.Add()
14937: stepName = "ps21.Profiles.Add"
14938: profile22 = ps21.Profiles.Add(plane20)
14939: stepName = "profile22.Holes2d.Add"
14940: point23 = profile22.Holes2d.Add(Coordinate(profile22, 0.025, 0.015, 0.005, 0), Coordinate(profile22, 0.025, 0.015, 0.005, 1))
14941: stepName = "profile22.End"
14942: validation24 = profile22.[End](1)
14943: If CInt(validation24) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation24))
14944: stepName = "profile22.Visible"
14945: profile22.Visible = False
14946: stepName = "doc.HoleDataCollection.Add"
14947: holedata25 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.006, 0.0, 0.0, 0.0, 0.0, 0)
14948: stepName = "helpers.BodyVolume"
14949: volume27 = BodyVolume(doc)
14950: stepName = "model.Holes.AddThroughAll"
14951: hole26 = model.Holes.AddThroughAll(profile22, 1, holedata25)
14952: stepName = "helpers.CheckFeature"
14953: CheckFeature(doc, hole26, volume27, "change", "model.Holes.AddThroughAll", False)
            Case "D05a"
            Case "D06a"
14956: stepName = "helpers.BasePlane"
14957: plane1 = BasePlane(doc, "XY")
14958: stepName = "doc.ProfileSets.Add"
14959: ps2 = doc.ProfileSets.Add()
14960: stepName = "ps2.Profiles.Add"
14961: profile3 = ps2.Profiles.Add(plane1)
14962: stepName = "profile3.Lines2d.AddBy2Points"
14963: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.06, 0.0, 0.0, 0), Coordinate(profile3, 0.06, 0.0, 0.0, 1))
14964: stepName = "profile3.Dimensions.Constraint"
14965: profile3.Dimensions.Constraint = False
14966: stepName = "profile3.Dimensions.AddLength"
14967: dimension5 = profile3.Dimensions.AddLength(line4)
14968: stepName = "profile3.Lines2d.AddBy2Points"
14969: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.06, 0.0, 0.0, 0), Coordinate(profile3, 0.06, 0.0, 0.0, 1), Coordinate(profile3, 0.06, 0.02, 0.0, 0), Coordinate(profile3, 0.06, 0.02, 0.0, 1))
14970: stepName = "profile3.Dimensions.Constraint"
14971: profile3.Dimensions.Constraint = False
14972: stepName = "profile3.Dimensions.AddLength"
14973: dimension7 = profile3.Dimensions.AddLength(line6)
14974: stepName = "profile3.Lines2d.AddBy2Points"
14975: line8 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.06, 0.02, 0.0, 0), Coordinate(profile3, 0.06, 0.02, 0.0, 1), Coordinate(profile3, 0.04, 0.04, 0.0, 0), Coordinate(profile3, 0.04, 0.04, 0.0, 1))
14976: stepName = "profile3.Dimensions.Constraint"
14977: profile3.Dimensions.Constraint = False
14978: stepName = "profile3.Dimensions.AddLength"
14979: dimension9 = profile3.Dimensions.AddLength(line8)
14980: stepName = "profile3.Lines2d.AddBy2Points"
14981: line10 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.04, 0.04, 0.0, 0), Coordinate(profile3, 0.04, 0.04, 0.0, 1), Coordinate(profile3, 0.0, 0.04, 0.0, 0), Coordinate(profile3, 0.0, 0.04, 0.0, 1))
14982: stepName = "profile3.Dimensions.Constraint"
14983: profile3.Dimensions.Constraint = False
14984: stepName = "profile3.Dimensions.AddLength"
14985: dimension11 = profile3.Dimensions.AddLength(line10)
14986: stepName = "profile3.Lines2d.AddBy2Points"
14987: line12 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.04, 0.0, 0), Coordinate(profile3, 0.0, 0.04, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
14988: stepName = "profile3.Dimensions.Constraint"
14989: profile3.Dimensions.Constraint = False
14990: stepName = "profile3.Dimensions.AddLength"
14991: dimension13 = profile3.Dimensions.AddLength(line12)
14992: stepName = "profile3.Relations2d.AddKeypoint"
14993: profile3.Relations2d.AddKeypoint(line4, 1, line6, 0)
14994: stepName = "profile3.Relations2d.AddKeypoint"
14995: profile3.Relations2d.AddKeypoint(line6, 1, line8, 0)
14996: stepName = "profile3.Relations2d.AddKeypoint"
14997: profile3.Relations2d.AddKeypoint(line8, 1, line10, 0)
14998: stepName = "profile3.Relations2d.AddKeypoint"
14999: profile3.Relations2d.AddKeypoint(line10, 1, line12, 0)
15000: stepName = "profile3.Relations2d.AddFix"
15001: profile3.Relations2d.AddFix(line4)
15002: stepName = "profile3.End"
15003: validation14 = profile3.[End](12)
15004: If CInt(validation14) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation14))
15005: stepName = "profile3.Visible"
15006: profile3.Visible = False
15007: stepName = "helpers.BodyVolume"
15008: volume15 = BodyVolume(doc)
15009: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
15010: array315 = TypedArray("Profile", New Object() {profile3})
15011: model = doc.Models.AddFiniteExtrudedProtrusion(1, array315, PlaneSide(plane1, 2, 2), 0.01)
15012: stepName = "helpers.CheckFeature"
15013: CheckFeature(doc, model, volume15, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
15014: stepName = "model.ExtrudedProtrusions.Item"
15015: feature16 = model.ExtrudedProtrusions.Item(1)
15016: stepName = "helpers.FaceAt"
15017: face17 = FaceAt(model, 0.02, 0.02, 0.01, 0, 0, 1)
15018: stepName = "doc.RefPlanes.AddParallelByDistance"
15019: plane18 = doc.RefPlanes.AddParallelByDistance(face17, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
15020: stepName = "doc.ProfileSets.Add"
15021: ps19 = doc.ProfileSets.Add()
15022: stepName = "ps19.Profiles.Add"
15023: profile20 = ps19.Profiles.Add(plane18)
15024: stepName = "profile20.Holes2d.Add"
15025: point21 = profile20.Holes2d.Add(Coordinate(profile20, 0.02, 0.02, 0.01, 0), Coordinate(profile20, 0.02, 0.02, 0.01, 1))
15026: stepName = "profile20.End"
15027: validation22 = profile20.[End](1)
15028: If CInt(validation22) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation22))
15029: stepName = "profile20.Visible"
15030: profile20.Visible = False
15031: stepName = "doc.HoleDataCollection.Add"
15032: holedata23 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.01, 0.0, 0.0, 0.0, 0.0, 0)
15033: stepName = "helpers.BodyVolume"
15034: volume25 = BodyVolume(doc)
15035: stepName = "model.Holes.AddThroughAll"
15036: hole24 = model.Holes.AddThroughAll(profile20, 1, holedata23)
15037: stepName = "helpers.CheckFeature"
15038: CheckFeature(doc, hole24, volume25, "change", "model.Holes.AddThroughAll", False)
            Case "D08a"
            Case "D08b"
            Case "D09a"
            Case "D09b"
            Case "D11a"
            Case "A12a/A12-sub"
15045: stepName = "helpers.Dependency"
15046: filename1 = Dependency("P01a")
15047: stepName = "doc.Occurrences.AddByFilename"
15048: occurrence2 = doc.Occurrences.AddByFilename(filename1)
15049: stepName = "helpers.ClearInitialRelations"
15050: ClearInitialRelations(occurrence2)
15051: stepName = "occurrence2.PutTransform"
15052: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
15053: stepName = "doc.Relations3d.AddGround"
15054: ground3 = doc.Relations3d.AddGround(occurrence2)
15055: stepName = "helpers.Dependency"
15056: filename4 = Dependency("P16a")
15057: stepName = "doc.Occurrences.AddByFilename"
15058: occurrence5 = doc.Occurrences.AddByFilename(filename4)
15059: stepName = "helpers.ClearInitialRelations"
15060: ClearInitialRelations(occurrence5)
15061: stepName = "occurrence5.PutTransform"
15062: occurrence5.PutTransform(0.0, 0.0, 0.01, 0, 0, 0)
15063: stepName = "doc.Relations3d.AddGround"
15064: ground6 = doc.Relations3d.AddGround(occurrence5)
15065: stepName = "helpers.CheckAssembly"
15066: CheckAssembly(doc, 2, 2, 0)
            Case "A12b/A12-sub"
15068: stepName = "helpers.Dependency"
15069: filename1 = Dependency("P01a")
15070: stepName = "doc.Occurrences.AddByFilename"
15071: occurrence2 = doc.Occurrences.AddByFilename(filename1)
15072: stepName = "helpers.ClearInitialRelations"
15073: ClearInitialRelations(occurrence2)
15074: stepName = "occurrence2.PutTransform"
15075: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
15076: stepName = "doc.Relations3d.AddGround"
15077: ground3 = doc.Relations3d.AddGround(occurrence2)
15078: stepName = "helpers.Dependency"
15079: filename4 = Dependency("P16a")
15080: stepName = "doc.Occurrences.AddByFilename"
15081: occurrence5 = doc.Occurrences.AddByFilename(filename4)
15082: stepName = "helpers.ClearInitialRelations"
15083: ClearInitialRelations(occurrence5)
15084: stepName = "occurrence5.PutTransform"
15085: occurrence5.PutTransform(0.0, 0.0, 0.01, 0, 0, 0)
15086: stepName = "doc.Relations3d.AddGround"
15087: ground6 = doc.Relations3d.AddGround(occurrence5)
15088: stepName = "helpers.CheckAssembly"
15089: CheckAssembly(doc, 2, 2, 0)
            Case "A12c/A12-sub"
15091: stepName = "helpers.Dependency"
15092: filename1 = Dependency("P01a")
15093: stepName = "doc.Occurrences.AddByFilename"
15094: occurrence2 = doc.Occurrences.AddByFilename(filename1)
15095: stepName = "helpers.ClearInitialRelations"
15096: ClearInitialRelations(occurrence2)
15097: stepName = "occurrence2.PutTransform"
15098: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
15099: stepName = "doc.Relations3d.AddGround"
15100: ground3 = doc.Relations3d.AddGround(occurrence2)
15101: stepName = "helpers.Dependency"
15102: filename4 = Dependency("P16a")
15103: stepName = "doc.Occurrences.AddByFilename"
15104: occurrence5 = doc.Occurrences.AddByFilename(filename4)
15105: stepName = "helpers.ClearInitialRelations"
15106: ClearInitialRelations(occurrence5)
15107: stepName = "occurrence5.PutTransform"
15108: occurrence5.PutTransform(0.0, 0.0, 0.01, 0, 0, 0)
15109: stepName = "doc.Relations3d.AddGround"
15110: ground6 = doc.Relations3d.AddGround(occurrence5)
15111: stepName = "helpers.CheckAssembly"
15112: CheckAssembly(doc, 2, 2, 0)
            Case "A13a/A13-pair"
15114: stepName = "helpers.Dependency"
15115: filename1 = Dependency("P01a")
15116: stepName = "doc.Occurrences.AddByFilename"
15117: occurrence2 = doc.Occurrences.AddByFilename(filename1)
15118: stepName = "helpers.ClearInitialRelations"
15119: ClearInitialRelations(occurrence2)
15120: stepName = "occurrence2.PutTransform"
15121: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
15122: stepName = "doc.Relations3d.AddGround"
15123: ground3 = doc.Relations3d.AddGround(occurrence2)
15124: stepName = "helpers.Dependency"
15125: filename4 = Dependency("P16a")
15126: stepName = "doc.Occurrences.AddByFilename"
15127: occurrence5 = doc.Occurrences.AddByFilename(filename4)
15128: stepName = "helpers.ClearInitialRelations"
15129: ClearInitialRelations(occurrence5)
15130: stepName = "occurrence5.PutTransform"
15131: occurrence5.PutTransform(0.0, 0.0, 0.01, 0, 0, 0)
15132: stepName = "doc.Relations3d.AddGround"
15133: ground6 = doc.Relations3d.AddGround(occurrence5)
15134: stepName = "helpers.CheckAssembly"
15135: CheckAssembly(doc, 2, 2, 0)
            Case "A13a/A13-mid"
15137: stepName = "helpers.Dependency"
15138: filename1 = Dependency("P02a")
15139: stepName = "doc.Occurrences.AddByFilename"
15140: occurrence2 = doc.Occurrences.AddByFilename(filename1)
15141: stepName = "helpers.ClearInitialRelations"
15142: ClearInitialRelations(occurrence2)
15143: stepName = "occurrence2.PutTransform"
15144: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
15145: stepName = "doc.Relations3d.AddGround"
15146: ground3 = doc.Relations3d.AddGround(occurrence2)
15147: stepName = "helpers.SubAssemblyFile"
15148: filename4 = SubAssemblyFile(doc, "A13a/A13-pair", "A13-pair")
15149: stepName = "doc.Occurrences.AddByFilename"
15150: occurrence5 = doc.Occurrences.AddByFilename(filename4)
15151: stepName = "helpers.ClearInitialRelations"
15152: ClearInitialRelations(occurrence5)
15153: stepName = "occurrence5.PutTransform"
15154: occurrence5.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
15155: stepName = "doc.Relations3d.AddGround"
15156: ground6 = doc.Relations3d.AddGround(occurrence5)
15157: stepName = "helpers.CheckAssembly"
15158: CheckAssembly(doc, 2, 2, 0)
            Case "A13b/A13-pair"
15160: stepName = "helpers.Dependency"
15161: filename1 = Dependency("P01a")
15162: stepName = "doc.Occurrences.AddByFilename"
15163: occurrence2 = doc.Occurrences.AddByFilename(filename1)
15164: stepName = "helpers.ClearInitialRelations"
15165: ClearInitialRelations(occurrence2)
15166: stepName = "occurrence2.PutTransform"
15167: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
15168: stepName = "doc.Relations3d.AddGround"
15169: ground3 = doc.Relations3d.AddGround(occurrence2)
15170: stepName = "helpers.Dependency"
15171: filename4 = Dependency("P16a")
15172: stepName = "doc.Occurrences.AddByFilename"
15173: occurrence5 = doc.Occurrences.AddByFilename(filename4)
15174: stepName = "helpers.ClearInitialRelations"
15175: ClearInitialRelations(occurrence5)
15176: stepName = "occurrence5.PutTransform"
15177: occurrence5.PutTransform(0.0, 0.0, 0.01, 0, 0, 0)
15178: stepName = "doc.Relations3d.AddGround"
15179: ground6 = doc.Relations3d.AddGround(occurrence5)
15180: stepName = "helpers.CheckAssembly"
15181: CheckAssembly(doc, 2, 2, 0)
            Case "A13b/A13-mid"
15183: stepName = "helpers.Dependency"
15184: filename1 = Dependency("P02a")
15185: stepName = "doc.Occurrences.AddByFilename"
15186: occurrence2 = doc.Occurrences.AddByFilename(filename1)
15187: stepName = "helpers.ClearInitialRelations"
15188: ClearInitialRelations(occurrence2)
15189: stepName = "occurrence2.PutTransform"
15190: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
15191: stepName = "doc.Relations3d.AddGround"
15192: ground3 = doc.Relations3d.AddGround(occurrence2)
15193: stepName = "helpers.SubAssemblyFile"
15194: filename4 = SubAssemblyFile(doc, "A13b/A13-pair", "A13-pair")
15195: stepName = "doc.Occurrences.AddByFilename"
15196: occurrence5 = doc.Occurrences.AddByFilename(filename4)
15197: stepName = "helpers.ClearInitialRelations"
15198: ClearInitialRelations(occurrence5)
15199: stepName = "occurrence5.PutTransform"
15200: occurrence5.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
15201: stepName = "doc.Relations3d.AddGround"
15202: ground6 = doc.Relations3d.AddGround(occurrence5)
15203: stepName = "helpers.CheckAssembly"
15204: CheckAssembly(doc, 2, 2, 0)
            Case "A21a/A21-pair"
15206: stepName = "helpers.Dependency"
15207: filename1 = Dependency("P01a")
15208: stepName = "doc.Occurrences.AddByFilename"
15209: occurrence2 = doc.Occurrences.AddByFilename(filename1)
15210: stepName = "helpers.ClearInitialRelations"
15211: ClearInitialRelations(occurrence2)
15212: stepName = "occurrence2.PutTransform"
15213: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
15214: stepName = "doc.Relations3d.AddGround"
15215: ground3 = doc.Relations3d.AddGround(occurrence2)
15216: stepName = "helpers.Dependency"
15217: filename4 = Dependency("P16a")
15218: stepName = "doc.Occurrences.AddByFilename"
15219: occurrence5 = doc.Occurrences.AddByFilename(filename4)
15220: stepName = "helpers.ClearInitialRelations"
15221: ClearInitialRelations(occurrence5)
15222: stepName = "occurrence5.PutTransform"
15223: occurrence5.PutTransform(0.0, 0.0, 0.01, 0, 0, 0)
15224: stepName = "doc.Relations3d.AddGround"
15225: ground6 = doc.Relations3d.AddGround(occurrence5)
15226: stepName = "helpers.CheckAssembly"
15227: CheckAssembly(doc, 2, 2, 0)
            Case "A21b/A21-pair"
15229: stepName = "helpers.Dependency"
15230: filename1 = Dependency("P01a")
15231: stepName = "doc.Occurrences.AddByFilename"
15232: occurrence2 = doc.Occurrences.AddByFilename(filename1)
15233: stepName = "helpers.ClearInitialRelations"
15234: ClearInitialRelations(occurrence2)
15235: stepName = "occurrence2.PutTransform"
15236: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
15237: stepName = "doc.Relations3d.AddGround"
15238: ground3 = doc.Relations3d.AddGround(occurrence2)
15239: stepName = "helpers.Dependency"
15240: filename4 = Dependency("P16a")
15241: stepName = "doc.Occurrences.AddByFilename"
15242: occurrence5 = doc.Occurrences.AddByFilename(filename4)
15243: stepName = "helpers.ClearInitialRelations"
15244: ClearInitialRelations(occurrence5)
15245: stepName = "occurrence5.PutTransform"
15246: occurrence5.PutTransform(0.0, 0.0, 0.01, 0, 0, 0)
15247: stepName = "doc.Relations3d.AddGround"
15248: ground6 = doc.Relations3d.AddGround(occurrence5)
15249: stepName = "helpers.CheckAssembly"
15250: CheckAssembly(doc, 2, 2, 0)
            Case "A21c/A21-pair"
15252: stepName = "helpers.Dependency"
15253: filename1 = Dependency("P01a")
15254: stepName = "doc.Occurrences.AddByFilename"
15255: occurrence2 = doc.Occurrences.AddByFilename(filename1)
15256: stepName = "helpers.ClearInitialRelations"
15257: ClearInitialRelations(occurrence2)
15258: stepName = "occurrence2.PutTransform"
15259: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
15260: stepName = "doc.Relations3d.AddGround"
15261: ground3 = doc.Relations3d.AddGround(occurrence2)
15262: stepName = "helpers.Dependency"
15263: filename4 = Dependency("P16a")
15264: stepName = "doc.Occurrences.AddByFilename"
15265: occurrence5 = doc.Occurrences.AddByFilename(filename4)
15266: stepName = "helpers.ClearInitialRelations"
15267: ClearInitialRelations(occurrence5)
15268: stepName = "occurrence5.PutTransform"
15269: occurrence5.PutTransform(0.0, 0.0, 0.01, 0, 0, 0)
15270: stepName = "doc.Relations3d.AddGround"
15271: ground6 = doc.Relations3d.AddGround(occurrence5)
15272: stepName = "helpers.CheckAssembly"
15273: CheckAssembly(doc, 2, 2, 0)
            Case "A22a/A21-pair"
15275: stepName = "helpers.Dependency"
15276: filename1 = Dependency("P01a")
15277: stepName = "doc.Occurrences.AddByFilename"
15278: occurrence2 = doc.Occurrences.AddByFilename(filename1)
15279: stepName = "helpers.ClearInitialRelations"
15280: ClearInitialRelations(occurrence2)
15281: stepName = "occurrence2.PutTransform"
15282: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
15283: stepName = "doc.Relations3d.AddGround"
15284: ground3 = doc.Relations3d.AddGround(occurrence2)
15285: stepName = "helpers.Dependency"
15286: filename4 = Dependency("P16a")
15287: stepName = "doc.Occurrences.AddByFilename"
15288: occurrence5 = doc.Occurrences.AddByFilename(filename4)
15289: stepName = "helpers.ClearInitialRelations"
15290: ClearInitialRelations(occurrence5)
15291: stepName = "occurrence5.PutTransform"
15292: occurrence5.PutTransform(0.0, 0.0, 0.01, 0, 0, 0)
15293: stepName = "doc.Relations3d.AddGround"
15294: ground6 = doc.Relations3d.AddGround(occurrence5)
15295: stepName = "helpers.CheckAssembly"
15296: CheckAssembly(doc, 2, 2, 0)
            Case "A22b/A21-pair"
15298: stepName = "helpers.Dependency"
15299: filename1 = Dependency("P01a")
15300: stepName = "doc.Occurrences.AddByFilename"
15301: occurrence2 = doc.Occurrences.AddByFilename(filename1)
15302: stepName = "helpers.ClearInitialRelations"
15303: ClearInitialRelations(occurrence2)
15304: stepName = "occurrence2.PutTransform"
15305: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
15306: stepName = "doc.Relations3d.AddGround"
15307: ground3 = doc.Relations3d.AddGround(occurrence2)
15308: stepName = "helpers.Dependency"
15309: filename4 = Dependency("P16a")
15310: stepName = "doc.Occurrences.AddByFilename"
15311: occurrence5 = doc.Occurrences.AddByFilename(filename4)
15312: stepName = "helpers.ClearInitialRelations"
15313: ClearInitialRelations(occurrence5)
15314: stepName = "occurrence5.PutTransform"
15315: occurrence5.PutTransform(0.0, 0.0, 0.01, 0, 0, 0)
15316: stepName = "doc.Relations3d.AddGround"
15317: ground6 = doc.Relations3d.AddGround(occurrence5)
15318: stepName = "helpers.CheckAssembly"
15319: CheckAssembly(doc, 2, 2, 0)
            Case "A24a/A24-pair"
15321: stepName = "helpers.Dependency"
15322: filename1 = Dependency("P01a")
15323: stepName = "doc.Occurrences.AddByFilename"
15324: occurrence2 = doc.Occurrences.AddByFilename(filename1)
15325: stepName = "helpers.ClearInitialRelations"
15326: ClearInitialRelations(occurrence2)
15327: stepName = "occurrence2.PutTransform"
15328: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
15329: stepName = "doc.Relations3d.AddGround"
15330: ground3 = doc.Relations3d.AddGround(occurrence2)
15331: stepName = "helpers.Dependency"
15332: filename4 = Dependency("P16a")
15333: stepName = "doc.Occurrences.AddByFilename"
15334: occurrence5 = doc.Occurrences.AddByFilename(filename4)
15335: stepName = "helpers.ClearInitialRelations"
15336: ClearInitialRelations(occurrence5)
15337: stepName = "occurrence5.PutTransform"
15338: occurrence5.PutTransform(0.0, 0.0, 0.01, 0, 0, 0)
15339: stepName = "occurrence5.OccurrenceDocument.Models.Item"
15340: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
15341: stepName = "helpers.FaceAt"
15342: face7 = FaceAt(componentmodel6, 0.0, 0.0, 0.0, 0, 0, -1)
15343: stepName = "doc.CreateReference"
15344: reference8 = doc.CreateReference(occurrence5, face7)
15345: stepName = "occurrence2.OccurrenceDocument.Models.Item"
15346: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
15347: stepName = "helpers.FaceAt"
15348: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.01, 0, 0, 1)
15349: stepName = "doc.CreateReference"
15350: reference11 = doc.CreateReference(occurrence2, face10)
15351: stepName = "doc.Relations3d.AddPlanar"
15352: array316 = TypedArray("Double", New Object() {0.0, 0.0, 0.0})
15353: array317 = TypedArray("Double", New Object() {0.0, 0.0, 0.01})
15354: relation12 = doc.Relations3d.AddPlanar(reference8, reference11, False, array316, array317)
15355: stepName = "relation12.FixedOffset"
15356: relation12.FixedOffset = True
15357: stepName = "relation12.Offset"
15358: relation12.Offset = 0.0
15359: stepName = "relation12.NormalsAligned"
15360: relation12.NormalsAligned = False
15361: stepName = "helpers.CheckJoint"
15362: CheckJoint(relation12, "planar", 0.0, 0.0, False)
15363: stepName = "helpers.CheckAssembly"
15364: CheckAssembly(doc, 2, 2, 1)
            Case "A24b/A24-pair"
15366: stepName = "helpers.Dependency"
15367: filename1 = Dependency("P01a")
15368: stepName = "doc.Occurrences.AddByFilename"
15369: occurrence2 = doc.Occurrences.AddByFilename(filename1)
15370: stepName = "helpers.ClearInitialRelations"
15371: ClearInitialRelations(occurrence2)
15372: stepName = "occurrence2.PutTransform"
15373: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
15374: stepName = "doc.Relations3d.AddGround"
15375: ground3 = doc.Relations3d.AddGround(occurrence2)
15376: stepName = "helpers.Dependency"
15377: filename4 = Dependency("P16a")
15378: stepName = "doc.Occurrences.AddByFilename"
15379: occurrence5 = doc.Occurrences.AddByFilename(filename4)
15380: stepName = "helpers.ClearInitialRelations"
15381: ClearInitialRelations(occurrence5)
15382: stepName = "occurrence5.PutTransform"
15383: occurrence5.PutTransform(0.0, 0.0, 0.01, 0, 0, 0)
15384: stepName = "occurrence5.OccurrenceDocument.Models.Item"
15385: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
15386: stepName = "helpers.FaceAt"
15387: face7 = FaceAt(componentmodel6, 0.0, 0.0, 0.0, 0, 0, -1)
15388: stepName = "doc.CreateReference"
15389: reference8 = doc.CreateReference(occurrence5, face7)
15390: stepName = "occurrence2.OccurrenceDocument.Models.Item"
15391: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
15392: stepName = "helpers.FaceAt"
15393: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.01, 0, 0, 1)
15394: stepName = "doc.CreateReference"
15395: reference11 = doc.CreateReference(occurrence2, face10)
15396: stepName = "doc.Relations3d.AddPlanar"
15397: array318 = TypedArray("Double", New Object() {0.0, 0.0, 0.0})
15398: array319 = TypedArray("Double", New Object() {0.0, 0.0, 0.01})
15399: relation12 = doc.Relations3d.AddPlanar(reference8, reference11, False, array318, array319)
15400: stepName = "relation12.FixedOffset"
15401: relation12.FixedOffset = True
15402: stepName = "relation12.Offset"
15403: relation12.Offset = 0.0
15404: stepName = "relation12.NormalsAligned"
15405: relation12.NormalsAligned = False
15406: stepName = "helpers.CheckJoint"
15407: CheckJoint(relation12, "planar", 0.0, 0.0, False)
15408: stepName = "helpers.CheckAssembly"
15409: CheckAssembly(doc, 2, 2, 1)
            Case "F10a-block"
15411: stepName = "helpers.BasePlane"
15412: plane1 = BasePlane(doc, "XY")
15413: stepName = "doc.ProfileSets.Add"
15414: ps2 = doc.ProfileSets.Add()
15415: stepName = "ps2.Profiles.Add"
15416: profile3 = ps2.Profiles.Add(plane1)
15417: stepName = "profile3.Lines2d.AddBy2Points"
15418: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
15419: stepName = "profile3.Lines2d.AddBy2Points"
15420: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
15421: stepName = "profile3.Lines2d.AddBy2Points"
15422: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
15423: stepName = "profile3.Lines2d.AddBy2Points"
15424: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
15425: stepName = "profile3.Relations2d.AddKeypoint"
15426: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
15427: stepName = "profile3.Relations2d.AddKeypoint"
15428: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
15429: stepName = "profile3.Relations2d.AddKeypoint"
15430: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
15431: stepName = "profile3.Relations2d.AddKeypoint"
15432: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
15433: stepName = "profile3.Relations2d.AddFix"
15434: profile3.Relations2d.AddFix(line4)
15435: stepName = "profile3.Relations2d.AddFix"
15436: profile3.Relations2d.AddFix(line6)
15437: stepName = "profile3.Dimensions.Constraint"
15438: profile3.Dimensions.Constraint = False
15439: stepName = "profile3.Dimensions.AddLength"
15440: dimension8 = profile3.Dimensions.AddLength(line4)
15441: stepName = "profile3.Dimensions.AddLength"
15442: dimension9 = profile3.Dimensions.AddLength(line5)
15443: stepName = "profile3.End"
15444: validation10 = profile3.[End](12)
15445: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
15446: stepName = "profile3.Visible"
15447: profile3.Visible = False
15448: stepName = "helpers.BodyVolume"
15449: volume11 = BodyVolume(doc)
15450: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
15451: array320 = TypedArray("Profile", New Object() {profile3})
15452: model = doc.Models.AddFiniteExtrudedProtrusion(1, array320, PlaneSide(plane1, 2, 2), 0.01)
15453: stepName = "helpers.CheckFeature"
15454: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
15455: stepName = "model.ExtrudedProtrusions.Item"
15456: feature12 = model.ExtrudedProtrusions.Item(1)
            Case "F10a-pin"
15458: stepName = "helpers.BasePlane"
15459: plane1 = BasePlane(doc, "XY")
15460: stepName = "doc.ProfileSets.Add"
15461: ps2 = doc.ProfileSets.Add()
15462: stepName = "ps2.Profiles.Add"
15463: profile3 = ps2.Profiles.Add(plane1)
15464: stepName = "profile3.Circles2d.AddByCenterRadius"
15465: circle4 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), 0.0025)
15466: stepName = "profile3.Relations2d.AddFix"
15467: profile3.Relations2d.AddFix(circle4)
15468: stepName = "profile3.Dimensions.Constraint"
15469: profile3.Dimensions.Constraint = False
15470: stepName = "profile3.Dimensions.AddCircularDiameter"
15471: dimension5 = profile3.Dimensions.AddCircularDiameter(circle4)
15472: stepName = "profile3.End"
15473: validation6 = profile3.[End](12)
15474: If CInt(validation6) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation6))
15475: stepName = "profile3.Visible"
15476: profile3.Visible = False
15477: stepName = "helpers.BodyVolume"
15478: volume7 = BodyVolume(doc)
15479: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
15480: array321 = TypedArray("Profile", New Object() {profile3})
15481: model = doc.Models.AddFiniteExtrudedProtrusion(1, array321, PlaneSide(plane1, 2, 2), 0.02)
15482: stepName = "helpers.CheckFeature"
15483: CheckFeature(doc, model, volume7, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
15484: stepName = "model.ExtrudedProtrusions.Item"
15485: feature8 = model.ExtrudedProtrusions.Item(1)
            Case "F10b-block"
15487: stepName = "helpers.BasePlane"
15488: plane1 = BasePlane(doc, "XY")
15489: stepName = "doc.ProfileSets.Add"
15490: ps2 = doc.ProfileSets.Add()
15491: stepName = "ps2.Profiles.Add"
15492: profile3 = ps2.Profiles.Add(plane1)
15493: stepName = "profile3.Lines2d.AddBy2Points"
15494: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
15495: stepName = "profile3.Lines2d.AddBy2Points"
15496: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
15497: stepName = "profile3.Lines2d.AddBy2Points"
15498: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
15499: stepName = "profile3.Lines2d.AddBy2Points"
15500: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
15501: stepName = "profile3.Relations2d.AddKeypoint"
15502: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
15503: stepName = "profile3.Relations2d.AddKeypoint"
15504: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
15505: stepName = "profile3.Relations2d.AddKeypoint"
15506: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
15507: stepName = "profile3.Relations2d.AddKeypoint"
15508: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
15509: stepName = "profile3.Relations2d.AddFix"
15510: profile3.Relations2d.AddFix(line4)
15511: stepName = "profile3.Relations2d.AddFix"
15512: profile3.Relations2d.AddFix(line6)
15513: stepName = "profile3.Dimensions.Constraint"
15514: profile3.Dimensions.Constraint = False
15515: stepName = "profile3.Dimensions.AddLength"
15516: dimension8 = profile3.Dimensions.AddLength(line4)
15517: stepName = "profile3.Dimensions.AddLength"
15518: dimension9 = profile3.Dimensions.AddLength(line5)
15519: stepName = "profile3.End"
15520: validation10 = profile3.[End](12)
15521: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
15522: stepName = "profile3.Visible"
15523: profile3.Visible = False
15524: stepName = "helpers.BodyVolume"
15525: volume11 = BodyVolume(doc)
15526: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
15527: array322 = TypedArray("Profile", New Object() {profile3})
15528: model = doc.Models.AddFiniteExtrudedProtrusion(1, array322, PlaneSide(plane1, 2, 2), 0.01)
15529: stepName = "helpers.CheckFeature"
15530: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
15531: stepName = "model.ExtrudedProtrusions.Item"
15532: feature12 = model.ExtrudedProtrusions.Item(1)
            Case "F10b-pin"
15534: stepName = "helpers.BasePlane"
15535: plane1 = BasePlane(doc, "XY")
15536: stepName = "doc.ProfileSets.Add"
15537: ps2 = doc.ProfileSets.Add()
15538: stepName = "ps2.Profiles.Add"
15539: profile3 = ps2.Profiles.Add(plane1)
15540: stepName = "profile3.Circles2d.AddByCenterRadius"
15541: circle4 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), 0.0025)
15542: stepName = "profile3.Relations2d.AddFix"
15543: profile3.Relations2d.AddFix(circle4)
15544: stepName = "profile3.Dimensions.Constraint"
15545: profile3.Dimensions.Constraint = False
15546: stepName = "profile3.Dimensions.AddCircularDiameter"
15547: dimension5 = profile3.Dimensions.AddCircularDiameter(circle4)
15548: stepName = "profile3.End"
15549: validation6 = profile3.[End](12)
15550: If CInt(validation6) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation6))
15551: stepName = "profile3.Visible"
15552: profile3.Visible = False
15553: stepName = "helpers.BodyVolume"
15554: volume7 = BodyVolume(doc)
15555: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
15556: array323 = TypedArray("Profile", New Object() {profile3})
15557: model = doc.Models.AddFiniteExtrudedProtrusion(1, array323, PlaneSide(plane1, 2, 2), 0.02)
15558: stepName = "helpers.CheckFeature"
15559: CheckFeature(doc, model, volume7, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
15560: stepName = "model.ExtrudedProtrusions.Item"
15561: feature8 = model.ExtrudedProtrusions.Item(1)
            Case "F10c-block"
15563: stepName = "helpers.BasePlane"
15564: plane1 = BasePlane(doc, "XY")
15565: stepName = "doc.ProfileSets.Add"
15566: ps2 = doc.ProfileSets.Add()
15567: stepName = "ps2.Profiles.Add"
15568: profile3 = ps2.Profiles.Add(plane1)
15569: stepName = "profile3.Lines2d.AddBy2Points"
15570: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
15571: stepName = "profile3.Lines2d.AddBy2Points"
15572: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
15573: stepName = "profile3.Lines2d.AddBy2Points"
15574: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
15575: stepName = "profile3.Lines2d.AddBy2Points"
15576: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
15577: stepName = "profile3.Relations2d.AddKeypoint"
15578: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
15579: stepName = "profile3.Relations2d.AddKeypoint"
15580: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
15581: stepName = "profile3.Relations2d.AddKeypoint"
15582: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
15583: stepName = "profile3.Relations2d.AddKeypoint"
15584: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
15585: stepName = "profile3.Relations2d.AddFix"
15586: profile3.Relations2d.AddFix(line4)
15587: stepName = "profile3.Relations2d.AddFix"
15588: profile3.Relations2d.AddFix(line6)
15589: stepName = "profile3.Dimensions.Constraint"
15590: profile3.Dimensions.Constraint = False
15591: stepName = "profile3.Dimensions.AddLength"
15592: dimension8 = profile3.Dimensions.AddLength(line4)
15593: stepName = "profile3.Dimensions.AddLength"
15594: dimension9 = profile3.Dimensions.AddLength(line5)
15595: stepName = "profile3.End"
15596: validation10 = profile3.[End](12)
15597: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
15598: stepName = "profile3.Visible"
15599: profile3.Visible = False
15600: stepName = "helpers.BodyVolume"
15601: volume11 = BodyVolume(doc)
15602: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
15603: array324 = TypedArray("Profile", New Object() {profile3})
15604: model = doc.Models.AddFiniteExtrudedProtrusion(1, array324, PlaneSide(plane1, 2, 2), 0.01)
15605: stepName = "helpers.CheckFeature"
15606: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
15607: stepName = "model.ExtrudedProtrusions.Item"
15608: feature12 = model.ExtrudedProtrusions.Item(1)
            Case "F10c-pin"
15610: stepName = "helpers.BasePlane"
15611: plane1 = BasePlane(doc, "XY")
15612: stepName = "doc.ProfileSets.Add"
15613: ps2 = doc.ProfileSets.Add()
15614: stepName = "ps2.Profiles.Add"
15615: profile3 = ps2.Profiles.Add(plane1)
15616: stepName = "profile3.Circles2d.AddByCenterRadius"
15617: circle4 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), 0.0025)
15618: stepName = "profile3.Relations2d.AddFix"
15619: profile3.Relations2d.AddFix(circle4)
15620: stepName = "profile3.Dimensions.Constraint"
15621: profile3.Dimensions.Constraint = False
15622: stepName = "profile3.Dimensions.AddCircularDiameter"
15623: dimension5 = profile3.Dimensions.AddCircularDiameter(circle4)
15624: stepName = "profile3.End"
15625: validation6 = profile3.[End](12)
15626: If CInt(validation6) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation6))
15627: stepName = "profile3.Visible"
15628: profile3.Visible = False
15629: stepName = "helpers.BodyVolume"
15630: volume7 = BodyVolume(doc)
15631: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
15632: array325 = TypedArray("Profile", New Object() {profile3})
15633: model = doc.Models.AddFiniteExtrudedProtrusion(1, array325, PlaneSide(plane1, 2, 2), 0.02)
15634: stepName = "helpers.CheckFeature"
15635: CheckFeature(doc, model, volume7, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
15636: stepName = "model.ExtrudedProtrusions.Item"
15637: feature8 = model.ExtrudedProtrusions.Item(1)
            Case "F10d-block"
15639: stepName = "helpers.BasePlane"
15640: plane1 = BasePlane(doc, "XY")
15641: stepName = "doc.ProfileSets.Add"
15642: ps2 = doc.ProfileSets.Add()
15643: stepName = "ps2.Profiles.Add"
15644: profile3 = ps2.Profiles.Add(plane1)
15645: stepName = "profile3.Lines2d.AddBy2Points"
15646: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
15647: stepName = "profile3.Lines2d.AddBy2Points"
15648: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
15649: stepName = "profile3.Lines2d.AddBy2Points"
15650: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
15651: stepName = "profile3.Lines2d.AddBy2Points"
15652: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
15653: stepName = "profile3.Relations2d.AddKeypoint"
15654: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
15655: stepName = "profile3.Relations2d.AddKeypoint"
15656: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
15657: stepName = "profile3.Relations2d.AddKeypoint"
15658: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
15659: stepName = "profile3.Relations2d.AddKeypoint"
15660: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
15661: stepName = "profile3.Relations2d.AddFix"
15662: profile3.Relations2d.AddFix(line4)
15663: stepName = "profile3.Relations2d.AddFix"
15664: profile3.Relations2d.AddFix(line6)
15665: stepName = "profile3.Dimensions.Constraint"
15666: profile3.Dimensions.Constraint = False
15667: stepName = "profile3.Dimensions.AddLength"
15668: dimension8 = profile3.Dimensions.AddLength(line4)
15669: stepName = "profile3.Dimensions.AddLength"
15670: dimension9 = profile3.Dimensions.AddLength(line5)
15671: stepName = "profile3.End"
15672: validation10 = profile3.[End](12)
15673: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
15674: stepName = "profile3.Visible"
15675: profile3.Visible = False
15676: stepName = "helpers.BodyVolume"
15677: volume11 = BodyVolume(doc)
15678: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
15679: array326 = TypedArray("Profile", New Object() {profile3})
15680: model = doc.Models.AddFiniteExtrudedProtrusion(1, array326, PlaneSide(plane1, 2, 2), 0.01)
15681: stepName = "helpers.CheckFeature"
15682: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
15683: stepName = "model.ExtrudedProtrusions.Item"
15684: feature12 = model.ExtrudedProtrusions.Item(1)
            Case "F10d-pin"
15686: stepName = "helpers.BasePlane"
15687: plane1 = BasePlane(doc, "XY")
15688: stepName = "doc.ProfileSets.Add"
15689: ps2 = doc.ProfileSets.Add()
15690: stepName = "ps2.Profiles.Add"
15691: profile3 = ps2.Profiles.Add(plane1)
15692: stepName = "profile3.Circles2d.AddByCenterRadius"
15693: circle4 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), 0.0025)
15694: stepName = "profile3.Relations2d.AddFix"
15695: profile3.Relations2d.AddFix(circle4)
15696: stepName = "profile3.Dimensions.Constraint"
15697: profile3.Dimensions.Constraint = False
15698: stepName = "profile3.Dimensions.AddCircularDiameter"
15699: dimension5 = profile3.Dimensions.AddCircularDiameter(circle4)
15700: stepName = "profile3.End"
15701: validation6 = profile3.[End](12)
15702: If CInt(validation6) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation6))
15703: stepName = "profile3.Visible"
15704: profile3.Visible = False
15705: stepName = "helpers.BodyVolume"
15706: volume7 = BodyVolume(doc)
15707: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
15708: array327 = TypedArray("Profile", New Object() {profile3})
15709: model = doc.Models.AddFiniteExtrudedProtrusion(1, array327, PlaneSide(plane1, 2, 2), 0.02)
15710: stepName = "helpers.CheckFeature"
15711: CheckFeature(doc, model, volume7, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
15712: stepName = "model.ExtrudedProtrusions.Item"
15713: feature8 = model.ExtrudedProtrusions.Item(1)
            Case "F10e-block"
15715: stepName = "helpers.BasePlane"
15716: plane1 = BasePlane(doc, "XY")
15717: stepName = "doc.ProfileSets.Add"
15718: ps2 = doc.ProfileSets.Add()
15719: stepName = "ps2.Profiles.Add"
15720: profile3 = ps2.Profiles.Add(plane1)
15721: stepName = "profile3.Lines2d.AddBy2Points"
15722: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
15723: stepName = "profile3.Lines2d.AddBy2Points"
15724: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
15725: stepName = "profile3.Lines2d.AddBy2Points"
15726: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
15727: stepName = "profile3.Lines2d.AddBy2Points"
15728: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
15729: stepName = "profile3.Relations2d.AddKeypoint"
15730: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
15731: stepName = "profile3.Relations2d.AddKeypoint"
15732: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
15733: stepName = "profile3.Relations2d.AddKeypoint"
15734: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
15735: stepName = "profile3.Relations2d.AddKeypoint"
15736: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
15737: stepName = "profile3.Relations2d.AddFix"
15738: profile3.Relations2d.AddFix(line4)
15739: stepName = "profile3.Relations2d.AddFix"
15740: profile3.Relations2d.AddFix(line6)
15741: stepName = "profile3.Dimensions.Constraint"
15742: profile3.Dimensions.Constraint = False
15743: stepName = "profile3.Dimensions.AddLength"
15744: dimension8 = profile3.Dimensions.AddLength(line4)
15745: stepName = "profile3.Dimensions.AddLength"
15746: dimension9 = profile3.Dimensions.AddLength(line5)
15747: stepName = "profile3.End"
15748: validation10 = profile3.[End](12)
15749: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
15750: stepName = "profile3.Visible"
15751: profile3.Visible = False
15752: stepName = "helpers.BodyVolume"
15753: volume11 = BodyVolume(doc)
15754: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
15755: array328 = TypedArray("Profile", New Object() {profile3})
15756: model = doc.Models.AddFiniteExtrudedProtrusion(1, array328, PlaneSide(plane1, 2, 2), 0.01)
15757: stepName = "helpers.CheckFeature"
15758: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
15759: stepName = "model.ExtrudedProtrusions.Item"
15760: feature12 = model.ExtrudedProtrusions.Item(1)
            Case "F10e-pin"
15762: stepName = "helpers.BasePlane"
15763: plane1 = BasePlane(doc, "XY")
15764: stepName = "doc.ProfileSets.Add"
15765: ps2 = doc.ProfileSets.Add()
15766: stepName = "ps2.Profiles.Add"
15767: profile3 = ps2.Profiles.Add(plane1)
15768: stepName = "profile3.Circles2d.AddByCenterRadius"
15769: circle4 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), 0.0025)
15770: stepName = "profile3.Relations2d.AddFix"
15771: profile3.Relations2d.AddFix(circle4)
15772: stepName = "profile3.Dimensions.Constraint"
15773: profile3.Dimensions.Constraint = False
15774: stepName = "profile3.Dimensions.AddCircularDiameter"
15775: dimension5 = profile3.Dimensions.AddCircularDiameter(circle4)
15776: stepName = "profile3.End"
15777: validation6 = profile3.[End](12)
15778: If CInt(validation6) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation6))
15779: stepName = "profile3.Visible"
15780: profile3.Visible = False
15781: stepName = "helpers.BodyVolume"
15782: volume7 = BodyVolume(doc)
15783: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
15784: array329 = TypedArray("Profile", New Object() {profile3})
15785: model = doc.Models.AddFiniteExtrudedProtrusion(1, array329, PlaneSide(plane1, 2, 2), 0.02)
15786: stepName = "helpers.CheckFeature"
15787: CheckFeature(doc, model, volume7, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
15788: stepName = "model.ExtrudedProtrusions.Item"
15789: feature8 = model.ExtrudedProtrusions.Item(1)
            Case "F10f-block"
15791: stepName = "helpers.BasePlane"
15792: plane1 = BasePlane(doc, "XY")
15793: stepName = "doc.ProfileSets.Add"
15794: ps2 = doc.ProfileSets.Add()
15795: stepName = "ps2.Profiles.Add"
15796: profile3 = ps2.Profiles.Add(plane1)
15797: stepName = "profile3.Lines2d.AddBy2Points"
15798: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
15799: stepName = "profile3.Lines2d.AddBy2Points"
15800: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
15801: stepName = "profile3.Lines2d.AddBy2Points"
15802: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
15803: stepName = "profile3.Lines2d.AddBy2Points"
15804: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
15805: stepName = "profile3.Relations2d.AddKeypoint"
15806: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
15807: stepName = "profile3.Relations2d.AddKeypoint"
15808: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
15809: stepName = "profile3.Relations2d.AddKeypoint"
15810: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
15811: stepName = "profile3.Relations2d.AddKeypoint"
15812: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
15813: stepName = "profile3.Relations2d.AddFix"
15814: profile3.Relations2d.AddFix(line4)
15815: stepName = "profile3.Relations2d.AddFix"
15816: profile3.Relations2d.AddFix(line6)
15817: stepName = "profile3.Dimensions.Constraint"
15818: profile3.Dimensions.Constraint = False
15819: stepName = "profile3.Dimensions.AddLength"
15820: dimension8 = profile3.Dimensions.AddLength(line4)
15821: stepName = "profile3.Dimensions.AddLength"
15822: dimension9 = profile3.Dimensions.AddLength(line5)
15823: stepName = "profile3.End"
15824: validation10 = profile3.[End](12)
15825: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
15826: stepName = "profile3.Visible"
15827: profile3.Visible = False
15828: stepName = "helpers.BodyVolume"
15829: volume11 = BodyVolume(doc)
15830: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
15831: array330 = TypedArray("Profile", New Object() {profile3})
15832: model = doc.Models.AddFiniteExtrudedProtrusion(1, array330, PlaneSide(plane1, 2, 2), 0.01)
15833: stepName = "helpers.CheckFeature"
15834: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
15835: stepName = "model.ExtrudedProtrusions.Item"
15836: feature12 = model.ExtrudedProtrusions.Item(1)
            Case "F10f-pin"
15838: stepName = "helpers.BasePlane"
15839: plane1 = BasePlane(doc, "XY")
15840: stepName = "doc.ProfileSets.Add"
15841: ps2 = doc.ProfileSets.Add()
15842: stepName = "ps2.Profiles.Add"
15843: profile3 = ps2.Profiles.Add(plane1)
15844: stepName = "profile3.Circles2d.AddByCenterRadius"
15845: circle4 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), 0.0025)
15846: stepName = "profile3.Relations2d.AddFix"
15847: profile3.Relations2d.AddFix(circle4)
15848: stepName = "profile3.Dimensions.Constraint"
15849: profile3.Dimensions.Constraint = False
15850: stepName = "profile3.Dimensions.AddCircularDiameter"
15851: dimension5 = profile3.Dimensions.AddCircularDiameter(circle4)
15852: stepName = "profile3.End"
15853: validation6 = profile3.[End](12)
15854: If CInt(validation6) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation6))
15855: stepName = "profile3.Visible"
15856: profile3.Visible = False
15857: stepName = "helpers.BodyVolume"
15858: volume7 = BodyVolume(doc)
15859: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
15860: array331 = TypedArray("Profile", New Object() {profile3})
15861: model = doc.Models.AddFiniteExtrudedProtrusion(1, array331, PlaneSide(plane1, 2, 2), 0.02)
15862: stepName = "helpers.CheckFeature"
15863: CheckFeature(doc, model, volume7, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
15864: stepName = "model.ExtrudedProtrusions.Item"
15865: feature8 = model.ExtrudedProtrusions.Item(1)
            Case "F10g-block"
15867: stepName = "helpers.BasePlane"
15868: plane1 = BasePlane(doc, "XY")
15869: stepName = "doc.ProfileSets.Add"
15870: ps2 = doc.ProfileSets.Add()
15871: stepName = "ps2.Profiles.Add"
15872: profile3 = ps2.Profiles.Add(plane1)
15873: stepName = "profile3.Lines2d.AddBy2Points"
15874: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
15875: stepName = "profile3.Lines2d.AddBy2Points"
15876: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
15877: stepName = "profile3.Lines2d.AddBy2Points"
15878: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
15879: stepName = "profile3.Lines2d.AddBy2Points"
15880: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
15881: stepName = "profile3.Relations2d.AddKeypoint"
15882: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
15883: stepName = "profile3.Relations2d.AddKeypoint"
15884: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
15885: stepName = "profile3.Relations2d.AddKeypoint"
15886: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
15887: stepName = "profile3.Relations2d.AddKeypoint"
15888: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
15889: stepName = "profile3.Relations2d.AddFix"
15890: profile3.Relations2d.AddFix(line4)
15891: stepName = "profile3.Relations2d.AddFix"
15892: profile3.Relations2d.AddFix(line6)
15893: stepName = "profile3.Dimensions.Constraint"
15894: profile3.Dimensions.Constraint = False
15895: stepName = "profile3.Dimensions.AddLength"
15896: dimension8 = profile3.Dimensions.AddLength(line4)
15897: stepName = "profile3.Dimensions.AddLength"
15898: dimension9 = profile3.Dimensions.AddLength(line5)
15899: stepName = "profile3.End"
15900: validation10 = profile3.[End](12)
15901: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
15902: stepName = "profile3.Visible"
15903: profile3.Visible = False
15904: stepName = "helpers.BodyVolume"
15905: volume11 = BodyVolume(doc)
15906: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
15907: array332 = TypedArray("Profile", New Object() {profile3})
15908: model = doc.Models.AddFiniteExtrudedProtrusion(1, array332, PlaneSide(plane1, 2, 2), 0.01)
15909: stepName = "helpers.CheckFeature"
15910: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
15911: stepName = "model.ExtrudedProtrusions.Item"
15912: feature12 = model.ExtrudedProtrusions.Item(1)
            Case "F10g-pin"
15914: stepName = "helpers.BasePlane"
15915: plane1 = BasePlane(doc, "XY")
15916: stepName = "doc.ProfileSets.Add"
15917: ps2 = doc.ProfileSets.Add()
15918: stepName = "ps2.Profiles.Add"
15919: profile3 = ps2.Profiles.Add(plane1)
15920: stepName = "profile3.Circles2d.AddByCenterRadius"
15921: circle4 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), 0.0025)
15922: stepName = "profile3.Relations2d.AddFix"
15923: profile3.Relations2d.AddFix(circle4)
15924: stepName = "profile3.Dimensions.Constraint"
15925: profile3.Dimensions.Constraint = False
15926: stepName = "profile3.Dimensions.AddCircularDiameter"
15927: dimension5 = profile3.Dimensions.AddCircularDiameter(circle4)
15928: stepName = "profile3.End"
15929: validation6 = profile3.[End](12)
15930: If CInt(validation6) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation6))
15931: stepName = "profile3.Visible"
15932: profile3.Visible = False
15933: stepName = "helpers.BodyVolume"
15934: volume7 = BodyVolume(doc)
15935: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
15936: array333 = TypedArray("Profile", New Object() {profile3})
15937: model = doc.Models.AddFiniteExtrudedProtrusion(1, array333, PlaneSide(plane1, 2, 2), 0.02)
15938: stepName = "helpers.CheckFeature"
15939: CheckFeature(doc, model, volume7, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
15940: stepName = "model.ExtrudedProtrusions.Item"
15941: feature8 = model.ExtrudedProtrusions.Item(1)
            Case "D09a-D09-part"
15943: stepName = "helpers.BasePlane"
15944: plane1 = BasePlane(doc, "XY")
15945: stepName = "doc.ProfileSets.Add"
15946: ps2 = doc.ProfileSets.Add()
15947: stepName = "ps2.Profiles.Add"
15948: profile3 = ps2.Profiles.Add(plane1)
15949: stepName = "profile3.Lines2d.AddBy2Points"
15950: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
15951: stepName = "profile3.Lines2d.AddBy2Points"
15952: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
15953: stepName = "profile3.Lines2d.AddBy2Points"
15954: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
15955: stepName = "profile3.Lines2d.AddBy2Points"
15956: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
15957: stepName = "profile3.Relations2d.AddKeypoint"
15958: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
15959: stepName = "profile3.Relations2d.AddKeypoint"
15960: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
15961: stepName = "profile3.Relations2d.AddKeypoint"
15962: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
15963: stepName = "profile3.Relations2d.AddKeypoint"
15964: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
15965: stepName = "profile3.Relations2d.AddFix"
15966: profile3.Relations2d.AddFix(line4)
15967: stepName = "profile3.Relations2d.AddFix"
15968: profile3.Relations2d.AddFix(line6)
15969: stepName = "profile3.Dimensions.Constraint"
15970: profile3.Dimensions.Constraint = False
15971: stepName = "profile3.Dimensions.AddLength"
15972: dimension8 = profile3.Dimensions.AddLength(line4)
15973: stepName = "profile3.Dimensions.AddLength"
15974: dimension9 = profile3.Dimensions.AddLength(line5)
15975: stepName = "profile3.End"
15976: validation10 = profile3.[End](12)
15977: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
15978: stepName = "profile3.Visible"
15979: profile3.Visible = False
15980: stepName = "helpers.BodyVolume"
15981: volume11 = BodyVolume(doc)
15982: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
15983: array334 = TypedArray("Profile", New Object() {profile3})
15984: model = doc.Models.AddFiniteExtrudedProtrusion(1, array334, PlaneSide(plane1, 2, 2), 0.01)
15985: stepName = "helpers.CheckFeature"
15986: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
15987: stepName = "model.ExtrudedProtrusions.Item"
15988: feature12 = model.ExtrudedProtrusions.Item(1)
            Case "D09b-D09-part"
15990: stepName = "helpers.BasePlane"
15991: plane1 = BasePlane(doc, "XY")
15992: stepName = "doc.ProfileSets.Add"
15993: ps2 = doc.ProfileSets.Add()
15994: stepName = "ps2.Profiles.Add"
15995: profile3 = ps2.Profiles.Add(plane1)
15996: stepName = "profile3.Lines2d.AddBy2Points"
15997: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
15998: stepName = "profile3.Lines2d.AddBy2Points"
15999: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
16000: stepName = "profile3.Lines2d.AddBy2Points"
16001: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
16002: stepName = "profile3.Lines2d.AddBy2Points"
16003: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
16004: stepName = "profile3.Relations2d.AddKeypoint"
16005: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
16006: stepName = "profile3.Relations2d.AddKeypoint"
16007: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
16008: stepName = "profile3.Relations2d.AddKeypoint"
16009: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
16010: stepName = "profile3.Relations2d.AddKeypoint"
16011: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
16012: stepName = "profile3.Relations2d.AddFix"
16013: profile3.Relations2d.AddFix(line4)
16014: stepName = "profile3.Relations2d.AddFix"
16015: profile3.Relations2d.AddFix(line6)
16016: stepName = "profile3.Dimensions.Constraint"
16017: profile3.Dimensions.Constraint = False
16018: stepName = "profile3.Dimensions.AddLength"
16019: dimension8 = profile3.Dimensions.AddLength(line4)
16020: stepName = "profile3.Dimensions.AddLength"
16021: dimension9 = profile3.Dimensions.AddLength(line5)
16022: stepName = "profile3.End"
16023: validation10 = profile3.[End](12)
16024: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
16025: stepName = "profile3.Visible"
16026: profile3.Visible = False
16027: stepName = "helpers.BodyVolume"
16028: volume11 = BodyVolume(doc)
16029: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
16030: array335 = TypedArray("Profile", New Object() {profile3})
16031: model = doc.Models.AddFiniteExtrudedProtrusion(1, array335, PlaneSide(plane1, 2, 2), 0.01)
16032: stepName = "helpers.CheckFeature"
16033: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
16034: stepName = "model.ExtrudedProtrusions.Item"
16035: feature12 = model.ExtrudedProtrusions.Item(1)
            Case Else
16037: Throw New Exception("No emitted design: " & id)
        End Select
        Catch ex As Exception
16040: If flangeDiagnosticText <> "" Then LogMessage(id & ": " & flangeDiagnosticText)
16041: If Not ex.Data.Contains("FixtureLine") Then ex.Data("FixtureLine") = Erl()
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
16052: Return ConvertLibrary(DirectCast(library, System.Runtime.InteropServices.ComTypes.ITypeLib))
    End Function
    Public Shared Function ConvertLibrary(ByVal library As System.Runtime.InteropServices.ComTypes.ITypeLib) As System.Reflection.Assembly
16055: Dim name As String = System.Runtime.InteropServices.Marshal.GetTypeLibName(library)
16056: If Cache.ContainsKey(name) Then Return Cache(name)
16057: Dim converter As New System.Runtime.InteropServices.TypeLibConverter()
16058: Dim result As System.Reflection.Assembly = converter.ConvertTypeLibToAssembly(library, "Interop." & name & ".dll", System.Runtime.InteropServices.TypeLibImporterFlags.None, New InteropSink(), Nothing, Nothing, "Interop." & name, Nothing)
        Cache.Add(name, result)
16060: Return result
    End Function
End Class

'@
Add-Type -TypeDefinition $source -Language VisualBasic -ReferencedAssemblies 'System.dll','System.Core.dll','Microsoft.VisualBasic.dll','System.Web.Extensions.dll'
[SolidEdgeFixtureBuilder]::DiagnoseFlange($OutputFolder)
