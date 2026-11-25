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
    Public Const BuilderVersion As String = "2026.11.25.1"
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

    Private Sub DDraftRun(ByVal app As Object, ByVal id As String, ByVal data As Dictionary(Of String, Object), ByVal row As Dictionary(Of String, Object))
2830: Dim notes As New List(Of String)()
2831: Dim models As New Dictionary(Of String, Dictionary(Of String, Object))()
        For Each m As Object In DList(data("models"))
2833: Dim md As Dictionary(Of String, Object) = DDict(m)
            models(CStr(md("name"))) = md
            DBuildModel(app, md)
        Next
2837: Dim dft As Object = Nothing
2838: Dim sheetsData As Object() = DList(data("sheets"))
2839: Dim dftPath As String = Path.Combine(RunFolder, id & ".dft")
2840: Dim pdfPath As String = Path.Combine(RunFolder, id & ".pdf")
2841: Dim files As New List(Of String)()
2842: Dim dimRecords As New List(Of Object)()
2843: Dim viewCounts As New List(Of Object)()
2844: Dim extentBefore As String = ""
        Try
2846: stepName = "Documents.Add draft"
            dft = app.Documents.Add("SolidEdge.DraftDocument", DTemplate())
2848: Dim links As New Dictionary(Of String, Object)()
2849: Dim projection As String = ""
            Try
2851: Dim pv As Integer = CInt(dft.FilePreferences.DVProjectionAngle)
                projection = Convert.ToString([Enum].GetName(ApiType("DrawingViewProjectionAngleConstants"), pv)) & "=" & CStr(pv)
            Catch ex As Exception
                projection = "unknown"
            End Try
            notes.Add("projection angle " & projection)
2857: Dim firstAngle As Boolean = projection.ToLowerInvariant().Contains("first")
2858: Dim number As Integer = 0
            For Each s As Object In sheetsData
                number += 1
2861: Dim sd As Dictionary(Of String, Object) = DDict(s)
2862: stepName = "sheet " & CStr(number)
2863: Dim sh As Object
2864: If number = 1 Then
                    sh = dft.ActiveSheet
                Else
                    sh = dft.Sheets.Add("Sheet" & CStr(number), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value)
                    sh.Activate()
                End If
                sh.SheetSetup.SheetSizeOption = DSheetCode(CStr(sd("size")), CStr(sd("orientation")))
2871: Dim w As Double = CDbl(sh.SheetSetup.SheetWidth), h As Double = CDbl(sh.SheetSetup.SheetHeight)
2872: Dim modelName As String = CStr(sd("model"))
2873: Dim model As Dictionary(Of String, Object) = models(modelName)
2874: Dim modelPath As String = Path.Combine(RunFolder, CStr(model("file")))
2875: If Not links.ContainsKey(modelPath) Then links(modelPath) = dft.ModelLinks.Add(modelPath)
2876: Dim ml As Object = links(modelPath)
2877: Dim isAssembly As Boolean = (CStr(model("kind")) = "assembly")
2878: Dim viewObjs As New List(Of Object)()
2879: Dim baseView As Object = Nothing
2880: Dim baseScale As Double = 1.0
2881: Dim bw As Double = 0, bh As Double = 0
2882: Dim bx As Double = 0, by As Double = h * 0.5
                For Each vv As Object In DList(sd("views"))
2884: Dim v As Dictionary(Of String, Object) = DDict(vv)
2885: Dim t As String = CStr(v("type"))
2886: stepName = "sheet " & CStr(number) & " view " & t
2887: Dim scale As Double = If(DHas(v, "scale"), DScale(v("scale")), baseScale)
2888: Dim dv As Object = Nothing
2889: If t = "base" Then
2890: Dim orient As Integer = 4
2891: If DHas(v, "orientation") Then
2892: Dim o As String = CStr(v("orientation"))
2893: If o = "Top" Then orient = 1
2894: If o = "Front" Then orient = 4
                        ElseIf modelName = "D06a" Then
                            orient = 1
                        End If
                        bx = 0.05 + 0.04
2899: If baseView Is Nothing AndAlso viewObjs.Count = 0 Then
                            bx = If(w > 0.25, w * 0.30, w * 0.38)
                        End If
2902: If isAssembly Then
                            dv = sh.DrawingViews.AddAssemblyView(ml, orient, scale, bx, by, 0, "", False, 0)
                        Else
                            dv = sh.DrawingViews.AddPartView(ml, orient, scale, bx, by, 0)
                        End If
2907: If baseView Is Nothing Then
                            baseView = dv
                            baseScale = scale
                        End If
2911: Dim x0, y0, x1, y1 As Double
                        dv.Range(x0, y0, x1, y1)
                        bw = x1 - x0
                        bh = y1 - y0
                    ElseIf t = "projected" OrElse t = "iso" Then
2916: If baseView Is Nothing Then Throw New Exception("a projected view needs a base view")
2917: Dim ratio As Double = scale / baseScale
2918: Dim fold As Integer
2919: Dim px As Double, py As Double
2920: Dim dir As String = If(t = "iso", "iso", If(DHas(v, "direction"), CStr(v("direction")), If(CStr(v("orientation")) = "Top", "vertical", If(CStr(v("orientation")) = "Right", "beside", "iso"))))
2921: If dir = "iso" Then
                            ' the isometric view (view orientation 9) of the whole model, at its own scale, a view of its own beside the others
2923: If isAssembly Then
                                dv = sh.DrawingViews.AddAssemblyView(ml, 9, scale, w * 0.75, h * 0.62, 0, "", False, 0)
                            Else
                                dv = sh.DrawingViews.AddPartView(ml, 9, scale, w * 0.75, h * 0.62, 0)
                            End If
                        Else
2929: Dim wantTop As Boolean = (dir = "vertical")
2930: If wantTop Then
                                fold = If(firstAngle AndAlso DHas(v, "orientation"), 2, 1)
                                px = bx
                                py = by + If(fold = 1, 1, -1) * (bh / 2 + Math.Max(bw, bh) * ratio / 2 + 0.02)
                            Else
                                fold = If(firstAngle AndAlso DHas(v, "orientation"), 4, 3)
                                px = bx + If(fold = 3, 1, -1) * (bw / 2 + Math.Max(bw, bh) * ratio / 2 + 0.02)
                                py = by
                            End If
                            dv = sh.DrawingViews.AddByFold(baseView, fold, px, py)
2940: If Math.Abs(ratio - 1.0) > 0.000001 Then
                                dv.ScaleFactor = scale
                            End If
                        End If
                    ElseIf t = "section" Then
2945: Dim cp As Object = baseView.CuttingPlanes.Add()
2946: Dim bx0, by0 As Double
                        baseView.GetOrigin(bx0, by0)
2948: Dim lx As Double = bx0 + DNum(DDict(v("line"))("x")) / 1000 * baseScale
2949: If DHas(sd, "x_min") Then
                            ' A part not centred on x = 0: measure the cut from the left edge of the base view, which is the part's lowest x.
2951: Dim rx0, ry0, rx1, ry1 As Double
                            baseView.Range(rx0, ry0, rx1, ry1)
                            lx = rx0 + (DNum(DDict(v("line"))("x")) - DNum(sd("x_min"))) / 1000 * baseScale
                        End If
                        cp.Profile.Lines2d.AddBy2Points(lx, by0 - bh / 2 - 0.01, lx, by0 + bh / 2 + 0.01)
                        cp.Caption = "A"
                        dv = cp.CreateView(0)
                        dv.SetOrigin(bx0 + bw / 2 + 0.04 + bw / 2, by0)
                    ElseIf t = "detail" Then
2960: Dim bx0, by0 As Double
                        baseView.GetOrigin(bx0, by0)
2962: Dim radius As Double = DNum(v("diameter")) / 2000 * baseScale
2963: Dim cx As Double = bx0 + bw / 2, cy As Double = by0 + bh / 2
                        dv = sh.DrawingViews.AddDetailView(baseView, cx, cy, radius, scale, bx0 + bw / 2 + 0.05, by0 + bh / 2 + 0.03, False)
                    Else
2966: Throw New Exception("view type " & t)
                    End If
                    viewObjs.Add(dv)
2969: If DHas(v, "labels") AndAlso CBool(v("labels")) Then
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
2984: stepName = "sheet " & CStr(number) & " dimension"
2985: Dim spec As Dictionary(Of String, Object) = DDict(dd)
2986: Dim target As New List(Of Object)()
2987: If DHas(spec, "view") AndAlso viewObjs.Count > 1 Then target.Add(viewObjs(0))
                    target.Add(viewObjs(If(DHas(spec, "view") AndAlso viewObjs.Count > 1, viewObjs.Count - 1, 0)))
2989: If Not DHas(spec, "view") Then
                        target.Clear()
                        For Each vo As Object In viewObjs
                            target.Add(vo)
                        Next
                    End If
                    dimRecords.Add(DMakeDimension(sh, target, spec, modelName))
                Next
                For Each cc As Object In DList(sd("centerlines"))
2998: stepName = "sheet " & CStr(number) & " centerline"
2999: Dim cview As Object = viewObjs(viewObjs.Count - 1)
                    DMakeHoleCenterline(sh, cview)
                Next
3002: If DHas(sd, "note") Then
3003: stepName = "sheet " & CStr(number) & " note"
3004: Dim note As Dictionary(Of String, Object) = DDict(sd("note"))
3005: Dim x0, y0, x1, y1 As Double
                    baseView.Range(x0, y0, x1, y1)
3007: Dim topIdx As Integer = 0
3008: Dim allLines As List(Of Double()) = DLines(baseView)
                    For i As Integer = 0 To allLines.Count - 1
3010: If Math.Abs(allLines(i)(3) - allLines(i)(1)) < 0.0000001 AndAlso (topIdx = 0 OrElse allLines(i)(1) > allLines(topIdx - 1)(1)) Then topIdx = i + 1
                    Next
3012: If topIdx = 0 Then Throw New Exception("the base view has no horizontal top edge")
3013: Dim tl As Object = baseView.DVLines2d.Item(topIdx)
3014: Dim tx, ty As Double
                    tl.GetStartPoint(tx, ty)
                    ' The note: a rectangle balloon whose text is the note and whose leader ends on the top edge. Measured on Solid Edge 2026:
                    ' Leaders.Add leaves the document unsaveable (TabletPC inking error), the rectangle balloon saves, exports to PDF and reads back.
3018: Dim balloonTypes As Type = ApiType("DimBalloonTypeConstants")
3019: Dim calloutType As Object = [Enum].Parse(balloonTypes, "igDimBalloonRectangle")
                    notes.Add("note drawn as a rectangle balloon with a leader to the top edge")
3021: Dim bal As Object = sh.Balloons.AddByTerminator(tl, (x0 + x1) / 2, ty, 0, True)
                    bal.BalloonType = CInt(calloutType)
                    bal.BalloonText = CStr(note("text"))
                    bal.SetFreeSpacePoint(x1 + 0.03, y1 + 0.02, 0)
                End If
3026: If DHas(sd, "parts_list") Then
3027: stepName = "sheet " & CStr(number) & " parts list"
3028: Dim pls As Object = Nothing
3029: Dim last As String = ""
                    For Each holder As Object In New Object() {dft, sh, baseView}
                        Try
                            pls = holder.PartsLists
3033: If pls IsNot Nothing Then Exit For
                        Catch ex As Exception
                            last = ex.Message
                        End Try
                    Next
3038: If pls Is Nothing Then Throw New Exception("no PartsLists collection on the draft document, sheet or view: " & last)
3039: Dim balloons As Integer = If(DList(sd("balloons")).Length > 0, 1, 0)
3040: Dim pl As Object = pls.Add(baseView, "", balloons, 1)
                    pl.SetOrigin(w - 0.12, h - 0.03)
                    pl.Update()
                End If
            Next
3045: If DHas(data, "edit") Then
3046: stepName = "edit the part and update the drawing"
3047: Dim edit As Dictionary(Of String, Object) = DDict(data("edit"))
3048: Dim v1 As Object = dft.Sheets.Item(1).DrawingViews.Item(1)
3049: Dim a0, b0, a1, b1 As Double
                v1.Range(a0, b0, a1, b1)
                extentBefore = CStr(Math.Round((a1 - a0) * 1000, 3)) & " x " & CStr(Math.Round((b1 - b0) * 1000, 3))
3052: Dim partFile As String = Path.Combine(RunFolder, CStr(DDict(DList(data("models"))(0))("file")))
3053: Dim partDoc As Object = app.Documents.Open(partFile)
                Try
3055: Dim ext As Object = partDoc.Models.Item(1).ExtrudedProtrusions.Item(1)
                    Try
                        ext.Depth = DNum(edit("distance")) / 1000
                    Catch ex As Exception
3059: Dim names As New List(Of String)()
                        For Each mi As System.Reflection.MemberInfo In ApiType("ExtrudedProtrusion").GetMembers()
3061: If System.Text.RegularExpressions.Regex.IsMatch(mi.Name, "Depth|Length|Distance|Extent|Dimension|Offset") Then names.Add(mi.Name)
                        Next
3063: Throw New Exception("ExtrudedProtrusion length not settable (" & ex.Message & "); members: " & String.Join(" ", names.ToArray()))
                    End Try
3065: BlankProperties(partDoc)
                    partDoc.Save()
                    ' The part's STEP copy follows the edit, so it stays the reference for the saved part.
3068: BlankProperties(partDoc)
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
3081: Dim extentAfter As String = CStr(Math.Round((a1 - a0) * 1000, 3)) & " x " & CStr(Math.Round((b1 - b0) * 1000, 3))
                notes.Add("view extent before the part edit " & extentBefore & " mm, after " & extentAfter & " mm")
3083: If extentBefore = extentAfter Then Throw New Exception("the drawing view did not change when its part was edited (" & extentBefore & " mm)")
            End If
            ' title block fields: the recipe's own values; author and company are the fixed builder identity
3086: stepName = "title block"
3087: BlankProperties(dft)
            dft.SummaryInfo.Author = "Fixture Builder"
            dft.SummaryInfo.Company = "Fixture Builder"
3090: Dim tb2 As Object = data("title_block")
3091: If TypeOf tb2 Is Dictionary(Of String, Object) Then
3092: Dim t2 As Dictionary(Of String, Object) = DDict(tb2)
3093: If DHas(t2, "title") Then dft.SummaryInfo.Title = CStr(t2("title"))
3094: If DHas(t2, "part_number") Then dft.SummaryInfo.DocumentNumber = CStr(t2("part_number"))
3095: If DHas(t2, "designer") Then dft.SummaryInfo.Manager = CStr(t2("designer"))
            End If
3097: stepName = "SaveAs draft"
            dft.SaveAs(dftPath)
            files.Add(id & ".dft")
3100: stepName = "SaveAs PDF"
            dft.SaveAs(pdfPath)
            files.Add(id & ".pdf")
3103: If DHas(data, "export") Then
3104: stepName = "export DXF"
                files.AddRange(DExportDxf(dft, id, sheetsData.Length))
            End If
        Finally
3108: If dft IsNot Nothing Then dft.Close(False, System.Reflection.Missing.Value, False)
        End Try
3110: stepName = "draft readback"
3111: Dim problems As List(Of String) = DReadback(app, id, dftPath, data, dimRecords, notes, pdfPath)
3112: Dim pdfInfo As New FileInfo(pdfPath)
3113: If Not pdfInfo.Exists OrElse pdfInfo.Length < 600 Then problems.Add("the exported PDF is empty (" & CStr(If(pdfInfo.Exists, pdfInfo.Length, -1)) & " bytes)")
        row("measured") = New Dictionary(Of String, Object) From {{"sheets", sheetsData.Length}, {"views", viewCounts.ToArray()}, {"dimensions", dimRecords.ToArray()}, {"pdf_bytes", pdfInfo.Length}}
        row("observations") = notes.ToArray()
3116: If problems.Count > 0 Then
            row("status") = "fail"
            row("mismatches") = problems
3119: Throw New Exception(String.Join("; ", problems.ToArray()))
        End If
        For Each m As Object In DList(data("models"))
3122: Dim md As Dictionary(Of String, Object) = DDict(m)
            For Each part As Object In DList(md("parts"))
                files.Add(CStr(DDict(part)("id")) & ".par")
3125: If File.Exists(Path.Combine(RunFolder, CStr(DDict(part)("id")) & ".step")) Then files.Add(CStr(DDict(part)("id")) & ".step")
            Next
3127: If CStr(md("kind")) = "assembly" Then
                files.Add(CStr(md("file")))
3129: If File.Exists(Path.Combine(RunFolder, Path.ChangeExtension(CStr(md("file")), ".step"))) Then files.Add(Path.ChangeExtension(CStr(md("file")), ".step"))
            End If
        Next
        row("files") = files.ToArray()
    End Sub
    Private Function DExportDxf(ByVal dft As Object, ByVal id As String, ByVal sheetCount As Integer) As List(Of String)
3135: Dim made As New List(Of String)()
3136: If sheetCount <= 1 Then
            dft.SaveCopyAs(Path.Combine(RunFolder, id & ".dxf"))
            made.Add(id & ".dxf")
        Else
3140: Dim folder As String = Path.Combine(RunFolder, id & "-dxf")
            Directory.CreateDirectory(folder)
            For n As Integer = 1 To sheetCount
                dft.Sheets.Item(n).Activate()
                dft.SaveCopyAs(Path.Combine(folder, id & "-sheet" & CStr(n) & ".dxf"))
            Next
3146: Dim asm As System.Reflection.Assembly = System.Reflection.Assembly.Load("System.IO.Compression.FileSystem, Version=4.0.0.0, Culture=neutral, PublicKeyToken=b77a5c561934e089")
3147: Dim zipType As Type = asm.GetType("System.IO.Compression.ZipFile")
            zipType.GetMethod("CreateFromDirectory", New Type() {GetType(String), GetType(String)}).Invoke(Nothing, New Object() {folder, Path.Combine(RunFolder, id & ".zip")})
            made.Add(id & ".zip")
        End If
        For Each f As String In made
3152: If New FileInfo(Path.Combine(RunFolder, f)).Length = 0 Then Throw New Exception("export " & f & " is empty")
        Next
3154: Return made
    End Function
    Private Function DReadback(ByVal app As Object, ByVal id As String, ByVal path As String, ByVal data As Dictionary(Of String, Object), ByVal dimRecords As List(Of Object), ByVal notes As List(Of String), ByVal pdfPath As String) As List(Of String)
3157: Dim problems As New List(Of String)()
3158: Dim doc As Object = Nothing
        Try
3160: doc = app.Documents.Open(path)
3161: Dim sheetsData As Object() = DList(data("sheets"))
3162: Dim sheetCount As Integer = CInt(doc.Sheets.Count)
3163: Dim workSheets As New List(Of Object)()
            For i As Integer = 1 To sheetCount
3165: Dim sh As Object = doc.Sheets.Item(i)
3166: If CInt(sh.SectionType) = 0 Then workSheets.Add(sh)
            Next
3168: If workSheets.Count <> sheetsData.Length Then problems.Add("sheets: read back " & CStr(workSheets.Count) & ", expected " & CStr(sheetsData.Length))
3169: Dim dimsTotal As Integer = 0
            For i As Integer = 0 To Math.Min(workSheets.Count, sheetsData.Length) - 1
3171: Dim sh As Object = workSheets(i)
3172: Dim sd As Dictionary(Of String, Object) = DDict(sheetsData(i))
3173: Dim expectViews As Integer = DList(sd("views")).Length
3174: Dim gotViews As Integer = CInt(sh.DrawingViews.Count)
3175: If gotViews <> expectViews Then problems.Add("sheet " & CStr(i + 1) & " views: read back " & CStr(gotViews) & ", expected " & CStr(expectViews))
3176: Dim code As Integer = DSheetCode(CStr(sd("size")), CStr(sd("orientation")))
3177: If CInt(sh.SheetSetup.SheetSizeOption) <> code Then problems.Add("sheet " & CStr(i + 1) & " size code: read back " & CStr(sh.SheetSetup.SheetSizeOption) & ", expected " & CStr(code))
3178: Dim types As New List(Of String)()
                For k As Integer = 1 To gotViews
3180: Dim vw As Object = sh.DrawingViews.Item(k)
3181: Dim cap As String = ""
3182: If CInt(vw.DrawingViewType) = 4 Then
                        Try
                            cap = " caption " & CStr(vw.CaptionDisplayedTextPrimary)
                        Catch ex As Exception
                        End Try
                    End If
                    types.Add(CStr(CInt(vw.DrawingViewType)) & "@" & CStr(Math.Round(CDbl(vw.ScaleFactor), 4)) & cap)
                Next
                notes.Add("sheet " & CStr(i + 1) & " " & CStr(sd("size")) & " " & CStr(sd("orientation")) & " " & CStr(Math.Round(CDbl(sh.SheetSetup.SheetWidth) * 1000, 1)) & "x" & CStr(Math.Round(CDbl(sh.SheetSetup.SheetHeight) * 1000, 1)) & " mm, view type@scale: " & String.Join(", ", types.ToArray()))
3191: Dim expectScales As New List(Of Double)()
3192: Dim baseScale As Double = 1.0
                For Each vv As Object In DList(sd("views"))
3194: Dim v As Dictionary(Of String, Object) = DDict(vv)
3195: If DHas(v, "scale") Then
                        expectScales.Add(DScale(v("scale")))
3197: If CStr(v("type")) = "base" Then baseScale = DScale(v("scale"))
                    ElseIf CStr(v("type")) = "projected" OrElse CStr(v("type")) = "section" Then
                        expectScales.Add(baseScale)
                    End If
                Next
3202: Dim expectCenterlines As Integer = DList(sd("centerlines")).Length
3203: If expectCenterlines > 0 AndAlso CInt(sh.CenterLines.Count) <> expectCenterlines Then problems.Add("sheet " & CStr(i + 1) & " centerlines: read back " & CStr(sh.CenterLines.Count) & ", expected " & CStr(expectCenterlines))
3204: Dim gotDims As Integer = CInt(sh.Dimensions.Count)
                dimsTotal += gotDims
3206: Dim expectDims As Integer = DList(sd("dimensions")).Length
3207: If gotDims <> expectDims Then problems.Add("sheet " & CStr(i + 1) & " dimensions: read back " & CStr(gotDims) & ", expected " & CStr(expectDims))
3208: If DHas(sd, "note") Then
3209: Dim found As Boolean = False
                    For k As Integer = 1 To CInt(sh.Balloons.Count)
3211: If CStr(sh.Balloons.Item(k).BalloonText).Contains(CStr(DDict(sd("note"))("text"))) Then found = True
                    Next
3213: If Not found Then problems.Add("note text " & CStr(DDict(sd("note"))("text")) & " not found on the reopened sheet")
                End If
3215: If DHas(sd, "parts_list") Then
3216: Dim plc As Integer = 0
                    For Each holder As Object In New Object() {doc, sh}
                        Try
                            plc = Math.Max(plc, CInt(holder.PartsLists.Count))
                        Catch ex As Exception
                        End Try
                    Next
3223: If plc < 1 Then problems.Add("parts list missing after reopen")
3224: Dim expectBalloons As Integer = DList(sd("balloons")).Length
3225: If expectBalloons > 0 Then
3226: Dim bc As Integer = CInt(sh.Balloons.Count)
3227: If bc < expectBalloons Then problems.Add("balloons: read back " & CStr(bc) & ", expected " & CStr(expectBalloons))
                    End If
                End If
                ' dimension values as stored
3231: Dim stored As New List(Of String)()
                For k As Integer = 1 To gotDims
3233: Dim dm As Object = sh.Dimensions.Item(k)
                    stored.Add(CStr(Math.Round(CDbl(dm.Value) * 1000, 4)))
                Next
                notes.Add("sheet " & CStr(i + 1) & " dimension values as stored (m x 1000; an angle is in radians x 1000): " & String.Join(", ", stored.ToArray()))
3237: Dim recorded As Integer = 0
                For Each rec As Object In dimRecords
                    recorded += 1
                Next
            Next
3242: Dim tbd As Object = data("title_block")
3243: If TypeOf tbd Is Dictionary(Of String, Object) Then
3244: Dim t2 As Dictionary(Of String, Object) = DDict(tbd)
3245: If DHas(t2, "title") AndAlso CStr(doc.SummaryInfo.Title) <> CStr(t2("title")) Then problems.Add("title: read back " & CStr(doc.SummaryInfo.Title) & ", expected " & CStr(t2("title")))
3246: If DHas(t2, "part_number") AndAlso CStr(doc.SummaryInfo.DocumentNumber) <> CStr(t2("part_number")) Then problems.Add("part number: read back " & CStr(doc.SummaryInfo.DocumentNumber) & ", expected " & CStr(t2("part_number")))
3247: If DHas(t2, "designer") AndAlso CStr(doc.SummaryInfo.Manager) <> CStr(t2("designer")) Then problems.Add("designer: read back " & CStr(doc.SummaryInfo.Manager) & ", expected " & CStr(t2("designer")))
            End If
            notes.Add("author/company read back: " & CStr(doc.SummaryInfo.Author) & " / " & CStr(doc.SummaryInfo.Company))
3250: If DHas(data, "edit") Then
                ' Measured on Solid Edge 2026: a PDF saved from the drawing in the session that updated it after a part edit is 16 bytes;
                ' the same export from the reopened drawing is the full page.
                doc.UpdateAll(True)
3254: doc.SaveAs(pdfPath)
            End If
        Finally
3257: If doc IsNot Nothing Then doc.Close(False, System.Reflection.Missing.Value, False)
        End Try
3259: Return problems
    End Function

    Public Sub Run(ByVal output As String, ByVal payload As String)
3263: Dim app As Object = System.Runtime.InteropServices.Marshal.GetActiveObject("SolidEdge.Application")
3264: Dim oldAlerts As Boolean = CBool(app.DisplayAlerts)
3265: Dim serializer As New JavaScriptSerializer()
        serializer.MaxJsonLength = Integer.MaxValue
3267: Dim rows As New List(Of Object)()
        acceptedMeasurements.Clear()
        Try
            app.DisplayAlerts = False
3271: Dim version As String = CStr(app.Version)
3272: Dim parts As String() = version.Split("."c)
3273: If parts.Length <> 4 Then Throw New Exception("Expected Solid Edge aa.bb.cc.dd version")
3274: Dim build As String = parts(2) & "." & parts(3)
            ' Never reuse, empty or overwrite an existing folder: take the first free build_solidedge-<version>[-n].
3276: Dim stem As String = "build_solidedge-SolidEdge-" & BuilderVersion
3277: Dim attempt As Integer = 1
            Do
                RunFolder = Path.Combine(output, If(attempt = 1, stem, stem & "-" & CStr(attempt)))
3280: If Not Directory.Exists(RunFolder) AndAlso Not File.Exists(RunFolder) AndAlso Not File.Exists(RunFolder & ".zip") Then Exit Do
                attempt += 1
            Loop
            Directory.CreateDirectory(RunFolder)
            RunFolder = Path.GetFullPath(RunFolder)
            LogMessage("Output folder: " & RunFolder)
            For Each design As Object In CType(serializer.DeserializeObject(payload), Object())
3287: Dim id As String = CStr(design("id"))
                currentRecipe=id
                cardNotes.Clear()
3290: Dim row As New Dictionary(Of String, Object) From {{"id", id}, {"app", "SolidEdge"}, {"version", version}, {"build", build}, {"output", System.IO.Path.GetFileName(RunFolder)}, {"status", "not_scripted"}, {"error", CStr(design("why_not"))}, {"files", New String() {}}, {"seconds", 0.0}}
3291: Dim nativeSuffix As String = CStr(design("suffix"))
3292: Dim clock As System.Diagnostics.Stopwatch = System.Diagnostics.Stopwatch.StartNew()
3293: Dim doc As Object = Nothing
                Try
3295: If CBool(design("scripted")) AndAlso design.ContainsKey("draft") Then
                        DDraftRun(app, id, CType(design("draft"), Dictionary(Of String, Object)), row)
                        row("status") = "ok"
                        row("error") = ""
                    ElseIf CBool(design("scripted")) Then
3300: stepName = "Documents.Add"
3301: doc = app.Documents.Add(CStr(design("progid")))
3302: stepName = "ModelingMode"
3303: If CStr(design("suffix")) <> ".asm" Then doc.ModelingMode = 2
3304: stepName = "runtime interop"
                        InitializeInterop(app)
3306: If nativeSuffix=".asm" Then
                            stepName="privacy/initial assembly save"
3308: BlankProperties(doc)
3309: doc.SaveAs(Path.Combine(RunFolder,id & nativeSuffix))
                        End If
3311: BuildDesign(doc, id)
3312: If nativeSuffix=".asm" Then row("measured")=New Dictionary(Of String,Object) From {{"components",CInt(doc.Occurrences.Count)},{"relationships",CInt(doc.Relations3d.Count)},{"joints",jointRecords.ToArray()}}
3313: If cardNotes.Count>0 Then row("notes")=cardNotes.ToArray()
3314: stepName = "measure/expect"
3315: If nativeSuffix <> ".asm" Then
3316: Dim measured As Dictionary(Of String, Object) = MeasurePart(doc)
3317: If nativeSuffix=".psm" Then MeasureSheet(doc,measured)
                            row("measured") = measured
3319: Dim misses As List(Of String) = CompareExpected(measured, design("expect"))
                            CompareTwin(id,measured,design("expect"),misses)
                            row("mismatches") = misses
3322: If misses.Count > 0 Then
                                row("status") = "fail"
3324: Throw New Exception(String.Join("; ", misses.ToArray()))
                            End If
                        End If
3327: stepName = "privacy/native"
3328: BlankProperties(doc)
3329: stepName = "SaveAs/native"
3330: doc.SaveAs(Path.Combine(RunFolder, id & nativeSuffix))
3331: stepName = "privacy/STEP"
3332: BlankProperties(doc)
3333: stepName = "SaveAs/STEP"
3334: doc.SaveAs(Path.Combine(RunFolder, id & ".step"))
3335: If nativeSuffix <> ".asm" Then CompleteStepBodies(app, doc, id, row)
                        For Each suffix As String In New String() {nativeSuffix, ".step"}
3337: Dim saved As New FileInfo(Path.Combine(RunFolder, id & suffix))
3338: If Not saved.Exists OrElse saved.Length = 0 Then Throw New Exception("Save did not produce " & id & suffix)
                        Next
                        row("status") = "ok"
                        row("error") = ""
                        row("files") = New String() {id & nativeSuffix, id & ".step"}
3343: If nativeSuffix<>".asm" Then acceptedMeasurements(id)=CType(row("measured"),Dictionary(Of String,Object))
                    End If
                Catch ex As Exception
                    LogDispatchFailure(ex, stepName)
3347: Dim location As Integer = Erl()
3348: If ex.Data.Contains("FixtureLine") Then location = CInt(ex.Data("FixtureLine"))
3349: Dim errorText As String = id & ": " & stepName & ": line " & CStr(location) & ": " & SafeError(ex)
                    File.AppendAllText(Path.Combine(RunFolder, "FixtureBuilder.log"), errorText & Environment.NewLine)
3351: If CStr(row("status")) <> "fail" Then row("status") = If(ex.Data.Contains("ExpectationMismatch"),"fail",If(ex.Data.Contains("NotScripted"),"not_scripted","failed"))
3352: If nativeSuffix=".asm" Then row("joints")=jointRecords.ToArray()
                    row("error") = If(ex.Data.Contains("NotScripted"), SafeError(ex), errorText)
                Finally
3355: If doc IsNot Nothing Then
                        Try
3357: stepName = "Close"
3358: doc.Close(False, System.Reflection.Missing.Value, False)
                        Catch ex As Exception
3360: Dim errorText As String = id & ": Close: line " & CStr(Erl()) & ": " & SafeError(ex)
                            File.AppendAllText(Path.Combine(RunFolder, "FixtureBuilder.log"), errorText & Environment.NewLine)
                            row("status") = "failed"
                            row("error") = If(CStr(row("error")) = "", errorText, CStr(row("error")) & "; " & errorText)
                        End Try
                    End If
3366: If CStr(row("status")) = "ok" AndAlso nativeSuffix <> ".dft" Then
                        Try
                            Readback(app, id, nativeSuffix, row)
                        Catch ex As Exception
3370: Dim location As Integer = Erl()
3371: If ex.Data.Contains("FixtureLine") Then location = CInt(ex.Data("FixtureLine"))
3372: Dim errorText As String = id & ": " & stepName & ": line " & CStr(location) & ": " & SafeError(ex)
                            File.AppendAllText(Path.Combine(RunFolder, "FixtureBuilder.log"), errorText & Environment.NewLine)
                            row("status") = "failed"
                            row("error") = errorText
                        End Try
                    End If
3378: If CStr(row("status")) = "failed" OrElse CStr(row("status")) = "fail" OrElse (CStr(row("status")) = "not_scripted" AndAlso CBool(design("scripted"))) Then
                        ' Close first: Windows may lock a partially saved document.
                        For Each suffix As String In New String() {nativeSuffix, ".step", ".pdf", ".dxf", ".zip"}
                            Try
                                File.Delete(Path.Combine(RunFolder, id & suffix))
                            Catch ex As Exception
3384: Dim errorText As String = id & ": cleanup: line " & CStr(Erl()) & ": " & SafeError(ex)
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
3406: Dim arc10, arc6, arc8, axial18, axial6, axis12, axis7, axisline11, axisline6, bend18, bend21, bend34, chamfer14, chamfer15, chamfer16, circle10, circle14, circle15, circle16, circle4, circle5, componentmodel10, componentmodel12, componentmodel13, componentmodel15, componentmodel16, componentmodel19, componentmodel20, componentmodel22, componentmodel23, componentmodel6, componentmodel7, componentmodel9, corner13, diagnostic13, diagnostic16, dimension11, dimension12, dimension13, dimension14, dimension15, dimension16, dimension17, dimension18, dimension19, dimension20, dimension21, dimension22, dimension24, dimension25, dimension28, dimension29, dimension5, dimension6, dimension7, dimension8, dimension9, edge10, edge12, edge13, edge14, edge15, edge16, edge23, edge26, edge27, edge28, edge29, edge7, extent13, face10, face11, face12, face13, face14, face15, face16, face17, face19, face20, face21, face22, face23, face24, face7, face8, face9, feature10, feature12, feature14, feature16, feature18, feature19, feature20, feature22, feature24, feature25, feature27, feature31, feature7, feature8, feature9, filename1, filename13, filename2, filename4, filename5, flange14, flange17, ground15, ground3, ground4, ground5, ground6, hem17, hole16, hole19, hole20, hole24, hole26, holedata15, holedata18, holedata19, holedata23, holedata25, line10, line11, line12, line13, line14, line15, line16, line17, line18, line19, line20, line21, line22, line23, line24, line25, line26, line27, line4, line5, line6, line7, line8, line9, mirror20, mirror27, mirror28, mirror33, model, occurrence14, occurrence2, occurrence3, occurrence4, occurrence5, occurrence6, path1, pattern19, pattern22, pattern23, plane1, plane10, plane11, plane12, plane13, plane14, plane15, plane16, plane17, plane18, plane19, plane2, plane20, plane21, plane22, plane24, plane25, plane26, plane27, plane3, plane32, plane4, plane5, point13, point16, point17, point21, point23, profile12, profile13, profile14, profile15, profile16, profile17, profile19, profile20, profile22, profile23, profile3, profile4, profile7, ps11, ps12, ps13, ps14, ps15, ps16, ps18, ps19, ps2, ps21, ps22, ps3, ps6, rebend20, rebend33, reference11, reference12, reference14, reference15, reference17, reference18, reference21, reference22, reference24, reference25, reference8, reference9, relation12, relation13, relation14, relation19, relation25, relation26, relation7, round13, round14, round15, round16, round17, round30, spline4, surface21, thinwall13, unbend16, validation10, validation12, validation14, validation16, validation17, validation18, validation20, validation21, validation22, validation23, validation24, validation26, validation30, validation5, validation6, validation7, validation8, vertex14, vertex15, volume11, volume12, volume13, volume14, volume15, volume16, volume17, volume18, volume19, volume20, volume21, volume22, volume23, volume24, volume25, volume26, volume27, volume28, volume29, volume31, volume32, volume34, volume35, volume6, volume7, volume8, volume9, width114, width215 As Object
3407: Dim array1, array10, array100, array101, array102, array103, array104, array105, array106, array107, array108, array109, array11, array110, array111, array112, array113, array114, array115, array116, array117, array118, array119, array12, array120, array121, array122, array123, array124, array125, array126, array127, array128, array129, array13, array130, array131, array132, array133, array134, array135, array136, array137, array138, array139, array14, array140, array141, array142, array143, array144, array145, array146, array147, array148, array149, array15, array150, array151, array152, array153, array154, array155, array156, array157, array158, array159, array16, array160, array161, array162, array163, array164, array165, array166, array167, array168, array169, array17, array170, array171, array172, array173, array174, array175, array176, array177, array178, array179, array18, array180, array181, array182, array183, array184, array185, array186, array187, array188, array189, array19, array190, array191, array192, array193, array194, array195, array196, array197, array198, array199, array2, array20, array200, array201, array202, array203, array204, array205, array206, array207, array208, array209, array21, array210, array211, array212, array213, array214, array215, array216, array217, array218, array219, array22, array220, array221, array222, array223, array224, array225, array226, array227, array228, array229, array23, array230, array231, array232, array233, array234, array235, array236, array237, array238, array239, array24, array240, array241, array242, array243, array244, array245, array246, array247, array248, array249, array25, array250, array251, array252, array253, array254, array255, array256, array257, array258, array259, array26, array260, array261, array262, array263, array264, array265, array266, array267, array268, array269, array27, array270, array271, array272, array273, array274, array275, array276, array277, array278, array279, array28, array280, array281, array282, array283, array284, array285, array286, array287, array288, array289, array29, array290, array291, array292, array293, array294, array295, array296, array297, array298, array299, array3, array30, array300, array301, array302, array303, array304, array305, array306, array307, array308, array309, array31, array310, array311, array312, array313, array314, array315, array316, array317, array318, array319, array32, array320, array321, array322, array323, array324, array325, array326, array327, array328, array329, array33, array330, array331, array332, array333, array334, array335, array34, array35, array36, array37, array38, array39, array4, array40, array41, array42, array43, array44, array45, array46, array47, array48, array49, array5, array50, array51, array52, array53, array54, array55, array56, array57, array58, array59, array6, array60, array61, array62, array63, array64, array65, array66, array67, array68, array69, array7, array70, array71, array72, array73, array74, array75, array76, array77, array78, array79, array8, array80, array81, array82, array83, array84, array85, array86, array87, array88, array89, array9, array90, array91, array92, array93, array94, array95, array96, array97, array98, array99 As Array
        Try
        flangeDiagnosticText = ""
        jointRecords.Clear()
        Select Case id
            Case "P01a"
3413: stepName = "helpers.BasePlane"
3414: plane1 = BasePlane(doc, "XY")
3415: stepName = "doc.ProfileSets.Add"
3416: ps2 = doc.ProfileSets.Add()
3417: stepName = "ps2.Profiles.Add"
3418: profile3 = ps2.Profiles.Add(plane1)
3419: stepName = "profile3.Lines2d.AddBy2Points"
3420: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
3421: stepName = "profile3.Lines2d.AddBy2Points"
3422: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
3423: stepName = "profile3.Lines2d.AddBy2Points"
3424: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
3425: stepName = "profile3.Lines2d.AddBy2Points"
3426: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
3427: stepName = "profile3.Relations2d.AddKeypoint"
3428: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
3429: stepName = "profile3.Relations2d.AddKeypoint"
3430: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
3431: stepName = "profile3.Relations2d.AddKeypoint"
3432: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
3433: stepName = "profile3.Relations2d.AddKeypoint"
3434: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
3435: stepName = "profile3.Relations2d.AddFix"
3436: profile3.Relations2d.AddFix(line4)
3437: stepName = "profile3.Relations2d.AddFix"
3438: profile3.Relations2d.AddFix(line6)
3439: stepName = "profile3.Dimensions.Constraint"
3440: profile3.Dimensions.Constraint = False
3441: stepName = "profile3.Dimensions.AddLength"
3442: dimension8 = profile3.Dimensions.AddLength(line4)
3443: stepName = "profile3.Dimensions.AddLength"
3444: dimension9 = profile3.Dimensions.AddLength(line5)
3445: stepName = "profile3.End"
3446: validation10 = profile3.[End](12)
3447: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
3448: stepName = "profile3.Visible"
3449: profile3.Visible = False
3450: stepName = "helpers.BodyVolume"
3451: volume11 = BodyVolume(doc)
3452: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
3453: array1 = TypedArray("Profile", New Object() {profile3})
3454: model = doc.Models.AddFiniteExtrudedProtrusion(1, array1, PlaneSide(plane1, 2, 2), 0.01)
3455: stepName = "helpers.CheckFeature"
3456: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
3457: stepName = "model.ExtrudedProtrusions.Item"
3458: feature12 = model.ExtrudedProtrusions.Item(1)
            Case "P01b"
3460: stepName = "helpers.BasePlane"
3461: plane1 = BasePlane(doc, "XY")
3462: stepName = "doc.ProfileSets.Add"
3463: ps2 = doc.ProfileSets.Add()
3464: stepName = "ps2.Profiles.Add"
3465: profile3 = ps2.Profiles.Add(plane1)
3466: stepName = "profile3.Lines2d.AddBy2Points"
3467: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
3468: stepName = "profile3.Lines2d.AddBy2Points"
3469: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
3470: stepName = "profile3.Lines2d.AddBy2Points"
3471: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
3472: stepName = "profile3.Lines2d.AddBy2Points"
3473: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
3474: stepName = "profile3.Relations2d.AddKeypoint"
3475: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
3476: stepName = "profile3.Relations2d.AddKeypoint"
3477: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
3478: stepName = "profile3.Relations2d.AddKeypoint"
3479: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
3480: stepName = "profile3.Relations2d.AddKeypoint"
3481: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
3482: stepName = "profile3.Relations2d.AddFix"
3483: profile3.Relations2d.AddFix(line4)
3484: stepName = "profile3.Relations2d.AddFix"
3485: profile3.Relations2d.AddFix(line6)
3486: stepName = "profile3.Dimensions.Constraint"
3487: profile3.Dimensions.Constraint = False
3488: stepName = "profile3.Dimensions.AddLength"
3489: dimension8 = profile3.Dimensions.AddLength(line4)
3490: stepName = "profile3.Dimensions.AddLength"
3491: dimension9 = profile3.Dimensions.AddLength(line5)
3492: stepName = "profile3.End"
3493: validation10 = profile3.[End](12)
3494: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
3495: stepName = "profile3.Visible"
3496: profile3.Visible = False
3497: stepName = "helpers.BodyVolume"
3498: volume11 = BodyVolume(doc)
3499: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
3500: array2 = TypedArray("Profile", New Object() {profile3})
3501: model = doc.Models.AddFiniteExtrudedProtrusion(1, array2, PlaneSide(plane1, 2, 2), 0.012)
3502: stepName = "helpers.CheckFeature"
3503: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
3504: stepName = "model.ExtrudedProtrusions.Item"
3505: feature12 = model.ExtrudedProtrusions.Item(1)
            Case "P02a"
3507: stepName = "helpers.BasePlane"
3508: plane1 = BasePlane(doc, "XZ")
3509: stepName = "doc.ProfileSets.Add"
3510: ps2 = doc.ProfileSets.Add()
3511: stepName = "ps2.Profiles.Add"
3512: profile3 = ps2.Profiles.Add(plane1)
3513: stepName = "profile3.Lines2d.AddBy2Points"
3514: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1))
3515: stepName = "profile3.Lines2d.AddBy2Points"
3516: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.04, 0), Coordinate(profile3, 0.03, 0.0, 0.04, 1))
3517: stepName = "profile3.Lines2d.AddBy2Points"
3518: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.0, 0.04, 0), Coordinate(profile3, 0.03, 0.0, 0.04, 1), Coordinate(profile3, 0.02, 0.0, 0.04, 0), Coordinate(profile3, 0.02, 0.0, 0.04, 1))
3519: stepName = "profile3.Lines2d.AddBy2Points"
3520: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.0, 0.04, 0), Coordinate(profile3, 0.02, 0.0, 0.04, 1), Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1))
3521: stepName = "profile3.Relations2d.AddKeypoint"
3522: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
3523: stepName = "profile3.Relations2d.AddKeypoint"
3524: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
3525: stepName = "profile3.Relations2d.AddKeypoint"
3526: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
3527: stepName = "profile3.Relations2d.AddKeypoint"
3528: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
3529: stepName = "profile3.Relations2d.AddFix"
3530: profile3.Relations2d.AddFix(line4)
3531: stepName = "profile3.Relations2d.AddFix"
3532: profile3.Relations2d.AddFix(line6)
3533: stepName = "profile3.Dimensions.Constraint"
3534: profile3.Dimensions.Constraint = False
3535: stepName = "profile3.Dimensions.AddLength"
3536: dimension8 = profile3.Dimensions.AddLength(line4)
3537: stepName = "profile3.Dimensions.AddLength"
3538: dimension9 = profile3.Dimensions.AddLength(line5)
3539: stepName = "profile3.End"
3540: validation10 = profile3.[End](12)
3541: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
3542: stepName = "profile3.Visible"
3543: profile3.Visible = False
3544: stepName = "profile3.Lines2d.AddBy2Points"
3545: axisline11 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.1, 0), Coordinate(profile3, 0.0, 0.0, 0.1, 1))
3546: stepName = "profile3.SetAxisOfRevolution"
3547: axis12 = profile3.SetAxisOfRevolution(axisline11)
3548: stepName = "helpers.BodyVolume"
3549: volume13 = BodyVolume(doc)
3550: stepName = "doc.Models.AddFiniteRevolvedProtrusion"
3551: array3 = TypedArray("Profile", New Object() {profile3})
3552: model = doc.Models.AddFiniteRevolvedProtrusion(1, array3, axis12, 2, 6.283185307179586)
3553: stepName = "helpers.CheckFeature"
3554: CheckFeature(doc, model, volume13, "add", "doc.Models.AddFiniteRevolvedProtrusion", True)
3555: stepName = "model.RevolvedProtrusions.Item"
3556: feature14 = model.RevolvedProtrusions.Item(1)
            Case "P02b"
3558: stepName = "helpers.BasePlane"
3559: plane1 = BasePlane(doc, "XZ")
3560: stepName = "doc.ProfileSets.Add"
3561: ps2 = doc.ProfileSets.Add()
3562: stepName = "ps2.Profiles.Add"
3563: profile3 = ps2.Profiles.Add(plane1)
3564: stepName = "profile3.Lines2d.AddBy2Points"
3565: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1))
3566: stepName = "profile3.Lines2d.AddBy2Points"
3567: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.04, 0), Coordinate(profile3, 0.03, 0.0, 0.04, 1))
3568: stepName = "profile3.Lines2d.AddBy2Points"
3569: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.0, 0.04, 0), Coordinate(profile3, 0.03, 0.0, 0.04, 1), Coordinate(profile3, 0.02, 0.0, 0.04, 0), Coordinate(profile3, 0.02, 0.0, 0.04, 1))
3570: stepName = "profile3.Lines2d.AddBy2Points"
3571: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.0, 0.04, 0), Coordinate(profile3, 0.02, 0.0, 0.04, 1), Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1))
3572: stepName = "profile3.Relations2d.AddKeypoint"
3573: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
3574: stepName = "profile3.Relations2d.AddKeypoint"
3575: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
3576: stepName = "profile3.Relations2d.AddKeypoint"
3577: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
3578: stepName = "profile3.Relations2d.AddKeypoint"
3579: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
3580: stepName = "profile3.Relations2d.AddFix"
3581: profile3.Relations2d.AddFix(line4)
3582: stepName = "profile3.Relations2d.AddFix"
3583: profile3.Relations2d.AddFix(line6)
3584: stepName = "profile3.Dimensions.Constraint"
3585: profile3.Dimensions.Constraint = False
3586: stepName = "profile3.Dimensions.AddLength"
3587: dimension8 = profile3.Dimensions.AddLength(line4)
3588: stepName = "profile3.Dimensions.AddLength"
3589: dimension9 = profile3.Dimensions.AddLength(line5)
3590: stepName = "profile3.End"
3591: validation10 = profile3.[End](12)
3592: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
3593: stepName = "profile3.Visible"
3594: profile3.Visible = False
3595: stepName = "profile3.Lines2d.AddBy2Points"
3596: axisline11 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.1, 0), Coordinate(profile3, 0.0, 0.0, 0.1, 1))
3597: stepName = "profile3.SetAxisOfRevolution"
3598: axis12 = profile3.SetAxisOfRevolution(axisline11)
3599: stepName = "helpers.BodyVolume"
3600: volume13 = BodyVolume(doc)
3601: stepName = "doc.Models.AddFiniteRevolvedProtrusion"
3602: array4 = TypedArray("Profile", New Object() {profile3})
3603: model = doc.Models.AddFiniteRevolvedProtrusion(1, array4, axis12, 2, 4.71238898038469)
3604: stepName = "helpers.CheckFeature"
3605: CheckFeature(doc, model, volume13, "add", "doc.Models.AddFiniteRevolvedProtrusion", True)
3606: stepName = "model.RevolvedProtrusions.Item"
3607: feature14 = model.RevolvedProtrusions.Item(1)
            Case "P03a"
3609: stepName = "helpers.BasePlane"
3610: plane1 = BasePlane(doc, "XY")
3611: stepName = "doc.ProfileSets.Add"
3612: ps2 = doc.ProfileSets.Add()
3613: stepName = "ps2.Profiles.Add"
3614: profile3 = ps2.Profiles.Add(plane1)
3615: stepName = "profile3.Lines2d.AddBy2Points"
3616: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
3617: stepName = "profile3.Lines2d.AddBy2Points"
3618: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
3619: stepName = "profile3.Lines2d.AddBy2Points"
3620: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
3621: stepName = "profile3.Lines2d.AddBy2Points"
3622: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
3623: stepName = "profile3.Relations2d.AddKeypoint"
3624: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
3625: stepName = "profile3.Relations2d.AddKeypoint"
3626: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
3627: stepName = "profile3.Relations2d.AddKeypoint"
3628: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
3629: stepName = "profile3.Relations2d.AddKeypoint"
3630: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
3631: stepName = "profile3.Relations2d.AddFix"
3632: profile3.Relations2d.AddFix(line4)
3633: stepName = "profile3.Relations2d.AddFix"
3634: profile3.Relations2d.AddFix(line6)
3635: stepName = "profile3.Dimensions.Constraint"
3636: profile3.Dimensions.Constraint = False
3637: stepName = "profile3.Dimensions.AddLength"
3638: dimension8 = profile3.Dimensions.AddLength(line4)
3639: stepName = "profile3.Dimensions.AddLength"
3640: dimension9 = profile3.Dimensions.AddLength(line5)
3641: stepName = "profile3.End"
3642: validation10 = profile3.[End](12)
3643: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
3644: stepName = "profile3.Visible"
3645: profile3.Visible = False
3646: stepName = "helpers.BodyVolume"
3647: volume11 = BodyVolume(doc)
3648: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
3649: array5 = TypedArray("Profile", New Object() {profile3})
3650: model = doc.Models.AddFiniteExtrudedProtrusion(1, array5, PlaneSide(plane1, 2, 2), 0.01)
3651: stepName = "helpers.CheckFeature"
3652: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
3653: stepName = "model.ExtrudedProtrusions.Item"
3654: feature12 = model.ExtrudedProtrusions.Item(1)
3655: stepName = "helpers.FaceAt"
3656: face13 = FaceAt(model, 0.0, 0.0, 0.01, 0, 0, 1)
3657: stepName = "doc.RefPlanes.AddParallelByDistance"
3658: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
3659: stepName = "doc.ProfileSets.Add"
3660: ps15 = doc.ProfileSets.Add()
3661: stepName = "ps15.Profiles.Add"
3662: profile16 = ps15.Profiles.Add(plane14)
3663: stepName = "profile16.Holes2d.Add"
3664: point17 = profile16.Holes2d.Add(Coordinate(profile16, 0.0, 0.0, 0.01, 0), Coordinate(profile16, 0.0, 0.0, 0.01, 1))
3665: stepName = "profile16.End"
3666: validation18 = profile16.[End](1)
3667: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
3668: stepName = "profile16.Visible"
3669: profile16.Visible = False
3670: stepName = "doc.HoleDataCollection.Add"
3671: holedata19 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.005, 0.0, 0.0, 0.0, 0.0, 0)
3672: stepName = "helpers.BodyVolume"
3673: volume21 = BodyVolume(doc)
3674: stepName = "model.Holes.AddThroughAll"
3675: hole20 = model.Holes.AddThroughAll(profile16, 1, holedata19)
3676: stepName = "helpers.CheckFeature"
3677: CheckFeature(doc, hole20, volume21, "change", "model.Holes.AddThroughAll", False)
            Case "P03b"
3679: stepName = "helpers.BasePlane"
3680: plane1 = BasePlane(doc, "XY")
3681: stepName = "doc.ProfileSets.Add"
3682: ps2 = doc.ProfileSets.Add()
3683: stepName = "ps2.Profiles.Add"
3684: profile3 = ps2.Profiles.Add(plane1)
3685: stepName = "profile3.Lines2d.AddBy2Points"
3686: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
3687: stepName = "profile3.Lines2d.AddBy2Points"
3688: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
3689: stepName = "profile3.Lines2d.AddBy2Points"
3690: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
3691: stepName = "profile3.Lines2d.AddBy2Points"
3692: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
3693: stepName = "profile3.Relations2d.AddKeypoint"
3694: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
3695: stepName = "profile3.Relations2d.AddKeypoint"
3696: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
3697: stepName = "profile3.Relations2d.AddKeypoint"
3698: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
3699: stepName = "profile3.Relations2d.AddKeypoint"
3700: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
3701: stepName = "profile3.Relations2d.AddFix"
3702: profile3.Relations2d.AddFix(line4)
3703: stepName = "profile3.Relations2d.AddFix"
3704: profile3.Relations2d.AddFix(line6)
3705: stepName = "profile3.Dimensions.Constraint"
3706: profile3.Dimensions.Constraint = False
3707: stepName = "profile3.Dimensions.AddLength"
3708: dimension8 = profile3.Dimensions.AddLength(line4)
3709: stepName = "profile3.Dimensions.AddLength"
3710: dimension9 = profile3.Dimensions.AddLength(line5)
3711: stepName = "profile3.End"
3712: validation10 = profile3.[End](12)
3713: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
3714: stepName = "profile3.Visible"
3715: profile3.Visible = False
3716: stepName = "helpers.BodyVolume"
3717: volume11 = BodyVolume(doc)
3718: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
3719: array6 = TypedArray("Profile", New Object() {profile3})
3720: model = doc.Models.AddFiniteExtrudedProtrusion(1, array6, PlaneSide(plane1, 2, 2), 0.01)
3721: stepName = "helpers.CheckFeature"
3722: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
3723: stepName = "model.ExtrudedProtrusions.Item"
3724: feature12 = model.ExtrudedProtrusions.Item(1)
3725: stepName = "helpers.FaceAt"
3726: face13 = FaceAt(model, 0.0, 0.0, 0.01, 0, 0, 1)
3727: stepName = "doc.RefPlanes.AddParallelByDistance"
3728: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
3729: stepName = "doc.ProfileSets.Add"
3730: ps15 = doc.ProfileSets.Add()
3731: stepName = "ps15.Profiles.Add"
3732: profile16 = ps15.Profiles.Add(plane14)
3733: stepName = "profile16.Holes2d.Add"
3734: point17 = profile16.Holes2d.Add(Coordinate(profile16, 0.0, 0.0, 0.01, 0), Coordinate(profile16, 0.0, 0.0, 0.01, 1))
3735: stepName = "profile16.End"
3736: validation18 = profile16.[End](1)
3737: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
3738: stepName = "profile16.Visible"
3739: profile16.Visible = False
3740: stepName = "doc.HoleDataCollection.Add"
3741: holedata19 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igCounterboreHole"), 0.005, 0.009, 0.003, 0.0, 0.0, 0)
3742: stepName = "helpers.BodyVolume"
3743: volume21 = BodyVolume(doc)
3744: stepName = "model.Holes.AddThroughAll"
3745: hole20 = model.Holes.AddThroughAll(profile16, 1, holedata19)
3746: stepName = "helpers.CheckFeature"
3747: CheckFeature(doc, hole20, volume21, "change", "model.Holes.AddThroughAll", False)
            Case "P04a"
3749: stepName = "helpers.BasePlane"
3750: plane1 = BasePlane(doc, "XY")
3751: stepName = "doc.ProfileSets.Add"
3752: ps2 = doc.ProfileSets.Add()
3753: stepName = "ps2.Profiles.Add"
3754: profile3 = ps2.Profiles.Add(plane1)
3755: stepName = "profile3.Lines2d.AddBy2Points"
3756: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
3757: stepName = "profile3.Lines2d.AddBy2Points"
3758: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
3759: stepName = "profile3.Lines2d.AddBy2Points"
3760: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
3761: stepName = "profile3.Lines2d.AddBy2Points"
3762: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
3763: stepName = "profile3.Relations2d.AddKeypoint"
3764: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
3765: stepName = "profile3.Relations2d.AddKeypoint"
3766: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
3767: stepName = "profile3.Relations2d.AddKeypoint"
3768: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
3769: stepName = "profile3.Relations2d.AddKeypoint"
3770: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
3771: stepName = "profile3.Relations2d.AddFix"
3772: profile3.Relations2d.AddFix(line4)
3773: stepName = "profile3.Relations2d.AddFix"
3774: profile3.Relations2d.AddFix(line6)
3775: stepName = "profile3.Dimensions.Constraint"
3776: profile3.Dimensions.Constraint = False
3777: stepName = "profile3.Dimensions.AddLength"
3778: dimension8 = profile3.Dimensions.AddLength(line4)
3779: stepName = "profile3.Dimensions.AddLength"
3780: dimension9 = profile3.Dimensions.AddLength(line5)
3781: stepName = "profile3.End"
3782: validation10 = profile3.[End](12)
3783: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
3784: stepName = "profile3.Visible"
3785: profile3.Visible = False
3786: stepName = "helpers.BodyVolume"
3787: volume11 = BodyVolume(doc)
3788: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
3789: array7 = TypedArray("Profile", New Object() {profile3})
3790: model = doc.Models.AddFiniteExtrudedProtrusion(1, array7, PlaneSide(plane1, 2, 2), 0.01)
3791: stepName = "helpers.CheckFeature"
3792: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
3793: stepName = "model.ExtrudedProtrusions.Item"
3794: feature12 = model.ExtrudedProtrusions.Item(1)
3795: stepName = "helpers.EdgeAt"
3796: edge13 = EdgeAt(model, 0.01, 0.015, 0.005, 2)
3797: stepName = "helpers.BodyVolume"
3798: volume15 = BodyVolume(doc)
3799: stepName = "model.Rounds.Add"
3800: array8 = TypedArray("Edge", New Object() {edge13})
3801: array9 = TypedArray("Double", New Object() {0.002})
3802: round14 = model.Rounds.Add(1, array8, array9)
3803: stepName = "helpers.CheckFeature"
3804: CheckFeature(doc, round14, volume15, "change", "model.Rounds.Add", False)
            Case "P04b"
3806: stepName = "helpers.BasePlane"
3807: plane1 = BasePlane(doc, "XY")
3808: stepName = "doc.ProfileSets.Add"
3809: ps2 = doc.ProfileSets.Add()
3810: stepName = "ps2.Profiles.Add"
3811: profile3 = ps2.Profiles.Add(plane1)
3812: stepName = "profile3.Lines2d.AddBy2Points"
3813: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
3814: stepName = "profile3.Lines2d.AddBy2Points"
3815: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
3816: stepName = "profile3.Lines2d.AddBy2Points"
3817: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
3818: stepName = "profile3.Lines2d.AddBy2Points"
3819: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
3820: stepName = "profile3.Relations2d.AddKeypoint"
3821: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
3822: stepName = "profile3.Relations2d.AddKeypoint"
3823: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
3824: stepName = "profile3.Relations2d.AddKeypoint"
3825: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
3826: stepName = "profile3.Relations2d.AddKeypoint"
3827: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
3828: stepName = "profile3.Relations2d.AddFix"
3829: profile3.Relations2d.AddFix(line4)
3830: stepName = "profile3.Relations2d.AddFix"
3831: profile3.Relations2d.AddFix(line6)
3832: stepName = "profile3.Dimensions.Constraint"
3833: profile3.Dimensions.Constraint = False
3834: stepName = "profile3.Dimensions.AddLength"
3835: dimension8 = profile3.Dimensions.AddLength(line4)
3836: stepName = "profile3.Dimensions.AddLength"
3837: dimension9 = profile3.Dimensions.AddLength(line5)
3838: stepName = "profile3.End"
3839: validation10 = profile3.[End](12)
3840: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
3841: stepName = "profile3.Visible"
3842: profile3.Visible = False
3843: stepName = "helpers.BodyVolume"
3844: volume11 = BodyVolume(doc)
3845: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
3846: array10 = TypedArray("Profile", New Object() {profile3})
3847: model = doc.Models.AddFiniteExtrudedProtrusion(1, array10, PlaneSide(plane1, 2, 2), 0.01)
3848: stepName = "helpers.CheckFeature"
3849: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
3850: stepName = "model.ExtrudedProtrusions.Item"
3851: feature12 = model.ExtrudedProtrusions.Item(1)
3852: stepName = "helpers.EdgeAt"
3853: edge13 = EdgeAt(model, 0.01, 0.015, 0.005, 2)
3854: stepName = "helpers.BodyVolume"
3855: volume15 = BodyVolume(doc)
3856: stepName = "model.Rounds.Add"
3857: array11 = TypedArray("Edge", New Object() {edge13})
3858: array12 = TypedArray("Double", New Object() {0.003})
3859: round14 = model.Rounds.Add(1, array11, array12)
3860: stepName = "helpers.CheckFeature"
3861: CheckFeature(doc, round14, volume15, "change", "model.Rounds.Add", False)
            Case "P04c"
3863: stepName = "helpers.BasePlane"
3864: plane1 = BasePlane(doc, "XY")
3865: stepName = "doc.ProfileSets.Add"
3866: ps2 = doc.ProfileSets.Add()
3867: stepName = "ps2.Profiles.Add"
3868: profile3 = ps2.Profiles.Add(plane1)
3869: stepName = "profile3.Lines2d.AddBy2Points"
3870: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
3871: stepName = "profile3.Lines2d.AddBy2Points"
3872: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
3873: stepName = "profile3.Lines2d.AddBy2Points"
3874: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
3875: stepName = "profile3.Lines2d.AddBy2Points"
3876: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
3877: stepName = "profile3.Relations2d.AddKeypoint"
3878: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
3879: stepName = "profile3.Relations2d.AddKeypoint"
3880: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
3881: stepName = "profile3.Relations2d.AddKeypoint"
3882: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
3883: stepName = "profile3.Relations2d.AddKeypoint"
3884: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
3885: stepName = "profile3.Relations2d.AddFix"
3886: profile3.Relations2d.AddFix(line4)
3887: stepName = "profile3.Relations2d.AddFix"
3888: profile3.Relations2d.AddFix(line6)
3889: stepName = "profile3.Dimensions.Constraint"
3890: profile3.Dimensions.Constraint = False
3891: stepName = "profile3.Dimensions.AddLength"
3892: dimension8 = profile3.Dimensions.AddLength(line4)
3893: stepName = "profile3.Dimensions.AddLength"
3894: dimension9 = profile3.Dimensions.AddLength(line5)
3895: stepName = "profile3.End"
3896: validation10 = profile3.[End](12)
3897: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
3898: stepName = "profile3.Visible"
3899: profile3.Visible = False
3900: stepName = "helpers.BodyVolume"
3901: volume11 = BodyVolume(doc)
3902: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
3903: array13 = TypedArray("Profile", New Object() {profile3})
3904: model = doc.Models.AddFiniteExtrudedProtrusion(1, array13, PlaneSide(plane1, 2, 2), 0.01)
3905: stepName = "helpers.CheckFeature"
3906: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
3907: stepName = "model.ExtrudedProtrusions.Item"
3908: feature12 = model.ExtrudedProtrusions.Item(1)
3909: stepName = "helpers.EdgeAt"
3910: edge13 = EdgeAt(model, 0.01, 0.015, 0.005, 2)
3911: stepName = "helpers.EdgeAt"
3912: edge14 = EdgeAt(model, -0.01, 0.015, 0.005, 2)
3913: stepName = "helpers.BodyVolume"
3914: volume16 = BodyVolume(doc)
3915: stepName = "model.Rounds.Add"
3916: array14 = TypedArray("Edge", New Object() {edge13, edge14})
3917: array15 = TypedArray("Double", New Object() {0.002, 0.002})
3918: round15 = model.Rounds.Add(2, array14, array15)
3919: stepName = "helpers.CheckFeature"
3920: CheckFeature(doc, round15, volume16, "change", "model.Rounds.Add", False)
            Case "P04d"
3922: stepName = "helpers.BasePlane"
3923: plane1 = BasePlane(doc, "XY")
3924: stepName = "doc.ProfileSets.Add"
3925: ps2 = doc.ProfileSets.Add()
3926: stepName = "ps2.Profiles.Add"
3927: profile3 = ps2.Profiles.Add(plane1)
3928: stepName = "profile3.Lines2d.AddBy2Points"
3929: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
3930: stepName = "profile3.Lines2d.AddBy2Points"
3931: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
3932: stepName = "profile3.Lines2d.AddBy2Points"
3933: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
3934: stepName = "profile3.Lines2d.AddBy2Points"
3935: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
3936: stepName = "profile3.Relations2d.AddKeypoint"
3937: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
3938: stepName = "profile3.Relations2d.AddKeypoint"
3939: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
3940: stepName = "profile3.Relations2d.AddKeypoint"
3941: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
3942: stepName = "profile3.Relations2d.AddKeypoint"
3943: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
3944: stepName = "profile3.Relations2d.AddFix"
3945: profile3.Relations2d.AddFix(line4)
3946: stepName = "profile3.Relations2d.AddFix"
3947: profile3.Relations2d.AddFix(line6)
3948: stepName = "profile3.Dimensions.Constraint"
3949: profile3.Dimensions.Constraint = False
3950: stepName = "profile3.Dimensions.AddLength"
3951: dimension8 = profile3.Dimensions.AddLength(line4)
3952: stepName = "profile3.Dimensions.AddLength"
3953: dimension9 = profile3.Dimensions.AddLength(line5)
3954: stepName = "profile3.End"
3955: validation10 = profile3.[End](12)
3956: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
3957: stepName = "profile3.Visible"
3958: profile3.Visible = False
3959: stepName = "helpers.BodyVolume"
3960: volume11 = BodyVolume(doc)
3961: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
3962: array16 = TypedArray("Profile", New Object() {profile3})
3963: model = doc.Models.AddFiniteExtrudedProtrusion(1, array16, PlaneSide(plane1, 2, 2), 0.01)
3964: stepName = "helpers.CheckFeature"
3965: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
3966: stepName = "model.ExtrudedProtrusions.Item"
3967: feature12 = model.ExtrudedProtrusions.Item(1)
3968: stepName = "helpers.EdgeAt"
3969: edge13 = EdgeAt(model, 0.01, 0.015, 0.005, 2)
3970: stepName = "helpers.VertexAt"
3971: vertex14 = VertexAt(edge13, 0.01, 0.015, 0.0)
3972: stepName = "helpers.VertexAt"
3973: vertex15 = VertexAt(edge13, 0.01, 0.015, 0.01)
3974: stepName = "helpers.BodyVolume"
3975: volume17 = BodyVolume(doc)
3976: stepName = "model.Rounds.AddVariable"
3977: array17 = TypedArray("Edge", New Object() {edge13})
3978: array18 = TypedArray("Vertex", New Object() {vertex14, vertex15})
3979: array19 = TypedArray("Double", New Object() {0.001, 0.003})
3980: round16 = model.Rounds.AddVariable(1, array17, 2, array18, array19)
3981: stepName = "helpers.CheckFeature"
3982: CheckFeature(doc, round16, volume17, "change", "model.Rounds.AddVariable", False)
            Case "P04e"
3984: stepName = "helpers.BasePlane"
3985: plane1 = BasePlane(doc, "XY")
3986: stepName = "doc.ProfileSets.Add"
3987: ps2 = doc.ProfileSets.Add()
3988: stepName = "ps2.Profiles.Add"
3989: profile3 = ps2.Profiles.Add(plane1)
3990: stepName = "profile3.Lines2d.AddBy2Points"
3991: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
3992: stepName = "profile3.Lines2d.AddBy2Points"
3993: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
3994: stepName = "profile3.Lines2d.AddBy2Points"
3995: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
3996: stepName = "profile3.Lines2d.AddBy2Points"
3997: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
3998: stepName = "profile3.Relations2d.AddKeypoint"
3999: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
4000: stepName = "profile3.Relations2d.AddKeypoint"
4001: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
4002: stepName = "profile3.Relations2d.AddKeypoint"
4003: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
4004: stepName = "profile3.Relations2d.AddKeypoint"
4005: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
4006: stepName = "profile3.Relations2d.AddFix"
4007: profile3.Relations2d.AddFix(line4)
4008: stepName = "profile3.Relations2d.AddFix"
4009: profile3.Relations2d.AddFix(line6)
4010: stepName = "profile3.Dimensions.Constraint"
4011: profile3.Dimensions.Constraint = False
4012: stepName = "profile3.Dimensions.AddLength"
4013: dimension8 = profile3.Dimensions.AddLength(line4)
4014: stepName = "profile3.Dimensions.AddLength"
4015: dimension9 = profile3.Dimensions.AddLength(line5)
4016: stepName = "profile3.End"
4017: validation10 = profile3.[End](12)
4018: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
4019: stepName = "profile3.Visible"
4020: profile3.Visible = False
4021: stepName = "helpers.BodyVolume"
4022: volume11 = BodyVolume(doc)
4023: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
4024: array20 = TypedArray("Profile", New Object() {profile3})
4025: model = doc.Models.AddFiniteExtrudedProtrusion(1, array20, PlaneSide(plane1, 2, 2), 0.01)
4026: stepName = "helpers.CheckFeature"
4027: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
4028: stepName = "model.ExtrudedProtrusions.Item"
4029: feature12 = model.ExtrudedProtrusions.Item(1)
4030: stepName = "helpers.EdgeAt"
4031: edge13 = EdgeAt(model, 0.01, 0.015, 0.005, 2)
4032: stepName = "helpers.VertexAt"
4033: vertex14 = VertexAt(edge13, 0.01, 0.015, 0.0)
4034: stepName = "helpers.VertexAt"
4035: vertex15 = VertexAt(edge13, 0.01, 0.015, 0.01)
4036: stepName = "helpers.BodyVolume"
4037: volume17 = BodyVolume(doc)
4038: stepName = "model.Rounds.AddVariable"
4039: array21 = TypedArray("Edge", New Object() {edge13})
4040: array22 = TypedArray("Vertex", New Object() {vertex14, vertex15})
4041: array23 = TypedArray("Double", New Object() {0.003, 0.001})
4042: round16 = model.Rounds.AddVariable(1, array21, 2, array22, array23)
4043: stepName = "helpers.CheckFeature"
4044: CheckFeature(doc, round16, volume17, "change", "model.Rounds.AddVariable", False)
            Case "P05a"
4046: stepName = "helpers.BasePlane"
4047: plane1 = BasePlane(doc, "XY")
4048: stepName = "doc.ProfileSets.Add"
4049: ps2 = doc.ProfileSets.Add()
4050: stepName = "ps2.Profiles.Add"
4051: profile3 = ps2.Profiles.Add(plane1)
4052: stepName = "profile3.Lines2d.AddBy2Points"
4053: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
4054: stepName = "profile3.Lines2d.AddBy2Points"
4055: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
4056: stepName = "profile3.Lines2d.AddBy2Points"
4057: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
4058: stepName = "profile3.Lines2d.AddBy2Points"
4059: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
4060: stepName = "profile3.Relations2d.AddKeypoint"
4061: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
4062: stepName = "profile3.Relations2d.AddKeypoint"
4063: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
4064: stepName = "profile3.Relations2d.AddKeypoint"
4065: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
4066: stepName = "profile3.Relations2d.AddKeypoint"
4067: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
4068: stepName = "profile3.Relations2d.AddFix"
4069: profile3.Relations2d.AddFix(line4)
4070: stepName = "profile3.Relations2d.AddFix"
4071: profile3.Relations2d.AddFix(line6)
4072: stepName = "profile3.Dimensions.Constraint"
4073: profile3.Dimensions.Constraint = False
4074: stepName = "profile3.Dimensions.AddLength"
4075: dimension8 = profile3.Dimensions.AddLength(line4)
4076: stepName = "profile3.Dimensions.AddLength"
4077: dimension9 = profile3.Dimensions.AddLength(line5)
4078: stepName = "profile3.End"
4079: validation10 = profile3.[End](12)
4080: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
4081: stepName = "profile3.Visible"
4082: profile3.Visible = False
4083: stepName = "helpers.BodyVolume"
4084: volume11 = BodyVolume(doc)
4085: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
4086: array24 = TypedArray("Profile", New Object() {profile3})
4087: model = doc.Models.AddFiniteExtrudedProtrusion(1, array24, PlaneSide(plane1, 2, 2), 0.01)
4088: stepName = "helpers.CheckFeature"
4089: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
4090: stepName = "model.ExtrudedProtrusions.Item"
4091: feature12 = model.ExtrudedProtrusions.Item(1)
4092: stepName = "helpers.EdgeAt"
4093: edge13 = EdgeAt(model, 0.0, 0.015, 0.01, 0)
4094: stepName = "helpers.BodyVolume"
4095: volume15 = BodyVolume(doc)
4096: stepName = "model.Chamfers.AddEqualSetback"
4097: array25 = TypedArray("Edge", New Object() {edge13})
4098: chamfer14 = model.Chamfers.AddEqualSetback(1, array25, 0.001)
4099: stepName = "helpers.CheckFeature"
4100: CheckFeature(doc, chamfer14, volume15, "change", "model.Chamfers.AddEqualSetback", False)
            Case "P05b"
4102: stepName = "helpers.BasePlane"
4103: plane1 = BasePlane(doc, "XY")
4104: stepName = "doc.ProfileSets.Add"
4105: ps2 = doc.ProfileSets.Add()
4106: stepName = "ps2.Profiles.Add"
4107: profile3 = ps2.Profiles.Add(plane1)
4108: stepName = "profile3.Lines2d.AddBy2Points"
4109: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
4110: stepName = "profile3.Lines2d.AddBy2Points"
4111: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
4112: stepName = "profile3.Lines2d.AddBy2Points"
4113: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
4114: stepName = "profile3.Lines2d.AddBy2Points"
4115: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
4116: stepName = "profile3.Relations2d.AddKeypoint"
4117: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
4118: stepName = "profile3.Relations2d.AddKeypoint"
4119: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
4120: stepName = "profile3.Relations2d.AddKeypoint"
4121: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
4122: stepName = "profile3.Relations2d.AddKeypoint"
4123: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
4124: stepName = "profile3.Relations2d.AddFix"
4125: profile3.Relations2d.AddFix(line4)
4126: stepName = "profile3.Relations2d.AddFix"
4127: profile3.Relations2d.AddFix(line6)
4128: stepName = "profile3.Dimensions.Constraint"
4129: profile3.Dimensions.Constraint = False
4130: stepName = "profile3.Dimensions.AddLength"
4131: dimension8 = profile3.Dimensions.AddLength(line4)
4132: stepName = "profile3.Dimensions.AddLength"
4133: dimension9 = profile3.Dimensions.AddLength(line5)
4134: stepName = "profile3.End"
4135: validation10 = profile3.[End](12)
4136: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
4137: stepName = "profile3.Visible"
4138: profile3.Visible = False
4139: stepName = "helpers.BodyVolume"
4140: volume11 = BodyVolume(doc)
4141: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
4142: array26 = TypedArray("Profile", New Object() {profile3})
4143: model = doc.Models.AddFiniteExtrudedProtrusion(1, array26, PlaneSide(plane1, 2, 2), 0.01)
4144: stepName = "helpers.CheckFeature"
4145: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
4146: stepName = "model.ExtrudedProtrusions.Item"
4147: feature12 = model.ExtrudedProtrusions.Item(1)
4148: stepName = "helpers.EdgeAt"
4149: edge13 = EdgeAt(model, 0.0, 0.015, 0.01, 0)
4150: stepName = "helpers.BodyVolume"
4151: volume15 = BodyVolume(doc)
4152: stepName = "model.Chamfers.AddEqualSetback"
4153: array27 = TypedArray("Edge", New Object() {edge13})
4154: chamfer14 = model.Chamfers.AddEqualSetback(1, array27, 0.0015)
4155: stepName = "helpers.CheckFeature"
4156: CheckFeature(doc, chamfer14, volume15, "change", "model.Chamfers.AddEqualSetback", False)
            Case "P05c"
4158: stepName = "helpers.BasePlane"
4159: plane1 = BasePlane(doc, "XY")
4160: stepName = "doc.ProfileSets.Add"
4161: ps2 = doc.ProfileSets.Add()
4162: stepName = "ps2.Profiles.Add"
4163: profile3 = ps2.Profiles.Add(plane1)
4164: stepName = "profile3.Lines2d.AddBy2Points"
4165: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
4166: stepName = "profile3.Lines2d.AddBy2Points"
4167: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
4168: stepName = "profile3.Lines2d.AddBy2Points"
4169: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
4170: stepName = "profile3.Lines2d.AddBy2Points"
4171: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
4172: stepName = "profile3.Relations2d.AddKeypoint"
4173: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
4174: stepName = "profile3.Relations2d.AddKeypoint"
4175: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
4176: stepName = "profile3.Relations2d.AddKeypoint"
4177: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
4178: stepName = "profile3.Relations2d.AddKeypoint"
4179: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
4180: stepName = "profile3.Relations2d.AddFix"
4181: profile3.Relations2d.AddFix(line4)
4182: stepName = "profile3.Relations2d.AddFix"
4183: profile3.Relations2d.AddFix(line6)
4184: stepName = "profile3.Dimensions.Constraint"
4185: profile3.Dimensions.Constraint = False
4186: stepName = "profile3.Dimensions.AddLength"
4187: dimension8 = profile3.Dimensions.AddLength(line4)
4188: stepName = "profile3.Dimensions.AddLength"
4189: dimension9 = profile3.Dimensions.AddLength(line5)
4190: stepName = "profile3.End"
4191: validation10 = profile3.[End](12)
4192: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
4193: stepName = "profile3.Visible"
4194: profile3.Visible = False
4195: stepName = "helpers.BodyVolume"
4196: volume11 = BodyVolume(doc)
4197: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
4198: array28 = TypedArray("Profile", New Object() {profile3})
4199: model = doc.Models.AddFiniteExtrudedProtrusion(1, array28, PlaneSide(plane1, 2, 2), 0.01)
4200: stepName = "helpers.CheckFeature"
4201: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
4202: stepName = "model.ExtrudedProtrusions.Item"
4203: feature12 = model.ExtrudedProtrusions.Item(1)
4204: stepName = "helpers.EdgeAt"
4205: edge13 = EdgeAt(model, 0.0, 0.015, 0.01, 0)
4206: stepName = "helpers.ChamferFace"
4207: face14 = ChamferFace(model, edge13, False)
4208: stepName = "helpers.BodyVolume"
4209: volume16 = BodyVolume(doc)
4210: stepName = "model.Chamfers.AddUnequalSetback"
4211: array29 = TypedArray("Edge", New Object() {edge13})
4212: chamfer15 = model.Chamfers.AddUnequalSetback(face14, 1, array29, 0.001, 0.002)
4213: stepName = "helpers.CheckFeature"
4214: CheckFeature(doc, chamfer15, volume16, "change", "model.Chamfers.AddUnequalSetback", False)
            Case "P05d"
4216: stepName = "helpers.BasePlane"
4217: plane1 = BasePlane(doc, "XY")
4218: stepName = "doc.ProfileSets.Add"
4219: ps2 = doc.ProfileSets.Add()
4220: stepName = "ps2.Profiles.Add"
4221: profile3 = ps2.Profiles.Add(plane1)
4222: stepName = "profile3.Lines2d.AddBy2Points"
4223: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
4224: stepName = "profile3.Lines2d.AddBy2Points"
4225: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
4226: stepName = "profile3.Lines2d.AddBy2Points"
4227: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
4228: stepName = "profile3.Lines2d.AddBy2Points"
4229: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
4230: stepName = "profile3.Relations2d.AddKeypoint"
4231: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
4232: stepName = "profile3.Relations2d.AddKeypoint"
4233: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
4234: stepName = "profile3.Relations2d.AddKeypoint"
4235: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
4236: stepName = "profile3.Relations2d.AddKeypoint"
4237: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
4238: stepName = "profile3.Relations2d.AddFix"
4239: profile3.Relations2d.AddFix(line4)
4240: stepName = "profile3.Relations2d.AddFix"
4241: profile3.Relations2d.AddFix(line6)
4242: stepName = "profile3.Dimensions.Constraint"
4243: profile3.Dimensions.Constraint = False
4244: stepName = "profile3.Dimensions.AddLength"
4245: dimension8 = profile3.Dimensions.AddLength(line4)
4246: stepName = "profile3.Dimensions.AddLength"
4247: dimension9 = profile3.Dimensions.AddLength(line5)
4248: stepName = "profile3.End"
4249: validation10 = profile3.[End](12)
4250: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
4251: stepName = "profile3.Visible"
4252: profile3.Visible = False
4253: stepName = "helpers.BodyVolume"
4254: volume11 = BodyVolume(doc)
4255: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
4256: array30 = TypedArray("Profile", New Object() {profile3})
4257: model = doc.Models.AddFiniteExtrudedProtrusion(1, array30, PlaneSide(plane1, 2, 2), 0.01)
4258: stepName = "helpers.CheckFeature"
4259: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
4260: stepName = "model.ExtrudedProtrusions.Item"
4261: feature12 = model.ExtrudedProtrusions.Item(1)
4262: stepName = "helpers.EdgeAt"
4263: edge13 = EdgeAt(model, 0.0, 0.015, 0.01, 0)
4264: stepName = "helpers.ChamferFace"
4265: face14 = ChamferFace(model, edge13, True)
4266: stepName = "helpers.BodyVolume"
4267: volume16 = BodyVolume(doc)
4268: stepName = "model.Chamfers.AddUnequalSetback"
4269: array31 = TypedArray("Edge", New Object() {edge13})
4270: chamfer15 = model.Chamfers.AddUnequalSetback(face14, 1, array31, 0.001, 0.002)
4271: stepName = "helpers.CheckFeature"
4272: CheckFeature(doc, chamfer15, volume16, "change", "model.Chamfers.AddUnequalSetback", False)
            Case "P05e"
4274: stepName = "helpers.BasePlane"
4275: plane1 = BasePlane(doc, "XY")
4276: stepName = "doc.ProfileSets.Add"
4277: ps2 = doc.ProfileSets.Add()
4278: stepName = "ps2.Profiles.Add"
4279: profile3 = ps2.Profiles.Add(plane1)
4280: stepName = "profile3.Lines2d.AddBy2Points"
4281: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
4282: stepName = "profile3.Lines2d.AddBy2Points"
4283: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
4284: stepName = "profile3.Lines2d.AddBy2Points"
4285: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
4286: stepName = "profile3.Lines2d.AddBy2Points"
4287: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
4288: stepName = "profile3.Relations2d.AddKeypoint"
4289: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
4290: stepName = "profile3.Relations2d.AddKeypoint"
4291: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
4292: stepName = "profile3.Relations2d.AddKeypoint"
4293: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
4294: stepName = "profile3.Relations2d.AddKeypoint"
4295: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
4296: stepName = "profile3.Relations2d.AddFix"
4297: profile3.Relations2d.AddFix(line4)
4298: stepName = "profile3.Relations2d.AddFix"
4299: profile3.Relations2d.AddFix(line6)
4300: stepName = "profile3.Dimensions.Constraint"
4301: profile3.Dimensions.Constraint = False
4302: stepName = "profile3.Dimensions.AddLength"
4303: dimension8 = profile3.Dimensions.AddLength(line4)
4304: stepName = "profile3.Dimensions.AddLength"
4305: dimension9 = profile3.Dimensions.AddLength(line5)
4306: stepName = "profile3.End"
4307: validation10 = profile3.[End](12)
4308: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
4309: stepName = "profile3.Visible"
4310: profile3.Visible = False
4311: stepName = "helpers.BodyVolume"
4312: volume11 = BodyVolume(doc)
4313: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
4314: array32 = TypedArray("Profile", New Object() {profile3})
4315: model = doc.Models.AddFiniteExtrudedProtrusion(1, array32, PlaneSide(plane1, 2, 2), 0.01)
4316: stepName = "helpers.CheckFeature"
4317: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
4318: stepName = "model.ExtrudedProtrusions.Item"
4319: feature12 = model.ExtrudedProtrusions.Item(1)
4320: stepName = "helpers.EdgeAt"
4321: edge13 = EdgeAt(model, 0.0, 0.015, 0.01, 0)
4322: stepName = "helpers.FaceAt"
4323: face14 = FaceAt(model, 0.0, 0.0, 0.01, 0, 0, 1)
4324: stepName = "helpers.BodyVolume"
4325: volume16 = BodyVolume(doc)
4326: stepName = "model.Chamfers.AddSetbackAngle"
4327: array33 = TypedArray("Edge", New Object() {edge13})
4328: chamfer15 = model.Chamfers.AddSetbackAngle(face14, 1, array33, 0.002, 0.5235987755982988)
4329: stepName = "helpers.CheckFeature"
4330: CheckFeature(doc, chamfer15, volume16, "change", "model.Chamfers.AddSetbackAngle", False)
            Case "P05f"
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
4372: array34 = TypedArray("Profile", New Object() {profile3})
4373: model = doc.Models.AddFiniteExtrudedProtrusion(1, array34, PlaneSide(plane1, 2, 2), 0.01)
4374: stepName = "helpers.CheckFeature"
4375: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
4376: stepName = "model.ExtrudedProtrusions.Item"
4377: feature12 = model.ExtrudedProtrusions.Item(1)
4378: stepName = "helpers.EdgeAt"
4379: edge13 = EdgeAt(model, 0.0, 0.015, 0.01, 0)
4380: stepName = "helpers.FaceAt"
4381: face14 = FaceAt(model, 0.0, 0.0, 0.01, 0, 0, 1)
4382: stepName = "helpers.OtherFace"
4383: face15 = OtherFace(model, edge13, face14)
4384: stepName = "helpers.BodyVolume"
4385: volume17 = BodyVolume(doc)
4386: stepName = "model.Chamfers.AddSetbackAngle"
4387: array35 = TypedArray("Edge", New Object() {edge13})
4388: chamfer16 = model.Chamfers.AddSetbackAngle(face15, 1, array35, 0.002, 0.5235987755982988)
4389: stepName = "helpers.CheckFeature"
4390: CheckFeature(doc, chamfer16, volume17, "change", "model.Chamfers.AddSetbackAngle", False)
            Case "P06a"
4392: stepName = "helpers.BasePlane"
4393: plane1 = BasePlane(doc, "XY")
4394: stepName = "doc.ProfileSets.Add"
4395: ps2 = doc.ProfileSets.Add()
4396: stepName = "ps2.Profiles.Add"
4397: profile3 = ps2.Profiles.Add(plane1)
4398: stepName = "profile3.Lines2d.AddBy2Points"
4399: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
4400: stepName = "profile3.Lines2d.AddBy2Points"
4401: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
4402: stepName = "profile3.Lines2d.AddBy2Points"
4403: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
4404: stepName = "profile3.Lines2d.AddBy2Points"
4405: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
4406: stepName = "profile3.Relations2d.AddKeypoint"
4407: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
4408: stepName = "profile3.Relations2d.AddKeypoint"
4409: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
4410: stepName = "profile3.Relations2d.AddKeypoint"
4411: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
4412: stepName = "profile3.Relations2d.AddKeypoint"
4413: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
4414: stepName = "profile3.Relations2d.AddFix"
4415: profile3.Relations2d.AddFix(line4)
4416: stepName = "profile3.Relations2d.AddFix"
4417: profile3.Relations2d.AddFix(line6)
4418: stepName = "profile3.Dimensions.Constraint"
4419: profile3.Dimensions.Constraint = False
4420: stepName = "profile3.Dimensions.AddLength"
4421: dimension8 = profile3.Dimensions.AddLength(line4)
4422: stepName = "profile3.Dimensions.AddLength"
4423: dimension9 = profile3.Dimensions.AddLength(line5)
4424: stepName = "profile3.End"
4425: validation10 = profile3.[End](12)
4426: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
4427: stepName = "profile3.Visible"
4428: profile3.Visible = False
4429: stepName = "helpers.BodyVolume"
4430: volume11 = BodyVolume(doc)
4431: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
4432: array36 = TypedArray("Profile", New Object() {profile3})
4433: model = doc.Models.AddFiniteExtrudedProtrusion(1, array36, PlaneSide(plane1, 2, 2), 0.01)
4434: stepName = "helpers.CheckFeature"
4435: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
4436: stepName = "model.ExtrudedProtrusions.Item"
4437: feature12 = model.ExtrudedProtrusions.Item(1)
4438: stepName = "helpers.FaceAt"
4439: face14 = FaceAt(model, 0.0, 0.0, 0.01, 0, 0, 1)
4440: stepName = "helpers.BodyVolume"
4441: volume15 = BodyVolume(doc)
4442: stepName = "model.Thinwalls.Add"
4443: array37 = TypedArray("Face", New Object() {face14})
4444: thinwall13 = model.Thinwalls.Add(ApiConstant("FeaturePropertyConstants", "igInside"), 0.0015, array37)
4445: stepName = "helpers.CheckFeature"
4446: CheckFeature(doc, thinwall13, volume15, "change", "model.Thinwalls.Add", False)
            Case "P06b"
4448: stepName = "helpers.BasePlane"
4449: plane1 = BasePlane(doc, "XY")
4450: stepName = "doc.ProfileSets.Add"
4451: ps2 = doc.ProfileSets.Add()
4452: stepName = "ps2.Profiles.Add"
4453: profile3 = ps2.Profiles.Add(plane1)
4454: stepName = "profile3.Lines2d.AddBy2Points"
4455: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
4456: stepName = "profile3.Lines2d.AddBy2Points"
4457: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
4458: stepName = "profile3.Lines2d.AddBy2Points"
4459: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
4460: stepName = "profile3.Lines2d.AddBy2Points"
4461: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
4462: stepName = "profile3.Relations2d.AddKeypoint"
4463: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
4464: stepName = "profile3.Relations2d.AddKeypoint"
4465: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
4466: stepName = "profile3.Relations2d.AddKeypoint"
4467: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
4468: stepName = "profile3.Relations2d.AddKeypoint"
4469: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
4470: stepName = "profile3.Relations2d.AddFix"
4471: profile3.Relations2d.AddFix(line4)
4472: stepName = "profile3.Relations2d.AddFix"
4473: profile3.Relations2d.AddFix(line6)
4474: stepName = "profile3.Dimensions.Constraint"
4475: profile3.Dimensions.Constraint = False
4476: stepName = "profile3.Dimensions.AddLength"
4477: dimension8 = profile3.Dimensions.AddLength(line4)
4478: stepName = "profile3.Dimensions.AddLength"
4479: dimension9 = profile3.Dimensions.AddLength(line5)
4480: stepName = "profile3.End"
4481: validation10 = profile3.[End](12)
4482: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
4483: stepName = "profile3.Visible"
4484: profile3.Visible = False
4485: stepName = "helpers.BodyVolume"
4486: volume11 = BodyVolume(doc)
4487: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
4488: array38 = TypedArray("Profile", New Object() {profile3})
4489: model = doc.Models.AddFiniteExtrudedProtrusion(1, array38, PlaneSide(plane1, 2, 2), 0.01)
4490: stepName = "helpers.CheckFeature"
4491: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
4492: stepName = "model.ExtrudedProtrusions.Item"
4493: feature12 = model.ExtrudedProtrusions.Item(1)
4494: stepName = "helpers.FaceAt"
4495: face14 = FaceAt(model, 0.0, 0.0, 0.01, 0, 0, 1)
4496: stepName = "helpers.BodyVolume"
4497: volume15 = BodyVolume(doc)
4498: stepName = "model.Thinwalls.Add"
4499: array39 = TypedArray("Face", New Object() {face14})
4500: thinwall13 = model.Thinwalls.Add(ApiConstant("FeaturePropertyConstants", "igInside"), 0.002, array39)
4501: stepName = "helpers.CheckFeature"
4502: CheckFeature(doc, thinwall13, volume15, "change", "model.Thinwalls.Add", False)
            Case "P07a"
4504: stepName = "helpers.BasePlane"
4505: plane1 = BasePlane(doc, "XY")
4506: stepName = "doc.ProfileSets.Add"
4507: ps2 = doc.ProfileSets.Add()
4508: stepName = "ps2.Profiles.Add"
4509: profile3 = ps2.Profiles.Add(plane1)
4510: stepName = "profile3.Lines2d.AddBy2Points"
4511: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.06, 0.0, 0.0, 0), Coordinate(profile3, 0.06, 0.0, 0.0, 1))
4512: stepName = "profile3.Lines2d.AddBy2Points"
4513: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.06, 0.0, 0.0, 0), Coordinate(profile3, 0.06, 0.0, 0.0, 1), Coordinate(profile3, 0.06, 0.04, 0.0, 0), Coordinate(profile3, 0.06, 0.04, 0.0, 1))
4514: stepName = "profile3.Lines2d.AddBy2Points"
4515: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.06, 0.04, 0.0, 0), Coordinate(profile3, 0.06, 0.04, 0.0, 1), Coordinate(profile3, 0.0, 0.04, 0.0, 0), Coordinate(profile3, 0.0, 0.04, 0.0, 1))
4516: stepName = "profile3.Lines2d.AddBy2Points"
4517: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.04, 0.0, 0), Coordinate(profile3, 0.0, 0.04, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
4518: stepName = "profile3.Relations2d.AddKeypoint"
4519: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
4520: stepName = "profile3.Relations2d.AddKeypoint"
4521: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
4522: stepName = "profile3.Relations2d.AddKeypoint"
4523: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
4524: stepName = "profile3.Relations2d.AddKeypoint"
4525: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
4526: stepName = "profile3.Relations2d.AddFix"
4527: profile3.Relations2d.AddFix(line4)
4528: stepName = "profile3.Relations2d.AddFix"
4529: profile3.Relations2d.AddFix(line6)
4530: stepName = "profile3.Dimensions.Constraint"
4531: profile3.Dimensions.Constraint = False
4532: stepName = "profile3.Dimensions.AddLength"
4533: dimension8 = profile3.Dimensions.AddLength(line4)
4534: stepName = "profile3.Dimensions.AddLength"
4535: dimension9 = profile3.Dimensions.AddLength(line5)
4536: stepName = "profile3.End"
4537: validation10 = profile3.[End](12)
4538: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
4539: stepName = "profile3.Visible"
4540: profile3.Visible = False
4541: stepName = "helpers.BodyVolume"
4542: volume11 = BodyVolume(doc)
4543: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
4544: array40 = TypedArray("Profile", New Object() {profile3})
4545: model = doc.Models.AddFiniteExtrudedProtrusion(1, array40, PlaneSide(plane1, 2, 2), 0.005)
4546: stepName = "helpers.CheckFeature"
4547: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
4548: stepName = "model.ExtrudedProtrusions.Item"
4549: feature12 = model.ExtrudedProtrusions.Item(1)
4550: stepName = "helpers.FaceAt"
4551: face13 = FaceAt(model, 0.005, 0.005, 0.005, 0, 0, 1)
4552: stepName = "doc.RefPlanes.AddParallelByDistance"
4553: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
4554: stepName = "doc.ProfileSets.Add"
4555: ps15 = doc.ProfileSets.Add()
4556: stepName = "ps15.Profiles.Add"
4557: profile16 = ps15.Profiles.Add(plane14)
4558: stepName = "profile16.Holes2d.Add"
4559: point17 = profile16.Holes2d.Add(Coordinate(profile16, 0.005, 0.005, 0.005, 0), Coordinate(profile16, 0.005, 0.005, 0.005, 1))
4560: stepName = "profile16.End"
4561: validation18 = profile16.[End](1)
4562: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
4563: stepName = "profile16.Visible"
4564: profile16.Visible = False
4565: stepName = "doc.HoleDataCollection.Add"
4566: holedata19 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.004, 0.0, 0.0, 0.0, 0.0, 0)
4567: stepName = "helpers.BodyVolume"
4568: volume21 = BodyVolume(doc)
4569: stepName = "model.Holes.AddThroughAll"
4570: hole20 = model.Holes.AddThroughAll(profile16, 1, holedata19)
4571: stepName = "helpers.CheckFeature"
4572: CheckFeature(doc, hole20, volume21, "change", "model.Holes.AddThroughAll", False)
4573: stepName = "helpers.BasePlane"
4574: plane22 = BasePlane(doc, "XY")
4575: stepName = "helpers.BodyVolume"
4576: volume24 = BodyVolume(doc)
4577: stepName = "model.Patterns.AddByRectangular"
4578: array41 = TypedArray("Hole", New Object() {hole20})
4579: pattern23 = model.Patterns.AddByRectangular(1, array41, plane22, 3, 2, 0.01, 0.01, 0, ApiConstant("PatternOffsetTypeConstants", "sePatternFixedOffset"), 0)
4580: stepName = "helpers.CheckFeature"
4581: CheckFeature(doc, pattern23, volume24, "change", "model.Patterns.AddByRectangular", False)
            Case "P07b"
4583: stepName = "helpers.BasePlane"
4584: plane1 = BasePlane(doc, "XY")
4585: stepName = "doc.ProfileSets.Add"
4586: ps2 = doc.ProfileSets.Add()
4587: stepName = "ps2.Profiles.Add"
4588: profile3 = ps2.Profiles.Add(plane1)
4589: stepName = "profile3.Lines2d.AddBy2Points"
4590: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.06, 0.0, 0.0, 0), Coordinate(profile3, 0.06, 0.0, 0.0, 1))
4591: stepName = "profile3.Lines2d.AddBy2Points"
4592: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.06, 0.0, 0.0, 0), Coordinate(profile3, 0.06, 0.0, 0.0, 1), Coordinate(profile3, 0.06, 0.04, 0.0, 0), Coordinate(profile3, 0.06, 0.04, 0.0, 1))
4593: stepName = "profile3.Lines2d.AddBy2Points"
4594: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.06, 0.04, 0.0, 0), Coordinate(profile3, 0.06, 0.04, 0.0, 1), Coordinate(profile3, 0.0, 0.04, 0.0, 0), Coordinate(profile3, 0.0, 0.04, 0.0, 1))
4595: stepName = "profile3.Lines2d.AddBy2Points"
4596: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.04, 0.0, 0), Coordinate(profile3, 0.0, 0.04, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
4597: stepName = "profile3.Relations2d.AddKeypoint"
4598: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
4599: stepName = "profile3.Relations2d.AddKeypoint"
4600: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
4601: stepName = "profile3.Relations2d.AddKeypoint"
4602: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
4603: stepName = "profile3.Relations2d.AddKeypoint"
4604: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
4605: stepName = "profile3.Relations2d.AddFix"
4606: profile3.Relations2d.AddFix(line4)
4607: stepName = "profile3.Relations2d.AddFix"
4608: profile3.Relations2d.AddFix(line6)
4609: stepName = "profile3.Dimensions.Constraint"
4610: profile3.Dimensions.Constraint = False
4611: stepName = "profile3.Dimensions.AddLength"
4612: dimension8 = profile3.Dimensions.AddLength(line4)
4613: stepName = "profile3.Dimensions.AddLength"
4614: dimension9 = profile3.Dimensions.AddLength(line5)
4615: stepName = "profile3.End"
4616: validation10 = profile3.[End](12)
4617: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
4618: stepName = "profile3.Visible"
4619: profile3.Visible = False
4620: stepName = "helpers.BodyVolume"
4621: volume11 = BodyVolume(doc)
4622: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
4623: array42 = TypedArray("Profile", New Object() {profile3})
4624: model = doc.Models.AddFiniteExtrudedProtrusion(1, array42, PlaneSide(plane1, 2, 2), 0.005)
4625: stepName = "helpers.CheckFeature"
4626: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
4627: stepName = "model.ExtrudedProtrusions.Item"
4628: feature12 = model.ExtrudedProtrusions.Item(1)
4629: stepName = "helpers.FaceAt"
4630: face13 = FaceAt(model, 0.005, 0.005, 0.005, 0, 0, 1)
4631: stepName = "doc.RefPlanes.AddParallelByDistance"
4632: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
4633: stepName = "doc.ProfileSets.Add"
4634: ps15 = doc.ProfileSets.Add()
4635: stepName = "ps15.Profiles.Add"
4636: profile16 = ps15.Profiles.Add(plane14)
4637: stepName = "profile16.Holes2d.Add"
4638: point17 = profile16.Holes2d.Add(Coordinate(profile16, 0.005, 0.005, 0.005, 0), Coordinate(profile16, 0.005, 0.005, 0.005, 1))
4639: stepName = "profile16.End"
4640: validation18 = profile16.[End](1)
4641: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
4642: stepName = "profile16.Visible"
4643: profile16.Visible = False
4644: stepName = "doc.HoleDataCollection.Add"
4645: holedata19 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.004, 0.0, 0.0, 0.0, 0.0, 0)
4646: stepName = "helpers.BodyVolume"
4647: volume21 = BodyVolume(doc)
4648: stepName = "model.Holes.AddThroughAll"
4649: hole20 = model.Holes.AddThroughAll(profile16, 1, holedata19)
4650: stepName = "helpers.CheckFeature"
4651: CheckFeature(doc, hole20, volume21, "change", "model.Holes.AddThroughAll", False)
4652: stepName = "helpers.BasePlane"
4653: plane22 = BasePlane(doc, "XY")
4654: stepName = "helpers.BodyVolume"
4655: volume24 = BodyVolume(doc)
4656: stepName = "model.Patterns.AddByRectangular"
4657: array43 = TypedArray("Hole", New Object() {hole20})
4658: pattern23 = model.Patterns.AddByRectangular(1, array43, plane22, 4, 2, 0.01, 0.01, 0, ApiConstant("PatternOffsetTypeConstants", "sePatternFixedOffset"), 0)
4659: stepName = "helpers.CheckFeature"
4660: CheckFeature(doc, pattern23, volume24, "change", "model.Patterns.AddByRectangular", False)
            Case "P08a"
4662: stepName = "helpers.BasePlane"
4663: plane1 = BasePlane(doc, "XY")
4664: stepName = "doc.ProfileSets.Add"
4665: ps2 = doc.ProfileSets.Add()
4666: stepName = "ps2.Profiles.Add"
4667: profile3 = ps2.Profiles.Add(plane1)
4668: stepName = "profile3.Circles2d.AddByCenterRadius"
4669: circle4 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), 0.03)
4670: stepName = "profile3.Relations2d.AddFix"
4671: profile3.Relations2d.AddFix(circle4)
4672: stepName = "profile3.Dimensions.Constraint"
4673: profile3.Dimensions.Constraint = False
4674: stepName = "profile3.Dimensions.AddCircularDiameter"
4675: dimension5 = profile3.Dimensions.AddCircularDiameter(circle4)
4676: stepName = "profile3.End"
4677: validation6 = profile3.[End](12)
4678: If CInt(validation6) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation6))
4679: stepName = "profile3.Visible"
4680: profile3.Visible = False
4681: stepName = "helpers.BodyVolume"
4682: volume7 = BodyVolume(doc)
4683: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
4684: array44 = TypedArray("Profile", New Object() {profile3})
4685: model = doc.Models.AddFiniteExtrudedProtrusion(1, array44, PlaneSide(plane1, 2, 2), 0.005)
4686: stepName = "helpers.CheckFeature"
4687: CheckFeature(doc, model, volume7, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
4688: stepName = "model.ExtrudedProtrusions.Item"
4689: feature8 = model.ExtrudedProtrusions.Item(1)
4690: stepName = "helpers.FaceAt"
4691: face9 = FaceAt(model, 0.02, 0.0, 0.005, 0, 0, 1)
4692: stepName = "doc.RefPlanes.AddParallelByDistance"
4693: plane10 = doc.RefPlanes.AddParallelByDistance(face9, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
4694: stepName = "doc.ProfileSets.Add"
4695: ps11 = doc.ProfileSets.Add()
4696: stepName = "ps11.Profiles.Add"
4697: profile12 = ps11.Profiles.Add(plane10)
4698: stepName = "profile12.Holes2d.Add"
4699: point13 = profile12.Holes2d.Add(Coordinate(profile12, 0.02, 0.0, 0.005, 0), Coordinate(profile12, 0.02, 0.0, 0.005, 1))
4700: stepName = "profile12.End"
4701: validation14 = profile12.[End](1)
4702: If CInt(validation14) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation14))
4703: stepName = "profile12.Visible"
4704: profile12.Visible = False
4705: stepName = "doc.HoleDataCollection.Add"
4706: holedata15 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.006, 0.0, 0.0, 0.0, 0.0, 0)
4707: stepName = "helpers.BodyVolume"
4708: volume17 = BodyVolume(doc)
4709: stepName = "model.Holes.AddThroughAll"
4710: hole16 = model.Holes.AddThroughAll(profile12, 1, holedata15)
4711: stepName = "helpers.CheckFeature"
4712: CheckFeature(doc, hole16, volume17, "change", "model.Holes.AddThroughAll", False)
4713: stepName = "helpers.BasePlane"
4714: plane18 = BasePlane(doc, "XY")
4715: stepName = "helpers.BodyVolume"
4716: volume20 = BodyVolume(doc)
4717: stepName = "model.Patterns.AddByCircular"
4718: array45 = TypedArray("Hole", New Object() {hole16})
4719: array46 = TypedArray("Double", New Object() {0, 0, 0})
4720: pattern19 = model.Patterns.AddByCircular(1, array45, plane18, 6, 1.0471975511965976, array46, ApiConstant("PatternOffsetTypeConstants", "sePatternFixedOffset"), ApiConstant("PatternCurveAnchorSideConstants", "sePatternCurveLeftSide"), False)
4721: stepName = "helpers.CheckFeature"
4722: CheckFeature(doc, pattern19, volume20, "change", "model.Patterns.AddByCircular", False)
            Case "P08b"
4724: stepName = "helpers.BasePlane"
4725: plane1 = BasePlane(doc, "XY")
4726: stepName = "doc.ProfileSets.Add"
4727: ps2 = doc.ProfileSets.Add()
4728: stepName = "ps2.Profiles.Add"
4729: profile3 = ps2.Profiles.Add(plane1)
4730: stepName = "profile3.Circles2d.AddByCenterRadius"
4731: circle4 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), 0.03)
4732: stepName = "profile3.Relations2d.AddFix"
4733: profile3.Relations2d.AddFix(circle4)
4734: stepName = "profile3.Dimensions.Constraint"
4735: profile3.Dimensions.Constraint = False
4736: stepName = "profile3.Dimensions.AddCircularDiameter"
4737: dimension5 = profile3.Dimensions.AddCircularDiameter(circle4)
4738: stepName = "profile3.End"
4739: validation6 = profile3.[End](12)
4740: If CInt(validation6) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation6))
4741: stepName = "profile3.Visible"
4742: profile3.Visible = False
4743: stepName = "helpers.BodyVolume"
4744: volume7 = BodyVolume(doc)
4745: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
4746: array47 = TypedArray("Profile", New Object() {profile3})
4747: model = doc.Models.AddFiniteExtrudedProtrusion(1, array47, PlaneSide(plane1, 2, 2), 0.005)
4748: stepName = "helpers.CheckFeature"
4749: CheckFeature(doc, model, volume7, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
4750: stepName = "model.ExtrudedProtrusions.Item"
4751: feature8 = model.ExtrudedProtrusions.Item(1)
4752: stepName = "helpers.FaceAt"
4753: face9 = FaceAt(model, 0.02, 0.0, 0.005, 0, 0, 1)
4754: stepName = "doc.RefPlanes.AddParallelByDistance"
4755: plane10 = doc.RefPlanes.AddParallelByDistance(face9, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
4756: stepName = "doc.ProfileSets.Add"
4757: ps11 = doc.ProfileSets.Add()
4758: stepName = "ps11.Profiles.Add"
4759: profile12 = ps11.Profiles.Add(plane10)
4760: stepName = "profile12.Holes2d.Add"
4761: point13 = profile12.Holes2d.Add(Coordinate(profile12, 0.02, 0.0, 0.005, 0), Coordinate(profile12, 0.02, 0.0, 0.005, 1))
4762: stepName = "profile12.End"
4763: validation14 = profile12.[End](1)
4764: If CInt(validation14) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation14))
4765: stepName = "profile12.Visible"
4766: profile12.Visible = False
4767: stepName = "doc.HoleDataCollection.Add"
4768: holedata15 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.006, 0.0, 0.0, 0.0, 0.0, 0)
4769: stepName = "helpers.BodyVolume"
4770: volume17 = BodyVolume(doc)
4771: stepName = "model.Holes.AddThroughAll"
4772: hole16 = model.Holes.AddThroughAll(profile12, 1, holedata15)
4773: stepName = "helpers.CheckFeature"
4774: CheckFeature(doc, hole16, volume17, "change", "model.Holes.AddThroughAll", False)
4775: stepName = "helpers.BasePlane"
4776: plane18 = BasePlane(doc, "XY")
4777: stepName = "helpers.BodyVolume"
4778: volume20 = BodyVolume(doc)
4779: stepName = "model.Patterns.AddByCircular"
4780: array48 = TypedArray("Hole", New Object() {hole16})
4781: array49 = TypedArray("Double", New Object() {0, 0, 0})
4782: pattern19 = model.Patterns.AddByCircular(1, array48, plane18, 8, 0.7853981633974483, array49, ApiConstant("PatternOffsetTypeConstants", "sePatternFixedOffset"), ApiConstant("PatternCurveAnchorSideConstants", "sePatternCurveLeftSide"), False)
4783: stepName = "helpers.CheckFeature"
4784: CheckFeature(doc, pattern19, volume20, "change", "model.Patterns.AddByCircular", False)
            Case "P09a"
4786: stepName = "helpers.BasePlane"
4787: plane1 = BasePlane(doc, "XY")
4788: stepName = "doc.ProfileSets.Add"
4789: ps2 = doc.ProfileSets.Add()
4790: stepName = "ps2.Profiles.Add"
4791: profile3 = ps2.Profiles.Add(plane1)
4792: stepName = "profile3.Lines2d.AddBy2Points"
4793: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
4794: stepName = "profile3.Lines2d.AddBy2Points"
4795: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
4796: stepName = "profile3.Lines2d.AddBy2Points"
4797: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
4798: stepName = "profile3.Lines2d.AddBy2Points"
4799: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
4800: stepName = "profile3.Relations2d.AddKeypoint"
4801: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
4802: stepName = "profile3.Relations2d.AddKeypoint"
4803: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
4804: stepName = "profile3.Relations2d.AddKeypoint"
4805: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
4806: stepName = "profile3.Relations2d.AddKeypoint"
4807: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
4808: stepName = "profile3.Relations2d.AddFix"
4809: profile3.Relations2d.AddFix(line4)
4810: stepName = "profile3.Relations2d.AddFix"
4811: profile3.Relations2d.AddFix(line6)
4812: stepName = "profile3.Dimensions.Constraint"
4813: profile3.Dimensions.Constraint = False
4814: stepName = "profile3.Dimensions.AddLength"
4815: dimension8 = profile3.Dimensions.AddLength(line4)
4816: stepName = "profile3.Dimensions.AddLength"
4817: dimension9 = profile3.Dimensions.AddLength(line5)
4818: stepName = "profile3.End"
4819: validation10 = profile3.[End](12)
4820: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
4821: stepName = "profile3.Visible"
4822: profile3.Visible = False
4823: stepName = "helpers.BodyVolume"
4824: volume11 = BodyVolume(doc)
4825: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
4826: array50 = TypedArray("Profile", New Object() {profile3})
4827: model = doc.Models.AddFiniteExtrudedProtrusion(1, array50, PlaneSide(plane1, 2, 2), 0.01)
4828: stepName = "helpers.CheckFeature"
4829: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
4830: stepName = "model.ExtrudedProtrusions.Item"
4831: feature12 = model.ExtrudedProtrusions.Item(1)
4832: stepName = "helpers.FaceAt"
4833: face13 = FaceAt(model, 0.0, 0.015, 0.005, 0, 1, 0)
4834: stepName = "doc.RefPlanes.AddParallelByDistance"
4835: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
4836: stepName = "doc.ProfileSets.Add"
4837: ps15 = doc.ProfileSets.Add()
4838: stepName = "ps15.Profiles.Add"
4839: profile16 = ps15.Profiles.Add(plane14)
4840: stepName = "profile16.Lines2d.AddBy2Points"
4841: line17 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, -0.0025, 0.015, 0.0025, 0), Coordinate(profile16, -0.0025, 0.015, 0.0025, 1), Coordinate(profile16, 0.0025, 0.015, 0.0025, 0), Coordinate(profile16, 0.0025, 0.015, 0.0025, 1))
4842: stepName = "profile16.Lines2d.AddBy2Points"
4843: line18 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, 0.0025, 0.015, 0.0025, 0), Coordinate(profile16, 0.0025, 0.015, 0.0025, 1), Coordinate(profile16, 0.0025, 0.015, 0.0075, 0), Coordinate(profile16, 0.0025, 0.015, 0.0075, 1))
4844: stepName = "profile16.Lines2d.AddBy2Points"
4845: line19 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, 0.0025, 0.015, 0.0075, 0), Coordinate(profile16, 0.0025, 0.015, 0.0075, 1), Coordinate(profile16, -0.0025, 0.015, 0.0075, 0), Coordinate(profile16, -0.0025, 0.015, 0.0075, 1))
4846: stepName = "profile16.Lines2d.AddBy2Points"
4847: line20 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, -0.0025, 0.015, 0.0075, 0), Coordinate(profile16, -0.0025, 0.015, 0.0075, 1), Coordinate(profile16, -0.0025, 0.015, 0.0025, 0), Coordinate(profile16, -0.0025, 0.015, 0.0025, 1))
4848: stepName = "profile16.Relations2d.AddKeypoint"
4849: profile16.Relations2d.AddKeypoint(line17, 1, line18, 0)
4850: stepName = "profile16.Relations2d.AddKeypoint"
4851: profile16.Relations2d.AddKeypoint(line18, 1, line19, 0)
4852: stepName = "profile16.Relations2d.AddKeypoint"
4853: profile16.Relations2d.AddKeypoint(line19, 1, line20, 0)
4854: stepName = "profile16.Relations2d.AddKeypoint"
4855: profile16.Relations2d.AddKeypoint(line20, 1, line17, 0)
4856: stepName = "profile16.Relations2d.AddFix"
4857: profile16.Relations2d.AddFix(line17)
4858: stepName = "profile16.Relations2d.AddFix"
4859: profile16.Relations2d.AddFix(line19)
4860: stepName = "profile16.Dimensions.Constraint"
4861: profile16.Dimensions.Constraint = False
4862: stepName = "profile16.Dimensions.AddLength"
4863: dimension21 = profile16.Dimensions.AddLength(line17)
4864: stepName = "profile16.Dimensions.AddLength"
4865: dimension22 = profile16.Dimensions.AddLength(line18)
4866: stepName = "profile16.End"
4867: validation23 = profile16.[End](1)
4868: If CInt(validation23) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation23))
4869: stepName = "profile16.Visible"
4870: profile16.Visible = False
4871: stepName = "helpers.BodyVolume"
4872: volume25 = BodyVolume(doc)
4873: stepName = "model.ExtrudedProtrusions.AddFinite"
4874: feature24 = model.ExtrudedProtrusions.AddFinite(profile16, 1, PlaneSide(plane14, 1, 2), 0.005)
4875: stepName = "helpers.CheckFeature"
4876: CheckFeature(doc, feature24, volume25, "add", "model.ExtrudedProtrusions.AddFinite", False)
4877: stepName = "helpers.BasePlane"
4878: plane26 = BasePlane(doc, "XZ")
4879: stepName = "helpers.BodyVolume"
4880: volume28 = BodyVolume(doc)
4881: stepName = "model.MirrorCopies.Add"
4882: array51 = TypedArray("ExtrudedProtrusion", New Object() {feature24})
4883: mirror27 = model.MirrorCopies.Add(plane26, 1, array51)
4884: stepName = "helpers.CheckFeature"
4885: CheckFeature(doc, mirror27, volume28, "add", "model.MirrorCopies.Add", False)
            Case "P09b"
4887: stepName = "helpers.BasePlane"
4888: plane1 = BasePlane(doc, "XY")
4889: stepName = "doc.ProfileSets.Add"
4890: ps2 = doc.ProfileSets.Add()
4891: stepName = "ps2.Profiles.Add"
4892: profile3 = ps2.Profiles.Add(plane1)
4893: stepName = "profile3.Lines2d.AddBy2Points"
4894: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
4895: stepName = "profile3.Lines2d.AddBy2Points"
4896: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
4897: stepName = "profile3.Lines2d.AddBy2Points"
4898: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
4899: stepName = "profile3.Lines2d.AddBy2Points"
4900: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
4901: stepName = "profile3.Relations2d.AddKeypoint"
4902: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
4903: stepName = "profile3.Relations2d.AddKeypoint"
4904: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
4905: stepName = "profile3.Relations2d.AddKeypoint"
4906: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
4907: stepName = "profile3.Relations2d.AddKeypoint"
4908: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
4909: stepName = "profile3.Relations2d.AddFix"
4910: profile3.Relations2d.AddFix(line4)
4911: stepName = "profile3.Relations2d.AddFix"
4912: profile3.Relations2d.AddFix(line6)
4913: stepName = "profile3.Dimensions.Constraint"
4914: profile3.Dimensions.Constraint = False
4915: stepName = "profile3.Dimensions.AddLength"
4916: dimension8 = profile3.Dimensions.AddLength(line4)
4917: stepName = "profile3.Dimensions.AddLength"
4918: dimension9 = profile3.Dimensions.AddLength(line5)
4919: stepName = "profile3.End"
4920: validation10 = profile3.[End](12)
4921: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
4922: stepName = "profile3.Visible"
4923: profile3.Visible = False
4924: stepName = "helpers.BodyVolume"
4925: volume11 = BodyVolume(doc)
4926: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
4927: array52 = TypedArray("Profile", New Object() {profile3})
4928: model = doc.Models.AddFiniteExtrudedProtrusion(1, array52, PlaneSide(plane1, 2, 2), 0.01)
4929: stepName = "helpers.CheckFeature"
4930: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
4931: stepName = "model.ExtrudedProtrusions.Item"
4932: feature12 = model.ExtrudedProtrusions.Item(1)
4933: stepName = "helpers.FaceAt"
4934: face13 = FaceAt(model, 0.0, 0.015, 0.005, 0, 1, 0)
4935: stepName = "doc.RefPlanes.AddParallelByDistance"
4936: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
4937: stepName = "doc.ProfileSets.Add"
4938: ps15 = doc.ProfileSets.Add()
4939: stepName = "ps15.Profiles.Add"
4940: profile16 = ps15.Profiles.Add(plane14)
4941: stepName = "profile16.Lines2d.AddBy2Points"
4942: line17 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, -0.003, 0.015, 0.0025, 0), Coordinate(profile16, -0.003, 0.015, 0.0025, 1), Coordinate(profile16, 0.003, 0.015, 0.0025, 0), Coordinate(profile16, 0.003, 0.015, 0.0025, 1))
4943: stepName = "profile16.Lines2d.AddBy2Points"
4944: line18 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, 0.003, 0.015, 0.0025, 0), Coordinate(profile16, 0.003, 0.015, 0.0025, 1), Coordinate(profile16, 0.003, 0.015, 0.0075, 0), Coordinate(profile16, 0.003, 0.015, 0.0075, 1))
4945: stepName = "profile16.Lines2d.AddBy2Points"
4946: line19 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, 0.003, 0.015, 0.0075, 0), Coordinate(profile16, 0.003, 0.015, 0.0075, 1), Coordinate(profile16, -0.003, 0.015, 0.0075, 0), Coordinate(profile16, -0.003, 0.015, 0.0075, 1))
4947: stepName = "profile16.Lines2d.AddBy2Points"
4948: line20 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, -0.003, 0.015, 0.0075, 0), Coordinate(profile16, -0.003, 0.015, 0.0075, 1), Coordinate(profile16, -0.003, 0.015, 0.0025, 0), Coordinate(profile16, -0.003, 0.015, 0.0025, 1))
4949: stepName = "profile16.Relations2d.AddKeypoint"
4950: profile16.Relations2d.AddKeypoint(line17, 1, line18, 0)
4951: stepName = "profile16.Relations2d.AddKeypoint"
4952: profile16.Relations2d.AddKeypoint(line18, 1, line19, 0)
4953: stepName = "profile16.Relations2d.AddKeypoint"
4954: profile16.Relations2d.AddKeypoint(line19, 1, line20, 0)
4955: stepName = "profile16.Relations2d.AddKeypoint"
4956: profile16.Relations2d.AddKeypoint(line20, 1, line17, 0)
4957: stepName = "profile16.Relations2d.AddFix"
4958: profile16.Relations2d.AddFix(line17)
4959: stepName = "profile16.Relations2d.AddFix"
4960: profile16.Relations2d.AddFix(line19)
4961: stepName = "profile16.Dimensions.Constraint"
4962: profile16.Dimensions.Constraint = False
4963: stepName = "profile16.Dimensions.AddLength"
4964: dimension21 = profile16.Dimensions.AddLength(line17)
4965: stepName = "profile16.Dimensions.AddLength"
4966: dimension22 = profile16.Dimensions.AddLength(line18)
4967: stepName = "profile16.End"
4968: validation23 = profile16.[End](1)
4969: If CInt(validation23) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation23))
4970: stepName = "profile16.Visible"
4971: profile16.Visible = False
4972: stepName = "helpers.BodyVolume"
4973: volume25 = BodyVolume(doc)
4974: stepName = "model.ExtrudedProtrusions.AddFinite"
4975: feature24 = model.ExtrudedProtrusions.AddFinite(profile16, 1, PlaneSide(plane14, 1, 2), 0.005)
4976: stepName = "helpers.CheckFeature"
4977: CheckFeature(doc, feature24, volume25, "add", "model.ExtrudedProtrusions.AddFinite", False)
4978: stepName = "helpers.BasePlane"
4979: plane26 = BasePlane(doc, "XZ")
4980: stepName = "helpers.BodyVolume"
4981: volume28 = BodyVolume(doc)
4982: stepName = "model.MirrorCopies.Add"
4983: array53 = TypedArray("ExtrudedProtrusion", New Object() {feature24})
4984: mirror27 = model.MirrorCopies.Add(plane26, 1, array53)
4985: stepName = "helpers.CheckFeature"
4986: CheckFeature(doc, mirror27, volume28, "add", "model.MirrorCopies.Add", False)
            Case "P10a"
4988: stepName = "helpers.BasePlane"
4989: plane1 = BasePlane(doc, "XY")
4990: stepName = "doc.ProfileSets.Add"
4991: ps2 = doc.ProfileSets.Add()
4992: stepName = "ps2.Profiles.Add"
4993: profile3 = ps2.Profiles.Add(plane1)
4994: stepName = "profile3.Lines2d.AddBy2Points"
4995: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1))
4996: stepName = "profile3.Dimensions.Constraint"
4997: profile3.Dimensions.Constraint = False
4998: stepName = "profile3.Dimensions.AddLength"
4999: dimension5 = profile3.Dimensions.AddLength(line4)
5000: stepName = "profile3.Arcs2d.AddByCenterStartEnd"
5001: arc6 = profile3.Arcs2d.AddByCenterStartEnd(Coordinate(profile3, 0.03, 0.01, 0.0, 0), Coordinate(profile3, 0.03, 0.01, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1), Coordinate(profile3, 0.04, 0.01, 0.0, 0), Coordinate(profile3, 0.04, 0.01, 0.0, 1))
5002: stepName = "profile3.Dimensions.Constraint"
5003: profile3.Dimensions.Constraint = False
5004: stepName = "profile3.Dimensions.AddCircularDiameter"
5005: dimension7 = profile3.Dimensions.AddCircularDiameter(arc6)
5006: stepName = "profile3.Lines2d.AddBy2Points"
5007: line8 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.04, 0.01, 0.0, 0), Coordinate(profile3, 0.04, 0.01, 0.0, 1), Coordinate(profile3, 0.04, 0.03, 0.0, 0), Coordinate(profile3, 0.04, 0.03, 0.0, 1))
5008: stepName = "profile3.Dimensions.Constraint"
5009: profile3.Dimensions.Constraint = False
5010: stepName = "profile3.Dimensions.AddLength"
5011: dimension9 = profile3.Dimensions.AddLength(line8)
5012: stepName = "profile3.Relations2d.AddKeypoint"
5013: profile3.Relations2d.AddKeypoint(line4, 1, arc6, 1)
5014: stepName = "profile3.Relations2d.AddKeypoint"
5015: profile3.Relations2d.AddKeypoint(arc6, 2, line8, 0)
5016: stepName = "profile3.Relations2d.AddFix"
5017: profile3.Relations2d.AddFix(line4)
5018: stepName = "profile3.End"
5019: validation10 = profile3.[End](12)
5020: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
5021: stepName = "profile3.Visible"
5022: profile3.Visible = False
5023: stepName = "helpers.BasePlane"
5024: plane11 = BasePlane(doc, "YZ")
5025: stepName = "doc.ProfileSets.Add"
5026: ps12 = doc.ProfileSets.Add()
5027: stepName = "ps12.Profiles.Add"
5028: profile13 = ps12.Profiles.Add(plane11)
5029: stepName = "profile13.Circles2d.AddByCenterRadius"
5030: circle14 = profile13.Circles2d.AddByCenterRadius(Coordinate(profile13, 0.0, 0.0, 0.0, 0), Coordinate(profile13, 0.0, 0.0, 0.0, 1), 0.002)
5031: stepName = "profile13.Relations2d.AddFix"
5032: profile13.Relations2d.AddFix(circle14)
5033: stepName = "profile13.Dimensions.Constraint"
5034: profile13.Dimensions.Constraint = False
5035: stepName = "profile13.Dimensions.AddCircularDiameter"
5036: dimension15 = profile13.Dimensions.AddCircularDiameter(circle14)
5037: stepName = "profile13.End"
5038: validation16 = profile13.[End](1)
5039: If CInt(validation16) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation16))
5040: stepName = "profile13.Visible"
5041: profile13.Visible = False
5042: stepName = "helpers.BodyVolume"
5043: volume17 = BodyVolume(doc)
5044: stepName = "doc.Models.AddSweptProtrusion"
5045: array54 = TypedArray("Profile", New Object() {profile3})
5046: array55 = TypedArray("Int32", New Object() {ApiConstant("FeaturePropertyConstants", "igProfileBasedCrossSection")})
5047: array56 = TypedArray("Profile", New Object() {profile13})
5048: array57 = TypedArray("Int32", New Object() {ApiConstant("FeaturePropertyConstants", "igProfileBasedCrossSection")})
5049: array58 = TypedArray("Object", New Object() {TypedArray("Double", New Object() {0, 0})})
5050: model = TrySectionShapes(doc.Models, "AddSweptProtrusion", New Object() {1, array54, array55, 1, array56, array57, array58, Nothing, ApiConstant("FeaturePropertyConstants", "igLeft"), ApiConstant("FeaturePropertyConstants", "igNone"), 0, Nothing, ApiConstant("FeaturePropertyConstants", "igNone"), 0, Nothing})
5051: stepName = "helpers.CheckFeature"
5052: CheckFeature(doc, model, volume17, "add", "doc.Models.AddSweptProtrusion", True)
5053: stepName = "model.SweptProtrusions.Item"
5054: feature18 = model.SweptProtrusions.Item(1)
            Case "P10b"
5056: stepName = "helpers.BasePlane"
5057: plane1 = BasePlane(doc, "XY")
5058: stepName = "doc.ProfileSets.Add"
5059: ps2 = doc.ProfileSets.Add()
5060: stepName = "ps2.Profiles.Add"
5061: profile3 = ps2.Profiles.Add(plane1)
5062: stepName = "profile3.Lines2d.AddBy2Points"
5063: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1))
5064: stepName = "profile3.Dimensions.Constraint"
5065: profile3.Dimensions.Constraint = False
5066: stepName = "profile3.Dimensions.AddLength"
5067: dimension5 = profile3.Dimensions.AddLength(line4)
5068: stepName = "profile3.Arcs2d.AddByCenterStartEnd"
5069: arc6 = profile3.Arcs2d.AddByCenterStartEnd(Coordinate(profile3, 0.03, 0.01, 0.0, 0), Coordinate(profile3, 0.03, 0.01, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1), Coordinate(profile3, 0.04, 0.01, 0.0, 0), Coordinate(profile3, 0.04, 0.01, 0.0, 1))
5070: stepName = "profile3.Dimensions.Constraint"
5071: profile3.Dimensions.Constraint = False
5072: stepName = "profile3.Dimensions.AddCircularDiameter"
5073: dimension7 = profile3.Dimensions.AddCircularDiameter(arc6)
5074: stepName = "profile3.Lines2d.AddBy2Points"
5075: line8 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.04, 0.01, 0.0, 0), Coordinate(profile3, 0.04, 0.01, 0.0, 1), Coordinate(profile3, 0.04, 0.03, 0.0, 0), Coordinate(profile3, 0.04, 0.03, 0.0, 1))
5076: stepName = "profile3.Dimensions.Constraint"
5077: profile3.Dimensions.Constraint = False
5078: stepName = "profile3.Dimensions.AddLength"
5079: dimension9 = profile3.Dimensions.AddLength(line8)
5080: stepName = "profile3.Relations2d.AddKeypoint"
5081: profile3.Relations2d.AddKeypoint(line4, 1, arc6, 1)
5082: stepName = "profile3.Relations2d.AddKeypoint"
5083: profile3.Relations2d.AddKeypoint(arc6, 2, line8, 0)
5084: stepName = "profile3.Relations2d.AddFix"
5085: profile3.Relations2d.AddFix(line4)
5086: stepName = "profile3.End"
5087: validation10 = profile3.[End](12)
5088: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
5089: stepName = "profile3.Visible"
5090: profile3.Visible = False
5091: stepName = "helpers.BasePlane"
5092: plane11 = BasePlane(doc, "YZ")
5093: stepName = "doc.ProfileSets.Add"
5094: ps12 = doc.ProfileSets.Add()
5095: stepName = "ps12.Profiles.Add"
5096: profile13 = ps12.Profiles.Add(plane11)
5097: stepName = "profile13.Circles2d.AddByCenterRadius"
5098: circle14 = profile13.Circles2d.AddByCenterRadius(Coordinate(profile13, 0.0, 0.0, 0.0, 0), Coordinate(profile13, 0.0, 0.0, 0.0, 1), 0.0025)
5099: stepName = "profile13.Relations2d.AddFix"
5100: profile13.Relations2d.AddFix(circle14)
5101: stepName = "profile13.Dimensions.Constraint"
5102: profile13.Dimensions.Constraint = False
5103: stepName = "profile13.Dimensions.AddCircularDiameter"
5104: dimension15 = profile13.Dimensions.AddCircularDiameter(circle14)
5105: stepName = "profile13.End"
5106: validation16 = profile13.[End](1)
5107: If CInt(validation16) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation16))
5108: stepName = "profile13.Visible"
5109: profile13.Visible = False
5110: stepName = "helpers.BodyVolume"
5111: volume17 = BodyVolume(doc)
5112: stepName = "doc.Models.AddSweptProtrusion"
5113: array59 = TypedArray("Profile", New Object() {profile3})
5114: array60 = TypedArray("Int32", New Object() {ApiConstant("FeaturePropertyConstants", "igProfileBasedCrossSection")})
5115: array61 = TypedArray("Profile", New Object() {profile13})
5116: array62 = TypedArray("Int32", New Object() {ApiConstant("FeaturePropertyConstants", "igProfileBasedCrossSection")})
5117: array63 = TypedArray("Object", New Object() {TypedArray("Double", New Object() {0, 0})})
5118: model = TrySectionShapes(doc.Models, "AddSweptProtrusion", New Object() {1, array59, array60, 1, array61, array62, array63, Nothing, ApiConstant("FeaturePropertyConstants", "igLeft"), ApiConstant("FeaturePropertyConstants", "igNone"), 0, Nothing, ApiConstant("FeaturePropertyConstants", "igNone"), 0, Nothing})
5119: stepName = "helpers.CheckFeature"
5120: CheckFeature(doc, model, volume17, "add", "doc.Models.AddSweptProtrusion", True)
5121: stepName = "model.SweptProtrusions.Item"
5122: feature18 = model.SweptProtrusions.Item(1)
            Case "P11a"
5124: stepName = "helpers.BasePlane"
5125: plane1 = BasePlane(doc, "XY")
5126: stepName = "doc.ProfileSets.Add"
5127: ps2 = doc.ProfileSets.Add()
5128: stepName = "ps2.Profiles.Add"
5129: profile3 = ps2.Profiles.Add(plane1)
5130: stepName = "profile3.Lines2d.AddBy2Points"
5131: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.01, 0.0, 0), Coordinate(profile3, -0.01, -0.01, 0.0, 1), Coordinate(profile3, 0.01, -0.01, 0.0, 0), Coordinate(profile3, 0.01, -0.01, 0.0, 1))
5132: stepName = "profile3.Lines2d.AddBy2Points"
5133: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.01, 0.0, 0), Coordinate(profile3, 0.01, -0.01, 0.0, 1), Coordinate(profile3, 0.01, 0.01, 0.0, 0), Coordinate(profile3, 0.01, 0.01, 0.0, 1))
5134: stepName = "profile3.Lines2d.AddBy2Points"
5135: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.01, 0.0, 0), Coordinate(profile3, 0.01, 0.01, 0.0, 1), Coordinate(profile3, -0.01, 0.01, 0.0, 0), Coordinate(profile3, -0.01, 0.01, 0.0, 1))
5136: stepName = "profile3.Lines2d.AddBy2Points"
5137: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.01, 0.0, 0), Coordinate(profile3, -0.01, 0.01, 0.0, 1), Coordinate(profile3, -0.01, -0.01, 0.0, 0), Coordinate(profile3, -0.01, -0.01, 0.0, 1))
5138: stepName = "profile3.Relations2d.AddKeypoint"
5139: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
5140: stepName = "profile3.Relations2d.AddKeypoint"
5141: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
5142: stepName = "profile3.Relations2d.AddKeypoint"
5143: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
5144: stepName = "profile3.Relations2d.AddKeypoint"
5145: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
5146: stepName = "profile3.Relations2d.AddFix"
5147: profile3.Relations2d.AddFix(line4)
5148: stepName = "profile3.Relations2d.AddFix"
5149: profile3.Relations2d.AddFix(line6)
5150: stepName = "profile3.Dimensions.Constraint"
5151: profile3.Dimensions.Constraint = False
5152: stepName = "profile3.Dimensions.AddLength"
5153: dimension8 = profile3.Dimensions.AddLength(line4)
5154: stepName = "profile3.Dimensions.AddLength"
5155: dimension9 = profile3.Dimensions.AddLength(line5)
5156: stepName = "profile3.End"
5157: validation10 = profile3.[End](1)
5158: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
5159: stepName = "profile3.Visible"
5160: profile3.Visible = False
5161: stepName = "helpers.BasePlane"
5162: plane11 = BasePlane(doc, "XY")
5163: stepName = "doc.RefPlanes.AddParallelByDistance"
5164: plane12 = doc.RefPlanes.AddParallelByDistance(plane11, 0.03, PlaneSide(plane11, 2, 2))
5165: stepName = "doc.ProfileSets.Add"
5166: ps13 = doc.ProfileSets.Add()
5167: stepName = "ps13.Profiles.Add"
5168: profile14 = ps13.Profiles.Add(plane12)
5169: stepName = "profile14.Circles2d.AddByCenterRadius"
5170: circle15 = profile14.Circles2d.AddByCenterRadius(Coordinate(profile14, 0.0, 0.0, 0.03, 0), Coordinate(profile14, 0.0, 0.0, 0.03, 1), 0.005)
5171: stepName = "profile14.Relations2d.AddFix"
5172: profile14.Relations2d.AddFix(circle15)
5173: stepName = "profile14.Dimensions.Constraint"
5174: profile14.Dimensions.Constraint = False
5175: stepName = "profile14.Dimensions.AddCircularDiameter"
5176: dimension16 = profile14.Dimensions.AddCircularDiameter(circle15)
5177: stepName = "profile14.End"
5178: validation17 = profile14.[End](1)
5179: If CInt(validation17) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation17))
5180: stepName = "profile14.Visible"
5181: profile14.Visible = False
5182: stepName = "helpers.ValidateLoftSections"
5183: array64 = TypedArray("Profile", New Object() {profile3, profile14})
5184: array65 = TypedArray("Object", New Object() {plane1, plane12})
5185: ValidateLoftSections(array64, array65)
5186: stepName = "helpers.BodyVolume"
5187: volume18 = BodyVolume(doc)
5188: stepName = "doc.Models.AddLoftedProtrusion"
5189: array66 = TypedArray("Profile", New Object() {profile3, profile14})
5190: array67 = TypedArray("Int32", New Object() {ApiConstant("FeaturePropertyConstants", "igProfileBasedCrossSection"), ApiConstant("FeaturePropertyConstants", "igProfileBasedCrossSection")})
5191: array68 = TypedArray("Object", New Object() {TypedArray("Double", New Object() {Coordinate(profile3, -0.01, -0.01, 0.0, 0), Coordinate(profile3, -0.01, -0.01, 0.0, 1)}), TypedArray("Double", New Object() {0, 0})})
5192: model = TrySectionShapes(doc.Models, "AddLoftedProtrusion", New Object() {2, array66, array67, array68, Nothing, ApiConstant("FeaturePropertyConstants", "igLeft"), ApiConstant("FeaturePropertyConstants", "igNone"), 0, Nothing, ApiConstant("FeaturePropertyConstants", "igNone"), 0, Nothing, ApiConstant("FeaturePropertyConstants", "igNone"), 0, ApiConstant("FeaturePropertyConstants", "igNone"), 0})
5193: stepName = "helpers.CheckFeature"
5194: CheckFeature(doc, model, volume18, "add", "doc.Models.AddLoftedProtrusion", True)
5195: stepName = "model.LoftedProtrusions.Item"
5196: feature19 = model.LoftedProtrusions.Item(1)
            Case "P11b"
5198: stepName = "helpers.BasePlane"
5199: plane1 = BasePlane(doc, "XY")
5200: stepName = "doc.ProfileSets.Add"
5201: ps2 = doc.ProfileSets.Add()
5202: stepName = "ps2.Profiles.Add"
5203: profile3 = ps2.Profiles.Add(plane1)
5204: stepName = "profile3.Lines2d.AddBy2Points"
5205: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.01, 0.0, 0), Coordinate(profile3, -0.01, -0.01, 0.0, 1), Coordinate(profile3, 0.01, -0.01, 0.0, 0), Coordinate(profile3, 0.01, -0.01, 0.0, 1))
5206: stepName = "profile3.Lines2d.AddBy2Points"
5207: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.01, 0.0, 0), Coordinate(profile3, 0.01, -0.01, 0.0, 1), Coordinate(profile3, 0.01, 0.01, 0.0, 0), Coordinate(profile3, 0.01, 0.01, 0.0, 1))
5208: stepName = "profile3.Lines2d.AddBy2Points"
5209: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.01, 0.0, 0), Coordinate(profile3, 0.01, 0.01, 0.0, 1), Coordinate(profile3, -0.01, 0.01, 0.0, 0), Coordinate(profile3, -0.01, 0.01, 0.0, 1))
5210: stepName = "profile3.Lines2d.AddBy2Points"
5211: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.01, 0.0, 0), Coordinate(profile3, -0.01, 0.01, 0.0, 1), Coordinate(profile3, -0.01, -0.01, 0.0, 0), Coordinate(profile3, -0.01, -0.01, 0.0, 1))
5212: stepName = "profile3.Relations2d.AddKeypoint"
5213: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
5214: stepName = "profile3.Relations2d.AddKeypoint"
5215: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
5216: stepName = "profile3.Relations2d.AddKeypoint"
5217: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
5218: stepName = "profile3.Relations2d.AddKeypoint"
5219: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
5220: stepName = "profile3.Relations2d.AddFix"
5221: profile3.Relations2d.AddFix(line4)
5222: stepName = "profile3.Relations2d.AddFix"
5223: profile3.Relations2d.AddFix(line6)
5224: stepName = "profile3.Dimensions.Constraint"
5225: profile3.Dimensions.Constraint = False
5226: stepName = "profile3.Dimensions.AddLength"
5227: dimension8 = profile3.Dimensions.AddLength(line4)
5228: stepName = "profile3.Dimensions.AddLength"
5229: dimension9 = profile3.Dimensions.AddLength(line5)
5230: stepName = "profile3.End"
5231: validation10 = profile3.[End](1)
5232: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
5233: stepName = "profile3.Visible"
5234: profile3.Visible = False
5235: stepName = "helpers.BasePlane"
5236: plane11 = BasePlane(doc, "XY")
5237: stepName = "doc.RefPlanes.AddParallelByDistance"
5238: plane12 = doc.RefPlanes.AddParallelByDistance(plane11, 0.04, PlaneSide(plane11, 2, 2))
5239: stepName = "doc.ProfileSets.Add"
5240: ps13 = doc.ProfileSets.Add()
5241: stepName = "ps13.Profiles.Add"
5242: profile14 = ps13.Profiles.Add(plane12)
5243: stepName = "profile14.Circles2d.AddByCenterRadius"
5244: circle15 = profile14.Circles2d.AddByCenterRadius(Coordinate(profile14, 0.0, 0.0, 0.04, 0), Coordinate(profile14, 0.0, 0.0, 0.04, 1), 0.005)
5245: stepName = "profile14.Relations2d.AddFix"
5246: profile14.Relations2d.AddFix(circle15)
5247: stepName = "profile14.Dimensions.Constraint"
5248: profile14.Dimensions.Constraint = False
5249: stepName = "profile14.Dimensions.AddCircularDiameter"
5250: dimension16 = profile14.Dimensions.AddCircularDiameter(circle15)
5251: stepName = "profile14.End"
5252: validation17 = profile14.[End](1)
5253: If CInt(validation17) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation17))
5254: stepName = "profile14.Visible"
5255: profile14.Visible = False
5256: stepName = "helpers.ValidateLoftSections"
5257: array69 = TypedArray("Profile", New Object() {profile3, profile14})
5258: array70 = TypedArray("Object", New Object() {plane1, plane12})
5259: ValidateLoftSections(array69, array70)
5260: stepName = "helpers.BodyVolume"
5261: volume18 = BodyVolume(doc)
5262: stepName = "doc.Models.AddLoftedProtrusion"
5263: array71 = TypedArray("Profile", New Object() {profile3, profile14})
5264: array72 = TypedArray("Int32", New Object() {ApiConstant("FeaturePropertyConstants", "igProfileBasedCrossSection"), ApiConstant("FeaturePropertyConstants", "igProfileBasedCrossSection")})
5265: array73 = TypedArray("Object", New Object() {TypedArray("Double", New Object() {Coordinate(profile3, -0.01, -0.01, 0.0, 0), Coordinate(profile3, -0.01, -0.01, 0.0, 1)}), TypedArray("Double", New Object() {0, 0})})
5266: model = TrySectionShapes(doc.Models, "AddLoftedProtrusion", New Object() {2, array71, array72, array73, Nothing, ApiConstant("FeaturePropertyConstants", "igLeft"), ApiConstant("FeaturePropertyConstants", "igNone"), 0, Nothing, ApiConstant("FeaturePropertyConstants", "igNone"), 0, Nothing, ApiConstant("FeaturePropertyConstants", "igNone"), 0, ApiConstant("FeaturePropertyConstants", "igNone"), 0})
5267: stepName = "helpers.CheckFeature"
5268: CheckFeature(doc, model, volume18, "add", "doc.Models.AddLoftedProtrusion", True)
5269: stepName = "model.LoftedProtrusions.Item"
5270: feature19 = model.LoftedProtrusions.Item(1)
            Case "P12a"
5272: stepName = "helpers.ParametricPlate"
5273: model = ParametricPlate(doc, "plate_w", 20, 30, 10, "plate_w/2")
5274: stepName = "helpers.CheckFeature"
5275: CheckFeature(doc, model, 0.0, "add", "parametric plate", True)
            Case "P12b"
5277: stepName = "helpers.ParametricPlate"
5278: model = ParametricPlate(doc, "plate_w", 25, 30, 12.5, "plate_w/2")
5279: stepName = "helpers.CheckFeature"
5280: CheckFeature(doc, model, 0.0, "add", "parametric plate", True)
            Case "P13a"
5282: stepName = "helpers.BasePlane"
5283: plane1 = BasePlane(doc, "XY")
5284: stepName = "doc.RefPlanes.AddParallelByDistance"
5285: plane2 = doc.RefPlanes.AddParallelByDistance(plane1, 0.015, PlaneSide(plane1, 2, 2))
5286: stepName = "doc.ProfileSets.Add"
5287: ps3 = doc.ProfileSets.Add()
5288: stepName = "ps3.Profiles.Add"
5289: profile4 = ps3.Profiles.Add(plane2)
5290: stepName = "profile4.Circles2d.AddByCenterRadius"
5291: circle5 = profile4.Circles2d.AddByCenterRadius(Coordinate(profile4, 0.0, 0.0, 0.015, 0), Coordinate(profile4, 0.0, 0.0, 0.015, 1), 0.005)
5292: stepName = "profile4.Relations2d.AddFix"
5293: profile4.Relations2d.AddFix(circle5)
5294: stepName = "profile4.Dimensions.Constraint"
5295: profile4.Dimensions.Constraint = False
5296: stepName = "profile4.Dimensions.AddCircularDiameter"
5297: dimension6 = profile4.Dimensions.AddCircularDiameter(circle5)
5298: stepName = "profile4.End"
5299: validation7 = profile4.[End](12)
5300: If CInt(validation7) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation7))
5301: stepName = "profile4.Visible"
5302: profile4.Visible = False
5303: stepName = "helpers.BodyVolume"
5304: volume8 = BodyVolume(doc)
5305: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
5306: array74 = TypedArray("Profile", New Object() {profile4})
5307: model = doc.Models.AddFiniteExtrudedProtrusion(1, array74, PlaneSide(plane2, 2, 2), 0.005)
5308: stepName = "helpers.CheckFeature"
5309: CheckFeature(doc, model, volume8, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
5310: stepName = "model.ExtrudedProtrusions.Item"
5311: feature9 = model.ExtrudedProtrusions.Item(1)
            Case "P13b"
5313: stepName = "helpers.BasePlane"
5314: plane1 = BasePlane(doc, "XY")
5315: stepName = "doc.RefPlanes.AddParallelByDistance"
5316: plane2 = doc.RefPlanes.AddParallelByDistance(plane1, 0.02, PlaneSide(plane1, 2, 2))
5317: stepName = "doc.ProfileSets.Add"
5318: ps3 = doc.ProfileSets.Add()
5319: stepName = "ps3.Profiles.Add"
5320: profile4 = ps3.Profiles.Add(plane2)
5321: stepName = "profile4.Circles2d.AddByCenterRadius"
5322: circle5 = profile4.Circles2d.AddByCenterRadius(Coordinate(profile4, 0.0, 0.0, 0.02, 0), Coordinate(profile4, 0.0, 0.0, 0.02, 1), 0.005)
5323: stepName = "profile4.Relations2d.AddFix"
5324: profile4.Relations2d.AddFix(circle5)
5325: stepName = "profile4.Dimensions.Constraint"
5326: profile4.Dimensions.Constraint = False
5327: stepName = "profile4.Dimensions.AddCircularDiameter"
5328: dimension6 = profile4.Dimensions.AddCircularDiameter(circle5)
5329: stepName = "profile4.End"
5330: validation7 = profile4.[End](12)
5331: If CInt(validation7) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation7))
5332: stepName = "profile4.Visible"
5333: profile4.Visible = False
5334: stepName = "helpers.BodyVolume"
5335: volume8 = BodyVolume(doc)
5336: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
5337: array75 = TypedArray("Profile", New Object() {profile4})
5338: model = doc.Models.AddFiniteExtrudedProtrusion(1, array75, PlaneSide(plane2, 2, 2), 0.005)
5339: stepName = "helpers.CheckFeature"
5340: CheckFeature(doc, model, volume8, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
5341: stepName = "model.ExtrudedProtrusions.Item"
5342: feature9 = model.ExtrudedProtrusions.Item(1)
            Case "P14a"
5344: stepName = "helpers.Path3D"
5345: array76 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 0.02, 0.0, 0.0, 0.02, 0.02, 0.01})
5346: path1 = Path3D(doc, array76)
5347: stepName = "helpers.BasePlane"
5348: plane2 = BasePlane(doc, "YZ")
5349: stepName = "doc.ProfileSets.Add"
5350: ps3 = doc.ProfileSets.Add()
5351: stepName = "ps3.Profiles.Add"
5352: profile4 = ps3.Profiles.Add(plane2)
5353: stepName = "profile4.Circles2d.AddByCenterRadius"
5354: circle5 = profile4.Circles2d.AddByCenterRadius(Coordinate(profile4, 0.0, 0.0, 0.0, 0), Coordinate(profile4, 0.0, 0.0, 0.0, 1), 0.0015)
5355: stepName = "profile4.Relations2d.AddFix"
5356: profile4.Relations2d.AddFix(circle5)
5357: stepName = "profile4.Dimensions.Constraint"
5358: profile4.Dimensions.Constraint = False
5359: stepName = "profile4.Dimensions.AddCircularDiameter"
5360: dimension6 = profile4.Dimensions.AddCircularDiameter(circle5)
5361: stepName = "profile4.End"
5362: validation7 = profile4.[End](1)
5363: If CInt(validation7) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation7))
5364: stepName = "profile4.Visible"
5365: profile4.Visible = False
5366: stepName = "helpers.BodyVolume"
5367: volume8 = BodyVolume(doc)
5368: stepName = "helpers.Sweep3D"
5369: model = Sweep3D(doc, path1, profile4)
5370: stepName = "helpers.CheckFeature"
5371: CheckFeature(doc, model, volume8, "add", "doc.Models.AddSweptProtrusion", True)
5372: stepName = "model.SweptProtrusions.Item"
5373: feature9 = model.SweptProtrusions.Item(1)
            Case "P14b"
5375: stepName = "helpers.Path3D"
5376: array77 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 0.02, 0.0, 0.0, 0.02, 0.02, 0.015})
5377: path1 = Path3D(doc, array77)
5378: stepName = "helpers.BasePlane"
5379: plane2 = BasePlane(doc, "YZ")
5380: stepName = "doc.ProfileSets.Add"
5381: ps3 = doc.ProfileSets.Add()
5382: stepName = "ps3.Profiles.Add"
5383: profile4 = ps3.Profiles.Add(plane2)
5384: stepName = "profile4.Circles2d.AddByCenterRadius"
5385: circle5 = profile4.Circles2d.AddByCenterRadius(Coordinate(profile4, 0.0, 0.0, 0.0, 0), Coordinate(profile4, 0.0, 0.0, 0.0, 1), 0.0015)
5386: stepName = "profile4.Relations2d.AddFix"
5387: profile4.Relations2d.AddFix(circle5)
5388: stepName = "profile4.Dimensions.Constraint"
5389: profile4.Dimensions.Constraint = False
5390: stepName = "profile4.Dimensions.AddCircularDiameter"
5391: dimension6 = profile4.Dimensions.AddCircularDiameter(circle5)
5392: stepName = "profile4.End"
5393: validation7 = profile4.[End](1)
5394: If CInt(validation7) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation7))
5395: stepName = "profile4.Visible"
5396: profile4.Visible = False
5397: stepName = "helpers.BodyVolume"
5398: volume8 = BodyVolume(doc)
5399: stepName = "helpers.Sweep3D"
5400: model = Sweep3D(doc, path1, profile4)
5401: stepName = "helpers.CheckFeature"
5402: CheckFeature(doc, model, volume8, "add", "doc.Models.AddSweptProtrusion", True)
5403: stepName = "model.SweptProtrusions.Item"
5404: feature9 = model.SweptProtrusions.Item(1)
            Case "P15a"
5406: stepName = "helpers.BasePlane"
5407: plane1 = BasePlane(doc, "XY")
5408: stepName = "doc.ProfileSets.Add"
5409: ps2 = doc.ProfileSets.Add()
5410: stepName = "ps2.Profiles.Add"
5411: profile3 = ps2.Profiles.Add(plane1)
5412: stepName = "profile3.Lines2d.AddBy2Points"
5413: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
5414: stepName = "profile3.Lines2d.AddBy2Points"
5415: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
5416: stepName = "profile3.Lines2d.AddBy2Points"
5417: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
5418: stepName = "profile3.Lines2d.AddBy2Points"
5419: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
5420: stepName = "profile3.Relations2d.AddKeypoint"
5421: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
5422: stepName = "profile3.Relations2d.AddKeypoint"
5423: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
5424: stepName = "profile3.Relations2d.AddKeypoint"
5425: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
5426: stepName = "profile3.Relations2d.AddKeypoint"
5427: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
5428: stepName = "profile3.Relations2d.AddFix"
5429: profile3.Relations2d.AddFix(line4)
5430: stepName = "profile3.Relations2d.AddFix"
5431: profile3.Relations2d.AddFix(line6)
5432: stepName = "profile3.Dimensions.Constraint"
5433: profile3.Dimensions.Constraint = False
5434: stepName = "profile3.Dimensions.AddLength"
5435: dimension8 = profile3.Dimensions.AddLength(line4)
5436: stepName = "profile3.Dimensions.AddLength"
5437: dimension9 = profile3.Dimensions.AddLength(line5)
5438: stepName = "profile3.End"
5439: validation10 = profile3.[End](12)
5440: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
5441: stepName = "profile3.Visible"
5442: profile3.Visible = False
5443: stepName = "helpers.BodyVolume"
5444: volume11 = BodyVolume(doc)
5445: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
5446: array78 = TypedArray("Profile", New Object() {profile3})
5447: model = doc.Models.AddFiniteExtrudedProtrusion(1, array78, PlaneSide(plane1, 2, 2), 0.01)
5448: stepName = "helpers.CheckFeature"
5449: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
5450: stepName = "model.ExtrudedProtrusions.Item"
5451: feature12 = model.ExtrudedProtrusions.Item(1)
5452: stepName = "helpers.ApplyAppearance"
5453: ApplyAppearance(doc, model, "red", "model")
            Case "P15b"
5455: stepName = "helpers.BasePlane"
5456: plane1 = BasePlane(doc, "XY")
5457: stepName = "doc.ProfileSets.Add"
5458: ps2 = doc.ProfileSets.Add()
5459: stepName = "ps2.Profiles.Add"
5460: profile3 = ps2.Profiles.Add(plane1)
5461: stepName = "profile3.Lines2d.AddBy2Points"
5462: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
5463: stepName = "profile3.Lines2d.AddBy2Points"
5464: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
5465: stepName = "profile3.Lines2d.AddBy2Points"
5466: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
5467: stepName = "profile3.Lines2d.AddBy2Points"
5468: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
5469: stepName = "profile3.Relations2d.AddKeypoint"
5470: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
5471: stepName = "profile3.Relations2d.AddKeypoint"
5472: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
5473: stepName = "profile3.Relations2d.AddKeypoint"
5474: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
5475: stepName = "profile3.Relations2d.AddKeypoint"
5476: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
5477: stepName = "profile3.Relations2d.AddFix"
5478: profile3.Relations2d.AddFix(line4)
5479: stepName = "profile3.Relations2d.AddFix"
5480: profile3.Relations2d.AddFix(line6)
5481: stepName = "profile3.Dimensions.Constraint"
5482: profile3.Dimensions.Constraint = False
5483: stepName = "profile3.Dimensions.AddLength"
5484: dimension8 = profile3.Dimensions.AddLength(line4)
5485: stepName = "profile3.Dimensions.AddLength"
5486: dimension9 = profile3.Dimensions.AddLength(line5)
5487: stepName = "profile3.End"
5488: validation10 = profile3.[End](12)
5489: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
5490: stepName = "profile3.Visible"
5491: profile3.Visible = False
5492: stepName = "helpers.BodyVolume"
5493: volume11 = BodyVolume(doc)
5494: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
5495: array79 = TypedArray("Profile", New Object() {profile3})
5496: model = doc.Models.AddFiniteExtrudedProtrusion(1, array79, PlaneSide(plane1, 2, 2), 0.01)
5497: stepName = "helpers.CheckFeature"
5498: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
5499: stepName = "model.ExtrudedProtrusions.Item"
5500: feature12 = model.ExtrudedProtrusions.Item(1)
5501: stepName = "helpers.ApplyAppearance"
5502: ApplyAppearance(doc, model, "red", "model")
5503: stepName = "helpers.ApplyAppearance"
5504: ApplyAppearance(doc, model, "red", "model")
5505: stepName = "helpers.FaceAt"
5506: face13 = FaceAt(model, 0.0, 0.0, 0.01, 0, 0, 1)
5507: stepName = "helpers.ApplyAppearance"
5508: ApplyAppearance(doc, face13, "blue", "face")
            Case "P16a"
5510: stepName = "helpers.BasePlane"
5511: plane1 = BasePlane(doc, "XY")
5512: stepName = "doc.ProfileSets.Add"
5513: ps2 = doc.ProfileSets.Add()
5514: stepName = "ps2.Profiles.Add"
5515: profile3 = ps2.Profiles.Add(plane1)
5516: stepName = "profile3.Circles2d.AddByCenterRadius"
5517: circle4 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), 0.0025)
5518: stepName = "profile3.Relations2d.AddFix"
5519: profile3.Relations2d.AddFix(circle4)
5520: stepName = "profile3.Dimensions.Constraint"
5521: profile3.Dimensions.Constraint = False
5522: stepName = "profile3.Dimensions.AddCircularDiameter"
5523: dimension5 = profile3.Dimensions.AddCircularDiameter(circle4)
5524: stepName = "profile3.End"
5525: validation6 = profile3.[End](12)
5526: If CInt(validation6) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation6))
5527: stepName = "profile3.Visible"
5528: profile3.Visible = False
5529: stepName = "helpers.BodyVolume"
5530: volume7 = BodyVolume(doc)
5531: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
5532: array80 = TypedArray("Profile", New Object() {profile3})
5533: model = doc.Models.AddFiniteExtrudedProtrusion(1, array80, PlaneSide(plane1, 2, 2), 0.02)
5534: stepName = "helpers.CheckFeature"
5535: CheckFeature(doc, model, volume7, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
5536: stepName = "model.ExtrudedProtrusions.Item"
5537: feature8 = model.ExtrudedProtrusions.Item(1)
            Case "S01a"
5539: stepName = "helpers.BasePlane"
5540: plane1 = BasePlane(doc, "XY")
5541: stepName = "doc.ProfileSets.Add"
5542: ps2 = doc.ProfileSets.Add()
5543: stepName = "ps2.Profiles.Add"
5544: profile3 = ps2.Profiles.Add(plane1)
5545: stepName = "profile3.Lines2d.AddBy2Points"
5546: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
5547: stepName = "profile3.Lines2d.AddBy2Points"
5548: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
5549: stepName = "profile3.Lines2d.AddBy2Points"
5550: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
5551: stepName = "profile3.Lines2d.AddBy2Points"
5552: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
5553: stepName = "profile3.Relations2d.AddKeypoint"
5554: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
5555: stepName = "profile3.Relations2d.AddKeypoint"
5556: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
5557: stepName = "profile3.Relations2d.AddKeypoint"
5558: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
5559: stepName = "profile3.Relations2d.AddKeypoint"
5560: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
5561: stepName = "profile3.Relations2d.AddFix"
5562: profile3.Relations2d.AddFix(line4)
5563: stepName = "profile3.Relations2d.AddFix"
5564: profile3.Relations2d.AddFix(line6)
5565: stepName = "profile3.Dimensions.Constraint"
5566: profile3.Dimensions.Constraint = False
5567: stepName = "profile3.Dimensions.AddLength"
5568: dimension8 = profile3.Dimensions.AddLength(line4)
5569: stepName = "profile3.Dimensions.AddLength"
5570: dimension9 = profile3.Dimensions.AddLength(line5)
5571: stepName = "profile3.End"
5572: validation10 = profile3.[End](12)
5573: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
5574: stepName = "profile3.Visible"
5575: profile3.Visible = False
5576: stepName = "doc.SetGlobalParameter"
5577: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
5578: stepName = "doc.SetGlobalParameter"
5579: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
5580: stepName = "doc.SetGlobalParameter"
5581: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
5582: stepName = "helpers.BodyVolume"
5583: volume11 = BodyVolume(doc)
5584: stepName = "doc.Models.AddBaseTab"
5585: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
5586: stepName = "helpers.CheckFeature"
5587: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
            Case "S01b"
5589: stepName = "helpers.BasePlane"
5590: plane1 = BasePlane(doc, "XY")
5591: stepName = "doc.ProfileSets.Add"
5592: ps2 = doc.ProfileSets.Add()
5593: stepName = "ps2.Profiles.Add"
5594: profile3 = ps2.Profiles.Add(plane1)
5595: stepName = "profile3.Lines2d.AddBy2Points"
5596: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
5597: stepName = "profile3.Lines2d.AddBy2Points"
5598: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
5599: stepName = "profile3.Lines2d.AddBy2Points"
5600: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
5601: stepName = "profile3.Lines2d.AddBy2Points"
5602: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
5603: stepName = "profile3.Relations2d.AddKeypoint"
5604: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
5605: stepName = "profile3.Relations2d.AddKeypoint"
5606: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
5607: stepName = "profile3.Relations2d.AddKeypoint"
5608: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
5609: stepName = "profile3.Relations2d.AddKeypoint"
5610: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
5611: stepName = "profile3.Relations2d.AddFix"
5612: profile3.Relations2d.AddFix(line4)
5613: stepName = "profile3.Relations2d.AddFix"
5614: profile3.Relations2d.AddFix(line6)
5615: stepName = "profile3.Dimensions.Constraint"
5616: profile3.Dimensions.Constraint = False
5617: stepName = "profile3.Dimensions.AddLength"
5618: dimension8 = profile3.Dimensions.AddLength(line4)
5619: stepName = "profile3.Dimensions.AddLength"
5620: dimension9 = profile3.Dimensions.AddLength(line5)
5621: stepName = "profile3.End"
5622: validation10 = profile3.[End](12)
5623: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
5624: stepName = "profile3.Visible"
5625: profile3.Visible = False
5626: stepName = "doc.SetGlobalParameter"
5627: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.0025)
5628: stepName = "doc.SetGlobalParameter"
5629: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
5630: stepName = "doc.SetGlobalParameter"
5631: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
5632: stepName = "helpers.BodyVolume"
5633: volume11 = BodyVolume(doc)
5634: stepName = "doc.Models.AddBaseTab"
5635: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
5636: stepName = "helpers.CheckFeature"
5637: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
            Case "S02a"
5639: stepName = "helpers.BasePlane"
5640: plane1 = BasePlane(doc, "XY")
5641: stepName = "doc.ProfileSets.Add"
5642: ps2 = doc.ProfileSets.Add()
5643: stepName = "ps2.Profiles.Add"
5644: profile3 = ps2.Profiles.Add(plane1)
5645: stepName = "profile3.Lines2d.AddBy2Points"
5646: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
5647: stepName = "profile3.Lines2d.AddBy2Points"
5648: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
5649: stepName = "profile3.Lines2d.AddBy2Points"
5650: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
5651: stepName = "profile3.Lines2d.AddBy2Points"
5652: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
5653: stepName = "profile3.Relations2d.AddKeypoint"
5654: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
5655: stepName = "profile3.Relations2d.AddKeypoint"
5656: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
5657: stepName = "profile3.Relations2d.AddKeypoint"
5658: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
5659: stepName = "profile3.Relations2d.AddKeypoint"
5660: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
5661: stepName = "profile3.Relations2d.AddFix"
5662: profile3.Relations2d.AddFix(line4)
5663: stepName = "profile3.Relations2d.AddFix"
5664: profile3.Relations2d.AddFix(line6)
5665: stepName = "profile3.Dimensions.Constraint"
5666: profile3.Dimensions.Constraint = False
5667: stepName = "profile3.Dimensions.AddLength"
5668: dimension8 = profile3.Dimensions.AddLength(line4)
5669: stepName = "profile3.Dimensions.AddLength"
5670: dimension9 = profile3.Dimensions.AddLength(line5)
5671: stepName = "profile3.End"
5672: validation10 = profile3.[End](12)
5673: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
5674: stepName = "profile3.Visible"
5675: profile3.Visible = False
5676: stepName = "doc.SetGlobalParameter"
5677: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
5678: stepName = "doc.SetGlobalParameter"
5679: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
5680: stepName = "doc.SetGlobalParameter"
5681: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
5682: stepName = "helpers.BodyVolume"
5683: volume11 = BodyVolume(doc)
5684: stepName = "doc.Models.AddBaseTab"
5685: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
5686: stepName = "helpers.CheckFeature"
5687: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
5688: stepName = "helpers.EdgeAt"
5689: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
5690: stepName = "helpers.FlangeDiagnostic"
5691: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
5692: stepName = "helpers.BodyVolume"
5693: volume15 = BodyVolume(doc)
5694: stepName = "model.MultiEdgeFlanges.Add"
5695: array81 = TypedArray("Object", New Object() {edge12})
5696: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array81, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
5697: stepName = "helpers.CheckFeature"
5698: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
            Case "S02b"
5700: stepName = "helpers.BasePlane"
5701: plane1 = BasePlane(doc, "XY")
5702: stepName = "doc.ProfileSets.Add"
5703: ps2 = doc.ProfileSets.Add()
5704: stepName = "ps2.Profiles.Add"
5705: profile3 = ps2.Profiles.Add(plane1)
5706: stepName = "profile3.Lines2d.AddBy2Points"
5707: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
5708: stepName = "profile3.Lines2d.AddBy2Points"
5709: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
5710: stepName = "profile3.Lines2d.AddBy2Points"
5711: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
5712: stepName = "profile3.Lines2d.AddBy2Points"
5713: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
5714: stepName = "profile3.Relations2d.AddKeypoint"
5715: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
5716: stepName = "profile3.Relations2d.AddKeypoint"
5717: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
5718: stepName = "profile3.Relations2d.AddKeypoint"
5719: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
5720: stepName = "profile3.Relations2d.AddKeypoint"
5721: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
5722: stepName = "profile3.Relations2d.AddFix"
5723: profile3.Relations2d.AddFix(line4)
5724: stepName = "profile3.Relations2d.AddFix"
5725: profile3.Relations2d.AddFix(line6)
5726: stepName = "profile3.Dimensions.Constraint"
5727: profile3.Dimensions.Constraint = False
5728: stepName = "profile3.Dimensions.AddLength"
5729: dimension8 = profile3.Dimensions.AddLength(line4)
5730: stepName = "profile3.Dimensions.AddLength"
5731: dimension9 = profile3.Dimensions.AddLength(line5)
5732: stepName = "profile3.End"
5733: validation10 = profile3.[End](12)
5734: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
5735: stepName = "profile3.Visible"
5736: profile3.Visible = False
5737: stepName = "doc.SetGlobalParameter"
5738: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
5739: stepName = "doc.SetGlobalParameter"
5740: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
5741: stepName = "doc.SetGlobalParameter"
5742: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
5743: stepName = "helpers.BodyVolume"
5744: volume11 = BodyVolume(doc)
5745: stepName = "doc.Models.AddBaseTab"
5746: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
5747: stepName = "helpers.CheckFeature"
5748: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
5749: stepName = "helpers.EdgeAt"
5750: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
5751: stepName = "helpers.FlangeDiagnostic"
5752: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.025, 0.001, 0.44, 1.5707963267948966)
5753: stepName = "helpers.BodyVolume"
5754: volume15 = BodyVolume(doc)
5755: stepName = "model.MultiEdgeFlanges.Add"
5756: array82 = TypedArray("Object", New Object() {edge12})
5757: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array82, 2, 0.025, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
5758: stepName = "helpers.CheckFeature"
5759: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
            Case "S02c"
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
5812: stepName = "helpers.FlangeDiagnostic"
5813: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.0471975511965976)
5814: stepName = "helpers.BodyVolume"
5815: volume15 = BodyVolume(doc)
5816: stepName = "model.MultiEdgeFlanges.Add"
5817: array83 = TypedArray("Object", New Object() {edge12})
5818: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array83, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.0471975511965976, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
5819: stepName = "helpers.CheckFeature"
5820: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
            Case "S02d"
5822: stepName = "helpers.BasePlane"
5823: plane1 = BasePlane(doc, "XY")
5824: stepName = "doc.ProfileSets.Add"
5825: ps2 = doc.ProfileSets.Add()
5826: stepName = "ps2.Profiles.Add"
5827: profile3 = ps2.Profiles.Add(plane1)
5828: stepName = "profile3.Lines2d.AddBy2Points"
5829: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
5830: stepName = "profile3.Lines2d.AddBy2Points"
5831: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
5832: stepName = "profile3.Lines2d.AddBy2Points"
5833: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
5834: stepName = "profile3.Lines2d.AddBy2Points"
5835: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
5836: stepName = "profile3.Relations2d.AddKeypoint"
5837: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
5838: stepName = "profile3.Relations2d.AddKeypoint"
5839: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
5840: stepName = "profile3.Relations2d.AddKeypoint"
5841: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
5842: stepName = "profile3.Relations2d.AddKeypoint"
5843: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
5844: stepName = "profile3.Relations2d.AddFix"
5845: profile3.Relations2d.AddFix(line4)
5846: stepName = "profile3.Relations2d.AddFix"
5847: profile3.Relations2d.AddFix(line6)
5848: stepName = "profile3.Dimensions.Constraint"
5849: profile3.Dimensions.Constraint = False
5850: stepName = "profile3.Dimensions.AddLength"
5851: dimension8 = profile3.Dimensions.AddLength(line4)
5852: stepName = "profile3.Dimensions.AddLength"
5853: dimension9 = profile3.Dimensions.AddLength(line5)
5854: stepName = "profile3.End"
5855: validation10 = profile3.[End](12)
5856: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
5857: stepName = "profile3.Visible"
5858: profile3.Visible = False
5859: stepName = "doc.SetGlobalParameter"
5860: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
5861: stepName = "doc.SetGlobalParameter"
5862: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
5863: stepName = "doc.SetGlobalParameter"
5864: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
5865: stepName = "helpers.BodyVolume"
5866: volume11 = BodyVolume(doc)
5867: stepName = "doc.Models.AddBaseTab"
5868: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
5869: stepName = "helpers.CheckFeature"
5870: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
5871: stepName = "helpers.EdgeAt"
5872: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
5873: stepName = "helpers.FlangeDiagnostic"
5874: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
5875: stepName = "helpers.BodyVolume"
5876: volume15 = BodyVolume(doc)
5877: stepName = "model.MultiEdgeFlanges.Add"
5878: array84 = TypedArray("Object", New Object() {edge12})
5879: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array84, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igInsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
5880: stepName = "helpers.CheckFeature"
5881: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
            Case "S02e"
5883: stepName = "helpers.BasePlane"
5884: plane1 = BasePlane(doc, "XY")
5885: stepName = "doc.ProfileSets.Add"
5886: ps2 = doc.ProfileSets.Add()
5887: stepName = "ps2.Profiles.Add"
5888: profile3 = ps2.Profiles.Add(plane1)
5889: stepName = "profile3.Lines2d.AddBy2Points"
5890: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
5891: stepName = "profile3.Lines2d.AddBy2Points"
5892: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
5893: stepName = "profile3.Lines2d.AddBy2Points"
5894: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
5895: stepName = "profile3.Lines2d.AddBy2Points"
5896: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
5897: stepName = "profile3.Relations2d.AddKeypoint"
5898: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
5899: stepName = "profile3.Relations2d.AddKeypoint"
5900: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
5901: stepName = "profile3.Relations2d.AddKeypoint"
5902: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
5903: stepName = "profile3.Relations2d.AddKeypoint"
5904: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
5905: stepName = "profile3.Relations2d.AddFix"
5906: profile3.Relations2d.AddFix(line4)
5907: stepName = "profile3.Relations2d.AddFix"
5908: profile3.Relations2d.AddFix(line6)
5909: stepName = "profile3.Dimensions.Constraint"
5910: profile3.Dimensions.Constraint = False
5911: stepName = "profile3.Dimensions.AddLength"
5912: dimension8 = profile3.Dimensions.AddLength(line4)
5913: stepName = "profile3.Dimensions.AddLength"
5914: dimension9 = profile3.Dimensions.AddLength(line5)
5915: stepName = "profile3.End"
5916: validation10 = profile3.[End](12)
5917: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
5918: stepName = "profile3.Visible"
5919: profile3.Visible = False
5920: stepName = "doc.SetGlobalParameter"
5921: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
5922: stepName = "doc.SetGlobalParameter"
5923: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
5924: stepName = "doc.SetGlobalParameter"
5925: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
5926: stepName = "helpers.BodyVolume"
5927: volume11 = BodyVolume(doc)
5928: stepName = "doc.Models.AddBaseTab"
5929: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
5930: stepName = "helpers.CheckFeature"
5931: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
5932: stepName = "helpers.EdgeAt"
5933: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
5934: stepName = "helpers.FlangeDiagnostic"
5935: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
5936: stepName = "helpers.BodyVolume"
5937: volume15 = BodyVolume(doc)
5938: stepName = "model.MultiEdgeFlanges.Add"
5939: array85 = TypedArray("Object", New Object() {edge12})
5940: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array85, 2, 0.02, ApiConstant("FeaturePropertyConstants", "igOutside"), System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
5941: stepName = "helpers.CheckFeature"
5942: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
            Case "S02f"
5944: stepName = "helpers.BasePlane"
5945: plane1 = BasePlane(doc, "XY")
5946: stepName = "doc.ProfileSets.Add"
5947: ps2 = doc.ProfileSets.Add()
5948: stepName = "ps2.Profiles.Add"
5949: profile3 = ps2.Profiles.Add(plane1)
5950: stepName = "profile3.Lines2d.AddBy2Points"
5951: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
5952: stepName = "profile3.Lines2d.AddBy2Points"
5953: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
5954: stepName = "profile3.Lines2d.AddBy2Points"
5955: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
5956: stepName = "profile3.Lines2d.AddBy2Points"
5957: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
5958: stepName = "profile3.Relations2d.AddKeypoint"
5959: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
5960: stepName = "profile3.Relations2d.AddKeypoint"
5961: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
5962: stepName = "profile3.Relations2d.AddKeypoint"
5963: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
5964: stepName = "profile3.Relations2d.AddKeypoint"
5965: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
5966: stepName = "profile3.Relations2d.AddFix"
5967: profile3.Relations2d.AddFix(line4)
5968: stepName = "profile3.Relations2d.AddFix"
5969: profile3.Relations2d.AddFix(line6)
5970: stepName = "profile3.Dimensions.Constraint"
5971: profile3.Dimensions.Constraint = False
5972: stepName = "profile3.Dimensions.AddLength"
5973: dimension8 = profile3.Dimensions.AddLength(line4)
5974: stepName = "profile3.Dimensions.AddLength"
5975: dimension9 = profile3.Dimensions.AddLength(line5)
5976: stepName = "profile3.End"
5977: validation10 = profile3.[End](12)
5978: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
5979: stepName = "profile3.Visible"
5980: profile3.Visible = False
5981: stepName = "doc.SetGlobalParameter"
5982: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
5983: stepName = "doc.SetGlobalParameter"
5984: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
5985: stepName = "doc.SetGlobalParameter"
5986: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
5987: stepName = "helpers.BodyVolume"
5988: volume11 = BodyVolume(doc)
5989: stepName = "doc.Models.AddBaseTab"
5990: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
5991: stepName = "helpers.CheckFeature"
5992: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
5993: stepName = "helpers.EdgeAt"
5994: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
5995: stepName = "helpers.FlangeExtent"
5996: extent13 = FlangeExtent(edge12, "width")
5997: stepName = "helpers.FlangeWidth1"
5998: width114 = FlangeWidth1(edge12, "width", 0.02, 0.05)
5999: stepName = "helpers.FlangeWidth2"
6000: width215 = FlangeWidth2(edge12, "width", 0.02, 0.05)
6001: stepName = "helpers.FlangeDiagnostic"
6002: diagnostic16 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
6003: stepName = "helpers.BodyVolume"
6004: volume18 = BodyVolume(doc)
6005: stepName = "model.MultiEdgeFlanges.Add"
6006: array86 = TypedArray("Object", New Object() {edge12})
6007: flange17 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array86, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, extent13, width114, width215, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
6008: stepName = "helpers.CheckFeature"
6009: CheckFeature(doc, flange17, volume18, "add", "model.MultiEdgeFlanges.Add", False)
6010: stepName = "helpers.PartialFlange"
6011: PartialFlange(doc, model, 0.02, 0.05, -1.0)
            Case "S02g"
6013: stepName = "helpers.BasePlane"
6014: plane1 = BasePlane(doc, "XY")
6015: stepName = "doc.ProfileSets.Add"
6016: ps2 = doc.ProfileSets.Add()
6017: stepName = "ps2.Profiles.Add"
6018: profile3 = ps2.Profiles.Add(plane1)
6019: stepName = "profile3.Lines2d.AddBy2Points"
6020: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
6021: stepName = "profile3.Lines2d.AddBy2Points"
6022: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
6023: stepName = "profile3.Lines2d.AddBy2Points"
6024: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
6025: stepName = "profile3.Lines2d.AddBy2Points"
6026: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
6027: stepName = "profile3.Relations2d.AddKeypoint"
6028: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
6029: stepName = "profile3.Relations2d.AddKeypoint"
6030: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
6031: stepName = "profile3.Relations2d.AddKeypoint"
6032: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
6033: stepName = "profile3.Relations2d.AddKeypoint"
6034: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
6035: stepName = "profile3.Relations2d.AddFix"
6036: profile3.Relations2d.AddFix(line4)
6037: stepName = "profile3.Relations2d.AddFix"
6038: profile3.Relations2d.AddFix(line6)
6039: stepName = "profile3.Dimensions.Constraint"
6040: profile3.Dimensions.Constraint = False
6041: stepName = "profile3.Dimensions.AddLength"
6042: dimension8 = profile3.Dimensions.AddLength(line4)
6043: stepName = "profile3.Dimensions.AddLength"
6044: dimension9 = profile3.Dimensions.AddLength(line5)
6045: stepName = "profile3.End"
6046: validation10 = profile3.[End](12)
6047: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
6048: stepName = "profile3.Visible"
6049: profile3.Visible = False
6050: stepName = "doc.SetGlobalParameter"
6051: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
6052: stepName = "doc.SetGlobalParameter"
6053: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
6054: stepName = "doc.SetGlobalParameter"
6055: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
6056: stepName = "helpers.BodyVolume"
6057: volume11 = BodyVolume(doc)
6058: stepName = "doc.Models.AddBaseTab"
6059: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
6060: stepName = "helpers.CheckFeature"
6061: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
6062: stepName = "helpers.EdgeAt"
6063: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
6064: stepName = "helpers.FlangeExtent"
6065: extent13 = FlangeExtent(edge12, "offset")
6066: stepName = "helpers.FlangeWidth1"
6067: width114 = FlangeWidth1(edge12, "offset", 0.01, 0.03)
6068: stepName = "helpers.FlangeWidth2"
6069: width215 = FlangeWidth2(edge12, "offset", 0.01, 0.03)
6070: stepName = "helpers.FlangeDiagnostic"
6071: diagnostic16 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
6072: stepName = "helpers.BodyVolume"
6073: volume18 = BodyVolume(doc)
6074: stepName = "model.MultiEdgeFlanges.Add"
6075: array87 = TypedArray("Object", New Object() {edge12})
6076: flange17 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array87, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, extent13, width114, width215, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
6077: stepName = "helpers.CheckFeature"
6078: CheckFeature(doc, flange17, volume18, "add", "model.MultiEdgeFlanges.Add", False)
6079: stepName = "helpers.PartialFlange"
6080: PartialFlange(doc, model, 0.01, -1.0, 0.03)
            Case "S02h"
6082: stepName = "helpers.BasePlane"
6083: plane1 = BasePlane(doc, "XY")
6084: stepName = "doc.ProfileSets.Add"
6085: ps2 = doc.ProfileSets.Add()
6086: stepName = "ps2.Profiles.Add"
6087: profile3 = ps2.Profiles.Add(plane1)
6088: stepName = "profile3.Lines2d.AddBy2Points"
6089: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
6090: stepName = "profile3.Lines2d.AddBy2Points"
6091: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
6092: stepName = "profile3.Lines2d.AddBy2Points"
6093: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
6094: stepName = "profile3.Lines2d.AddBy2Points"
6095: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
6096: stepName = "profile3.Relations2d.AddKeypoint"
6097: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
6098: stepName = "profile3.Relations2d.AddKeypoint"
6099: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
6100: stepName = "profile3.Relations2d.AddKeypoint"
6101: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
6102: stepName = "profile3.Relations2d.AddKeypoint"
6103: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
6104: stepName = "profile3.Relations2d.AddFix"
6105: profile3.Relations2d.AddFix(line4)
6106: stepName = "profile3.Relations2d.AddFix"
6107: profile3.Relations2d.AddFix(line6)
6108: stepName = "profile3.Dimensions.Constraint"
6109: profile3.Dimensions.Constraint = False
6110: stepName = "profile3.Dimensions.AddLength"
6111: dimension8 = profile3.Dimensions.AddLength(line4)
6112: stepName = "profile3.Dimensions.AddLength"
6113: dimension9 = profile3.Dimensions.AddLength(line5)
6114: stepName = "profile3.End"
6115: validation10 = profile3.[End](12)
6116: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
6117: stepName = "profile3.Visible"
6118: profile3.Visible = False
6119: stepName = "doc.SetGlobalParameter"
6120: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
6121: stepName = "doc.SetGlobalParameter"
6122: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
6123: stepName = "doc.SetGlobalParameter"
6124: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
6125: stepName = "helpers.BodyVolume"
6126: volume11 = BodyVolume(doc)
6127: stepName = "doc.Models.AddBaseTab"
6128: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
6129: stepName = "helpers.CheckFeature"
6130: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
6131: stepName = "helpers.EdgeAt"
6132: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
6133: stepName = "helpers.FlangeDiagnostic"
6134: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
6135: stepName = "helpers.BodyVolume"
6136: volume15 = BodyVolume(doc)
6137: stepName = "model.MultiEdgeFlanges.Add"
6138: array88 = TypedArray("Object", New Object() {edge12})
6139: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array88, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
6140: stepName = "helpers.CheckFeature"
6141: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
6142: stepName = "helpers.FlangeRelief"
6143: FlangeRelief(flange14, "default", -1.0, 0.001)
            Case "S03a"
6145: stepName = "helpers.BasePlane"
6146: plane1 = BasePlane(doc, "XY")
6147: stepName = "doc.ProfileSets.Add"
6148: ps2 = doc.ProfileSets.Add()
6149: stepName = "ps2.Profiles.Add"
6150: profile3 = ps2.Profiles.Add(plane1)
6151: stepName = "profile3.Lines2d.AddBy2Points"
6152: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
6153: stepName = "profile3.Lines2d.AddBy2Points"
6154: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
6155: stepName = "profile3.Lines2d.AddBy2Points"
6156: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
6157: stepName = "profile3.Lines2d.AddBy2Points"
6158: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
6159: stepName = "profile3.Relations2d.AddKeypoint"
6160: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
6161: stepName = "profile3.Relations2d.AddKeypoint"
6162: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
6163: stepName = "profile3.Relations2d.AddKeypoint"
6164: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
6165: stepName = "profile3.Relations2d.AddKeypoint"
6166: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
6167: stepName = "profile3.Relations2d.AddFix"
6168: profile3.Relations2d.AddFix(line4)
6169: stepName = "profile3.Relations2d.AddFix"
6170: profile3.Relations2d.AddFix(line6)
6171: stepName = "profile3.Dimensions.Constraint"
6172: profile3.Dimensions.Constraint = False
6173: stepName = "profile3.Dimensions.AddLength"
6174: dimension8 = profile3.Dimensions.AddLength(line4)
6175: stepName = "profile3.Dimensions.AddLength"
6176: dimension9 = profile3.Dimensions.AddLength(line5)
6177: stepName = "profile3.End"
6178: validation10 = profile3.[End](12)
6179: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
6180: stepName = "profile3.Visible"
6181: profile3.Visible = False
6182: stepName = "doc.SetGlobalParameter"
6183: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
6184: stepName = "doc.SetGlobalParameter"
6185: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
6186: stepName = "doc.SetGlobalParameter"
6187: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
6188: stepName = "helpers.BodyVolume"
6189: volume11 = BodyVolume(doc)
6190: stepName = "doc.Models.AddBaseTab"
6191: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
6192: stepName = "helpers.CheckFeature"
6193: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
6194: stepName = "helpers.BodyVolume"
6195: volume12 = BodyVolume(doc)
6196: stepName = "helpers.MultiFlange"
6197: corner13 = MultiFlange(doc, model, "{""edges"":[{""edge"":{""through"":[50,60,2],""dir"":""X""}},{""edge"":{""through"":[100,30,2],""dir"":""Y""}}],""height"":20,""angle"":90,""direction"":""+Z"",""height_datum"":""default"",""bend_position"":""default"",""bend_radius"":1,""corner_relief"":""round"",""corner_relief_size"":4,""corner_gap"":0.5}", 0.002, 0.001, 0.44)
6198: stepName = "helpers.CheckFeature"
6199: CheckFeature(doc, corner13, volume12, "add", "multi-edge flange", False)
            Case "S03b"
6201: stepName = "helpers.BasePlane"
6202: plane1 = BasePlane(doc, "XY")
6203: stepName = "doc.ProfileSets.Add"
6204: ps2 = doc.ProfileSets.Add()
6205: stepName = "ps2.Profiles.Add"
6206: profile3 = ps2.Profiles.Add(plane1)
6207: stepName = "profile3.Lines2d.AddBy2Points"
6208: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
6209: stepName = "profile3.Lines2d.AddBy2Points"
6210: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
6211: stepName = "profile3.Lines2d.AddBy2Points"
6212: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
6213: stepName = "profile3.Lines2d.AddBy2Points"
6214: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
6215: stepName = "profile3.Relations2d.AddKeypoint"
6216: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
6217: stepName = "profile3.Relations2d.AddKeypoint"
6218: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
6219: stepName = "profile3.Relations2d.AddKeypoint"
6220: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
6221: stepName = "profile3.Relations2d.AddKeypoint"
6222: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
6223: stepName = "profile3.Relations2d.AddFix"
6224: profile3.Relations2d.AddFix(line4)
6225: stepName = "profile3.Relations2d.AddFix"
6226: profile3.Relations2d.AddFix(line6)
6227: stepName = "profile3.Dimensions.Constraint"
6228: profile3.Dimensions.Constraint = False
6229: stepName = "profile3.Dimensions.AddLength"
6230: dimension8 = profile3.Dimensions.AddLength(line4)
6231: stepName = "profile3.Dimensions.AddLength"
6232: dimension9 = profile3.Dimensions.AddLength(line5)
6233: stepName = "profile3.End"
6234: validation10 = profile3.[End](12)
6235: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
6236: stepName = "profile3.Visible"
6237: profile3.Visible = False
6238: stepName = "doc.SetGlobalParameter"
6239: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
6240: stepName = "doc.SetGlobalParameter"
6241: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
6242: stepName = "doc.SetGlobalParameter"
6243: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
6244: stepName = "helpers.BodyVolume"
6245: volume11 = BodyVolume(doc)
6246: stepName = "doc.Models.AddBaseTab"
6247: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
6248: stepName = "helpers.CheckFeature"
6249: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
6250: stepName = "helpers.BodyVolume"
6251: volume12 = BodyVolume(doc)
6252: stepName = "helpers.MultiFlange"
6253: corner13 = MultiFlange(doc, model, "{""edges"":[{""edge"":{""through"":[50,60,2],""dir"":""X""}},{""edge"":{""through"":[100,30,2],""dir"":""Y""}}],""height"":20,""angle"":90,""direction"":""+Z"",""height_datum"":""default"",""bend_position"":""default"",""bend_radius"":1,""corner_relief"":""square"",""corner_relief_size"":4,""corner_gap"":0.5}", 0.002, 0.001, 0.44)
6254: stepName = "helpers.CheckFeature"
6255: CheckFeature(doc, corner13, volume12, "add", "multi-edge flange", False)
            Case "S03c"
6257: stepName = "helpers.BasePlane"
6258: plane1 = BasePlane(doc, "XY")
6259: stepName = "doc.ProfileSets.Add"
6260: ps2 = doc.ProfileSets.Add()
6261: stepName = "ps2.Profiles.Add"
6262: profile3 = ps2.Profiles.Add(plane1)
6263: stepName = "profile3.Lines2d.AddBy2Points"
6264: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
6265: stepName = "profile3.Lines2d.AddBy2Points"
6266: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
6267: stepName = "profile3.Lines2d.AddBy2Points"
6268: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
6269: stepName = "profile3.Lines2d.AddBy2Points"
6270: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
6271: stepName = "profile3.Relations2d.AddKeypoint"
6272: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
6273: stepName = "profile3.Relations2d.AddKeypoint"
6274: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
6275: stepName = "profile3.Relations2d.AddKeypoint"
6276: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
6277: stepName = "profile3.Relations2d.AddKeypoint"
6278: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
6279: stepName = "profile3.Relations2d.AddFix"
6280: profile3.Relations2d.AddFix(line4)
6281: stepName = "profile3.Relations2d.AddFix"
6282: profile3.Relations2d.AddFix(line6)
6283: stepName = "profile3.Dimensions.Constraint"
6284: profile3.Dimensions.Constraint = False
6285: stepName = "profile3.Dimensions.AddLength"
6286: dimension8 = profile3.Dimensions.AddLength(line4)
6287: stepName = "profile3.Dimensions.AddLength"
6288: dimension9 = profile3.Dimensions.AddLength(line5)
6289: stepName = "profile3.End"
6290: validation10 = profile3.[End](12)
6291: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
6292: stepName = "profile3.Visible"
6293: profile3.Visible = False
6294: stepName = "doc.SetGlobalParameter"
6295: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
6296: stepName = "doc.SetGlobalParameter"
6297: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
6298: stepName = "doc.SetGlobalParameter"
6299: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
6300: stepName = "helpers.BodyVolume"
6301: volume11 = BodyVolume(doc)
6302: stepName = "doc.Models.AddBaseTab"
6303: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
6304: stepName = "helpers.CheckFeature"
6305: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
6306: stepName = "helpers.BodyVolume"
6307: volume12 = BodyVolume(doc)
6308: stepName = "helpers.MultiFlange"
6309: corner13 = MultiFlange(doc, model, "{""edges"":[{""edge"":{""through"":[50,60,2],""dir"":""X""}},{""edge"":{""through"":[100,30,2],""dir"":""Y""}}],""height"":20,""angle"":90,""direction"":""+Z"",""height_datum"":""default"",""bend_position"":""default"",""bend_radius"":1,""corner_relief"":""tear"",""corner_relief_size"":4,""corner_gap"":0.5}", 0.002, 0.001, 0.44)
6310: stepName = "helpers.CheckFeature"
6311: CheckFeature(doc, corner13, volume12, "add", "multi-edge flange", False)
            Case "S03d"
6313: stepName = "helpers.BasePlane"
6314: plane1 = BasePlane(doc, "XY")
6315: stepName = "doc.ProfileSets.Add"
6316: ps2 = doc.ProfileSets.Add()
6317: stepName = "ps2.Profiles.Add"
6318: profile3 = ps2.Profiles.Add(plane1)
6319: stepName = "profile3.Lines2d.AddBy2Points"
6320: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
6321: stepName = "profile3.Lines2d.AddBy2Points"
6322: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
6323: stepName = "profile3.Lines2d.AddBy2Points"
6324: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
6325: stepName = "profile3.Lines2d.AddBy2Points"
6326: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
6327: stepName = "profile3.Relations2d.AddKeypoint"
6328: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
6329: stepName = "profile3.Relations2d.AddKeypoint"
6330: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
6331: stepName = "profile3.Relations2d.AddKeypoint"
6332: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
6333: stepName = "profile3.Relations2d.AddKeypoint"
6334: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
6335: stepName = "profile3.Relations2d.AddFix"
6336: profile3.Relations2d.AddFix(line4)
6337: stepName = "profile3.Relations2d.AddFix"
6338: profile3.Relations2d.AddFix(line6)
6339: stepName = "profile3.Dimensions.Constraint"
6340: profile3.Dimensions.Constraint = False
6341: stepName = "profile3.Dimensions.AddLength"
6342: dimension8 = profile3.Dimensions.AddLength(line4)
6343: stepName = "profile3.Dimensions.AddLength"
6344: dimension9 = profile3.Dimensions.AddLength(line5)
6345: stepName = "profile3.End"
6346: validation10 = profile3.[End](12)
6347: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
6348: stepName = "profile3.Visible"
6349: profile3.Visible = False
6350: stepName = "doc.SetGlobalParameter"
6351: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
6352: stepName = "doc.SetGlobalParameter"
6353: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
6354: stepName = "doc.SetGlobalParameter"
6355: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
6356: stepName = "helpers.BodyVolume"
6357: volume11 = BodyVolume(doc)
6358: stepName = "doc.Models.AddBaseTab"
6359: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
6360: stepName = "helpers.CheckFeature"
6361: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
6362: stepName = "helpers.BodyVolume"
6363: volume12 = BodyVolume(doc)
6364: stepName = "helpers.MultiFlange"
6365: corner13 = MultiFlange(doc, model, "{""edges"":[{""edge"":{""through"":[50,60,2],""dir"":""X""}},{""edge"":{""through"":[100,30,2],""dir"":""Y""}}],""height"":20,""angle"":90,""direction"":""+Z"",""height_datum"":""default"",""bend_position"":""default"",""bend_radius"":1,""corner_relief"":""round"",""corner_relief_size"":5,""corner_gap"":0.5}", 0.002, 0.001, 0.44)
6366: stepName = "helpers.CheckFeature"
6367: CheckFeature(doc, corner13, volume12, "add", "multi-edge flange", False)
            Case "S03e"
6369: stepName = "helpers.BasePlane"
6370: plane1 = BasePlane(doc, "XY")
6371: stepName = "doc.ProfileSets.Add"
6372: ps2 = doc.ProfileSets.Add()
6373: stepName = "ps2.Profiles.Add"
6374: profile3 = ps2.Profiles.Add(plane1)
6375: stepName = "profile3.Lines2d.AddBy2Points"
6376: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
6377: stepName = "profile3.Lines2d.AddBy2Points"
6378: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
6379: stepName = "profile3.Lines2d.AddBy2Points"
6380: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
6381: stepName = "profile3.Lines2d.AddBy2Points"
6382: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
6383: stepName = "profile3.Relations2d.AddKeypoint"
6384: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
6385: stepName = "profile3.Relations2d.AddKeypoint"
6386: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
6387: stepName = "profile3.Relations2d.AddKeypoint"
6388: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
6389: stepName = "profile3.Relations2d.AddKeypoint"
6390: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
6391: stepName = "profile3.Relations2d.AddFix"
6392: profile3.Relations2d.AddFix(line4)
6393: stepName = "profile3.Relations2d.AddFix"
6394: profile3.Relations2d.AddFix(line6)
6395: stepName = "profile3.Dimensions.Constraint"
6396: profile3.Dimensions.Constraint = False
6397: stepName = "profile3.Dimensions.AddLength"
6398: dimension8 = profile3.Dimensions.AddLength(line4)
6399: stepName = "profile3.Dimensions.AddLength"
6400: dimension9 = profile3.Dimensions.AddLength(line5)
6401: stepName = "profile3.End"
6402: validation10 = profile3.[End](12)
6403: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
6404: stepName = "profile3.Visible"
6405: profile3.Visible = False
6406: stepName = "doc.SetGlobalParameter"
6407: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
6408: stepName = "doc.SetGlobalParameter"
6409: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
6410: stepName = "doc.SetGlobalParameter"
6411: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
6412: stepName = "helpers.BodyVolume"
6413: volume11 = BodyVolume(doc)
6414: stepName = "doc.Models.AddBaseTab"
6415: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
6416: stepName = "helpers.CheckFeature"
6417: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
6418: stepName = "helpers.BodyVolume"
6419: volume12 = BodyVolume(doc)
6420: stepName = "helpers.MultiFlange"
6421: corner13 = MultiFlange(doc, model, "{""edges"":[{""edge"":{""through"":[50,60,2],""dir"":""X""}},{""edge"":{""through"":[100,30,2],""dir"":""Y""}}],""height"":20,""angle"":90,""direction"":""+Z"",""height_datum"":""default"",""bend_position"":""default"",""bend_radius"":1,""corner_relief"":""round"",""corner_relief_size"":4,""corner_gap"":0.8}", 0.002, 0.001, 0.44)
6422: stepName = "helpers.CheckFeature"
6423: CheckFeature(doc, corner13, volume12, "add", "multi-edge flange", False)
            Case "S04a"
6425: stepName = "helpers.BasePlane"
6426: plane1 = BasePlane(doc, "XY")
6427: stepName = "doc.ProfileSets.Add"
6428: ps2 = doc.ProfileSets.Add()
6429: stepName = "ps2.Profiles.Add"
6430: profile3 = ps2.Profiles.Add(plane1)
6431: stepName = "profile3.Lines2d.AddBy2Points"
6432: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
6433: stepName = "profile3.Lines2d.AddBy2Points"
6434: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
6435: stepName = "profile3.Lines2d.AddBy2Points"
6436: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
6437: stepName = "profile3.Lines2d.AddBy2Points"
6438: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
6439: stepName = "profile3.Relations2d.AddKeypoint"
6440: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
6441: stepName = "profile3.Relations2d.AddKeypoint"
6442: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
6443: stepName = "profile3.Relations2d.AddKeypoint"
6444: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
6445: stepName = "profile3.Relations2d.AddKeypoint"
6446: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
6447: stepName = "profile3.Relations2d.AddFix"
6448: profile3.Relations2d.AddFix(line4)
6449: stepName = "profile3.Relations2d.AddFix"
6450: profile3.Relations2d.AddFix(line6)
6451: stepName = "profile3.Dimensions.Constraint"
6452: profile3.Dimensions.Constraint = False
6453: stepName = "profile3.Dimensions.AddLength"
6454: dimension8 = profile3.Dimensions.AddLength(line4)
6455: stepName = "profile3.Dimensions.AddLength"
6456: dimension9 = profile3.Dimensions.AddLength(line5)
6457: stepName = "profile3.End"
6458: validation10 = profile3.[End](12)
6459: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
6460: stepName = "profile3.Visible"
6461: profile3.Visible = False
6462: stepName = "doc.SetGlobalParameter"
6463: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
6464: stepName = "doc.SetGlobalParameter"
6465: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
6466: stepName = "doc.SetGlobalParameter"
6467: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
6468: stepName = "helpers.BodyVolume"
6469: volume11 = BodyVolume(doc)
6470: stepName = "doc.Models.AddBaseTab"
6471: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
6472: stepName = "helpers.CheckFeature"
6473: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
6474: stepName = "helpers.EdgeAt"
6475: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
6476: stepName = "helpers.FlangeDiagnostic"
6477: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
6478: stepName = "helpers.BodyVolume"
6479: volume15 = BodyVolume(doc)
6480: stepName = "model.MultiEdgeFlanges.Add"
6481: array89 = TypedArray("Object", New Object() {edge12})
6482: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array89, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
6483: stepName = "helpers.CheckFeature"
6484: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
6485: stepName = "helpers.BodyVolume"
6486: volume16 = BodyVolume(doc)
6487: stepName = "helpers.MakeHem"
6488: hem17 = MakeHem(doc, model, "single", "-Y", 0.001, 0.008, 0.002, 0.44)
6489: stepName = "helpers.CheckFeature"
6490: CheckFeature(doc, hem17, volume16, "add", "hem", False)
            Case "S04b"
6492: stepName = "helpers.BasePlane"
6493: plane1 = BasePlane(doc, "XY")
6494: stepName = "doc.ProfileSets.Add"
6495: ps2 = doc.ProfileSets.Add()
6496: stepName = "ps2.Profiles.Add"
6497: profile3 = ps2.Profiles.Add(plane1)
6498: stepName = "profile3.Lines2d.AddBy2Points"
6499: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
6500: stepName = "profile3.Lines2d.AddBy2Points"
6501: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
6502: stepName = "profile3.Lines2d.AddBy2Points"
6503: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
6504: stepName = "profile3.Lines2d.AddBy2Points"
6505: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
6506: stepName = "profile3.Relations2d.AddKeypoint"
6507: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
6508: stepName = "profile3.Relations2d.AddKeypoint"
6509: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
6510: stepName = "profile3.Relations2d.AddKeypoint"
6511: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
6512: stepName = "profile3.Relations2d.AddKeypoint"
6513: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
6514: stepName = "profile3.Relations2d.AddFix"
6515: profile3.Relations2d.AddFix(line4)
6516: stepName = "profile3.Relations2d.AddFix"
6517: profile3.Relations2d.AddFix(line6)
6518: stepName = "profile3.Dimensions.Constraint"
6519: profile3.Dimensions.Constraint = False
6520: stepName = "profile3.Dimensions.AddLength"
6521: dimension8 = profile3.Dimensions.AddLength(line4)
6522: stepName = "profile3.Dimensions.AddLength"
6523: dimension9 = profile3.Dimensions.AddLength(line5)
6524: stepName = "profile3.End"
6525: validation10 = profile3.[End](12)
6526: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
6527: stepName = "profile3.Visible"
6528: profile3.Visible = False
6529: stepName = "doc.SetGlobalParameter"
6530: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
6531: stepName = "doc.SetGlobalParameter"
6532: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
6533: stepName = "doc.SetGlobalParameter"
6534: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
6535: stepName = "helpers.BodyVolume"
6536: volume11 = BodyVolume(doc)
6537: stepName = "doc.Models.AddBaseTab"
6538: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
6539: stepName = "helpers.CheckFeature"
6540: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
6541: stepName = "helpers.EdgeAt"
6542: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
6543: stepName = "helpers.FlangeDiagnostic"
6544: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
6545: stepName = "helpers.BodyVolume"
6546: volume15 = BodyVolume(doc)
6547: stepName = "model.MultiEdgeFlanges.Add"
6548: array90 = TypedArray("Object", New Object() {edge12})
6549: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array90, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
6550: stepName = "helpers.CheckFeature"
6551: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
6552: stepName = "helpers.BodyVolume"
6553: volume16 = BodyVolume(doc)
6554: stepName = "helpers.MakeHem"
6555: hem17 = MakeHem(doc, model, "single", "-Y", 0.0015, 0.008, 0.002, 0.44)
6556: stepName = "helpers.CheckFeature"
6557: CheckFeature(doc, hem17, volume16, "add", "hem", False)
            Case "S04c"
6559: stepName = "helpers.BasePlane"
6560: plane1 = BasePlane(doc, "XY")
6561: stepName = "doc.ProfileSets.Add"
6562: ps2 = doc.ProfileSets.Add()
6563: stepName = "ps2.Profiles.Add"
6564: profile3 = ps2.Profiles.Add(plane1)
6565: stepName = "profile3.Lines2d.AddBy2Points"
6566: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
6567: stepName = "profile3.Lines2d.AddBy2Points"
6568: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
6569: stepName = "profile3.Lines2d.AddBy2Points"
6570: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
6571: stepName = "profile3.Lines2d.AddBy2Points"
6572: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
6573: stepName = "profile3.Relations2d.AddKeypoint"
6574: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
6575: stepName = "profile3.Relations2d.AddKeypoint"
6576: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
6577: stepName = "profile3.Relations2d.AddKeypoint"
6578: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
6579: stepName = "profile3.Relations2d.AddKeypoint"
6580: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
6581: stepName = "profile3.Relations2d.AddFix"
6582: profile3.Relations2d.AddFix(line4)
6583: stepName = "profile3.Relations2d.AddFix"
6584: profile3.Relations2d.AddFix(line6)
6585: stepName = "profile3.Dimensions.Constraint"
6586: profile3.Dimensions.Constraint = False
6587: stepName = "profile3.Dimensions.AddLength"
6588: dimension8 = profile3.Dimensions.AddLength(line4)
6589: stepName = "profile3.Dimensions.AddLength"
6590: dimension9 = profile3.Dimensions.AddLength(line5)
6591: stepName = "profile3.End"
6592: validation10 = profile3.[End](12)
6593: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
6594: stepName = "profile3.Visible"
6595: profile3.Visible = False
6596: stepName = "doc.SetGlobalParameter"
6597: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
6598: stepName = "doc.SetGlobalParameter"
6599: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
6600: stepName = "doc.SetGlobalParameter"
6601: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
6602: stepName = "helpers.BodyVolume"
6603: volume11 = BodyVolume(doc)
6604: stepName = "doc.Models.AddBaseTab"
6605: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
6606: stepName = "helpers.CheckFeature"
6607: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
6608: stepName = "helpers.EdgeAt"
6609: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
6610: stepName = "helpers.FlangeDiagnostic"
6611: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
6612: stepName = "helpers.BodyVolume"
6613: volume15 = BodyVolume(doc)
6614: stepName = "model.MultiEdgeFlanges.Add"
6615: array91 = TypedArray("Object", New Object() {edge12})
6616: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array91, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
6617: stepName = "helpers.CheckFeature"
6618: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
6619: stepName = "helpers.BodyVolume"
6620: volume16 = BodyVolume(doc)
6621: stepName = "helpers.MakeHem"
6622: hem17 = MakeHem(doc, model, "double", "-Y", -1.0, -1.0, 0.002, 0.44)
6623: stepName = "helpers.CheckFeature"
6624: CheckFeature(doc, hem17, volume16, "add", "hem", False)
            Case "S04d"
6626: stepName = "helpers.BasePlane"
6627: plane1 = BasePlane(doc, "XY")
6628: stepName = "doc.ProfileSets.Add"
6629: ps2 = doc.ProfileSets.Add()
6630: stepName = "ps2.Profiles.Add"
6631: profile3 = ps2.Profiles.Add(plane1)
6632: stepName = "profile3.Lines2d.AddBy2Points"
6633: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
6634: stepName = "profile3.Lines2d.AddBy2Points"
6635: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
6636: stepName = "profile3.Lines2d.AddBy2Points"
6637: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
6638: stepName = "profile3.Lines2d.AddBy2Points"
6639: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
6640: stepName = "profile3.Relations2d.AddKeypoint"
6641: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
6642: stepName = "profile3.Relations2d.AddKeypoint"
6643: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
6644: stepName = "profile3.Relations2d.AddKeypoint"
6645: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
6646: stepName = "profile3.Relations2d.AddKeypoint"
6647: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
6648: stepName = "profile3.Relations2d.AddFix"
6649: profile3.Relations2d.AddFix(line4)
6650: stepName = "profile3.Relations2d.AddFix"
6651: profile3.Relations2d.AddFix(line6)
6652: stepName = "profile3.Dimensions.Constraint"
6653: profile3.Dimensions.Constraint = False
6654: stepName = "profile3.Dimensions.AddLength"
6655: dimension8 = profile3.Dimensions.AddLength(line4)
6656: stepName = "profile3.Dimensions.AddLength"
6657: dimension9 = profile3.Dimensions.AddLength(line5)
6658: stepName = "profile3.End"
6659: validation10 = profile3.[End](12)
6660: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
6661: stepName = "profile3.Visible"
6662: profile3.Visible = False
6663: stepName = "doc.SetGlobalParameter"
6664: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
6665: stepName = "doc.SetGlobalParameter"
6666: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
6667: stepName = "doc.SetGlobalParameter"
6668: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
6669: stepName = "helpers.BodyVolume"
6670: volume11 = BodyVolume(doc)
6671: stepName = "doc.Models.AddBaseTab"
6672: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
6673: stepName = "helpers.CheckFeature"
6674: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
6675: stepName = "helpers.EdgeAt"
6676: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
6677: stepName = "helpers.FlangeDiagnostic"
6678: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
6679: stepName = "helpers.BodyVolume"
6680: volume15 = BodyVolume(doc)
6681: stepName = "model.MultiEdgeFlanges.Add"
6682: array92 = TypedArray("Object", New Object() {edge12})
6683: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array92, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
6684: stepName = "helpers.CheckFeature"
6685: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
6686: stepName = "helpers.BodyVolume"
6687: volume16 = BodyVolume(doc)
6688: stepName = "helpers.MakeHem"
6689: hem17 = MakeHem(doc, model, "teardrop", "-Y", -1.0, -1.0, 0.002, 0.44)
6690: stepName = "helpers.CheckFeature"
6691: CheckFeature(doc, hem17, volume16, "add", "hem", False)
            Case "S04e"
6693: stepName = "helpers.BasePlane"
6694: plane1 = BasePlane(doc, "XY")
6695: stepName = "doc.ProfileSets.Add"
6696: ps2 = doc.ProfileSets.Add()
6697: stepName = "ps2.Profiles.Add"
6698: profile3 = ps2.Profiles.Add(plane1)
6699: stepName = "profile3.Lines2d.AddBy2Points"
6700: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
6701: stepName = "profile3.Lines2d.AddBy2Points"
6702: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
6703: stepName = "profile3.Lines2d.AddBy2Points"
6704: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
6705: stepName = "profile3.Lines2d.AddBy2Points"
6706: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
6707: stepName = "profile3.Relations2d.AddKeypoint"
6708: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
6709: stepName = "profile3.Relations2d.AddKeypoint"
6710: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
6711: stepName = "profile3.Relations2d.AddKeypoint"
6712: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
6713: stepName = "profile3.Relations2d.AddKeypoint"
6714: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
6715: stepName = "profile3.Relations2d.AddFix"
6716: profile3.Relations2d.AddFix(line4)
6717: stepName = "profile3.Relations2d.AddFix"
6718: profile3.Relations2d.AddFix(line6)
6719: stepName = "profile3.Dimensions.Constraint"
6720: profile3.Dimensions.Constraint = False
6721: stepName = "profile3.Dimensions.AddLength"
6722: dimension8 = profile3.Dimensions.AddLength(line4)
6723: stepName = "profile3.Dimensions.AddLength"
6724: dimension9 = profile3.Dimensions.AddLength(line5)
6725: stepName = "profile3.End"
6726: validation10 = profile3.[End](12)
6727: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
6728: stepName = "profile3.Visible"
6729: profile3.Visible = False
6730: stepName = "doc.SetGlobalParameter"
6731: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
6732: stepName = "doc.SetGlobalParameter"
6733: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
6734: stepName = "doc.SetGlobalParameter"
6735: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
6736: stepName = "helpers.BodyVolume"
6737: volume11 = BodyVolume(doc)
6738: stepName = "doc.Models.AddBaseTab"
6739: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
6740: stepName = "helpers.CheckFeature"
6741: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
6742: stepName = "helpers.EdgeAt"
6743: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
6744: stepName = "helpers.FlangeDiagnostic"
6745: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
6746: stepName = "helpers.BodyVolume"
6747: volume15 = BodyVolume(doc)
6748: stepName = "model.MultiEdgeFlanges.Add"
6749: array93 = TypedArray("Object", New Object() {edge12})
6750: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array93, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
6751: stepName = "helpers.CheckFeature"
6752: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
6753: stepName = "helpers.BodyVolume"
6754: volume16 = BodyVolume(doc)
6755: stepName = "helpers.MakeHem"
6756: hem17 = MakeHem(doc, model, "rolled", "-Y", -1.0, -1.0, 0.002, 0.44)
6757: stepName = "helpers.CheckFeature"
6758: CheckFeature(doc, hem17, volume16, "add", "hem", False)
            Case "S04f"
6760: stepName = "helpers.BasePlane"
6761: plane1 = BasePlane(doc, "XY")
6762: stepName = "doc.ProfileSets.Add"
6763: ps2 = doc.ProfileSets.Add()
6764: stepName = "ps2.Profiles.Add"
6765: profile3 = ps2.Profiles.Add(plane1)
6766: stepName = "profile3.Lines2d.AddBy2Points"
6767: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
6768: stepName = "profile3.Lines2d.AddBy2Points"
6769: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
6770: stepName = "profile3.Lines2d.AddBy2Points"
6771: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
6772: stepName = "profile3.Lines2d.AddBy2Points"
6773: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
6774: stepName = "profile3.Relations2d.AddKeypoint"
6775: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
6776: stepName = "profile3.Relations2d.AddKeypoint"
6777: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
6778: stepName = "profile3.Relations2d.AddKeypoint"
6779: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
6780: stepName = "profile3.Relations2d.AddKeypoint"
6781: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
6782: stepName = "profile3.Relations2d.AddFix"
6783: profile3.Relations2d.AddFix(line4)
6784: stepName = "profile3.Relations2d.AddFix"
6785: profile3.Relations2d.AddFix(line6)
6786: stepName = "profile3.Dimensions.Constraint"
6787: profile3.Dimensions.Constraint = False
6788: stepName = "profile3.Dimensions.AddLength"
6789: dimension8 = profile3.Dimensions.AddLength(line4)
6790: stepName = "profile3.Dimensions.AddLength"
6791: dimension9 = profile3.Dimensions.AddLength(line5)
6792: stepName = "profile3.End"
6793: validation10 = profile3.[End](12)
6794: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
6795: stepName = "profile3.Visible"
6796: profile3.Visible = False
6797: stepName = "doc.SetGlobalParameter"
6798: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
6799: stepName = "doc.SetGlobalParameter"
6800: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
6801: stepName = "doc.SetGlobalParameter"
6802: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
6803: stepName = "helpers.BodyVolume"
6804: volume11 = BodyVolume(doc)
6805: stepName = "doc.Models.AddBaseTab"
6806: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
6807: stepName = "helpers.CheckFeature"
6808: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
6809: stepName = "helpers.EdgeAt"
6810: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
6811: stepName = "helpers.FlangeDiagnostic"
6812: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
6813: stepName = "helpers.BodyVolume"
6814: volume15 = BodyVolume(doc)
6815: stepName = "model.MultiEdgeFlanges.Add"
6816: array94 = TypedArray("Object", New Object() {edge12})
6817: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array94, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
6818: stepName = "helpers.CheckFeature"
6819: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
6820: stepName = "helpers.BodyVolume"
6821: volume16 = BodyVolume(doc)
6822: stepName = "helpers.MakeHem"
6823: hem17 = MakeHem(doc, model, "single", "+Y", 0.001, 0.008, 0.002, 0.44)
6824: stepName = "helpers.CheckFeature"
6825: CheckFeature(doc, hem17, volume16, "add", "hem", False)
            Case "S04g"
6827: stepName = "helpers.BasePlane"
6828: plane1 = BasePlane(doc, "XY")
6829: stepName = "doc.ProfileSets.Add"
6830: ps2 = doc.ProfileSets.Add()
6831: stepName = "ps2.Profiles.Add"
6832: profile3 = ps2.Profiles.Add(plane1)
6833: stepName = "profile3.Lines2d.AddBy2Points"
6834: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
6835: stepName = "profile3.Lines2d.AddBy2Points"
6836: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
6837: stepName = "profile3.Lines2d.AddBy2Points"
6838: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
6839: stepName = "profile3.Lines2d.AddBy2Points"
6840: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
6841: stepName = "profile3.Relations2d.AddKeypoint"
6842: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
6843: stepName = "profile3.Relations2d.AddKeypoint"
6844: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
6845: stepName = "profile3.Relations2d.AddKeypoint"
6846: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
6847: stepName = "profile3.Relations2d.AddKeypoint"
6848: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
6849: stepName = "profile3.Relations2d.AddFix"
6850: profile3.Relations2d.AddFix(line4)
6851: stepName = "profile3.Relations2d.AddFix"
6852: profile3.Relations2d.AddFix(line6)
6853: stepName = "profile3.Dimensions.Constraint"
6854: profile3.Dimensions.Constraint = False
6855: stepName = "profile3.Dimensions.AddLength"
6856: dimension8 = profile3.Dimensions.AddLength(line4)
6857: stepName = "profile3.Dimensions.AddLength"
6858: dimension9 = profile3.Dimensions.AddLength(line5)
6859: stepName = "profile3.End"
6860: validation10 = profile3.[End](12)
6861: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
6862: stepName = "profile3.Visible"
6863: profile3.Visible = False
6864: stepName = "doc.SetGlobalParameter"
6865: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
6866: stepName = "doc.SetGlobalParameter"
6867: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
6868: stepName = "doc.SetGlobalParameter"
6869: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
6870: stepName = "helpers.BodyVolume"
6871: volume11 = BodyVolume(doc)
6872: stepName = "doc.Models.AddBaseTab"
6873: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
6874: stepName = "helpers.CheckFeature"
6875: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
6876: stepName = "helpers.EdgeAt"
6877: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
6878: stepName = "helpers.FlangeDiagnostic"
6879: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
6880: stepName = "helpers.BodyVolume"
6881: volume15 = BodyVolume(doc)
6882: stepName = "model.MultiEdgeFlanges.Add"
6883: array95 = TypedArray("Object", New Object() {edge12})
6884: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array95, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
6885: stepName = "helpers.CheckFeature"
6886: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
6887: stepName = "helpers.BodyVolume"
6888: volume16 = BodyVolume(doc)
6889: stepName = "helpers.MakeHem"
6890: hem17 = MakeHem(doc, model, "single", "-Y", 0.001, 0.012, 0.002, 0.44)
6891: stepName = "helpers.CheckFeature"
6892: CheckFeature(doc, hem17, volume16, "add", "hem", False)
            Case "S05a"
6894: stepName = "helpers.BasePlane"
6895: plane1 = BasePlane(doc, "XY")
6896: stepName = "doc.ProfileSets.Add"
6897: ps2 = doc.ProfileSets.Add()
6898: stepName = "ps2.Profiles.Add"
6899: profile3 = ps2.Profiles.Add(plane1)
6900: stepName = "profile3.Lines2d.AddBy2Points"
6901: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
6902: stepName = "profile3.Lines2d.AddBy2Points"
6903: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
6904: stepName = "profile3.Lines2d.AddBy2Points"
6905: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
6906: stepName = "profile3.Lines2d.AddBy2Points"
6907: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
6908: stepName = "profile3.Relations2d.AddKeypoint"
6909: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
6910: stepName = "profile3.Relations2d.AddKeypoint"
6911: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
6912: stepName = "profile3.Relations2d.AddKeypoint"
6913: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
6914: stepName = "profile3.Relations2d.AddKeypoint"
6915: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
6916: stepName = "profile3.Relations2d.AddFix"
6917: profile3.Relations2d.AddFix(line4)
6918: stepName = "profile3.Relations2d.AddFix"
6919: profile3.Relations2d.AddFix(line6)
6920: stepName = "profile3.Dimensions.Constraint"
6921: profile3.Dimensions.Constraint = False
6922: stepName = "profile3.Dimensions.AddLength"
6923: dimension8 = profile3.Dimensions.AddLength(line4)
6924: stepName = "profile3.Dimensions.AddLength"
6925: dimension9 = profile3.Dimensions.AddLength(line5)
6926: stepName = "profile3.End"
6927: validation10 = profile3.[End](12)
6928: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
6929: stepName = "profile3.Visible"
6930: profile3.Visible = False
6931: stepName = "doc.SetGlobalParameter"
6932: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
6933: stepName = "doc.SetGlobalParameter"
6934: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
6935: stepName = "doc.SetGlobalParameter"
6936: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
6937: stepName = "helpers.BodyVolume"
6938: volume11 = BodyVolume(doc)
6939: stepName = "doc.Models.AddBaseTab"
6940: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
6941: stepName = "helpers.CheckFeature"
6942: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
6943: stepName = "helpers.BodyVolume"
6944: volume12 = BodyVolume(doc)
6945: stepName = "helpers.MultiFlange"
6946: corner13 = MultiFlange(doc, model, "{""edges"":[{""edge"":{""through"":[50,60,2],""dir"":""X""}},{""edge"":{""through"":[100,30,2],""dir"":""Y""}}],""height"":20,""angle"":90,""direction"":""+Z"",""height_datum"":""default"",""bend_position"":""default"",""bend_radius"":1,""corner_relief"":""round"",""corner_relief_size"":4,""corner_gap"":0.5}", 0.002, 0.001, 0.44)
6947: stepName = "helpers.CheckFeature"
6948: CheckFeature(doc, corner13, volume12, "add", "multi-edge flange", False)
6949: stepName = "helpers.MakeFlatPattern"
6950: MakeFlatPattern(doc, model)
            Case "S06a"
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
7002: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
7003: stepName = "helpers.FlangeDiagnostic"
7004: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
7005: stepName = "helpers.BodyVolume"
7006: volume15 = BodyVolume(doc)
7007: stepName = "model.MultiEdgeFlanges.Add"
7008: array96 = TypedArray("Object", New Object() {edge12})
7009: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array96, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), ApiConstant("FlangeFeatureConstants", "seFlangeBendReliefRound"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
7010: stepName = "helpers.CheckFeature"
7011: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
7012: stepName = "helpers.FlangeRelief"
7013: FlangeRelief(flange14, "round", 0.003, -1.0)
            Case "S06b"
7015: stepName = "helpers.BasePlane"
7016: plane1 = BasePlane(doc, "XY")
7017: stepName = "doc.ProfileSets.Add"
7018: ps2 = doc.ProfileSets.Add()
7019: stepName = "ps2.Profiles.Add"
7020: profile3 = ps2.Profiles.Add(plane1)
7021: stepName = "profile3.Lines2d.AddBy2Points"
7022: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
7023: stepName = "profile3.Lines2d.AddBy2Points"
7024: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
7025: stepName = "profile3.Lines2d.AddBy2Points"
7026: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
7027: stepName = "profile3.Lines2d.AddBy2Points"
7028: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
7029: stepName = "profile3.Relations2d.AddKeypoint"
7030: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
7031: stepName = "profile3.Relations2d.AddKeypoint"
7032: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
7033: stepName = "profile3.Relations2d.AddKeypoint"
7034: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
7035: stepName = "profile3.Relations2d.AddKeypoint"
7036: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
7037: stepName = "profile3.Relations2d.AddFix"
7038: profile3.Relations2d.AddFix(line4)
7039: stepName = "profile3.Relations2d.AddFix"
7040: profile3.Relations2d.AddFix(line6)
7041: stepName = "profile3.Dimensions.Constraint"
7042: profile3.Dimensions.Constraint = False
7043: stepName = "profile3.Dimensions.AddLength"
7044: dimension8 = profile3.Dimensions.AddLength(line4)
7045: stepName = "profile3.Dimensions.AddLength"
7046: dimension9 = profile3.Dimensions.AddLength(line5)
7047: stepName = "profile3.End"
7048: validation10 = profile3.[End](12)
7049: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
7050: stepName = "profile3.Visible"
7051: profile3.Visible = False
7052: stepName = "doc.SetGlobalParameter"
7053: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
7054: stepName = "doc.SetGlobalParameter"
7055: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
7056: stepName = "doc.SetGlobalParameter"
7057: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
7058: stepName = "helpers.BodyVolume"
7059: volume11 = BodyVolume(doc)
7060: stepName = "doc.Models.AddBaseTab"
7061: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
7062: stepName = "helpers.CheckFeature"
7063: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
7064: stepName = "helpers.EdgeAt"
7065: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
7066: stepName = "helpers.FlangeDiagnostic"
7067: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
7068: stepName = "helpers.BodyVolume"
7069: volume15 = BodyVolume(doc)
7070: stepName = "model.MultiEdgeFlanges.Add"
7071: array97 = TypedArray("Object", New Object() {edge12})
7072: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array97, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
7073: stepName = "helpers.CheckFeature"
7074: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
7075: stepName = "helpers.FlangeRelief"
7076: FlangeRelief(flange14, "straight", 0.003, -1.0)
            Case "S06c"
7078: stepName = "helpers.BasePlane"
7079: plane1 = BasePlane(doc, "XY")
7080: stepName = "doc.ProfileSets.Add"
7081: ps2 = doc.ProfileSets.Add()
7082: stepName = "ps2.Profiles.Add"
7083: profile3 = ps2.Profiles.Add(plane1)
7084: stepName = "profile3.Lines2d.AddBy2Points"
7085: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
7086: stepName = "profile3.Lines2d.AddBy2Points"
7087: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
7088: stepName = "profile3.Lines2d.AddBy2Points"
7089: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
7090: stepName = "profile3.Lines2d.AddBy2Points"
7091: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
7092: stepName = "profile3.Relations2d.AddKeypoint"
7093: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
7094: stepName = "profile3.Relations2d.AddKeypoint"
7095: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
7096: stepName = "profile3.Relations2d.AddKeypoint"
7097: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
7098: stepName = "profile3.Relations2d.AddKeypoint"
7099: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
7100: stepName = "profile3.Relations2d.AddFix"
7101: profile3.Relations2d.AddFix(line4)
7102: stepName = "profile3.Relations2d.AddFix"
7103: profile3.Relations2d.AddFix(line6)
7104: stepName = "profile3.Dimensions.Constraint"
7105: profile3.Dimensions.Constraint = False
7106: stepName = "profile3.Dimensions.AddLength"
7107: dimension8 = profile3.Dimensions.AddLength(line4)
7108: stepName = "profile3.Dimensions.AddLength"
7109: dimension9 = profile3.Dimensions.AddLength(line5)
7110: stepName = "profile3.End"
7111: validation10 = profile3.[End](12)
7112: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
7113: stepName = "profile3.Visible"
7114: profile3.Visible = False
7115: stepName = "doc.SetGlobalParameter"
7116: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
7117: stepName = "doc.SetGlobalParameter"
7118: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
7119: stepName = "doc.SetGlobalParameter"
7120: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
7121: stepName = "helpers.BodyVolume"
7122: volume11 = BodyVolume(doc)
7123: stepName = "doc.Models.AddBaseTab"
7124: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
7125: stepName = "helpers.CheckFeature"
7126: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
7127: stepName = "helpers.EdgeAt"
7128: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
7129: stepName = "helpers.FlangeDiagnostic"
7130: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
7131: stepName = "helpers.BodyVolume"
7132: volume15 = BodyVolume(doc)
7133: stepName = "model.MultiEdgeFlanges.Add"
7134: array98 = TypedArray("Object", New Object() {edge12})
7135: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array98, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
7136: stepName = "helpers.CheckFeature"
7137: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
7138: stepName = "helpers.FlangeRelief"
7139: FlangeRelief(flange14, "default", 0.003, -1.0)
            Case "S06d"
7141: stepName = "helpers.BasePlane"
7142: plane1 = BasePlane(doc, "XY")
7143: stepName = "doc.ProfileSets.Add"
7144: ps2 = doc.ProfileSets.Add()
7145: stepName = "ps2.Profiles.Add"
7146: profile3 = ps2.Profiles.Add(plane1)
7147: stepName = "profile3.Lines2d.AddBy2Points"
7148: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
7149: stepName = "profile3.Lines2d.AddBy2Points"
7150: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
7151: stepName = "profile3.Lines2d.AddBy2Points"
7152: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
7153: stepName = "profile3.Lines2d.AddBy2Points"
7154: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
7155: stepName = "profile3.Relations2d.AddKeypoint"
7156: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
7157: stepName = "profile3.Relations2d.AddKeypoint"
7158: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
7159: stepName = "profile3.Relations2d.AddKeypoint"
7160: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
7161: stepName = "profile3.Relations2d.AddKeypoint"
7162: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
7163: stepName = "profile3.Relations2d.AddFix"
7164: profile3.Relations2d.AddFix(line4)
7165: stepName = "profile3.Relations2d.AddFix"
7166: profile3.Relations2d.AddFix(line6)
7167: stepName = "profile3.Dimensions.Constraint"
7168: profile3.Dimensions.Constraint = False
7169: stepName = "profile3.Dimensions.AddLength"
7170: dimension8 = profile3.Dimensions.AddLength(line4)
7171: stepName = "profile3.Dimensions.AddLength"
7172: dimension9 = profile3.Dimensions.AddLength(line5)
7173: stepName = "profile3.End"
7174: validation10 = profile3.[End](12)
7175: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
7176: stepName = "profile3.Visible"
7177: profile3.Visible = False
7178: stepName = "doc.SetGlobalParameter"
7179: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
7180: stepName = "doc.SetGlobalParameter"
7181: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
7182: stepName = "doc.SetGlobalParameter"
7183: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
7184: stepName = "helpers.BodyVolume"
7185: volume11 = BodyVolume(doc)
7186: stepName = "doc.Models.AddBaseTab"
7187: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
7188: stepName = "helpers.CheckFeature"
7189: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
7190: stepName = "helpers.EdgeAt"
7191: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
7192: stepName = "helpers.FlangeDiagnostic"
7193: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
7194: stepName = "helpers.BodyVolume"
7195: volume15 = BodyVolume(doc)
7196: stepName = "model.MultiEdgeFlanges.Add"
7197: array99 = TypedArray("Object", New Object() {edge12})
7198: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array99, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), ApiConstant("FlangeFeatureConstants", "seFlangeBendReliefRound"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
7199: stepName = "helpers.CheckFeature"
7200: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
7201: stepName = "helpers.FlangeRelief"
7202: FlangeRelief(flange14, "round", -1.0, -1.0)
            Case "S07a"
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
7258: array100 = TypedArray("Edge", New Object() {edge12})
7259: array101 = TypedArray("Double", New Object() {0.003})
7260: round13 = model.Rounds.Add(1, array100, array101)
7261: stepName = "helpers.CheckFeature"
7262: CheckFeature(doc, round13, volume14, "change", "model.Rounds.Add", False)
            Case "S07b"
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
7314: edge12 = EdgeAt(model, 0.1, 0.06, 0.001, 2)
7315: stepName = "helpers.BodyVolume"
7316: volume14 = BodyVolume(doc)
7317: stepName = "model.Rounds.Add"
7318: array102 = TypedArray("Edge", New Object() {edge12})
7319: array103 = TypedArray("Double", New Object() {0.005})
7320: round13 = model.Rounds.Add(1, array102, array103)
7321: stepName = "helpers.CheckFeature"
7322: CheckFeature(doc, round13, volume14, "change", "model.Rounds.Add", False)
            Case "S07c"
7324: stepName = "helpers.BasePlane"
7325: plane1 = BasePlane(doc, "XY")
7326: stepName = "doc.ProfileSets.Add"
7327: ps2 = doc.ProfileSets.Add()
7328: stepName = "ps2.Profiles.Add"
7329: profile3 = ps2.Profiles.Add(plane1)
7330: stepName = "profile3.Lines2d.AddBy2Points"
7331: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
7332: stepName = "profile3.Lines2d.AddBy2Points"
7333: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
7334: stepName = "profile3.Lines2d.AddBy2Points"
7335: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
7336: stepName = "profile3.Lines2d.AddBy2Points"
7337: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
7338: stepName = "profile3.Relations2d.AddKeypoint"
7339: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
7340: stepName = "profile3.Relations2d.AddKeypoint"
7341: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
7342: stepName = "profile3.Relations2d.AddKeypoint"
7343: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
7344: stepName = "profile3.Relations2d.AddKeypoint"
7345: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
7346: stepName = "profile3.Relations2d.AddFix"
7347: profile3.Relations2d.AddFix(line4)
7348: stepName = "profile3.Relations2d.AddFix"
7349: profile3.Relations2d.AddFix(line6)
7350: stepName = "profile3.Dimensions.Constraint"
7351: profile3.Dimensions.Constraint = False
7352: stepName = "profile3.Dimensions.AddLength"
7353: dimension8 = profile3.Dimensions.AddLength(line4)
7354: stepName = "profile3.Dimensions.AddLength"
7355: dimension9 = profile3.Dimensions.AddLength(line5)
7356: stepName = "profile3.End"
7357: validation10 = profile3.[End](12)
7358: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
7359: stepName = "profile3.Visible"
7360: profile3.Visible = False
7361: stepName = "doc.SetGlobalParameter"
7362: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
7363: stepName = "doc.SetGlobalParameter"
7364: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
7365: stepName = "doc.SetGlobalParameter"
7366: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
7367: stepName = "helpers.BodyVolume"
7368: volume11 = BodyVolume(doc)
7369: stepName = "doc.Models.AddBaseTab"
7370: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
7371: stepName = "helpers.CheckFeature"
7372: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
7373: stepName = "helpers.EdgeAt"
7374: edge12 = EdgeAt(model, 0.0, 0.0, 0.001, 2)
7375: stepName = "helpers.EdgeAt"
7376: edge13 = EdgeAt(model, 0.1, 0.0, 0.001, 2)
7377: stepName = "helpers.EdgeAt"
7378: edge14 = EdgeAt(model, 0.1, 0.06, 0.001, 2)
7379: stepName = "helpers.EdgeAt"
7380: edge15 = EdgeAt(model, 0.0, 0.06, 0.001, 2)
7381: stepName = "helpers.BodyVolume"
7382: volume17 = BodyVolume(doc)
7383: stepName = "model.Rounds.Add"
7384: array104 = TypedArray("Edge", New Object() {edge12, edge13, edge14, edge15})
7385: array105 = TypedArray("Double", New Object() {0.003, 0.003, 0.003, 0.003})
7386: round16 = model.Rounds.Add(4, array104, array105)
7387: stepName = "helpers.CheckFeature"
7388: CheckFeature(doc, round16, volume17, "change", "model.Rounds.Add", False)
            Case "S13a"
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
            Case "S13b"
7463: stepName = "helpers.BasePlane"
7464: plane1 = BasePlane(doc, "XY")
7465: stepName = "doc.ProfileSets.Add"
7466: ps2 = doc.ProfileSets.Add()
7467: stepName = "ps2.Profiles.Add"
7468: profile3 = ps2.Profiles.Add(plane1)
7469: stepName = "profile3.Lines2d.AddBy2Points"
7470: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
7471: stepName = "profile3.Lines2d.AddBy2Points"
7472: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
7473: stepName = "profile3.Lines2d.AddBy2Points"
7474: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
7475: stepName = "profile3.Lines2d.AddBy2Points"
7476: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
7477: stepName = "profile3.Relations2d.AddKeypoint"
7478: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
7479: stepName = "profile3.Relations2d.AddKeypoint"
7480: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
7481: stepName = "profile3.Relations2d.AddKeypoint"
7482: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
7483: stepName = "profile3.Relations2d.AddKeypoint"
7484: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
7485: stepName = "profile3.Relations2d.AddFix"
7486: profile3.Relations2d.AddFix(line4)
7487: stepName = "profile3.Relations2d.AddFix"
7488: profile3.Relations2d.AddFix(line6)
7489: stepName = "profile3.Dimensions.Constraint"
7490: profile3.Dimensions.Constraint = False
7491: stepName = "profile3.Dimensions.AddLength"
7492: dimension8 = profile3.Dimensions.AddLength(line4)
7493: stepName = "profile3.Dimensions.AddLength"
7494: dimension9 = profile3.Dimensions.AddLength(line5)
7495: stepName = "profile3.End"
7496: validation10 = profile3.[End](12)
7497: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
7498: stepName = "profile3.Visible"
7499: profile3.Visible = False
7500: stepName = "doc.SetGlobalParameter"
7501: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
7502: stepName = "doc.SetGlobalParameter"
7503: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
7504: stepName = "doc.SetGlobalParameter"
7505: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
7506: stepName = "helpers.BodyVolume"
7507: volume11 = BodyVolume(doc)
7508: stepName = "doc.Models.AddBaseTab"
7509: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
7510: stepName = "helpers.CheckFeature"
7511: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
7512: stepName = "helpers.FaceAt"
7513: face12 = FaceAt(model, 0.01, 0.01, 0.002, 0, 0, 1)
7514: stepName = "doc.RefPlanes.AddParallelByDistance"
7515: plane13 = doc.RefPlanes.AddParallelByDistance(face12, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
7516: stepName = "doc.ProfileSets.Add"
7517: ps14 = doc.ProfileSets.Add()
7518: stepName = "ps14.Profiles.Add"
7519: profile15 = ps14.Profiles.Add(plane13)
7520: stepName = "profile15.Holes2d.Add"
7521: point16 = profile15.Holes2d.Add(Coordinate(profile15, 0.01, 0.01, 0.002, 0), Coordinate(profile15, 0.01, 0.01, 0.002, 1))
7522: stepName = "profile15.End"
7523: validation17 = profile15.[End](1)
7524: If CInt(validation17) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation17))
7525: stepName = "profile15.Visible"
7526: profile15.Visible = False
7527: stepName = "doc.HoleDataCollection.Add"
7528: holedata18 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.006, 0.0, 0.0, 0.0, 0.0, 0)
7529: stepName = "helpers.BodyVolume"
7530: volume20 = BodyVolume(doc)
7531: stepName = "model.Holes.AddThroughAll"
7532: hole19 = model.Holes.AddThroughAll(profile15, 1, holedata18)
7533: stepName = "helpers.CheckFeature"
7534: CheckFeature(doc, hole19, volume20, "change", "model.Holes.AddThroughAll", False)
7535: stepName = "helpers.BasePlane"
7536: plane21 = BasePlane(doc, "XY")
7537: stepName = "helpers.BodyVolume"
7538: volume23 = BodyVolume(doc)
7539: stepName = "model.Patterns.AddByRectangular"
7540: array106 = TypedArray("Hole", New Object() {hole19})
7541: pattern22 = model.Patterns.AddByRectangular(1, array106, plane21, 3, 1, 0.015, 0.015, 0, ApiConstant("PatternOffsetTypeConstants", "sePatternFixedOffset"), 0)
7542: stepName = "helpers.CheckFeature"
7543: CheckFeature(doc, pattern22, volume23, "change", "model.Patterns.AddByRectangular", False)
            Case "S13c"
7545: stepName = "helpers.BasePlane"
7546: plane1 = BasePlane(doc, "XY")
7547: stepName = "doc.ProfileSets.Add"
7548: ps2 = doc.ProfileSets.Add()
7549: stepName = "ps2.Profiles.Add"
7550: profile3 = ps2.Profiles.Add(plane1)
7551: stepName = "profile3.Lines2d.AddBy2Points"
7552: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
7553: stepName = "profile3.Lines2d.AddBy2Points"
7554: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
7555: stepName = "profile3.Lines2d.AddBy2Points"
7556: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
7557: stepName = "profile3.Lines2d.AddBy2Points"
7558: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
7559: stepName = "profile3.Relations2d.AddKeypoint"
7560: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
7561: stepName = "profile3.Relations2d.AddKeypoint"
7562: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
7563: stepName = "profile3.Relations2d.AddKeypoint"
7564: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
7565: stepName = "profile3.Relations2d.AddKeypoint"
7566: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
7567: stepName = "profile3.Relations2d.AddFix"
7568: profile3.Relations2d.AddFix(line4)
7569: stepName = "profile3.Relations2d.AddFix"
7570: profile3.Relations2d.AddFix(line6)
7571: stepName = "profile3.Dimensions.Constraint"
7572: profile3.Dimensions.Constraint = False
7573: stepName = "profile3.Dimensions.AddLength"
7574: dimension8 = profile3.Dimensions.AddLength(line4)
7575: stepName = "profile3.Dimensions.AddLength"
7576: dimension9 = profile3.Dimensions.AddLength(line5)
7577: stepName = "profile3.End"
7578: validation10 = profile3.[End](12)
7579: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
7580: stepName = "profile3.Visible"
7581: profile3.Visible = False
7582: stepName = "doc.SetGlobalParameter"
7583: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
7584: stepName = "doc.SetGlobalParameter"
7585: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
7586: stepName = "doc.SetGlobalParameter"
7587: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
7588: stepName = "helpers.BodyVolume"
7589: volume11 = BodyVolume(doc)
7590: stepName = "doc.Models.AddBaseTab"
7591: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
7592: stepName = "helpers.CheckFeature"
7593: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
7594: stepName = "helpers.FaceAt"
7595: face12 = FaceAt(model, 0.01, 0.01, 0.002, 0, 0, 1)
7596: stepName = "doc.RefPlanes.AddParallelByDistance"
7597: plane13 = doc.RefPlanes.AddParallelByDistance(face12, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
7598: stepName = "doc.ProfileSets.Add"
7599: ps14 = doc.ProfileSets.Add()
7600: stepName = "ps14.Profiles.Add"
7601: profile15 = ps14.Profiles.Add(plane13)
7602: stepName = "profile15.Holes2d.Add"
7603: point16 = profile15.Holes2d.Add(Coordinate(profile15, 0.01, 0.01, 0.002, 0), Coordinate(profile15, 0.01, 0.01, 0.002, 1))
7604: stepName = "profile15.End"
7605: validation17 = profile15.[End](1)
7606: If CInt(validation17) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation17))
7607: stepName = "profile15.Visible"
7608: profile15.Visible = False
7609: stepName = "doc.HoleDataCollection.Add"
7610: holedata18 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.006, 0.0, 0.0, 0.0, 0.0, 0)
7611: stepName = "helpers.BodyVolume"
7612: volume20 = BodyVolume(doc)
7613: stepName = "model.Holes.AddThroughAll"
7614: hole19 = model.Holes.AddThroughAll(profile15, 1, holedata18)
7615: stepName = "helpers.CheckFeature"
7616: CheckFeature(doc, hole19, volume20, "change", "model.Holes.AddThroughAll", False)
7617: stepName = "helpers.BasePlane"
7618: plane21 = BasePlane(doc, "XY")
7619: stepName = "helpers.BodyVolume"
7620: volume23 = BodyVolume(doc)
7621: stepName = "model.Patterns.AddByRectangular"
7622: array107 = TypedArray("Hole", New Object() {hole19})
7623: pattern22 = model.Patterns.AddByRectangular(1, array107, plane21, 3, 1, 0.015, 0.015, 0, ApiConstant("PatternOffsetTypeConstants", "sePatternFixedOffset"), 0)
7624: stepName = "helpers.CheckFeature"
7625: CheckFeature(doc, pattern22, volume23, "change", "model.Patterns.AddByRectangular", False)
7626: stepName = "helpers.BasePlane"
7627: plane24 = BasePlane(doc, "YZ")
7628: stepName = "doc.RefPlanes.AddParallelByDistance"
7629: plane25 = doc.RefPlanes.AddParallelByDistance(plane24, 0.05, PlaneSide(plane24, 0, 2))
7630: stepName = "helpers.BasePlane"
7631: plane26 = BasePlane(doc, "YZ")
7632: stepName = "doc.RefPlanes.AddParallelByDistance"
7633: plane27 = doc.RefPlanes.AddParallelByDistance(plane26, 0.05, PlaneSide(plane26, 0, 2))
7634: stepName = "helpers.BodyVolume"
7635: volume29 = BodyVolume(doc)
7636: stepName = "model.MirrorCopies.Add"
7637: array108 = TypedArray("Object", New Object() {hole19, pattern22})
7638: mirror28 = model.MirrorCopies.Add(plane27, 2, array108)
7639: stepName = "helpers.CheckFeature"
7640: CheckFeature(doc, mirror28, volume29, "change", "model.MirrorCopies.Add", False)
            Case "S13d"
7642: stepName = "helpers.BasePlane"
7643: plane1 = BasePlane(doc, "XY")
7644: stepName = "doc.ProfileSets.Add"
7645: ps2 = doc.ProfileSets.Add()
7646: stepName = "ps2.Profiles.Add"
7647: profile3 = ps2.Profiles.Add(plane1)
7648: stepName = "profile3.Lines2d.AddBy2Points"
7649: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
7650: stepName = "profile3.Lines2d.AddBy2Points"
7651: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
7652: stepName = "profile3.Lines2d.AddBy2Points"
7653: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
7654: stepName = "profile3.Lines2d.AddBy2Points"
7655: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
7656: stepName = "profile3.Relations2d.AddKeypoint"
7657: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
7658: stepName = "profile3.Relations2d.AddKeypoint"
7659: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
7660: stepName = "profile3.Relations2d.AddKeypoint"
7661: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
7662: stepName = "profile3.Relations2d.AddKeypoint"
7663: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
7664: stepName = "profile3.Relations2d.AddFix"
7665: profile3.Relations2d.AddFix(line4)
7666: stepName = "profile3.Relations2d.AddFix"
7667: profile3.Relations2d.AddFix(line6)
7668: stepName = "profile3.Dimensions.Constraint"
7669: profile3.Dimensions.Constraint = False
7670: stepName = "profile3.Dimensions.AddLength"
7671: dimension8 = profile3.Dimensions.AddLength(line4)
7672: stepName = "profile3.Dimensions.AddLength"
7673: dimension9 = profile3.Dimensions.AddLength(line5)
7674: stepName = "profile3.End"
7675: validation10 = profile3.[End](12)
7676: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
7677: stepName = "profile3.Visible"
7678: profile3.Visible = False
7679: stepName = "doc.SetGlobalParameter"
7680: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
7681: stepName = "doc.SetGlobalParameter"
7682: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
7683: stepName = "doc.SetGlobalParameter"
7684: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
7685: stepName = "helpers.BodyVolume"
7686: volume11 = BodyVolume(doc)
7687: stepName = "doc.Models.AddBaseTab"
7688: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
7689: stepName = "helpers.CheckFeature"
7690: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
7691: stepName = "helpers.FaceAt"
7692: face12 = FaceAt(model, 0.01, 0.01, 0.002, 0, 0, 1)
7693: stepName = "doc.RefPlanes.AddParallelByDistance"
7694: plane13 = doc.RefPlanes.AddParallelByDistance(face12, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
7695: stepName = "doc.ProfileSets.Add"
7696: ps14 = doc.ProfileSets.Add()
7697: stepName = "ps14.Profiles.Add"
7698: profile15 = ps14.Profiles.Add(plane13)
7699: stepName = "profile15.Holes2d.Add"
7700: point16 = profile15.Holes2d.Add(Coordinate(profile15, 0.01, 0.01, 0.002, 0), Coordinate(profile15, 0.01, 0.01, 0.002, 1))
7701: stepName = "profile15.End"
7702: validation17 = profile15.[End](1)
7703: If CInt(validation17) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation17))
7704: stepName = "profile15.Visible"
7705: profile15.Visible = False
7706: stepName = "doc.HoleDataCollection.Add"
7707: holedata18 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.006, 0.0, 0.0, 0.0, 0.0, 0)
7708: stepName = "helpers.BodyVolume"
7709: volume20 = BodyVolume(doc)
7710: stepName = "model.Holes.AddThroughAll"
7711: hole19 = model.Holes.AddThroughAll(profile15, 1, holedata18)
7712: stepName = "helpers.CheckFeature"
7713: CheckFeature(doc, hole19, volume20, "change", "model.Holes.AddThroughAll", False)
7714: stepName = "helpers.BasePlane"
7715: plane21 = BasePlane(doc, "XY")
7716: stepName = "helpers.BodyVolume"
7717: volume23 = BodyVolume(doc)
7718: stepName = "model.Patterns.AddByRectangular"
7719: array109 = TypedArray("Hole", New Object() {hole19})
7720: pattern22 = model.Patterns.AddByRectangular(1, array109, plane21, 3, 1, 0.015, 0.015, 0, ApiConstant("PatternOffsetTypeConstants", "sePatternFixedOffset"), 0)
7721: stepName = "helpers.CheckFeature"
7722: CheckFeature(doc, pattern22, volume23, "change", "model.Patterns.AddByRectangular", False)
7723: stepName = "helpers.BasePlane"
7724: plane24 = BasePlane(doc, "YZ")
7725: stepName = "doc.RefPlanes.AddParallelByDistance"
7726: plane25 = doc.RefPlanes.AddParallelByDistance(plane24, 0.05, PlaneSide(plane24, 0, 2))
7727: stepName = "helpers.BasePlane"
7728: plane26 = BasePlane(doc, "YZ")
7729: stepName = "doc.RefPlanes.AddParallelByDistance"
7730: plane27 = doc.RefPlanes.AddParallelByDistance(plane26, 0.05, PlaneSide(plane26, 0, 2))
7731: stepName = "helpers.BodyVolume"
7732: volume29 = BodyVolume(doc)
7733: stepName = "model.MirrorCopies.Add"
7734: array110 = TypedArray("Object", New Object() {hole19, pattern22})
7735: mirror28 = model.MirrorCopies.Add(plane27, 2, array110)
7736: stepName = "helpers.CheckFeature"
7737: CheckFeature(doc, mirror28, volume29, "change", "model.MirrorCopies.Add", False)
7738: stepName = "helpers.MakeFlatPattern"
7739: MakeFlatPattern(doc, model)
            Case "A01a"
7741: stepName = "helpers.Dependency"
7742: filename1 = Dependency("P01a")
7743: stepName = "doc.Occurrences.AddByFilename"
7744: occurrence2 = doc.Occurrences.AddByFilename(filename1)
7745: stepName = "helpers.ClearInitialRelations"
7746: ClearInitialRelations(occurrence2)
7747: stepName = "occurrence2.PutTransform"
7748: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
7749: stepName = "doc.Relations3d.AddGround"
7750: ground3 = doc.Relations3d.AddGround(occurrence2)
7751: stepName = "helpers.Dependency"
7752: filename4 = Dependency("P02a")
7753: stepName = "doc.Occurrences.AddByFilename"
7754: occurrence5 = doc.Occurrences.AddByFilename(filename4)
7755: stepName = "helpers.ClearInitialRelations"
7756: ClearInitialRelations(occurrence5)
7757: stepName = "occurrence5.PutTransform"
7758: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
7759: stepName = "helpers.CheckAssembly"
7760: CheckAssembly(doc, 2, 1, 0)
            Case "A01b"
7762: stepName = "helpers.Dependency"
7763: filename1 = Dependency("P01a")
7764: stepName = "doc.Occurrences.AddByFilename"
7765: occurrence2 = doc.Occurrences.AddByFilename(filename1)
7766: stepName = "helpers.ClearInitialRelations"
7767: ClearInitialRelations(occurrence2)
7768: stepName = "occurrence2.PutTransform"
7769: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
7770: stepName = "doc.Relations3d.AddGround"
7771: ground3 = doc.Relations3d.AddGround(occurrence2)
7772: stepName = "helpers.Dependency"
7773: filename4 = Dependency("P02a")
7774: stepName = "doc.Occurrences.AddByFilename"
7775: occurrence5 = doc.Occurrences.AddByFilename(filename4)
7776: stepName = "helpers.ClearInitialRelations"
7777: ClearInitialRelations(occurrence5)
7778: stepName = "occurrence5.PutTransform"
7779: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
7780: stepName = "ground3.Delete"
7781: ground3.Delete()
7782: stepName = "helpers.CheckAssembly"
7783: CheckAssembly(doc, 2, 0, 0)
            Case "A01c"
7785: stepName = "helpers.Dependency"
7786: filename1 = Dependency("P01a")
7787: stepName = "doc.Occurrences.AddByFilename"
7788: occurrence2 = doc.Occurrences.AddByFilename(filename1)
7789: stepName = "helpers.ClearInitialRelations"
7790: ClearInitialRelations(occurrence2)
7791: stepName = "occurrence2.PutTransform"
7792: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
7793: stepName = "doc.Relations3d.AddGround"
7794: ground3 = doc.Relations3d.AddGround(occurrence2)
7795: stepName = "helpers.Dependency"
7796: filename4 = Dependency("P02a")
7797: stepName = "doc.Occurrences.AddByFilename"
7798: occurrence5 = doc.Occurrences.AddByFilename(filename4)
7799: stepName = "helpers.ClearInitialRelations"
7800: ClearInitialRelations(occurrence5)
7801: stepName = "occurrence5.PutTransform"
7802: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
7803: stepName = "doc.Relations3d.AddGround"
7804: ground6 = doc.Relations3d.AddGround(occurrence5)
7805: stepName = "helpers.CheckAssembly"
7806: CheckAssembly(doc, 2, 2, 0)
            Case "A01d"
7808: stepName = "helpers.Dependency"
7809: filename1 = Dependency("P01a")
7810: stepName = "doc.Occurrences.AddByFilename"
7811: occurrence2 = doc.Occurrences.AddByFilename(filename1)
7812: stepName = "helpers.ClearInitialRelations"
7813: ClearInitialRelations(occurrence2)
7814: stepName = "occurrence2.PutTransform"
7815: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
7816: stepName = "doc.Relations3d.AddGround"
7817: ground3 = doc.Relations3d.AddGround(occurrence2)
7818: stepName = "helpers.Dependency"
7819: filename4 = Dependency("P02a")
7820: stepName = "doc.Occurrences.AddByFilename"
7821: occurrence5 = doc.Occurrences.AddByFilename(filename4)
7822: stepName = "helpers.ClearInitialRelations"
7823: ClearInitialRelations(occurrence5)
7824: stepName = "occurrence5.PutTransform"
7825: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
7826: stepName = "occurrence5.Visible"
7827: occurrence5.Visible = False
7828: stepName = "helpers.CheckAssembly"
7829: CheckAssembly(doc, 2, 1, 0)
            Case "A01e"
7831: stepName = "helpers.Dependency"
7832: filename1 = Dependency("P01a")
7833: stepName = "doc.Occurrences.AddByFilename"
7834: occurrence2 = doc.Occurrences.AddByFilename(filename1)
7835: stepName = "helpers.ClearInitialRelations"
7836: ClearInitialRelations(occurrence2)
7837: stepName = "occurrence2.PutTransform"
7838: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
7839: stepName = "doc.Relations3d.AddGround"
7840: ground3 = doc.Relations3d.AddGround(occurrence2)
7841: stepName = "helpers.Dependency"
7842: filename4 = Dependency("P02a")
7843: stepName = "doc.Occurrences.AddByFilename"
7844: occurrence5 = doc.Occurrences.AddByFilename(filename4)
7845: stepName = "helpers.ClearInitialRelations"
7846: ClearInitialRelations(occurrence5)
7847: stepName = "occurrence5.PutTransform"
7848: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
7849: stepName = "helpers.SuppressOccurrence"
7850: SuppressOccurrence(occurrence5, True)
7851: stepName = "helpers.CheckAssembly"
7852: CheckAssembly(doc, 1, 1, 0)
            Case "A02a"
7854: stepName = "helpers.Dependency"
7855: filename1 = Dependency("P01a")
7856: stepName = "doc.Occurrences.AddByFilename"
7857: occurrence2 = doc.Occurrences.AddByFilename(filename1)
7858: stepName = "helpers.ClearInitialRelations"
7859: ClearInitialRelations(occurrence2)
7860: stepName = "occurrence2.PutTransform"
7861: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
7862: stepName = "doc.Relations3d.AddGround"
7863: ground3 = doc.Relations3d.AddGround(occurrence2)
7864: stepName = "helpers.Dependency"
7865: filename4 = Dependency("P02a")
7866: stepName = "doc.Occurrences.AddByFilename"
7867: occurrence5 = doc.Occurrences.AddByFilename(filename4)
7868: stepName = "helpers.ClearInitialRelations"
7869: ClearInitialRelations(occurrence5)
7870: stepName = "occurrence5.PutTransform"
7871: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
7872: stepName = "occurrence5.OccurrenceDocument.Models.Item"
7873: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
7874: stepName = "helpers.FaceAt"
7875: face7 = FaceAt(componentmodel6, 0.025, 0.0, 0.0, 0, 0, -1)
7876: stepName = "doc.CreateReference"
7877: reference8 = doc.CreateReference(occurrence5, face7)
7878: stepName = "occurrence2.OccurrenceDocument.Models.Item"
7879: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
7880: stepName = "helpers.FaceAt"
7881: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.01, 0, 0, 1)
7882: stepName = "doc.CreateReference"
7883: reference11 = doc.CreateReference(occurrence2, face10)
7884: stepName = "doc.Relations3d.AddPlanar"
7885: array111 = TypedArray("Double", New Object() {0.025, 0.0, 0.0})
7886: array112 = TypedArray("Double", New Object() {0.0, 0.0, 0.01})
7887: relation12 = doc.Relations3d.AddPlanar(reference8, reference11, False, array111, array112)
7888: stepName = "relation12.FixedOffset"
7889: relation12.FixedOffset = True
7890: stepName = "relation12.Offset"
7891: relation12.Offset = 0.0
7892: stepName = "relation12.NormalsAligned"
7893: relation12.NormalsAligned = False
7894: stepName = "helpers.CheckJoint"
7895: CheckJoint(relation12, "planar", 0.0, 0.0, False)
7896: stepName = "helpers.CheckAssembly"
7897: CheckAssembly(doc, 2, 2, 1)
            Case "A02b"
7899: stepName = "helpers.Dependency"
7900: filename1 = Dependency("P01a")
7901: stepName = "doc.Occurrences.AddByFilename"
7902: occurrence2 = doc.Occurrences.AddByFilename(filename1)
7903: stepName = "helpers.ClearInitialRelations"
7904: ClearInitialRelations(occurrence2)
7905: stepName = "occurrence2.PutTransform"
7906: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
7907: stepName = "doc.Relations3d.AddGround"
7908: ground3 = doc.Relations3d.AddGround(occurrence2)
7909: stepName = "helpers.Dependency"
7910: filename4 = Dependency("P02a")
7911: stepName = "doc.Occurrences.AddByFilename"
7912: occurrence5 = doc.Occurrences.AddByFilename(filename4)
7913: stepName = "helpers.ClearInitialRelations"
7914: ClearInitialRelations(occurrence5)
7915: stepName = "occurrence5.PutTransform"
7916: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
7917: stepName = "occurrence5.OccurrenceDocument.Models.Item"
7918: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
7919: stepName = "helpers.FaceAt"
7920: face7 = FaceAt(componentmodel6, 0.025, 0.0, 0.0, 0, 0, -1)
7921: stepName = "doc.CreateReference"
7922: reference8 = doc.CreateReference(occurrence5, face7)
7923: stepName = "occurrence2.OccurrenceDocument.Models.Item"
7924: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
7925: stepName = "helpers.FaceAt"
7926: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.01, 0, 0, 1)
7927: stepName = "doc.CreateReference"
7928: reference11 = doc.CreateReference(occurrence2, face10)
7929: stepName = "doc.Relations3d.AddPlanar"
7930: array113 = TypedArray("Double", New Object() {0.025, 0.0, 0.0})
7931: array114 = TypedArray("Double", New Object() {0.0, 0.0, 0.01})
7932: relation12 = doc.Relations3d.AddPlanar(reference8, reference11, False, array113, array114)
7933: stepName = "relation12.FixedOffset"
7934: relation12.FixedOffset = True
7935: stepName = "relation12.Offset"
7936: relation12.Offset = 0.005
7937: stepName = "relation12.NormalsAligned"
7938: relation12.NormalsAligned = False
7939: stepName = "helpers.CheckJoint"
7940: CheckJoint(relation12, "planar", 0.005, 0.0, False)
7941: stepName = "helpers.CheckAssembly"
7942: CheckAssembly(doc, 2, 2, 1)
            Case "A03a"
7944: stepName = "helpers.Dependency"
7945: filename1 = Dependency("P01a")
7946: stepName = "doc.Occurrences.AddByFilename"
7947: occurrence2 = doc.Occurrences.AddByFilename(filename1)
7948: stepName = "helpers.ClearInitialRelations"
7949: ClearInitialRelations(occurrence2)
7950: stepName = "occurrence2.PutTransform"
7951: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
7952: stepName = "doc.Relations3d.AddGround"
7953: ground3 = doc.Relations3d.AddGround(occurrence2)
7954: stepName = "helpers.Dependency"
7955: filename4 = Dependency("P02a")
7956: stepName = "doc.Occurrences.AddByFilename"
7957: occurrence5 = doc.Occurrences.AddByFilename(filename4)
7958: stepName = "helpers.ClearInitialRelations"
7959: ClearInitialRelations(occurrence5)
7960: stepName = "occurrence5.PutTransform"
7961: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
7962: stepName = "occurrence5.OccurrenceDocument.Models.Item"
7963: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
7964: stepName = "helpers.FaceAt"
7965: face7 = FaceAt(componentmodel6, 0.025, 0.0, 0.0, 0, 0, -1)
7966: stepName = "doc.CreateReference"
7967: reference8 = doc.CreateReference(occurrence5, face7)
7968: stepName = "occurrence2.OccurrenceDocument.Models.Item"
7969: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
7970: stepName = "helpers.FaceAt"
7971: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.0, 0, 0, -1)
7972: stepName = "doc.CreateReference"
7973: reference11 = doc.CreateReference(occurrence2, face10)
7974: stepName = "doc.Relations3d.AddPlanar"
7975: array115 = TypedArray("Double", New Object() {0.025, 0.0, 0.0})
7976: array116 = TypedArray("Double", New Object() {0.0, 0.0, 0.0})
7977: relation12 = doc.Relations3d.AddPlanar(reference8, reference11, True, array115, array116)
7978: stepName = "relation12.FixedOffset"
7979: relation12.FixedOffset = True
7980: stepName = "relation12.Offset"
7981: relation12.Offset = 0.0
7982: stepName = "relation12.NormalsAligned"
7983: relation12.NormalsAligned = True
7984: stepName = "helpers.CheckJoint"
7985: CheckJoint(relation12, "planar", 0.0, 0.0, True)
7986: stepName = "helpers.CheckAssembly"
7987: CheckAssembly(doc, 2, 2, 1)
            Case "A03b"
7989: stepName = "helpers.Dependency"
7990: filename1 = Dependency("P01a")
7991: stepName = "doc.Occurrences.AddByFilename"
7992: occurrence2 = doc.Occurrences.AddByFilename(filename1)
7993: stepName = "helpers.ClearInitialRelations"
7994: ClearInitialRelations(occurrence2)
7995: stepName = "occurrence2.PutTransform"
7996: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
7997: stepName = "doc.Relations3d.AddGround"
7998: ground3 = doc.Relations3d.AddGround(occurrence2)
7999: stepName = "helpers.Dependency"
8000: filename4 = Dependency("P02a")
8001: stepName = "doc.Occurrences.AddByFilename"
8002: occurrence5 = doc.Occurrences.AddByFilename(filename4)
8003: stepName = "helpers.ClearInitialRelations"
8004: ClearInitialRelations(occurrence5)
8005: stepName = "occurrence5.PutTransform"
8006: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
8007: stepName = "occurrence5.OccurrenceDocument.Models.Item"
8008: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
8009: stepName = "helpers.FaceAt"
8010: face7 = FaceAt(componentmodel6, 0.025, 0.0, 0.0, 0, 0, -1)
8011: stepName = "doc.CreateReference"
8012: reference8 = doc.CreateReference(occurrence5, face7)
8013: stepName = "occurrence2.OccurrenceDocument.Models.Item"
8014: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
8015: stepName = "helpers.FaceAt"
8016: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.0, 0, 0, -1)
8017: stepName = "doc.CreateReference"
8018: reference11 = doc.CreateReference(occurrence2, face10)
8019: stepName = "doc.Relations3d.AddPlanar"
8020: array117 = TypedArray("Double", New Object() {0.025, 0.0, 0.0})
8021: array118 = TypedArray("Double", New Object() {0.0, 0.0, 0.0})
8022: relation12 = doc.Relations3d.AddPlanar(reference8, reference11, True, array117, array118)
8023: stepName = "relation12.FixedOffset"
8024: relation12.FixedOffset = True
8025: stepName = "relation12.Offset"
8026: relation12.Offset = 0.005
8027: stepName = "relation12.NormalsAligned"
8028: relation12.NormalsAligned = True
8029: stepName = "helpers.CheckJoint"
8030: CheckJoint(relation12, "planar", 0.005, 0.0, True)
8031: stepName = "helpers.CheckAssembly"
8032: CheckAssembly(doc, 2, 2, 1)
            Case "A04a"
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
8045: filename4 = Dependency("P02a")
8046: stepName = "doc.Occurrences.AddByFilename"
8047: occurrence5 = doc.Occurrences.AddByFilename(filename4)
8048: stepName = "helpers.ClearInitialRelations"
8049: ClearInitialRelations(occurrence5)
8050: stepName = "occurrence5.PutTransform"
8051: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
8052: stepName = "occurrence2.OccurrenceDocument.Models.Item"
8053: componentmodel6 = occurrence2.OccurrenceDocument.Models.Item(1)
8054: stepName = "helpers.FaceAt"
8055: face7 = FaceAt(componentmodel6, 0.0, 0.0, 0.01, 0, 0, 1)
8056: stepName = "doc.CreateReference"
8057: reference8 = doc.CreateReference(occurrence2, face7)
8058: stepName = "occurrence5.OccurrenceDocument.Models.Item"
8059: componentmodel9 = occurrence5.OccurrenceDocument.Models.Item(1)
8060: stepName = "helpers.FaceAt"
8061: face10 = FaceAt(componentmodel9, 0.025, 0.0, 0.04, 0, 0, 1)
8062: stepName = "doc.CreateReference"
8063: reference11 = doc.CreateReference(occurrence5, face10)
8064: stepName = "doc.Relations3d.AddAngular"
8065: relation12 = doc.Relations3d.AddAngular(reference8, reference11, False, False, occurrence2, occurrence5, 0.5235987755982988, True, True, True)
8066: stepName = "helpers.CheckJoint"
8067: CheckJoint(relation12, "angular", 0.0, 0.5235987755982988, False)
8068: stepName = "helpers.CheckAssembly"
8069: CheckAssembly(doc, 2, 2, 1)
            Case "A04b"
8071: stepName = "helpers.Dependency"
8072: filename1 = Dependency("P01a")
8073: stepName = "doc.Occurrences.AddByFilename"
8074: occurrence2 = doc.Occurrences.AddByFilename(filename1)
8075: stepName = "helpers.ClearInitialRelations"
8076: ClearInitialRelations(occurrence2)
8077: stepName = "occurrence2.PutTransform"
8078: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
8079: stepName = "doc.Relations3d.AddGround"
8080: ground3 = doc.Relations3d.AddGround(occurrence2)
8081: stepName = "helpers.Dependency"
8082: filename4 = Dependency("P02a")
8083: stepName = "doc.Occurrences.AddByFilename"
8084: occurrence5 = doc.Occurrences.AddByFilename(filename4)
8085: stepName = "helpers.ClearInitialRelations"
8086: ClearInitialRelations(occurrence5)
8087: stepName = "occurrence5.PutTransform"
8088: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
8089: stepName = "occurrence2.OccurrenceDocument.Models.Item"
8090: componentmodel6 = occurrence2.OccurrenceDocument.Models.Item(1)
8091: stepName = "helpers.FaceAt"
8092: face7 = FaceAt(componentmodel6, 0.0, 0.0, 0.01, 0, 0, 1)
8093: stepName = "doc.CreateReference"
8094: reference8 = doc.CreateReference(occurrence2, face7)
8095: stepName = "occurrence5.OccurrenceDocument.Models.Item"
8096: componentmodel9 = occurrence5.OccurrenceDocument.Models.Item(1)
8097: stepName = "helpers.FaceAt"
8098: face10 = FaceAt(componentmodel9, 0.025, 0.0, 0.04, 0, 0, 1)
8099: stepName = "doc.CreateReference"
8100: reference11 = doc.CreateReference(occurrence5, face10)
8101: stepName = "doc.Relations3d.AddAngular"
8102: relation12 = doc.Relations3d.AddAngular(reference8, reference11, False, False, occurrence2, occurrence5, 0.7853981633974483, True, True, True)
8103: stepName = "helpers.CheckJoint"
8104: CheckJoint(relation12, "angular", 0.0, 0.7853981633974483, False)
8105: stepName = "helpers.CheckAssembly"
8106: CheckAssembly(doc, 2, 2, 1)
            Case "A05a"
8108: stepName = "helpers.Dependency"
8109: filename1 = Dependency("P03a")
8110: stepName = "doc.Occurrences.AddByFilename"
8111: occurrence2 = doc.Occurrences.AddByFilename(filename1)
8112: stepName = "helpers.ClearInitialRelations"
8113: ClearInitialRelations(occurrence2)
8114: stepName = "occurrence2.PutTransform"
8115: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
8116: stepName = "doc.Relations3d.AddGround"
8117: ground3 = doc.Relations3d.AddGround(occurrence2)
8118: stepName = "helpers.Dependency"
8119: filename4 = Dependency("P16a")
8120: stepName = "doc.Occurrences.AddByFilename"
8121: occurrence5 = doc.Occurrences.AddByFilename(filename4)
8122: stepName = "helpers.ClearInitialRelations"
8123: ClearInitialRelations(occurrence5)
8124: stepName = "occurrence5.PutTransform"
8125: occurrence5.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
8126: stepName = "occurrence5.OccurrenceDocument.Models.Item"
8127: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
8128: stepName = "helpers.CurvedEdgeAt"
8129: edge7 = CurvedEdgeAt(componentmodel6, 0.0025, 0.0, 0.0, 0, 1, 0)
8130: stepName = "doc.CreateReference"
8131: reference8 = doc.CreateReference(occurrence5, edge7)
8132: stepName = "occurrence2.OccurrenceDocument.Models.Item"
8133: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
8134: stepName = "helpers.CurvedEdgeAt"
8135: edge10 = CurvedEdgeAt(componentmodel9, 0.0025, 0.0, 0.01, 0, 1, 0)
8136: stepName = "doc.CreateReference"
8137: reference11 = doc.CreateReference(occurrence2, edge10)
8138: stepName = "occurrence5.OccurrenceDocument.Models.Item"
8139: componentmodel12 = occurrence5.OccurrenceDocument.Models.Item(1)
8140: stepName = "helpers.FaceAt"
8141: face13 = FaceAt(componentmodel12, 0.0025, 0.0, 0.0, 1, 0, 0)
8142: stepName = "doc.CreateReference"
8143: reference14 = doc.CreateReference(occurrence5, face13)
8144: stepName = "occurrence2.OccurrenceDocument.Models.Item"
8145: componentmodel15 = occurrence2.OccurrenceDocument.Models.Item(1)
8146: stepName = "helpers.FaceAt"
8147: face16 = FaceAt(componentmodel15, 0.0025, 0.0, 0.01, -1, 0, 0)
8148: stepName = "doc.CreateReference"
8149: reference17 = doc.CreateReference(occurrence2, face16)
8150: stepName = "doc.Relations3d.AddAxial"
8151: axial18 = doc.Relations3d.AddAxial(reference14, reference17, False)
8152: stepName = "occurrence5.OccurrenceDocument.Models.Item"
8153: componentmodel19 = occurrence5.OccurrenceDocument.Models.Item(1)
8154: stepName = "helpers.FaceAt"
8155: face20 = FaceAt(componentmodel19, 0.0025, 0.0, 0.0, 0, 0, -1)
8156: stepName = "doc.CreateReference"
8157: reference21 = doc.CreateReference(occurrence5, face20)
8158: stepName = "occurrence2.OccurrenceDocument.Models.Item"
8159: componentmodel22 = occurrence2.OccurrenceDocument.Models.Item(1)
8160: stepName = "helpers.FaceAt"
8161: face23 = FaceAt(componentmodel22, 0.0025, 0.0, 0.01, 0, 0, 1)
8162: stepName = "doc.CreateReference"
8163: reference24 = doc.CreateReference(occurrence2, face23)
8164: stepName = "doc.Relations3d.AddPlanar"
8165: array119 = TypedArray("Double", New Object() {0.0025, 0.0, 0.0})
8166: array120 = TypedArray("Double", New Object() {0.0025, 0.0, 0.01})
8167: relation25 = doc.Relations3d.AddPlanar(reference21, reference24, False, array119, array120)
8168: stepName = "relation25.FixedOffset"
8169: relation25.FixedOffset = True
8170: stepName = "relation25.Offset"
8171: relation25.Offset = 0.0
8172: stepName = "relation25.NormalsAligned"
8173: relation25.NormalsAligned = False
8174: stepName = "helpers.CheckJoint"
8175: CheckJoint(axial18, "axial", 0.0, 0.0, False)
8176: stepName = "helpers.CheckJoint"
8177: CheckJoint(relation25, "planar", 0.0, 0.0, False)
8178: stepName = "helpers.CheckAssembly"
8179: CheckAssembly(doc, 2, 3, 2)
            Case "A05b"
8181: stepName = "helpers.Dependency"
8182: filename1 = Dependency("P03a")
8183: stepName = "doc.Occurrences.AddByFilename"
8184: occurrence2 = doc.Occurrences.AddByFilename(filename1)
8185: stepName = "helpers.ClearInitialRelations"
8186: ClearInitialRelations(occurrence2)
8187: stepName = "occurrence2.PutTransform"
8188: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
8189: stepName = "doc.Relations3d.AddGround"
8190: ground3 = doc.Relations3d.AddGround(occurrence2)
8191: stepName = "helpers.Dependency"
8192: filename4 = Dependency("P16a")
8193: stepName = "doc.Occurrences.AddByFilename"
8194: occurrence5 = doc.Occurrences.AddByFilename(filename4)
8195: stepName = "helpers.ClearInitialRelations"
8196: ClearInitialRelations(occurrence5)
8197: stepName = "occurrence5.PutTransform"
8198: occurrence5.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
8199: stepName = "occurrence5.OccurrenceDocument.Models.Item"
8200: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
8201: stepName = "helpers.CurvedEdgeAt"
8202: edge7 = CurvedEdgeAt(componentmodel6, 0.0025, 0.0, 0.0, 0, 1, 0)
8203: stepName = "doc.CreateReference"
8204: reference8 = doc.CreateReference(occurrence5, edge7)
8205: stepName = "occurrence2.OccurrenceDocument.Models.Item"
8206: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
8207: stepName = "helpers.CurvedEdgeAt"
8208: edge10 = CurvedEdgeAt(componentmodel9, 0.0025, 0.0, 0.01, 0, 1, 0)
8209: stepName = "doc.CreateReference"
8210: reference11 = doc.CreateReference(occurrence2, edge10)
8211: stepName = "occurrence5.OccurrenceDocument.Models.Item"
8212: componentmodel12 = occurrence5.OccurrenceDocument.Models.Item(1)
8213: stepName = "helpers.FaceAt"
8214: face13 = FaceAt(componentmodel12, 0.0025, 0.0, 0.0, 1, 0, 0)
8215: stepName = "doc.CreateReference"
8216: reference14 = doc.CreateReference(occurrence5, face13)
8217: stepName = "occurrence2.OccurrenceDocument.Models.Item"
8218: componentmodel15 = occurrence2.OccurrenceDocument.Models.Item(1)
8219: stepName = "helpers.FaceAt"
8220: face16 = FaceAt(componentmodel15, 0.0025, 0.0, 0.01, -1, 0, 0)
8221: stepName = "doc.CreateReference"
8222: reference17 = doc.CreateReference(occurrence2, face16)
8223: stepName = "doc.Relations3d.AddAxial"
8224: axial18 = doc.Relations3d.AddAxial(reference14, reference17, False)
8225: stepName = "occurrence5.OccurrenceDocument.Models.Item"
8226: componentmodel19 = occurrence5.OccurrenceDocument.Models.Item(1)
8227: stepName = "helpers.FaceAt"
8228: face20 = FaceAt(componentmodel19, 0.0025, 0.0, 0.0, 0, 0, -1)
8229: stepName = "doc.CreateReference"
8230: reference21 = doc.CreateReference(occurrence5, face20)
8231: stepName = "occurrence2.OccurrenceDocument.Models.Item"
8232: componentmodel22 = occurrence2.OccurrenceDocument.Models.Item(1)
8233: stepName = "helpers.FaceAt"
8234: face23 = FaceAt(componentmodel22, 0.0025, 0.0, 0.01, 0, 0, 1)
8235: stepName = "doc.CreateReference"
8236: reference24 = doc.CreateReference(occurrence2, face23)
8237: stepName = "doc.Relations3d.AddPlanar"
8238: array121 = TypedArray("Double", New Object() {0.0025, 0.0, 0.0})
8239: array122 = TypedArray("Double", New Object() {0.0025, 0.0, 0.01})
8240: relation25 = doc.Relations3d.AddPlanar(reference21, reference24, False, array121, array122)
8241: stepName = "relation25.FixedOffset"
8242: relation25.FixedOffset = True
8243: stepName = "relation25.Offset"
8244: relation25.Offset = 0.002
8245: stepName = "relation25.NormalsAligned"
8246: relation25.NormalsAligned = False
8247: stepName = "helpers.CheckJoint"
8248: CheckJoint(axial18, "axial", 0.0, 0.0, False)
8249: stepName = "helpers.CheckJoint"
8250: CheckJoint(relation25, "planar", 0.002, 0.0, False)
8251: stepName = "helpers.CheckAssembly"
8252: CheckAssembly(doc, 2, 3, 2)
            Case "A06a"
8254: stepName = "helpers.Dependency"
8255: filename1 = Dependency("P01a")
8256: stepName = "doc.Occurrences.AddByFilename"
8257: occurrence2 = doc.Occurrences.AddByFilename(filename1)
8258: stepName = "helpers.ClearInitialRelations"
8259: ClearInitialRelations(occurrence2)
8260: stepName = "occurrence2.PutTransform"
8261: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
8262: stepName = "doc.Relations3d.AddGround"
8263: ground3 = doc.Relations3d.AddGround(occurrence2)
8264: stepName = "helpers.Dependency"
8265: filename4 = Dependency("P16a")
8266: stepName = "doc.Occurrences.AddByFilename"
8267: occurrence5 = doc.Occurrences.AddByFilename(filename4)
8268: stepName = "helpers.ClearInitialRelations"
8269: ClearInitialRelations(occurrence5)
8270: stepName = "occurrence5.PutTransform"
8271: occurrence5.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
8272: stepName = "occurrence5.OccurrenceDocument.Models.Item"
8273: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
8274: stepName = "helpers.FaceAt"
8275: face7 = FaceAt(componentmodel6, 0.0025, 0.0, 0.01, 1, 0, 0)
8276: stepName = "doc.CreateReference"
8277: reference8 = doc.CreateReference(occurrence5, face7)
8278: stepName = "occurrence2.OccurrenceDocument.Models.Item"
8279: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
8280: stepName = "helpers.FaceAt"
8281: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.01, 0, 0, 1)
8282: stepName = "doc.CreateReference"
8283: reference11 = doc.CreateReference(occurrence2, face10)
8284: stepName = "doc.Relations3d.AddTangent"
8285: array123 = TypedArray("Double", New Object() {0.0025, 0.0, 0.01})
8286: array124 = TypedArray("Double", New Object() {0.0, 0.0, 0.01})
8287: relation12 = doc.Relations3d.AddTangent(reference8, reference11, array123, array124, 0.0, True)
8288: stepName = "helpers.CheckJoint"
8289: CheckJoint(relation12, "tangent", 0.0, 0.0, False)
8290: stepName = "helpers.CheckAssembly"
8291: CheckAssembly(doc, 2, 2, 1)
            Case "A06b"
8293: stepName = "helpers.Dependency"
8294: filename1 = Dependency("P01a")
8295: stepName = "doc.Occurrences.AddByFilename"
8296: occurrence2 = doc.Occurrences.AddByFilename(filename1)
8297: stepName = "helpers.ClearInitialRelations"
8298: ClearInitialRelations(occurrence2)
8299: stepName = "occurrence2.PutTransform"
8300: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
8301: stepName = "doc.Relations3d.AddGround"
8302: ground3 = doc.Relations3d.AddGround(occurrence2)
8303: stepName = "helpers.Dependency"
8304: filename4 = Dependency("P16a")
8305: stepName = "doc.Occurrences.AddByFilename"
8306: occurrence5 = doc.Occurrences.AddByFilename(filename4)
8307: stepName = "helpers.ClearInitialRelations"
8308: ClearInitialRelations(occurrence5)
8309: stepName = "occurrence5.PutTransform"
8310: occurrence5.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
8311: stepName = "occurrence5.OccurrenceDocument.Models.Item"
8312: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
8313: stepName = "helpers.FaceAt"
8314: face7 = FaceAt(componentmodel6, 0.0025, 0.0, 0.01, 1, 0, 0)
8315: stepName = "doc.CreateReference"
8316: reference8 = doc.CreateReference(occurrence5, face7)
8317: stepName = "occurrence2.OccurrenceDocument.Models.Item"
8318: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
8319: stepName = "helpers.FaceAt"
8320: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.01, 0, 0, 1)
8321: stepName = "doc.CreateReference"
8322: reference11 = doc.CreateReference(occurrence2, face10)
8323: stepName = "doc.Relations3d.AddTangent"
8324: array125 = TypedArray("Double", New Object() {0.0025, 0.0, 0.01})
8325: array126 = TypedArray("Double", New Object() {0.0, 0.0, 0.01})
8326: relation12 = doc.Relations3d.AddTangent(reference8, reference11, array125, array126, 0.0, False)
8327: stepName = "helpers.CheckJoint"
8328: CheckJoint(relation12, "tangent", 0.0, 0.0, False)
8329: stepName = "helpers.CheckAssembly"
8330: CheckAssembly(doc, 2, 2, 1)
            Case "A07a"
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
8343: filename4 = Dependency("P02a")
8344: stepName = "doc.Occurrences.AddByFilename"
8345: occurrence5 = doc.Occurrences.AddByFilename(filename4)
8346: stepName = "helpers.ClearInitialRelations"
8347: ClearInitialRelations(occurrence5)
8348: stepName = "occurrence5.PutTransform"
8349: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
8350: stepName = "helpers.PatternOccurrence"
8351: PatternOccurrence(doc, occurrence5, "linear", 3, 0.07, "X")
8352: stepName = "helpers.CheckPlacements"
8353: array127 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 70.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 140.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 210.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0})
8354: CheckPlacements(doc, array127)
8355: stepName = "helpers.CheckDistinctOccurrences"
8356: CheckDistinctOccurrences(doc, 4)
8357: stepName = "helpers.CheckAssembly"
8358: CheckAssembly(doc, -1, 1, 0)
            Case "A07b"
8360: stepName = "helpers.Dependency"
8361: filename1 = Dependency("P01a")
8362: stepName = "doc.Occurrences.AddByFilename"
8363: occurrence2 = doc.Occurrences.AddByFilename(filename1)
8364: stepName = "helpers.ClearInitialRelations"
8365: ClearInitialRelations(occurrence2)
8366: stepName = "occurrence2.PutTransform"
8367: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
8368: stepName = "doc.Relations3d.AddGround"
8369: ground3 = doc.Relations3d.AddGround(occurrence2)
8370: stepName = "helpers.Dependency"
8371: filename4 = Dependency("P02a")
8372: stepName = "doc.Occurrences.AddByFilename"
8373: occurrence5 = doc.Occurrences.AddByFilename(filename4)
8374: stepName = "helpers.ClearInitialRelations"
8375: ClearInitialRelations(occurrence5)
8376: stepName = "occurrence5.PutTransform"
8377: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
8378: stepName = "helpers.PatternOccurrence"
8379: PatternOccurrence(doc, occurrence5, "linear", 4, 0.07, "X")
8380: stepName = "helpers.CheckPlacements"
8381: array128 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 70.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 140.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 210.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 280.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0})
8382: CheckPlacements(doc, array128)
8383: stepName = "helpers.CheckDistinctOccurrences"
8384: CheckDistinctOccurrences(doc, 5)
8385: stepName = "helpers.CheckAssembly"
8386: CheckAssembly(doc, -1, 1, 0)
            Case "A08a"
8388: stepName = "helpers.Dependency"
8389: filename1 = Dependency("P01a")
8390: stepName = "doc.Occurrences.AddByFilename"
8391: occurrence2 = doc.Occurrences.AddByFilename(filename1)
8392: stepName = "helpers.ClearInitialRelations"
8393: ClearInitialRelations(occurrence2)
8394: stepName = "occurrence2.PutTransform"
8395: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
8396: stepName = "doc.Relations3d.AddGround"
8397: ground3 = doc.Relations3d.AddGround(occurrence2)
8398: stepName = "helpers.Dependency"
8399: filename4 = Dependency("P02a")
8400: stepName = "doc.Occurrences.AddByFilename"
8401: occurrence5 = doc.Occurrences.AddByFilename(filename4)
8402: stepName = "helpers.ClearInitialRelations"
8403: ClearInitialRelations(occurrence5)
8404: stepName = "occurrence5.PutTransform"
8405: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
8406: stepName = "helpers.AssemblyState"
8407: array129 = TypedArray("Occurrence", New Object() {occurrence5})
8408: AssemblyState(doc, array129, "second", "master", True)
8409: stepName = "helpers.CheckAssembly"
8410: CheckAssembly(doc, 2, 1, 0)
            Case "A08b"
8412: stepName = "helpers.Dependency"
8413: filename1 = Dependency("P01a")
8414: stepName = "doc.Occurrences.AddByFilename"
8415: occurrence2 = doc.Occurrences.AddByFilename(filename1)
8416: stepName = "helpers.ClearInitialRelations"
8417: ClearInitialRelations(occurrence2)
8418: stepName = "occurrence2.PutTransform"
8419: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
8420: stepName = "doc.Relations3d.AddGround"
8421: ground3 = doc.Relations3d.AddGround(occurrence2)
8422: stepName = "helpers.Dependency"
8423: filename4 = Dependency("P02a")
8424: stepName = "doc.Occurrences.AddByFilename"
8425: occurrence5 = doc.Occurrences.AddByFilename(filename4)
8426: stepName = "helpers.ClearInitialRelations"
8427: ClearInitialRelations(occurrence5)
8428: stepName = "occurrence5.PutTransform"
8429: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
8430: stepName = "helpers.AssemblyState"
8431: array130 = TypedArray("Occurrence", New Object() {occurrence5})
8432: AssemblyState(doc, array130, "second", "second", True)
8433: stepName = "helpers.CheckAssembly"
8434: CheckAssembly(doc, 1, 1, 0)
            Case "A09a"
8436: stepName = "helpers.Dependency"
8437: filename1 = Dependency("P01a")
8438: stepName = "doc.Occurrences.AddByFilename"
8439: occurrence2 = doc.Occurrences.AddByFilename(filename1)
8440: stepName = "helpers.ClearInitialRelations"
8441: ClearInitialRelations(occurrence2)
8442: stepName = "occurrence2.PutTransform"
8443: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
8444: stepName = "doc.Relations3d.AddGround"
8445: ground3 = doc.Relations3d.AddGround(occurrence2)
8446: stepName = "helpers.Dependency"
8447: filename4 = Dependency("P02a")
8448: stepName = "doc.Occurrences.AddByFilename"
8449: occurrence5 = doc.Occurrences.AddByFilename(filename4)
8450: stepName = "helpers.ClearInitialRelations"
8451: ClearInitialRelations(occurrence5)
8452: stepName = "occurrence5.PutTransform"
8453: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
8454: stepName = "helpers.AssemblyState"
8455: array131 = TypedArray("Occurrence", New Object() {occurrence5})
8456: AssemblyState(doc, array131, "View1", "Default", False)
8457: stepName = "helpers.CheckAssembly"
8458: CheckAssembly(doc, 2, 1, 0)
            Case "A09b"
8460: stepName = "helpers.Dependency"
8461: filename1 = Dependency("P01a")
8462: stepName = "doc.Occurrences.AddByFilename"
8463: occurrence2 = doc.Occurrences.AddByFilename(filename1)
8464: stepName = "helpers.ClearInitialRelations"
8465: ClearInitialRelations(occurrence2)
8466: stepName = "occurrence2.PutTransform"
8467: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
8468: stepName = "doc.Relations3d.AddGround"
8469: ground3 = doc.Relations3d.AddGround(occurrence2)
8470: stepName = "helpers.Dependency"
8471: filename4 = Dependency("P02a")
8472: stepName = "doc.Occurrences.AddByFilename"
8473: occurrence5 = doc.Occurrences.AddByFilename(filename4)
8474: stepName = "helpers.ClearInitialRelations"
8475: ClearInitialRelations(occurrence5)
8476: stepName = "occurrence5.PutTransform"
8477: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
8478: stepName = "helpers.AssemblyState"
8479: array132 = TypedArray("Occurrence", New Object() {occurrence5})
8480: AssemblyState(doc, array132, "View1", "View1", False)
8481: stepName = "helpers.CheckAssembly"
8482: CheckAssembly(doc, 2, 1, 0)
            Case "A10a"
8484: stepName = "helpers.Dependency"
8485: filename1 = Dependency("P01a")
8486: stepName = "doc.Occurrences.AddByFilename"
8487: occurrence2 = doc.Occurrences.AddByFilename(filename1)
8488: stepName = "helpers.ClearInitialRelations"
8489: ClearInitialRelations(occurrence2)
8490: stepName = "occurrence2.PutTransform"
8491: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
8492: stepName = "doc.Relations3d.AddGround"
8493: ground3 = doc.Relations3d.AddGround(occurrence2)
8494: stepName = "helpers.Dependency"
8495: filename4 = Dependency("P02a")
8496: stepName = "doc.Occurrences.AddByFilename"
8497: occurrence5 = doc.Occurrences.AddByFilename(filename4)
8498: stepName = "helpers.ClearInitialRelations"
8499: ClearInitialRelations(occurrence5)
8500: stepName = "occurrence5.PutTransform"
8501: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
8502: stepName = "helpers.ApplyAppearance"
8503: ApplyAppearance(doc, occurrence2, "blue", "occurrence")
8504: stepName = "helpers.CheckAssembly"
8505: CheckAssembly(doc, 2, 1, 0)
            Case "A10b"
8507: stepName = "helpers.Dependency"
8508: filename1 = Dependency("P01a")
8509: stepName = "doc.Occurrences.AddByFilename"
8510: occurrence2 = doc.Occurrences.AddByFilename(filename1)
8511: stepName = "helpers.ClearInitialRelations"
8512: ClearInitialRelations(occurrence2)
8513: stepName = "occurrence2.PutTransform"
8514: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
8515: stepName = "doc.Relations3d.AddGround"
8516: ground3 = doc.Relations3d.AddGround(occurrence2)
8517: stepName = "helpers.Dependency"
8518: filename4 = Dependency("P02a")
8519: stepName = "doc.Occurrences.AddByFilename"
8520: occurrence5 = doc.Occurrences.AddByFilename(filename4)
8521: stepName = "helpers.ClearInitialRelations"
8522: ClearInitialRelations(occurrence5)
8523: stepName = "occurrence5.PutTransform"
8524: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
8525: stepName = "helpers.ApplyAppearance"
8526: ApplyAppearance(doc, occurrence2, "green", "occurrence")
8527: stepName = "helpers.CheckAssembly"
8528: CheckAssembly(doc, 2, 1, 0)
            Case "A11a"
8530: stepName = "helpers.Dependency"
8531: filename1 = Dependency("P01a")
8532: stepName = "doc.Occurrences.AddByFilename"
8533: occurrence2 = doc.Occurrences.AddByFilename(filename1)
8534: stepName = "helpers.ClearInitialRelations"
8535: ClearInitialRelations(occurrence2)
8536: stepName = "occurrence2.PutTransform"
8537: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
8538: stepName = "doc.Relations3d.AddGround"
8539: ground3 = doc.Relations3d.AddGround(occurrence2)
8540: stepName = "helpers.Dependency"
8541: filename4 = Dependency("P01a")
8542: stepName = "doc.Occurrences.AddByFilename"
8543: occurrence5 = doc.Occurrences.AddByFilename(filename4)
8544: stepName = "helpers.ClearInitialRelations"
8545: ClearInitialRelations(occurrence5)
8546: stepName = "occurrence5.PutTransform"
8547: occurrence5.PutTransform(0.04, 0.0, 0.0, 0, 0, 1.5707963267948966)
8548: stepName = "helpers.CheckFree"
8549: CheckFree(occurrence5, "block2", "XYZ", "XYZ")
8550: stepName = "helpers.CheckPlacements"
8551: array133 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 40.0, 0.0, 0.0, 0.0, -1.0, 0.0, 1.0, 0.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0})
8552: CheckPlacements(doc, array133)
8553: stepName = "helpers.CheckAssembly"
8554: CheckAssembly(doc, 2, 1, 0)
            Case "A11b"
8556: stepName = "helpers.Dependency"
8557: filename1 = Dependency("P01a")
8558: stepName = "doc.Occurrences.AddByFilename"
8559: occurrence2 = doc.Occurrences.AddByFilename(filename1)
8560: stepName = "helpers.ClearInitialRelations"
8561: ClearInitialRelations(occurrence2)
8562: stepName = "occurrence2.PutTransform"
8563: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
8564: stepName = "doc.Relations3d.AddGround"
8565: ground3 = doc.Relations3d.AddGround(occurrence2)
8566: stepName = "helpers.Dependency"
8567: filename4 = Dependency("P01a")
8568: stepName = "doc.Occurrences.AddByFilename"
8569: occurrence5 = doc.Occurrences.AddByFilename(filename4)
8570: stepName = "helpers.ClearInitialRelations"
8571: ClearInitialRelations(occurrence5)
8572: stepName = "occurrence5.PutTransform"
8573: occurrence5.PutTransform(0.04, 0.0, 0.02, 3.141592653589793, 0, 0)
8574: stepName = "helpers.CheckFree"
8575: CheckFree(occurrence5, "block2", "XYZ", "XYZ")
8576: stepName = "helpers.CheckPlacements"
8577: array134 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 40.0, 0.0, 20.0, 1.0, 0.0, 0.0, 0.0, -1.0, 0.0, 0.0, 0.0, -1.0, 1.0, 1.0})
8578: CheckPlacements(doc, array134)
8579: stepName = "helpers.CheckAssembly"
8580: CheckAssembly(doc, 2, 1, 0)
            Case "A11c"
8582: stepName = "helpers.Dependency"
8583: filename1 = Dependency("P01a")
8584: stepName = "doc.Occurrences.AddByFilename"
8585: occurrence2 = doc.Occurrences.AddByFilename(filename1)
8586: stepName = "helpers.ClearInitialRelations"
8587: ClearInitialRelations(occurrence2)
8588: stepName = "occurrence2.PutTransform"
8589: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
8590: stepName = "doc.Relations3d.AddGround"
8591: ground3 = doc.Relations3d.AddGround(occurrence2)
8592: stepName = "helpers.Dependency"
8593: filename4 = Dependency("P01a")
8594: stepName = "doc.Occurrences.AddByFilename"
8595: occurrence5 = doc.Occurrences.AddByFilename(filename4)
8596: stepName = "helpers.ClearInitialRelations"
8597: ClearInitialRelations(occurrence5)
8598: stepName = "occurrence5.PutTransform"
8599: occurrence5.PutTransform(0.04, 0.0, 0.0, 0, 1.5707963267948966, 0)
8600: stepName = "helpers.CheckFree"
8601: CheckFree(occurrence5, "block2", "XYZ", "XYZ")
8602: stepName = "helpers.CheckPlacements"
8603: array135 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 40.0, 0.0, 0.0, 0.0, 0.0, 1.0, 0.0, 1.0, 0.0, -1.0, 0.0, 0.0, 1.0, 1.0})
8604: CheckPlacements(doc, array135)
8605: stepName = "helpers.CheckAssembly"
8606: CheckAssembly(doc, 2, 1, 0)
            Case "A12a"
8608: stepName = "helpers.SubAssemblyFile"
8609: filename1 = SubAssemblyFile(doc, "A12a/A12-sub", "A12-sub")
8610: stepName = "helpers.Dependency"
8611: filename2 = Dependency("P02a")
8612: stepName = "doc.Occurrences.AddByFilename"
8613: occurrence3 = doc.Occurrences.AddByFilename(filename2)
8614: stepName = "helpers.ClearInitialRelations"
8615: ClearInitialRelations(occurrence3)
8616: stepName = "occurrence3.PutTransform"
8617: occurrence3.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
8618: stepName = "doc.Relations3d.AddGround"
8619: ground4 = doc.Relations3d.AddGround(occurrence3)
8620: stepName = "doc.Occurrences.AddByFilename"
8621: occurrence5 = doc.Occurrences.AddByFilename(filename1)
8622: stepName = "helpers.ClearInitialRelations"
8623: ClearInitialRelations(occurrence5)
8624: stepName = "occurrence5.PutTransform"
8625: occurrence5.PutTransform(0.06, 0.0, 0.0, 0, 0, 0)
8626: stepName = "helpers.CheckFree"
8627: CheckFree(occurrence5, "sub", "XYZ", "XYZ")
8628: stepName = "helpers.CheckPlacements"
8629: array136 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0, 60.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 60.0, 0.0, 10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0})
8630: CheckPlacements(doc, array136)
8631: stepName = "helpers.CheckAssembly"
8632: CheckAssembly(doc, 2, 1, 0)
            Case "A12b"
8634: stepName = "helpers.SubAssemblyFile"
8635: filename1 = SubAssemblyFile(doc, "A12b/A12-sub", "A12-sub")
8636: stepName = "helpers.Dependency"
8637: filename2 = Dependency("P02a")
8638: stepName = "doc.Occurrences.AddByFilename"
8639: occurrence3 = doc.Occurrences.AddByFilename(filename2)
8640: stepName = "helpers.ClearInitialRelations"
8641: ClearInitialRelations(occurrence3)
8642: stepName = "occurrence3.PutTransform"
8643: occurrence3.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
8644: stepName = "doc.Relations3d.AddGround"
8645: ground4 = doc.Relations3d.AddGround(occurrence3)
8646: stepName = "doc.Occurrences.AddByFilename"
8647: occurrence5 = doc.Occurrences.AddByFilename(filename1)
8648: stepName = "helpers.ClearInitialRelations"
8649: ClearInitialRelations(occurrence5)
8650: stepName = "occurrence5.PutTransform"
8651: occurrence5.PutTransform(0.06, 0.0, 0.0, 0, 0, 0)
8652: stepName = "doc.Relations3d.AddGround"
8653: ground6 = doc.Relations3d.AddGround(occurrence5)
8654: stepName = "helpers.CheckPlacements"
8655: array137 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0, 60.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 60.0, 0.0, 10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0})
8656: CheckPlacements(doc, array137)
8657: stepName = "helpers.CheckAssembly"
8658: CheckAssembly(doc, 2, 2, 0)
            Case "A12c"
8660: stepName = "helpers.SubAssemblyFile"
8661: filename1 = SubAssemblyFile(doc, "A12c/A12-sub", "A12-sub")
8662: stepName = "helpers.Dependency"
8663: filename2 = Dependency("P02a")
8664: stepName = "doc.Occurrences.AddByFilename"
8665: occurrence3 = doc.Occurrences.AddByFilename(filename2)
8666: stepName = "helpers.ClearInitialRelations"
8667: ClearInitialRelations(occurrence3)
8668: stepName = "occurrence3.PutTransform"
8669: occurrence3.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
8670: stepName = "doc.Relations3d.AddGround"
8671: ground4 = doc.Relations3d.AddGround(occurrence3)
8672: stepName = "doc.Occurrences.AddByFilename"
8673: occurrence5 = doc.Occurrences.AddByFilename(filename1)
8674: stepName = "helpers.ClearInitialRelations"
8675: ClearInitialRelations(occurrence5)
8676: stepName = "occurrence5.PutTransform"
8677: occurrence5.PutTransform(0.06, 0.0, 0.0, 0, 0, 1.5707963267948966)
8678: stepName = "helpers.CheckFree"
8679: CheckFree(occurrence5, "sub", "XYZ", "XYZ")
8680: stepName = "helpers.CheckPlacements"
8681: array138 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0, 60.0, 0.0, 0.0, 0.0, -1.0, 0.0, 1.0, 0.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 60.0, 0.0, 10.0, 0.0, -1.0, 0.0, 1.0, 0.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0})
8682: CheckPlacements(doc, array138)
8683: stepName = "helpers.CheckAssembly"
8684: CheckAssembly(doc, 2, 1, 0)
            Case "A13a"
8686: stepName = "helpers.SubAssemblyFile"
8687: filename1 = SubAssemblyFile(doc, "A13a/A13-pair", "A13-pair")
8688: stepName = "helpers.SubAssemblyFile"
8689: filename2 = SubAssemblyFile(doc, "A13a/A13-mid", "A13-mid")
8690: stepName = "doc.Occurrences.AddByFilename"
8691: occurrence3 = doc.Occurrences.AddByFilename(filename2)
8692: stepName = "helpers.ClearInitialRelations"
8693: ClearInitialRelations(occurrence3)
8694: stepName = "occurrence3.PutTransform"
8695: occurrence3.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
8696: stepName = "doc.Relations3d.AddGround"
8697: ground4 = doc.Relations3d.AddGround(occurrence3)
8698: stepName = "helpers.CheckPlacements"
8699: array139 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 0.0, 0.0, 10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0})
8700: CheckPlacements(doc, array139)
8701: stepName = "helpers.CheckAssembly"
8702: CheckAssembly(doc, 1, 1, 0)
            Case "A13b"
8704: stepName = "helpers.SubAssemblyFile"
8705: filename1 = SubAssemblyFile(doc, "A13b/A13-pair", "A13-pair")
8706: stepName = "helpers.SubAssemblyFile"
8707: filename2 = SubAssemblyFile(doc, "A13b/A13-mid", "A13-mid")
8708: stepName = "doc.Occurrences.AddByFilename"
8709: occurrence3 = doc.Occurrences.AddByFilename(filename2)
8710: stepName = "helpers.ClearInitialRelations"
8711: ClearInitialRelations(occurrence3)
8712: stepName = "occurrence3.PutTransform"
8713: occurrence3.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
8714: stepName = "doc.Relations3d.AddGround"
8715: ground4 = doc.Relations3d.AddGround(occurrence3)
8716: stepName = "doc.Occurrences.AddByFilename"
8717: occurrence5 = doc.Occurrences.AddByFilename(filename2)
8718: stepName = "helpers.ClearInitialRelations"
8719: ClearInitialRelations(occurrence5)
8720: stepName = "occurrence5.PutTransform"
8721: occurrence5.PutTransform(0.08, 0.0, 0.0, 0, 0, 1.5707963267948966)
8722: stepName = "helpers.CheckFree"
8723: CheckFree(occurrence5, "mid2", "XYZ", "XYZ")
8724: stepName = "helpers.CheckPlacements"
8725: array140 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 0.0, 0.0, 10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0, 80.0, 0.0, 0.0, 0.0, -1.0, 0.0, 1.0, 0.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0, 80.0, 0.0, 0.0, 0.0, -1.0, 0.0, 1.0, 0.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 80.0, 0.0, 10.0, 0.0, -1.0, 0.0, 1.0, 0.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0})
8726: CheckPlacements(doc, array140)
8727: stepName = "helpers.CheckAssembly"
8728: CheckAssembly(doc, 2, 1, 0)
            Case "A14a"
8730: stepName = "helpers.Dependency"
8731: filename1 = Dependency("P01a")
8732: stepName = "doc.Occurrences.AddByFilename"
8733: occurrence2 = doc.Occurrences.AddByFilename(filename1)
8734: stepName = "helpers.ClearInitialRelations"
8735: ClearInitialRelations(occurrence2)
8736: stepName = "occurrence2.PutTransform"
8737: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
8738: stepName = "doc.Relations3d.AddGround"
8739: ground3 = doc.Relations3d.AddGround(occurrence2)
8740: stepName = "helpers.Dependency"
8741: filename4 = Dependency("P01a")
8742: stepName = "doc.Occurrences.AddByFilename"
8743: occurrence5 = doc.Occurrences.AddByFilename(filename4)
8744: stepName = "helpers.ClearInitialRelations"
8745: ClearInitialRelations(occurrence5)
8746: stepName = "occurrence5.PutTransform"
8747: occurrence5.PutTransform(0.0, 0.0, 0.01, 0, 0, 0)
8748: stepName = "occurrence5.OccurrenceDocument.Models.Item"
8749: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
8750: stepName = "helpers.FaceAt"
8751: face7 = FaceAt(componentmodel6, 0.0, 0.0, 0.0, 0, 0, -1)
8752: stepName = "doc.CreateReference"
8753: reference8 = doc.CreateReference(occurrence5, face7)
8754: stepName = "occurrence2.OccurrenceDocument.Models.Item"
8755: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
8756: stepName = "helpers.FaceAt"
8757: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.01, 0, 0, 1)
8758: stepName = "doc.CreateReference"
8759: reference11 = doc.CreateReference(occurrence2, face10)
8760: stepName = "doc.Relations3d.AddPlanar"
8761: array141 = TypedArray("Double", New Object() {0.0, 0.0, 0.0})
8762: array142 = TypedArray("Double", New Object() {0.0, 0.0, 0.01})
8763: relation12 = doc.Relations3d.AddPlanar(reference8, reference11, False, array141, array142)
8764: stepName = "relation12.FixedOffset"
8765: relation12.FixedOffset = True
8766: stepName = "relation12.Offset"
8767: relation12.Offset = 0.0
8768: stepName = "relation12.NormalsAligned"
8769: relation12.NormalsAligned = False
8770: stepName = "occurrence5.OccurrenceDocument.Models.Item"
8771: componentmodel13 = occurrence5.OccurrenceDocument.Models.Item(1)
8772: stepName = "helpers.FaceAt"
8773: face14 = FaceAt(componentmodel13, 0.01, 0.0, 0.005, 1, 0, 0)
8774: stepName = "doc.CreateReference"
8775: reference15 = doc.CreateReference(occurrence5, face14)
8776: stepName = "occurrence2.OccurrenceDocument.Models.Item"
8777: componentmodel16 = occurrence2.OccurrenceDocument.Models.Item(1)
8778: stepName = "helpers.FaceAt"
8779: face17 = FaceAt(componentmodel16, 0.01, 0.0, 0.005, 1, 0, 0)
8780: stepName = "doc.CreateReference"
8781: reference18 = doc.CreateReference(occurrence2, face17)
8782: stepName = "doc.Relations3d.AddPlanar"
8783: array143 = TypedArray("Double", New Object() {0.01, 0.0, 0.005})
8784: array144 = TypedArray("Double", New Object() {0.01, 0.0, 0.005})
8785: relation19 = doc.Relations3d.AddPlanar(reference15, reference18, True, array143, array144)
8786: stepName = "relation19.FixedOffset"
8787: relation19.FixedOffset = True
8788: stepName = "relation19.Offset"
8789: relation19.Offset = 0.0
8790: stepName = "relation19.NormalsAligned"
8791: relation19.NormalsAligned = True
8792: stepName = "occurrence5.OccurrenceDocument.Models.Item"
8793: componentmodel20 = occurrence5.OccurrenceDocument.Models.Item(1)
8794: stepName = "helpers.FaceAt"
8795: face21 = FaceAt(componentmodel20, 0.0, 0.015, 0.005, 0, 1, 0)
8796: stepName = "doc.CreateReference"
8797: reference22 = doc.CreateReference(occurrence5, face21)
8798: stepName = "occurrence2.OccurrenceDocument.Models.Item"
8799: componentmodel23 = occurrence2.OccurrenceDocument.Models.Item(1)
8800: stepName = "helpers.FaceAt"
8801: face24 = FaceAt(componentmodel23, 0.0, 0.015, 0.005, 0, 1, 0)
8802: stepName = "doc.CreateReference"
8803: reference25 = doc.CreateReference(occurrence2, face24)
8804: stepName = "doc.Relations3d.AddPlanar"
8805: array145 = TypedArray("Double", New Object() {0.0, 0.015, 0.005})
8806: array146 = TypedArray("Double", New Object() {0.0, 0.015, 0.005})
8807: relation26 = doc.Relations3d.AddPlanar(reference22, reference25, True, array145, array146)
8808: stepName = "relation26.FixedOffset"
8809: relation26.FixedOffset = True
8810: stepName = "relation26.Offset"
8811: relation26.Offset = 0.0
8812: stepName = "relation26.NormalsAligned"
8813: relation26.NormalsAligned = True
8814: stepName = "helpers.CheckJoint"
8815: CheckJoint(relation12, "planar", 0.0, 0.0, False)
8816: stepName = "helpers.CheckJoint"
8817: CheckJoint(relation19, "planar", 0.0, 0.0, True)
8818: stepName = "helpers.CheckJoint"
8819: CheckJoint(relation26, "planar", 0.0, 0.0, True)
8820: stepName = "helpers.CheckFree"
8821: CheckFree(occurrence5, "block2", "", "")
8822: stepName = "helpers.CheckPlacements"
8823: array147 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 0.0, 0.0, 10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0})
8824: CheckPlacements(doc, array147)
8825: stepName = "helpers.CheckAssembly"
8826: CheckAssembly(doc, 2, 4, 3)
            Case "A14b"
8828: stepName = "helpers.Dependency"
8829: filename1 = Dependency("P01a")
8830: stepName = "doc.Occurrences.AddByFilename"
8831: occurrence2 = doc.Occurrences.AddByFilename(filename1)
8832: stepName = "helpers.ClearInitialRelations"
8833: ClearInitialRelations(occurrence2)
8834: stepName = "occurrence2.PutTransform"
8835: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
8836: stepName = "doc.Relations3d.AddGround"
8837: ground3 = doc.Relations3d.AddGround(occurrence2)
8838: stepName = "helpers.Dependency"
8839: filename4 = Dependency("P01a")
8840: stepName = "doc.Occurrences.AddByFilename"
8841: occurrence5 = doc.Occurrences.AddByFilename(filename4)
8842: stepName = "helpers.ClearInitialRelations"
8843: ClearInitialRelations(occurrence5)
8844: stepName = "occurrence5.PutTransform"
8845: occurrence5.PutTransform(0.005, 0.0, 0.01, 0, 0, 0)
8846: stepName = "occurrence5.OccurrenceDocument.Models.Item"
8847: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
8848: stepName = "helpers.FaceAt"
8849: face7 = FaceAt(componentmodel6, 0.0, 0.0, 0.0, 0, 0, -1)
8850: stepName = "doc.CreateReference"
8851: reference8 = doc.CreateReference(occurrence5, face7)
8852: stepName = "occurrence2.OccurrenceDocument.Models.Item"
8853: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
8854: stepName = "helpers.FaceAt"
8855: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.01, 0, 0, 1)
8856: stepName = "doc.CreateReference"
8857: reference11 = doc.CreateReference(occurrence2, face10)
8858: stepName = "doc.Relations3d.AddPlanar"
8859: array148 = TypedArray("Double", New Object() {0.0, 0.0, 0.0})
8860: array149 = TypedArray("Double", New Object() {0.0, 0.0, 0.01})
8861: relation12 = doc.Relations3d.AddPlanar(reference8, reference11, False, array148, array149)
8862: stepName = "relation12.FixedOffset"
8863: relation12.FixedOffset = True
8864: stepName = "relation12.Offset"
8865: relation12.Offset = 0.0
8866: stepName = "relation12.NormalsAligned"
8867: relation12.NormalsAligned = False
8868: stepName = "occurrence5.OccurrenceDocument.Models.Item"
8869: componentmodel13 = occurrence5.OccurrenceDocument.Models.Item(1)
8870: stepName = "helpers.FaceAt"
8871: face14 = FaceAt(componentmodel13, 0.01, 0.0, 0.005, 1, 0, 0)
8872: stepName = "doc.CreateReference"
8873: reference15 = doc.CreateReference(occurrence5, face14)
8874: stepName = "occurrence2.OccurrenceDocument.Models.Item"
8875: componentmodel16 = occurrence2.OccurrenceDocument.Models.Item(1)
8876: stepName = "helpers.FaceAt"
8877: face17 = FaceAt(componentmodel16, 0.01, 0.0, 0.005, 1, 0, 0)
8878: stepName = "doc.CreateReference"
8879: reference18 = doc.CreateReference(occurrence2, face17)
8880: stepName = "doc.Relations3d.AddPlanar"
8881: array150 = TypedArray("Double", New Object() {0.01, 0.0, 0.005})
8882: array151 = TypedArray("Double", New Object() {0.01, 0.0, 0.005})
8883: relation19 = doc.Relations3d.AddPlanar(reference15, reference18, True, array150, array151)
8884: stepName = "relation19.FixedOffset"
8885: relation19.FixedOffset = True
8886: stepName = "relation19.Offset"
8887: relation19.Offset = -0.005
8888: stepName = "relation19.NormalsAligned"
8889: relation19.NormalsAligned = True
8890: stepName = "occurrence5.OccurrenceDocument.Models.Item"
8891: componentmodel20 = occurrence5.OccurrenceDocument.Models.Item(1)
8892: stepName = "helpers.FaceAt"
8893: face21 = FaceAt(componentmodel20, 0.0, 0.015, 0.005, 0, 1, 0)
8894: stepName = "doc.CreateReference"
8895: reference22 = doc.CreateReference(occurrence5, face21)
8896: stepName = "occurrence2.OccurrenceDocument.Models.Item"
8897: componentmodel23 = occurrence2.OccurrenceDocument.Models.Item(1)
8898: stepName = "helpers.FaceAt"
8899: face24 = FaceAt(componentmodel23, 0.0, 0.015, 0.005, 0, 1, 0)
8900: stepName = "doc.CreateReference"
8901: reference25 = doc.CreateReference(occurrence2, face24)
8902: stepName = "doc.Relations3d.AddPlanar"
8903: array152 = TypedArray("Double", New Object() {0.0, 0.015, 0.005})
8904: array153 = TypedArray("Double", New Object() {0.0, 0.015, 0.005})
8905: relation26 = doc.Relations3d.AddPlanar(reference22, reference25, True, array152, array153)
8906: stepName = "relation26.FixedOffset"
8907: relation26.FixedOffset = True
8908: stepName = "relation26.Offset"
8909: relation26.Offset = 0.0
8910: stepName = "relation26.NormalsAligned"
8911: relation26.NormalsAligned = True
8912: stepName = "helpers.CheckJoint"
8913: CheckJoint(relation12, "planar", 0.0, 0.0, False)
8914: stepName = "helpers.CheckJoint"
8915: CheckJoint(relation19, "planar", -0.005, 0.0, True)
8916: stepName = "helpers.CheckJoint"
8917: CheckJoint(relation26, "planar", 0.0, 0.0, True)
8918: stepName = "helpers.CheckFree"
8919: CheckFree(occurrence5, "block2", "", "")
8920: stepName = "helpers.CheckPlacements"
8921: array154 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 5.0, 0.0, 10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0})
8922: CheckPlacements(doc, array154)
8923: stepName = "helpers.CheckAssembly"
8924: CheckAssembly(doc, 2, 4, 3)
            Case "A14c"
8926: stepName = "helpers.Dependency"
8927: filename1 = Dependency("P01a")
8928: stepName = "doc.Occurrences.AddByFilename"
8929: occurrence2 = doc.Occurrences.AddByFilename(filename1)
8930: stepName = "helpers.ClearInitialRelations"
8931: ClearInitialRelations(occurrence2)
8932: stepName = "occurrence2.PutTransform"
8933: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
8934: stepName = "doc.Relations3d.AddGround"
8935: ground3 = doc.Relations3d.AddGround(occurrence2)
8936: stepName = "helpers.Dependency"
8937: filename4 = Dependency("P01a")
8938: stepName = "doc.Occurrences.AddByFilename"
8939: occurrence5 = doc.Occurrences.AddByFilename(filename4)
8940: stepName = "helpers.ClearInitialRelations"
8941: ClearInitialRelations(occurrence5)
8942: stepName = "occurrence5.PutTransform"
8943: occurrence5.PutTransform(0.0, 0.0, 0.01, 0, 0, 3.141592653589793)
8944: stepName = "occurrence5.OccurrenceDocument.Models.Item"
8945: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
8946: stepName = "helpers.FaceAt"
8947: face7 = FaceAt(componentmodel6, 0.0, 0.0, 0.0, 0, 0, -1)
8948: stepName = "doc.CreateReference"
8949: reference8 = doc.CreateReference(occurrence5, face7)
8950: stepName = "occurrence2.OccurrenceDocument.Models.Item"
8951: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
8952: stepName = "helpers.FaceAt"
8953: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.01, 0, 0, 1)
8954: stepName = "doc.CreateReference"
8955: reference11 = doc.CreateReference(occurrence2, face10)
8956: stepName = "doc.Relations3d.AddPlanar"
8957: array155 = TypedArray("Double", New Object() {0.0, 0.0, 0.0})
8958: array156 = TypedArray("Double", New Object() {0.0, 0.0, 0.01})
8959: relation12 = doc.Relations3d.AddPlanar(reference8, reference11, False, array155, array156)
8960: stepName = "relation12.FixedOffset"
8961: relation12.FixedOffset = True
8962: stepName = "relation12.Offset"
8963: relation12.Offset = 0.0
8964: stepName = "relation12.NormalsAligned"
8965: relation12.NormalsAligned = False
8966: stepName = "occurrence5.OccurrenceDocument.Models.Item"
8967: componentmodel13 = occurrence5.OccurrenceDocument.Models.Item(1)
8968: stepName = "helpers.FaceAt"
8969: face14 = FaceAt(componentmodel13, -0.01, 0.0, 0.005, -1, 0, 0)
8970: stepName = "doc.CreateReference"
8971: reference15 = doc.CreateReference(occurrence5, face14)
8972: stepName = "occurrence2.OccurrenceDocument.Models.Item"
8973: componentmodel16 = occurrence2.OccurrenceDocument.Models.Item(1)
8974: stepName = "helpers.FaceAt"
8975: face17 = FaceAt(componentmodel16, 0.01, 0.0, 0.005, 1, 0, 0)
8976: stepName = "doc.CreateReference"
8977: reference18 = doc.CreateReference(occurrence2, face17)
8978: stepName = "doc.Relations3d.AddPlanar"
8979: array157 = TypedArray("Double", New Object() {-0.01, 0.0, 0.005})
8980: array158 = TypedArray("Double", New Object() {0.01, 0.0, 0.005})
8981: relation19 = doc.Relations3d.AddPlanar(reference15, reference18, True, array157, array158)
8982: stepName = "relation19.FixedOffset"
8983: relation19.FixedOffset = True
8984: stepName = "relation19.Offset"
8985: relation19.Offset = 0.0
8986: stepName = "relation19.NormalsAligned"
8987: relation19.NormalsAligned = True
8988: stepName = "occurrence5.OccurrenceDocument.Models.Item"
8989: componentmodel20 = occurrence5.OccurrenceDocument.Models.Item(1)
8990: stepName = "helpers.FaceAt"
8991: face21 = FaceAt(componentmodel20, 0.0, -0.015, 0.005, 0, -1, 0)
8992: stepName = "doc.CreateReference"
8993: reference22 = doc.CreateReference(occurrence5, face21)
8994: stepName = "occurrence2.OccurrenceDocument.Models.Item"
8995: componentmodel23 = occurrence2.OccurrenceDocument.Models.Item(1)
8996: stepName = "helpers.FaceAt"
8997: face24 = FaceAt(componentmodel23, 0.0, 0.015, 0.005, 0, 1, 0)
8998: stepName = "doc.CreateReference"
8999: reference25 = doc.CreateReference(occurrence2, face24)
9000: stepName = "doc.Relations3d.AddPlanar"
9001: array159 = TypedArray("Double", New Object() {0.0, -0.015, 0.005})
9002: array160 = TypedArray("Double", New Object() {0.0, 0.015, 0.005})
9003: relation26 = doc.Relations3d.AddPlanar(reference22, reference25, True, array159, array160)
9004: stepName = "relation26.FixedOffset"
9005: relation26.FixedOffset = True
9006: stepName = "relation26.Offset"
9007: relation26.Offset = 0.0
9008: stepName = "relation26.NormalsAligned"
9009: relation26.NormalsAligned = True
9010: stepName = "helpers.CheckJoint"
9011: CheckJoint(relation12, "planar", 0.0, 0.0, False)
9012: stepName = "helpers.CheckJoint"
9013: CheckJoint(relation19, "planar", 0.0, 0.0, True)
9014: stepName = "helpers.CheckJoint"
9015: CheckJoint(relation26, "planar", 0.0, 0.0, True)
9016: stepName = "helpers.CheckFree"
9017: CheckFree(occurrence5, "block2", "", "")
9018: stepName = "helpers.CheckPlacements"
9019: array161 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 0.0, 0.0, 10.0, -1.0, 0.0, 0.0, 0.0, -1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0})
9020: CheckPlacements(doc, array161)
9021: stepName = "helpers.CheckAssembly"
9022: CheckAssembly(doc, 2, 4, 3)
            Case "A15a"
9024: stepName = "helpers.Dependency"
9025: filename1 = Dependency("P02a")
9026: stepName = "doc.Occurrences.AddByFilename"
9027: occurrence2 = doc.Occurrences.AddByFilename(filename1)
9028: stepName = "helpers.ClearInitialRelations"
9029: ClearInitialRelations(occurrence2)
9030: stepName = "occurrence2.PutTransform"
9031: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
9032: stepName = "doc.Relations3d.AddGround"
9033: ground3 = doc.Relations3d.AddGround(occurrence2)
9034: stepName = "helpers.Dependency"
9035: filename4 = Dependency("P01a")
9036: stepName = "doc.Occurrences.AddByFilename"
9037: occurrence5 = doc.Occurrences.AddByFilename(filename4)
9038: stepName = "helpers.ClearInitialRelations"
9039: ClearInitialRelations(occurrence5)
9040: stepName = "occurrence5.PutTransform"
9041: occurrence5.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
9042: stepName = "helpers.AxialZ"
9043: axial6 = AxialZ(doc, occurrence5, occurrence2, True)
9044: stepName = "occurrence5.OccurrenceDocument.Models.Item"
9045: componentmodel7 = occurrence5.OccurrenceDocument.Models.Item(1)
9046: stepName = "helpers.FaceAt"
9047: face8 = FaceAt(componentmodel7, 0.0, 0.0, 0.0, 0, 0, -1)
9048: stepName = "doc.CreateReference"
9049: reference9 = doc.CreateReference(occurrence5, face8)
9050: stepName = "occurrence2.OccurrenceDocument.Models.Item"
9051: componentmodel10 = occurrence2.OccurrenceDocument.Models.Item(1)
9052: stepName = "helpers.FaceAt"
9053: face11 = FaceAt(componentmodel10, 0.025, 0.0, 0.0, 0, 0, -1)
9054: stepName = "doc.CreateReference"
9055: reference12 = doc.CreateReference(occurrence2, face11)
9056: stepName = "doc.Relations3d.AddPlanar"
9057: array162 = TypedArray("Double", New Object() {0.0, 0.0, 0.0})
9058: array163 = TypedArray("Double", New Object() {0.025, 0.0, 0.0})
9059: relation13 = doc.Relations3d.AddPlanar(reference9, reference12, True, array162, array163)
9060: stepName = "relation13.FixedOffset"
9061: relation13.FixedOffset = True
9062: stepName = "relation13.Offset"
9063: relation13.Offset = 0.0
9064: stepName = "relation13.NormalsAligned"
9065: relation13.NormalsAligned = True
9066: stepName = "helpers.CardNote"
9067: CardNote("no limit stored: Solid Edge stores no rotation, cone or in-plane limit through its API")
9068: stepName = "occurrence5.PutTransform"
9069: occurrence5.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
9070: stepName = "helpers.CheckJoint"
9071: CheckJoint(axial6, "axialz", 0.0, 0.0, True)
9072: stepName = "helpers.CheckJoint"
9073: CheckJoint(relation13, "planar", 0.0, 0.0, True)
9074: stepName = "helpers.CheckFree"
9075: CheckFree(occurrence5, "block", "Z", "")
9076: stepName = "helpers.CheckPlacements"
9077: array164 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0})
9078: CheckPlacements(doc, array164)
9079: stepName = "helpers.CheckAssembly"
9080: CheckAssembly(doc, 2, 3, 2)
            Case "A15b"
9082: stepName = "helpers.Dependency"
9083: filename1 = Dependency("P02a")
9084: stepName = "doc.Occurrences.AddByFilename"
9085: occurrence2 = doc.Occurrences.AddByFilename(filename1)
9086: stepName = "helpers.ClearInitialRelations"
9087: ClearInitialRelations(occurrence2)
9088: stepName = "occurrence2.PutTransform"
9089: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
9090: stepName = "doc.Relations3d.AddGround"
9091: ground3 = doc.Relations3d.AddGround(occurrence2)
9092: stepName = "helpers.Dependency"
9093: filename4 = Dependency("P01a")
9094: stepName = "doc.Occurrences.AddByFilename"
9095: occurrence5 = doc.Occurrences.AddByFilename(filename4)
9096: stepName = "helpers.ClearInitialRelations"
9097: ClearInitialRelations(occurrence5)
9098: stepName = "occurrence5.PutTransform"
9099: occurrence5.PutTransform(0.0, 0.0, 0.0, 0, 0, 0.5235987755982988)
9100: stepName = "helpers.AxialZ"
9101: axial6 = AxialZ(doc, occurrence5, occurrence2, True)
9102: stepName = "occurrence5.OccurrenceDocument.Models.Item"
9103: componentmodel7 = occurrence5.OccurrenceDocument.Models.Item(1)
9104: stepName = "helpers.FaceAt"
9105: face8 = FaceAt(componentmodel7, 0.0, 0.0, 0.0, 0, 0, -1)
9106: stepName = "doc.CreateReference"
9107: reference9 = doc.CreateReference(occurrence5, face8)
9108: stepName = "occurrence2.OccurrenceDocument.Models.Item"
9109: componentmodel10 = occurrence2.OccurrenceDocument.Models.Item(1)
9110: stepName = "helpers.FaceAt"
9111: face11 = FaceAt(componentmodel10, 0.025, 0.0, 0.0, 0, 0, -1)
9112: stepName = "doc.CreateReference"
9113: reference12 = doc.CreateReference(occurrence2, face11)
9114: stepName = "doc.Relations3d.AddPlanar"
9115: array165 = TypedArray("Double", New Object() {0.0, 0.0, 0.0})
9116: array166 = TypedArray("Double", New Object() {0.025, 0.0, 0.0})
9117: relation13 = doc.Relations3d.AddPlanar(reference9, reference12, True, array165, array166)
9118: stepName = "relation13.FixedOffset"
9119: relation13.FixedOffset = True
9120: stepName = "relation13.Offset"
9121: relation13.Offset = 0.0
9122: stepName = "relation13.NormalsAligned"
9123: relation13.NormalsAligned = True
9124: stepName = "helpers.CardNote"
9125: CardNote("no limit stored: Solid Edge stores no rotation, cone or in-plane limit through its API")
9126: stepName = "occurrence5.PutTransform"
9127: occurrence5.PutTransform(0.0, 0.0, 0.0, 0, 0, 0.5235987755982988)
9128: stepName = "helpers.CheckJoint"
9129: CheckJoint(axial6, "axialz", 0.0, 0.0, True)
9130: stepName = "helpers.CheckJoint"
9131: CheckJoint(relation13, "planar", 0.0, 0.0, True)
9132: stepName = "helpers.CheckFree"
9133: CheckFree(occurrence5, "block", "Z", "")
9134: stepName = "helpers.CheckPlacements"
9135: array167 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0, 0.0, 0.0, 0.0, 0.866025, -0.5, 0.0, 0.5, 0.866025, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0})
9136: CheckPlacements(doc, array167)
9137: stepName = "helpers.CheckAssembly"
9138: CheckAssembly(doc, 2, 3, 2)
            Case "A15c"
9140: stepName = "helpers.Dependency"
9141: filename1 = Dependency("P02a")
9142: stepName = "doc.Occurrences.AddByFilename"
9143: occurrence2 = doc.Occurrences.AddByFilename(filename1)
9144: stepName = "helpers.ClearInitialRelations"
9145: ClearInitialRelations(occurrence2)
9146: stepName = "occurrence2.PutTransform"
9147: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
9148: stepName = "doc.Relations3d.AddGround"
9149: ground3 = doc.Relations3d.AddGround(occurrence2)
9150: stepName = "helpers.Dependency"
9151: filename4 = Dependency("P01a")
9152: stepName = "doc.Occurrences.AddByFilename"
9153: occurrence5 = doc.Occurrences.AddByFilename(filename4)
9154: stepName = "helpers.ClearInitialRelations"
9155: ClearInitialRelations(occurrence5)
9156: stepName = "occurrence5.PutTransform"
9157: occurrence5.PutTransform(0.0, 0.0, 0.0, 0, 0, 1.5707963267948966)
9158: stepName = "helpers.AxialZ"
9159: axial6 = AxialZ(doc, occurrence5, occurrence2, True)
9160: stepName = "occurrence5.OccurrenceDocument.Models.Item"
9161: componentmodel7 = occurrence5.OccurrenceDocument.Models.Item(1)
9162: stepName = "helpers.FaceAt"
9163: face8 = FaceAt(componentmodel7, 0.0, 0.0, 0.0, 0, 0, -1)
9164: stepName = "doc.CreateReference"
9165: reference9 = doc.CreateReference(occurrence5, face8)
9166: stepName = "occurrence2.OccurrenceDocument.Models.Item"
9167: componentmodel10 = occurrence2.OccurrenceDocument.Models.Item(1)
9168: stepName = "helpers.FaceAt"
9169: face11 = FaceAt(componentmodel10, 0.025, 0.0, 0.0, 0, 0, -1)
9170: stepName = "doc.CreateReference"
9171: reference12 = doc.CreateReference(occurrence2, face11)
9172: stepName = "doc.Relations3d.AddPlanar"
9173: array168 = TypedArray("Double", New Object() {0.0, 0.0, 0.0})
9174: array169 = TypedArray("Double", New Object() {0.025, 0.0, 0.0})
9175: relation13 = doc.Relations3d.AddPlanar(reference9, reference12, True, array168, array169)
9176: stepName = "relation13.FixedOffset"
9177: relation13.FixedOffset = True
9178: stepName = "relation13.Offset"
9179: relation13.Offset = 0.0
9180: stepName = "relation13.NormalsAligned"
9181: relation13.NormalsAligned = True
9182: stepName = "helpers.CardNote"
9183: CardNote("no limit stored: Solid Edge stores no rotation, cone or in-plane limit through its API")
9184: stepName = "occurrence5.PutTransform"
9185: occurrence5.PutTransform(0.0, 0.0, 0.0, 0, 0, 1.5707963267948966)
9186: stepName = "helpers.CheckJoint"
9187: CheckJoint(axial6, "axialz", 0.0, 0.0, True)
9188: stepName = "helpers.CheckJoint"
9189: CheckJoint(relation13, "planar", 0.0, 0.0, True)
9190: stepName = "helpers.CheckFree"
9191: CheckFree(occurrence5, "block", "Z", "")
9192: stepName = "helpers.CheckPlacements"
9193: array170 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0, 0.0, 0.0, 0.0, 0.0, -1.0, 0.0, 1.0, 0.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0})
9194: CheckPlacements(doc, array170)
9195: stepName = "helpers.CheckAssembly"
9196: CheckAssembly(doc, 2, 3, 2)
            Case "A16a"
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
9215: occurrence5.PutTransform(0.0, 0.0, 0.01, 0, 0, 0)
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
9229: array171 = TypedArray("Double", New Object() {0.0, 0.0, 0.0})
9230: array172 = TypedArray("Double", New Object() {0.0, 0.0, 0.01})
9231: relation12 = doc.Relations3d.AddPlanar(reference8, reference11, False, array171, array172)
9232: stepName = "relation12.FixedOffset"
9233: relation12.FixedOffset = True
9234: stepName = "relation12.Offset"
9235: relation12.Offset = 0.0
9236: stepName = "relation12.NormalsAligned"
9237: relation12.NormalsAligned = False
9238: stepName = "helpers.PlaneAlign"
9239: relation13 = PlaneAlign(doc, occurrence5, "XZ", occurrence2, "XZ", True, 0.0, 0.0, 0.0, False)
9240: stepName = "helpers.PlaneAlign"
9241: relation14 = PlaneAlign(doc, occurrence5, "YZ", occurrence2, "YZ", True, 0.0, -0.02, 0.02, True)
9242: stepName = "occurrence5.PutTransform"
9243: occurrence5.PutTransform(0.0, 0.0, 0.01, 0, 0, 0)
9244: stepName = "helpers.CheckJoint"
9245: CheckJoint(relation12, "planar", 0.0, 0.0, False)
9246: stepName = "helpers.CheckJoint"
9247: CheckJoint(relation13, "planar", 0.0, 0.0, True)
9248: stepName = "helpers.CheckJoint"
9249: CheckJoint(relation14, "ranged", -0.02, 0.02, True)
9250: stepName = "helpers.CheckFree"
9251: CheckFree(occurrence5, "block2", "", "X")
9252: stepName = "helpers.CheckPlacements"
9253: array173 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 0.0, 0.0, 10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0})
9254: CheckPlacements(doc, array173)
9255: stepName = "helpers.CheckAssembly"
9256: CheckAssembly(doc, 2, 4, 3)
            Case "A16b"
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
9275: occurrence5.PutTransform(0.02, 0.0, 0.01, 0, 0, 0)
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
9289: array174 = TypedArray("Double", New Object() {0.0, 0.0, 0.0})
9290: array175 = TypedArray("Double", New Object() {0.0, 0.0, 0.01})
9291: relation12 = doc.Relations3d.AddPlanar(reference8, reference11, False, array174, array175)
9292: stepName = "relation12.FixedOffset"
9293: relation12.FixedOffset = True
9294: stepName = "relation12.Offset"
9295: relation12.Offset = 0.0
9296: stepName = "relation12.NormalsAligned"
9297: relation12.NormalsAligned = False
9298: stepName = "helpers.PlaneAlign"
9299: relation13 = PlaneAlign(doc, occurrence5, "XZ", occurrence2, "XZ", True, 0.0, 0.0, 0.0, False)
9300: stepName = "helpers.PlaneAlign"
9301: relation14 = PlaneAlign(doc, occurrence5, "YZ", occurrence2, "YZ", True, 0.02, -0.02, 0.02, True)
9302: stepName = "occurrence5.PutTransform"
9303: occurrence5.PutTransform(0.02, 0.0, 0.01, 0, 0, 0)
9304: stepName = "helpers.CheckJoint"
9305: CheckJoint(relation12, "planar", 0.0, 0.0, False)
9306: stepName = "helpers.CheckJoint"
9307: CheckJoint(relation13, "planar", 0.0, 0.0, True)
9308: stepName = "helpers.CheckJoint"
9309: CheckJoint(relation14, "ranged", -0.02, 0.02, True)
9310: stepName = "helpers.CheckFree"
9311: CheckFree(occurrence5, "block2", "", "X")
9312: stepName = "helpers.CheckPlacements"
9313: array176 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 20.0, 0.0, 10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0})
9314: CheckPlacements(doc, array176)
9315: stepName = "helpers.CheckAssembly"
9316: CheckAssembly(doc, 2, 4, 3)
            Case "A16c"
9318: stepName = "helpers.Dependency"
9319: filename1 = Dependency("P01a")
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
9335: occurrence5.PutTransform(0.04, 0.0, 0.01, 0, 0, 0)
9336: stepName = "occurrence5.OccurrenceDocument.Models.Item"
9337: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
9338: stepName = "helpers.FaceAt"
9339: face7 = FaceAt(componentmodel6, 0.0, 0.0, 0.0, 0, 0, -1)
9340: stepName = "doc.CreateReference"
9341: reference8 = doc.CreateReference(occurrence5, face7)
9342: stepName = "occurrence2.OccurrenceDocument.Models.Item"
9343: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
9344: stepName = "helpers.FaceAt"
9345: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.01, 0, 0, 1)
9346: stepName = "doc.CreateReference"
9347: reference11 = doc.CreateReference(occurrence2, face10)
9348: stepName = "doc.Relations3d.AddPlanar"
9349: array177 = TypedArray("Double", New Object() {0.0, 0.0, 0.0})
9350: array178 = TypedArray("Double", New Object() {0.0, 0.0, 0.01})
9351: relation12 = doc.Relations3d.AddPlanar(reference8, reference11, False, array177, array178)
9352: stepName = "relation12.FixedOffset"
9353: relation12.FixedOffset = True
9354: stepName = "relation12.Offset"
9355: relation12.Offset = 0.0
9356: stepName = "relation12.NormalsAligned"
9357: relation12.NormalsAligned = False
9358: stepName = "helpers.PlaneAlign"
9359: relation13 = PlaneAlign(doc, occurrence5, "XZ", occurrence2, "XZ", True, 0.0, 0.0, 0.0, False)
9360: stepName = "helpers.PlaneAlign"
9361: relation14 = PlaneAlign(doc, occurrence5, "YZ", occurrence2, "YZ", True, 0.04, -0.04, 0.0, True)
9362: stepName = "occurrence5.PutTransform"
9363: occurrence5.PutTransform(0.04, 0.0, 0.01, 0, 0, 0)
9364: stepName = "helpers.CheckJoint"
9365: CheckJoint(relation12, "planar", 0.0, 0.0, False)
9366: stepName = "helpers.CheckJoint"
9367: CheckJoint(relation13, "planar", 0.0, 0.0, True)
9368: stepName = "helpers.CheckJoint"
9369: CheckJoint(relation14, "ranged", -0.04, 0.0, True)
9370: stepName = "helpers.CheckFree"
9371: CheckFree(occurrence5, "block2", "", "X")
9372: stepName = "helpers.CheckPlacements"
9373: array179 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 40.0, 0.0, 10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0})
9374: CheckPlacements(doc, array179)
9375: stepName = "helpers.CheckAssembly"
9376: CheckAssembly(doc, 2, 4, 3)
            Case "A17a"
9378: stepName = "helpers.Dependency"
9379: filename1 = Dependency("P02a")
9380: stepName = "doc.Occurrences.AddByFilename"
9381: occurrence2 = doc.Occurrences.AddByFilename(filename1)
9382: stepName = "helpers.ClearInitialRelations"
9383: ClearInitialRelations(occurrence2)
9384: stepName = "occurrence2.PutTransform"
9385: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
9386: stepName = "doc.Relations3d.AddGround"
9387: ground3 = doc.Relations3d.AddGround(occurrence2)
9388: stepName = "helpers.Dependency"
9389: filename4 = Dependency("P01a")
9390: stepName = "doc.Occurrences.AddByFilename"
9391: occurrence5 = doc.Occurrences.AddByFilename(filename4)
9392: stepName = "helpers.ClearInitialRelations"
9393: ClearInitialRelations(occurrence5)
9394: stepName = "occurrence5.PutTransform"
9395: occurrence5.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
9396: stepName = "helpers.AxialZ"
9397: axial6 = AxialZ(doc, occurrence5, occurrence2, True)
9398: stepName = "helpers.PlaneAlign"
9399: relation7 = PlaneAlign(doc, occurrence5, "XY", occurrence2, "XY", True, 0.0, -0.04, 0.0, True)
9400: stepName = "occurrence5.PutTransform"
9401: occurrence5.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
9402: stepName = "helpers.CheckJoint"
9403: CheckJoint(axial6, "axialz", 0.0, 0.0, True)
9404: stepName = "helpers.CheckJoint"
9405: CheckJoint(relation7, "ranged", -0.04, 0.0, True)
9406: stepName = "helpers.CheckFree"
9407: CheckFree(occurrence5, "block", "Z", "Z")
9408: stepName = "helpers.CheckPlacements"
9409: array180 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0})
9410: CheckPlacements(doc, array180)
9411: stepName = "helpers.CheckAssembly"
9412: CheckAssembly(doc, 2, 3, 2)
            Case "A17b"
9414: stepName = "helpers.Dependency"
9415: filename1 = Dependency("P02a")
9416: stepName = "doc.Occurrences.AddByFilename"
9417: occurrence2 = doc.Occurrences.AddByFilename(filename1)
9418: stepName = "helpers.ClearInitialRelations"
9419: ClearInitialRelations(occurrence2)
9420: stepName = "occurrence2.PutTransform"
9421: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
9422: stepName = "doc.Relations3d.AddGround"
9423: ground3 = doc.Relations3d.AddGround(occurrence2)
9424: stepName = "helpers.Dependency"
9425: filename4 = Dependency("P01a")
9426: stepName = "doc.Occurrences.AddByFilename"
9427: occurrence5 = doc.Occurrences.AddByFilename(filename4)
9428: stepName = "helpers.ClearInitialRelations"
9429: ClearInitialRelations(occurrence5)
9430: stepName = "occurrence5.PutTransform"
9431: occurrence5.PutTransform(0.0, 0.0, 0.035, 0, 0, 0.7853981633974483)
9432: stepName = "helpers.AxialZ"
9433: axial6 = AxialZ(doc, occurrence5, occurrence2, True)
9434: stepName = "helpers.PlaneAlign"
9435: relation7 = PlaneAlign(doc, occurrence5, "XY", occurrence2, "XY", True, 0.035, -0.04, 0.0, True)
9436: stepName = "occurrence5.PutTransform"
9437: occurrence5.PutTransform(0.0, 0.0, 0.035, 0, 0, 0.7853981633974483)
9438: stepName = "helpers.CheckJoint"
9439: CheckJoint(axial6, "axialz", 0.0, 0.0, True)
9440: stepName = "helpers.CheckJoint"
9441: CheckJoint(relation7, "ranged", -0.04, 0.0, True)
9442: stepName = "helpers.CheckFree"
9443: CheckFree(occurrence5, "block", "Z", "Z")
9444: stepName = "helpers.CheckPlacements"
9445: array181 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0, 0.0, 0.0, 35.0, 0.707107, -0.707107, 0.0, 0.707107, 0.707107, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0})
9446: CheckPlacements(doc, array181)
9447: stepName = "helpers.CheckAssembly"
9448: CheckAssembly(doc, 2, 3, 2)
            Case "A18a"
9450: stepName = "helpers.Dependency"
9451: filename1 = Dependency("P01a")
9452: stepName = "doc.Occurrences.AddByFilename"
9453: occurrence2 = doc.Occurrences.AddByFilename(filename1)
9454: stepName = "helpers.ClearInitialRelations"
9455: ClearInitialRelations(occurrence2)
9456: stepName = "occurrence2.PutTransform"
9457: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
9458: stepName = "doc.Relations3d.AddGround"
9459: ground3 = doc.Relations3d.AddGround(occurrence2)
9460: stepName = "helpers.Dependency"
9461: filename4 = Dependency("P01a")
9462: stepName = "doc.Occurrences.AddByFilename"
9463: occurrence5 = doc.Occurrences.AddByFilename(filename4)
9464: stepName = "helpers.ClearInitialRelations"
9465: ClearInitialRelations(occurrence5)
9466: stepName = "occurrence5.PutTransform"
9467: occurrence5.PutTransform(0.0, 0.0, 0.01, 0, 0, 0)
9468: stepName = "occurrence5.OccurrenceDocument.Models.Item"
9469: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
9470: stepName = "helpers.FaceAt"
9471: face7 = FaceAt(componentmodel6, 0.0, 0.0, 0.0, 0, 0, -1)
9472: stepName = "doc.CreateReference"
9473: reference8 = doc.CreateReference(occurrence5, face7)
9474: stepName = "occurrence2.OccurrenceDocument.Models.Item"
9475: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
9476: stepName = "helpers.FaceAt"
9477: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.01, 0, 0, 1)
9478: stepName = "doc.CreateReference"
9479: reference11 = doc.CreateReference(occurrence2, face10)
9480: stepName = "doc.Relations3d.AddPlanar"
9481: array182 = TypedArray("Double", New Object() {0.0, 0.0, 0.0})
9482: array183 = TypedArray("Double", New Object() {0.0, 0.0, 0.01})
9483: relation12 = doc.Relations3d.AddPlanar(reference8, reference11, False, array182, array183)
9484: stepName = "relation12.FixedOffset"
9485: relation12.FixedOffset = True
9486: stepName = "relation12.Offset"
9487: relation12.Offset = 0.0
9488: stepName = "relation12.NormalsAligned"
9489: relation12.NormalsAligned = False
9490: stepName = "helpers.CardNote"
9491: CardNote("no limit stored: Solid Edge stores no rotation, cone or in-plane limit through its API")
9492: stepName = "occurrence5.PutTransform"
9493: occurrence5.PutTransform(0.0, 0.0, 0.01, 0, 0, 0)
9494: stepName = "helpers.CheckJoint"
9495: CheckJoint(relation12, "planar", 0.0, 0.0, False)
9496: stepName = "helpers.CheckFree"
9497: CheckFree(occurrence5, "block2", "Z", "XY")
9498: stepName = "helpers.CheckPlacements"
9499: array184 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 0.0, 0.0, 10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0})
9500: CheckPlacements(doc, array184)
9501: stepName = "helpers.CheckAssembly"
9502: CheckAssembly(doc, 2, 2, 1)
            Case "A18b"
9504: stepName = "helpers.Dependency"
9505: filename1 = Dependency("P01a")
9506: stepName = "doc.Occurrences.AddByFilename"
9507: occurrence2 = doc.Occurrences.AddByFilename(filename1)
9508: stepName = "helpers.ClearInitialRelations"
9509: ClearInitialRelations(occurrence2)
9510: stepName = "occurrence2.PutTransform"
9511: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
9512: stepName = "doc.Relations3d.AddGround"
9513: ground3 = doc.Relations3d.AddGround(occurrence2)
9514: stepName = "helpers.Dependency"
9515: filename4 = Dependency("P01a")
9516: stepName = "doc.Occurrences.AddByFilename"
9517: occurrence5 = doc.Occurrences.AddByFilename(filename4)
9518: stepName = "helpers.ClearInitialRelations"
9519: ClearInitialRelations(occurrence5)
9520: stepName = "occurrence5.PutTransform"
9521: occurrence5.PutTransform(0.015, 0.005, 0.01, 0, 0, 0.5235987755982988)
9522: stepName = "occurrence5.OccurrenceDocument.Models.Item"
9523: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
9524: stepName = "helpers.FaceAt"
9525: face7 = FaceAt(componentmodel6, 0.0, 0.0, 0.0, 0, 0, -1)
9526: stepName = "doc.CreateReference"
9527: reference8 = doc.CreateReference(occurrence5, face7)
9528: stepName = "occurrence2.OccurrenceDocument.Models.Item"
9529: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
9530: stepName = "helpers.FaceAt"
9531: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.01, 0, 0, 1)
9532: stepName = "doc.CreateReference"
9533: reference11 = doc.CreateReference(occurrence2, face10)
9534: stepName = "doc.Relations3d.AddPlanar"
9535: array185 = TypedArray("Double", New Object() {0.0, 0.0, 0.0})
9536: array186 = TypedArray("Double", New Object() {0.0, 0.0, 0.01})
9537: relation12 = doc.Relations3d.AddPlanar(reference8, reference11, False, array185, array186)
9538: stepName = "relation12.FixedOffset"
9539: relation12.FixedOffset = True
9540: stepName = "relation12.Offset"
9541: relation12.Offset = 0.0
9542: stepName = "relation12.NormalsAligned"
9543: relation12.NormalsAligned = False
9544: stepName = "helpers.CardNote"
9545: CardNote("no limit stored: Solid Edge stores no rotation, cone or in-plane limit through its API")
9546: stepName = "occurrence5.PutTransform"
9547: occurrence5.PutTransform(0.015, 0.005, 0.01, 0, 0, 0.5235987755982988)
9548: stepName = "helpers.CheckJoint"
9549: CheckJoint(relation12, "planar", 0.0, 0.0, False)
9550: stepName = "helpers.CheckFree"
9551: CheckFree(occurrence5, "block2", "Z", "XY")
9552: stepName = "helpers.CheckPlacements"
9553: array187 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 15.0, 5.0, 10.0, 0.866025, -0.5, 0.0, 0.5, 0.866025, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0})
9554: CheckPlacements(doc, array187)
9555: stepName = "helpers.CheckAssembly"
9556: CheckAssembly(doc, 2, 2, 1)
            Case "A18c"
9558: stepName = "helpers.Dependency"
9559: filename1 = Dependency("P01a")
9560: stepName = "doc.Occurrences.AddByFilename"
9561: occurrence2 = doc.Occurrences.AddByFilename(filename1)
9562: stepName = "helpers.ClearInitialRelations"
9563: ClearInitialRelations(occurrence2)
9564: stepName = "occurrence2.PutTransform"
9565: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
9566: stepName = "doc.Relations3d.AddGround"
9567: ground3 = doc.Relations3d.AddGround(occurrence2)
9568: stepName = "helpers.Dependency"
9569: filename4 = Dependency("P01a")
9570: stepName = "doc.Occurrences.AddByFilename"
9571: occurrence5 = doc.Occurrences.AddByFilename(filename4)
9572: stepName = "helpers.ClearInitialRelations"
9573: ClearInitialRelations(occurrence5)
9574: stepName = "occurrence5.PutTransform"
9575: occurrence5.PutTransform(0.02, -0.02, 0.01, 0, 0, 1.5707963267948966)
9576: stepName = "occurrence5.OccurrenceDocument.Models.Item"
9577: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
9578: stepName = "helpers.FaceAt"
9579: face7 = FaceAt(componentmodel6, 0.0, 0.0, 0.0, 0, 0, -1)
9580: stepName = "doc.CreateReference"
9581: reference8 = doc.CreateReference(occurrence5, face7)
9582: stepName = "occurrence2.OccurrenceDocument.Models.Item"
9583: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
9584: stepName = "helpers.FaceAt"
9585: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.01, 0, 0, 1)
9586: stepName = "doc.CreateReference"
9587: reference11 = doc.CreateReference(occurrence2, face10)
9588: stepName = "doc.Relations3d.AddPlanar"
9589: array188 = TypedArray("Double", New Object() {0.0, 0.0, 0.0})
9590: array189 = TypedArray("Double", New Object() {0.0, 0.0, 0.01})
9591: relation12 = doc.Relations3d.AddPlanar(reference8, reference11, False, array188, array189)
9592: stepName = "relation12.FixedOffset"
9593: relation12.FixedOffset = True
9594: stepName = "relation12.Offset"
9595: relation12.Offset = 0.0
9596: stepName = "relation12.NormalsAligned"
9597: relation12.NormalsAligned = False
9598: stepName = "helpers.CardNote"
9599: CardNote("no limit stored: Solid Edge stores no rotation, cone or in-plane limit through its API")
9600: stepName = "occurrence5.PutTransform"
9601: occurrence5.PutTransform(0.02, -0.02, 0.01, 0, 0, 1.5707963267948966)
9602: stepName = "helpers.CheckJoint"
9603: CheckJoint(relation12, "planar", 0.0, 0.0, False)
9604: stepName = "helpers.CheckFree"
9605: CheckFree(occurrence5, "block2", "Z", "XY")
9606: stepName = "helpers.CheckPlacements"
9607: array190 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 20.0, -20.0, 10.0, 0.0, -1.0, 0.0, 1.0, 0.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0})
9608: CheckPlacements(doc, array190)
9609: stepName = "helpers.CheckAssembly"
9610: CheckAssembly(doc, 2, 2, 1)
            Case "A19a"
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
9629: occurrence5.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
9630: stepName = "helpers.BallJoint"
9631: BallJoint(doc, occurrence5, occurrence2, 0.0025, 0.0, 0.0, 0.0, 0.0, 0.01)
9632: stepName = "occurrence5.PutTransform"
9633: occurrence5.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
9634: stepName = "helpers.CheckFree"
9635: CheckFree(occurrence5, "pin", "XYZ", "")
9636: stepName = "helpers.CheckPlacements"
9637: array191 = TypedArray("Double", New Object() {0.0, 0.0, -10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0})
9638: CheckPlacements(doc, array191)
9639: stepName = "helpers.CheckAssembly"
9640: CheckAssembly(doc, 2, 4, 3)
            Case "A19b"
9642: stepName = "helpers.Dependency"
9643: filename1 = Dependency("P01a")
9644: stepName = "doc.Occurrences.AddByFilename"
9645: occurrence2 = doc.Occurrences.AddByFilename(filename1)
9646: stepName = "helpers.ClearInitialRelations"
9647: ClearInitialRelations(occurrence2)
9648: stepName = "occurrence2.PutTransform"
9649: occurrence2.PutTransform(0.0, 0.0, -0.01, 0, 0, 0)
9650: stepName = "doc.Relations3d.AddGround"
9651: ground3 = doc.Relations3d.AddGround(occurrence2)
9652: stepName = "helpers.Dependency"
9653: filename4 = Dependency("P16a")
9654: stepName = "doc.Occurrences.AddByFilename"
9655: occurrence5 = doc.Occurrences.AddByFilename(filename4)
9656: stepName = "helpers.ClearInitialRelations"
9657: ClearInitialRelations(occurrence5)
9658: stepName = "occurrence5.PutTransform"
9659: occurrence5.PutTransform(0.0, 0.0, 0.0, 0.5235987755982988, 0, 0)
9660: stepName = "helpers.BallJoint"
9661: BallJoint(doc, occurrence5, occurrence2, 0.0025, 0.0, 0.0, 0.0, 0.0, 0.01)
9662: stepName = "occurrence5.PutTransform"
9663: occurrence5.PutTransform(0.0, 0.0, 0.0, 0.5235987755982988, 0, 0)
9664: stepName = "helpers.CheckFree"
9665: CheckFree(occurrence5, "pin", "XYZ", "")
9666: stepName = "helpers.CheckPlacements"
9667: array192 = TypedArray("Double", New Object() {0.0, 0.0, -10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 0.866025, -0.5, 0.0, 0.5, 0.866025, 1.0, 0.0})
9668: CheckPlacements(doc, array192)
9669: stepName = "helpers.CheckAssembly"
9670: CheckAssembly(doc, 2, 4, 3)
            Case "A19c"
9672: stepName = "helpers.Dependency"
9673: filename1 = Dependency("P01a")
9674: stepName = "doc.Occurrences.AddByFilename"
9675: occurrence2 = doc.Occurrences.AddByFilename(filename1)
9676: stepName = "helpers.ClearInitialRelations"
9677: ClearInitialRelations(occurrence2)
9678: stepName = "occurrence2.PutTransform"
9679: occurrence2.PutTransform(0.0, 0.0, -0.01, 0, 0, 0)
9680: stepName = "doc.Relations3d.AddGround"
9681: ground3 = doc.Relations3d.AddGround(occurrence2)
9682: stepName = "helpers.Dependency"
9683: filename4 = Dependency("P16a")
9684: stepName = "doc.Occurrences.AddByFilename"
9685: occurrence5 = doc.Occurrences.AddByFilename(filename4)
9686: stepName = "helpers.ClearInitialRelations"
9687: ClearInitialRelations(occurrence5)
9688: stepName = "occurrence5.PutTransform"
9689: occurrence5.PutTransform(0.0, 0.0, 0.0, 0, 0.7853981633974483, 0)
9690: stepName = "helpers.BallJoint"
9691: BallJoint(doc, occurrence5, occurrence2, 0.0025, 0.0, 0.0, 0.0, 0.0, 0.01)
9692: stepName = "helpers.CardNote"
9693: CardNote("no limit stored: Solid Edge stores no rotation, cone or in-plane limit through its API")
9694: stepName = "occurrence5.PutTransform"
9695: occurrence5.PutTransform(0.0, 0.0, 0.0, 0, 0.7853981633974483, 0)
9696: stepName = "helpers.CheckFree"
9697: CheckFree(occurrence5, "pin", "XYZ", "")
9698: stepName = "helpers.CheckPlacements"
9699: array193 = TypedArray("Double", New Object() {0.0, 0.0, -10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 0.0, 0.0, 0.0, 0.707107, 0.0, 0.707107, 0.0, 1.0, 0.0, -0.707107, 0.0, 0.707107, 1.0, 0.0})
9700: CheckPlacements(doc, array193)
9701: stepName = "helpers.CheckAssembly"
9702: CheckAssembly(doc, 2, 4, 3)
            Case "A20a"
9704: stepName = "helpers.Dependency"
9705: filename1 = Dependency("P04a")
9706: stepName = "doc.Occurrences.AddByFilename"
9707: occurrence2 = doc.Occurrences.AddByFilename(filename1)
9708: stepName = "helpers.ClearInitialRelations"
9709: ClearInitialRelations(occurrence2)
9710: stepName = "occurrence2.PutTransform"
9711: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
9712: stepName = "doc.Relations3d.AddGround"
9713: ground3 = doc.Relations3d.AddGround(occurrence2)
9714: stepName = "helpers.MirrorOccurrence"
9715: occurrence4 = MirrorOccurrence(doc, occurrence2, "X", 0.02)
9716: stepName = "helpers.CheckPlacements"
9717: array194 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 40.0, 0.0, 0.0, -1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0})
9718: CheckPlacements(doc, array194)
9719: stepName = "helpers.CheckProbes"
9720: array195 = TypedArray("Double", New Object() {9.9, 14.9, 5.0, 0.0, 30.1, 14.9, 5.0, 0.0, 49.9, 14.9, 5.0, 1.0})
9721: CheckProbes(doc, array195)
9722: stepName = "helpers.CheckAssembly"
9723: CheckAssembly(doc, 2, 1, 0)
            Case "A20b"
9725: stepName = "helpers.Dependency"
9726: filename1 = Dependency("P04a")
9727: stepName = "doc.Occurrences.AddByFilename"
9728: occurrence2 = doc.Occurrences.AddByFilename(filename1)
9729: stepName = "helpers.ClearInitialRelations"
9730: ClearInitialRelations(occurrence2)
9731: stepName = "occurrence2.PutTransform"
9732: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
9733: stepName = "doc.Relations3d.AddGround"
9734: ground3 = doc.Relations3d.AddGround(occurrence2)
9735: stepName = "helpers.MirrorOccurrence"
9736: occurrence4 = MirrorOccurrence(doc, occurrence2, "Y", 0.04)
9737: stepName = "helpers.CheckPlacements"
9738: array196 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 80.0, 0.0, 1.0, 0.0, 0.0, 0.0, -1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0})
9739: CheckPlacements(doc, array196)
9740: stepName = "helpers.CheckProbes"
9741: array197 = TypedArray("Double", New Object() {9.9, 14.9, 5.0, 0.0, 9.9, 65.1, 5.0, 0.0, 9.9, 94.9, 5.0, 1.0})
9742: CheckProbes(doc, array197)
9743: stepName = "helpers.CheckAssembly"
9744: CheckAssembly(doc, 2, 1, 0)
            Case "A20c"
9746: stepName = "helpers.Dependency"
9747: filename1 = Dependency("P04a")
9748: stepName = "doc.Occurrences.AddByFilename"
9749: occurrence2 = doc.Occurrences.AddByFilename(filename1)
9750: stepName = "helpers.ClearInitialRelations"
9751: ClearInitialRelations(occurrence2)
9752: stepName = "occurrence2.PutTransform"
9753: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
9754: stepName = "doc.Relations3d.AddGround"
9755: ground3 = doc.Relations3d.AddGround(occurrence2)
9756: stepName = "helpers.MirroredPartFile"
9757: filename4 = MirroredPartFile(doc, "P04a", "P04a-mirrored", "YZ")
9758: stepName = "doc.Occurrences.AddByFilename"
9759: occurrence5 = doc.Occurrences.AddByFilename(filename4)
9760: stepName = "helpers.ClearInitialRelations"
9761: ClearInitialRelations(occurrence5)
9762: stepName = "occurrence5.PutTransform"
9763: occurrence5.PutTransform(0.04, 0.0, 0.0, 0, 0, 0)
9764: stepName = "helpers.CheckPlacements"
9765: array198 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 40.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0})
9766: CheckPlacements(doc, array198)
9767: stepName = "helpers.CheckProbes"
9768: array199 = TypedArray("Double", New Object() {9.9, 14.9, 5.0, 0.0, 30.1, 14.9, 5.0, 0.0, 49.9, 14.9, 5.0, 1.0})
9769: CheckProbes(doc, array199)
9770: stepName = "helpers.CheckAssembly"
9771: CheckAssembly(doc, 2, 1, 0)
            Case "A21a"
9773: stepName = "helpers.SubAssemblyFile"
9774: filename1 = SubAssemblyFile(doc, "A21a/A21-pair", "A21-pair")
9775: stepName = "doc.Occurrences.AddByFilename"
9776: occurrence2 = doc.Occurrences.AddByFilename(filename1)
9777: stepName = "helpers.ClearInitialRelations"
9778: ClearInitialRelations(occurrence2)
9779: stepName = "occurrence2.PutTransform"
9780: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
9781: stepName = "doc.Relations3d.AddGround"
9782: ground3 = doc.Relations3d.AddGround(occurrence2)
9783: stepName = "helpers.PatternOccurrence"
9784: PatternOccurrence(doc, occurrence2, "linear", 3, 0.04, "X")
9785: stepName = "helpers.CheckPlacements"
9786: array200 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 0.0, 0.0, 10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0, 40.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 40.0, 0.0, 10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0, 80.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 80.0, 0.0, 10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0})
9787: CheckPlacements(doc, array200)
9788: stepName = "helpers.CheckDistinctOccurrences"
9789: CheckDistinctOccurrences(doc, 3)
9790: stepName = "helpers.CheckAssembly"
9791: CheckAssembly(doc, -1, 1, 0)
            Case "A21b"
9793: stepName = "helpers.SubAssemblyFile"
9794: filename1 = SubAssemblyFile(doc, "A21b/A21-pair", "A21-pair")
9795: stepName = "doc.Occurrences.AddByFilename"
9796: occurrence2 = doc.Occurrences.AddByFilename(filename1)
9797: stepName = "helpers.ClearInitialRelations"
9798: ClearInitialRelations(occurrence2)
9799: stepName = "occurrence2.PutTransform"
9800: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
9801: stepName = "doc.Relations3d.AddGround"
9802: ground3 = doc.Relations3d.AddGround(occurrence2)
9803: stepName = "helpers.PatternOccurrence"
9804: PatternOccurrence(doc, occurrence2, "linear", 2, 0.025, "X")
9805: stepName = "helpers.CheckPlacements"
9806: array201 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 0.0, 0.0, 10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0, 25.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 25.0, 0.0, 10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0})
9807: CheckPlacements(doc, array201)
9808: stepName = "helpers.CheckDistinctOccurrences"
9809: CheckDistinctOccurrences(doc, 2)
9810: stepName = "helpers.CheckAssembly"
9811: CheckAssembly(doc, -1, 1, 0)
            Case "A21c"
9813: stepName = "helpers.SubAssemblyFile"
9814: filename1 = SubAssemblyFile(doc, "A21c/A21-pair", "A21-pair")
9815: stepName = "doc.Occurrences.AddByFilename"
9816: occurrence2 = doc.Occurrences.AddByFilename(filename1)
9817: stepName = "helpers.ClearInitialRelations"
9818: ClearInitialRelations(occurrence2)
9819: stepName = "occurrence2.PutTransform"
9820: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
9821: stepName = "doc.Relations3d.AddGround"
9822: ground3 = doc.Relations3d.AddGround(occurrence2)
9823: stepName = "helpers.PatternOccurrence"
9824: PatternOccurrence(doc, occurrence2, "linear", 3, 0.04, "Y")
9825: stepName = "helpers.CheckPlacements"
9826: array202 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 0.0, 0.0, 10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0, 0.0, 40.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 0.0, 40.0, 10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0, 0.0, 80.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 0.0, 80.0, 10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0})
9827: CheckPlacements(doc, array202)
9828: stepName = "helpers.CheckDistinctOccurrences"
9829: CheckDistinctOccurrences(doc, 3)
9830: stepName = "helpers.CheckAssembly"
9831: CheckAssembly(doc, -1, 1, 0)
            Case "A22a"
9833: stepName = "helpers.SubAssemblyFile"
9834: filename1 = SubAssemblyFile(doc, "A22a/A21-pair", "A21-pair")
9835: stepName = "doc.Occurrences.AddByFilename"
9836: occurrence2 = doc.Occurrences.AddByFilename(filename1)
9837: stepName = "helpers.ClearInitialRelations"
9838: ClearInitialRelations(occurrence2)
9839: stepName = "occurrence2.PutTransform"
9840: occurrence2.PutTransform(0.04, 0.0, 0.0, 0, 0, 0)
9841: stepName = "doc.Relations3d.AddGround"
9842: ground3 = doc.Relations3d.AddGround(occurrence2)
9843: stepName = "helpers.PatternOccurrence"
9844: PatternOccurrence(doc, occurrence2, "circular", 3, 2.0943951023931953, "Z")
9845: stepName = "helpers.CheckPlacements"
9846: array203 = TypedArray("Double", New Object() {40.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 40.0, 0.0, 10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0, -20.0, 34.641016, 0.0, -0.5, -0.866025, 0.0, 0.866025, -0.5, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, -20.0, 34.641016, 10.0, -0.5, -0.866025, 0.0, 0.866025, -0.5, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0, -20.0, -34.641016, 0.0, -0.5, 0.866025, 0.0, -0.866025, -0.5, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, -20.0, -34.641016, 10.0, -0.5, 0.866025, 0.0, -0.866025, -0.5, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0})
9847: CheckPlacements(doc, array203)
9848: stepName = "helpers.CheckDistinctOccurrences"
9849: CheckDistinctOccurrences(doc, 3)
9850: stepName = "helpers.CheckAssembly"
9851: CheckAssembly(doc, -1, 1, 0)
            Case "A22b"
9853: stepName = "helpers.SubAssemblyFile"
9854: filename1 = SubAssemblyFile(doc, "A22b/A21-pair", "A21-pair")
9855: stepName = "doc.Occurrences.AddByFilename"
9856: occurrence2 = doc.Occurrences.AddByFilename(filename1)
9857: stepName = "helpers.ClearInitialRelations"
9858: ClearInitialRelations(occurrence2)
9859: stepName = "occurrence2.PutTransform"
9860: occurrence2.PutTransform(0.04, 0.0, 0.0, 0, 0, 0)
9861: stepName = "doc.Relations3d.AddGround"
9862: ground3 = doc.Relations3d.AddGround(occurrence2)
9863: stepName = "helpers.PatternOccurrence"
9864: PatternOccurrence(doc, occurrence2, "circular", 2, 3.141592653589793, "Z")
9865: stepName = "helpers.CheckPlacements"
9866: array204 = TypedArray("Double", New Object() {40.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 40.0, 0.0, 10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0, -40.0, 0.0, 0.0, -1.0, 0.0, 0.0, 0.0, -1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, -40.0, 0.0, 10.0, -1.0, 0.0, 0.0, 0.0, -1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0})
9867: CheckPlacements(doc, array204)
9868: stepName = "helpers.CheckDistinctOccurrences"
9869: CheckDistinctOccurrences(doc, 2)
9870: stepName = "helpers.CheckAssembly"
9871: CheckAssembly(doc, -1, 1, 0)
            Case "A23a"
9873: stepName = "helpers.Dependency"
9874: filename1 = Dependency("P01a")
9875: stepName = "doc.Occurrences.AddByFilename"
9876: occurrence2 = doc.Occurrences.AddByFilename(filename1)
9877: stepName = "helpers.ClearInitialRelations"
9878: ClearInitialRelations(occurrence2)
9879: stepName = "occurrence2.PutTransform"
9880: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
9881: stepName = "doc.Relations3d.AddGround"
9882: ground3 = doc.Relations3d.AddGround(occurrence2)
9883: stepName = "helpers.Dependency"
9884: filename4 = Dependency("P16a")
9885: stepName = "doc.Occurrences.AddByFilename"
9886: occurrence5 = doc.Occurrences.AddByFilename(filename4)
9887: stepName = "helpers.ClearInitialRelations"
9888: ClearInitialRelations(occurrence5)
9889: stepName = "occurrence5.PutTransform"
9890: occurrence5.PutTransform(0.04, 0.0, 0.0, 0, 0, 0)
9891: stepName = "helpers.CardNote"
9892: CardNote("every part is already its own file link: placed from P01a.par and P16a.par")
9893: stepName = "helpers.CheckFree"
9894: CheckFree(occurrence5, "pin", "XYZ", "XYZ")
9895: stepName = "helpers.CheckPlacements"
9896: array205 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 40.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0})
9897: CheckPlacements(doc, array205)
9898: stepName = "helpers.CheckAssembly"
9899: CheckAssembly(doc, 2, 1, 0)
            Case "A23c"
9901: stepName = "helpers.Dependency"
9902: filename2 = Dependency("P01a")
9903: stepName = "helpers.CopyPartFile"
9904: filename1 = CopyPartFile(filename2, "A23c-P01a")
9905: stepName = "doc.Occurrences.AddByFilename"
9906: occurrence3 = doc.Occurrences.AddByFilename(filename1)
9907: stepName = "helpers.ClearInitialRelations"
9908: ClearInitialRelations(occurrence3)
9909: stepName = "occurrence3.PutTransform"
9910: occurrence3.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
9911: stepName = "doc.Relations3d.AddGround"
9912: ground4 = doc.Relations3d.AddGround(occurrence3)
9913: stepName = "helpers.Dependency"
9914: filename5 = Dependency("P16a")
9915: stepName = "doc.Occurrences.AddByFilename"
9916: occurrence6 = doc.Occurrences.AddByFilename(filename5)
9917: stepName = "helpers.ClearInitialRelations"
9918: ClearInitialRelations(occurrence6)
9919: stepName = "occurrence6.PutTransform"
9920: occurrence6.PutTransform(0.04, 0.0, 0.0, 0, 0, 0)
9921: stepName = "helpers.EditPartHeight"
9922: EditPartHeight(doc, occurrence3, 0.012)
9923: stepName = "helpers.CardNote"
9924: CardNote("every part is already its own file link: placed from A23c-P01a.par and P16a.par")
9925: stepName = "helpers.CheckFree"
9926: CheckFree(occurrence6, "pin", "XYZ", "XYZ")
9927: stepName = "helpers.CheckPlacements"
9928: array206 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 40.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0})
9929: CheckPlacements(doc, array206)
9930: stepName = "helpers.CheckProbes"
9931: array207 = TypedArray("Double", New Object() {0.0, 0.0, 11.0, 1.0, 0.0, 0.0, 13.0, 0.0})
9932: CheckProbes(doc, array207)
9933: stepName = "helpers.CheckAssembly"
9934: CheckAssembly(doc, 2, 1, 0)
            Case "A24a"
9936: stepName = "helpers.SubAssemblyFile"
9937: filename1 = SubAssemblyFile(doc, "A24a/A24-pair", "A24-pair")
9938: stepName = "doc.Occurrences.AddByFilename"
9939: occurrence2 = doc.Occurrences.AddByFilename(filename1)
9940: stepName = "helpers.ClearInitialRelations"
9941: ClearInitialRelations(occurrence2)
9942: stepName = "occurrence2.PutTransform"
9943: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
9944: stepName = "doc.Relations3d.AddGround"
9945: ground3 = doc.Relations3d.AddGround(occurrence2)
9946: stepName = "doc.Occurrences.AddByFilename"
9947: occurrence4 = doc.Occurrences.AddByFilename(filename1)
9948: stepName = "helpers.ClearInitialRelations"
9949: ClearInitialRelations(occurrence4)
9950: stepName = "occurrence4.PutTransform"
9951: occurrence4.PutTransform(0.05, 0.0, 0.0, 0, 0, 0)
9952: stepName = "doc.Relations3d.AddGround"
9953: ground5 = doc.Relations3d.AddGround(occurrence4)
9954: stepName = "helpers.SetFlexible"
9955: SetFlexible(doc, occurrence4)
9956: stepName = "helpers.MoveSubOccurrence"
9957: MoveSubOccurrence(occurrence4, 2, 0.006, 0.0, 0.0)
9958: stepName = "helpers.CardNote"
9959: CardNote("flexible subassembly: Solid Edge does not solve its relations for a part moved through the API, so the free moves are checked and the locked ones are not (the rigid copy refuses every move)")
9960: stepName = "helpers.CheckFreeInSub"
9961: CheckFreeInSub(occurrence2, 2, "pair1/pin", "", "", False)
9962: stepName = "helpers.CheckFreeInSub"
9963: CheckFreeInSub(occurrence4, 2, "pair2/pin", "Z", "XY", True)
9964: stepName = "helpers.CheckPlacements"
9965: array208 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 0.0, 0.0, 10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0, 50.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 56.0, 0.0, 10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0})
9966: CheckPlacements(doc, array208)
9967: stepName = "helpers.CheckAssembly"
9968: CheckAssembly(doc, 2, 2, 0)
            Case "A24b"
9970: stepName = "helpers.SubAssemblyFile"
9971: filename1 = SubAssemblyFile(doc, "A24b/A24-pair", "A24-pair")
9972: stepName = "doc.Occurrences.AddByFilename"
9973: occurrence2 = doc.Occurrences.AddByFilename(filename1)
9974: stepName = "helpers.ClearInitialRelations"
9975: ClearInitialRelations(occurrence2)
9976: stepName = "occurrence2.PutTransform"
9977: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
9978: stepName = "doc.Relations3d.AddGround"
9979: ground3 = doc.Relations3d.AddGround(occurrence2)
9980: stepName = "doc.Occurrences.AddByFilename"
9981: occurrence4 = doc.Occurrences.AddByFilename(filename1)
9982: stepName = "helpers.ClearInitialRelations"
9983: ClearInitialRelations(occurrence4)
9984: stepName = "occurrence4.PutTransform"
9985: occurrence4.PutTransform(0.05, 0.0, 0.0, 0, 0, 0)
9986: stepName = "doc.Relations3d.AddGround"
9987: ground5 = doc.Relations3d.AddGround(occurrence4)
9988: stepName = "helpers.SetFlexible"
9989: SetFlexible(doc, occurrence2)
9990: stepName = "helpers.MoveSubOccurrence"
9991: MoveSubOccurrence(occurrence2, 2, -0.006, 0.0, 0.0)
9992: stepName = "helpers.SetFlexible"
9993: SetFlexible(doc, occurrence4)
9994: stepName = "helpers.MoveSubOccurrence"
9995: MoveSubOccurrence(occurrence4, 2, 0.006, 0.0, 0.0)
9996: stepName = "helpers.CardNote"
9997: CardNote("flexible subassembly: Solid Edge does not solve its relations for a part moved through the API, so the free moves are checked and the locked ones are not (the rigid copy refuses every move)")
9998: stepName = "helpers.CheckFreeInSub"
9999: CheckFreeInSub(occurrence2, 2, "pair1/pin", "Z", "XY", True)
10000: stepName = "helpers.CheckFreeInSub"
10001: CheckFreeInSub(occurrence4, 2, "pair2/pin", "Z", "XY", True)
10002: stepName = "helpers.CheckPlacements"
10003: array209 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, -6.0, 0.0, 10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0, 50.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 56.0, 0.0, 10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0})
10004: CheckPlacements(doc, array209)
10005: stepName = "helpers.CheckAssembly"
10006: CheckAssembly(doc, 2, 2, 0)
            Case "A25a"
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
10039: array210 = TypedArray("Double", New Object() {0.0, 0.0, 0.0})
10040: array211 = TypedArray("Double", New Object() {0.0, 0.0, 0.01})
10041: relation12 = doc.Relations3d.AddPlanar(reference8, reference11, False, array210, array211)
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
10058: stepName = "helpers.CheckJoint"
10059: CheckJoint(relation12, "planar", 0.0, 0.0, False)
10060: stepName = "helpers.CheckFree"
10061: CheckFree(occurrence5, "pin", "Z", "XY")
10062: stepName = "helpers.CheckPlacements"
10063: array212 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 0.0, 0.0, 10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0, 60.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0})
10064: CheckPlacements(doc, array212)
10065: stepName = "helpers.CheckAssembly"
10066: CheckAssembly(doc, 3, 3, 1)
            Case "A25b"
10068: stepName = "helpers.Dependency"
10069: filename1 = Dependency("P01a")
10070: stepName = "doc.Occurrences.AddByFilename"
10071: occurrence2 = doc.Occurrences.AddByFilename(filename1)
10072: stepName = "helpers.ClearInitialRelations"
10073: ClearInitialRelations(occurrence2)
10074: stepName = "occurrence2.PutTransform"
10075: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
10076: stepName = "doc.Relations3d.AddGround"
10077: ground3 = doc.Relations3d.AddGround(occurrence2)
10078: stepName = "helpers.Dependency"
10079: filename4 = Dependency("P16a")
10080: stepName = "doc.Occurrences.AddByFilename"
10081: occurrence5 = doc.Occurrences.AddByFilename(filename4)
10082: stepName = "helpers.ClearInitialRelations"
10083: ClearInitialRelations(occurrence5)
10084: stepName = "occurrence5.PutTransform"
10085: occurrence5.PutTransform(0.0, 0.0, 0.01, 0, 0, 0)
10086: stepName = "occurrence5.OccurrenceDocument.Models.Item"
10087: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
10088: stepName = "helpers.FaceAt"
10089: face7 = FaceAt(componentmodel6, 0.0, 0.0, 0.0, 0, 0, -1)
10090: stepName = "doc.CreateReference"
10091: reference8 = doc.CreateReference(occurrence5, face7)
10092: stepName = "occurrence2.OccurrenceDocument.Models.Item"
10093: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
10094: stepName = "helpers.FaceAt"
10095: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.01, 0, 0, 1)
10096: stepName = "doc.CreateReference"
10097: reference11 = doc.CreateReference(occurrence2, face10)
10098: stepName = "doc.Relations3d.AddPlanar"
10099: array213 = TypedArray("Double", New Object() {0.0, 0.0, 0.0})
10100: array214 = TypedArray("Double", New Object() {0.0, 0.0, 0.01})
10101: relation12 = doc.Relations3d.AddPlanar(reference8, reference11, False, array213, array214)
10102: stepName = "relation12.FixedOffset"
10103: relation12.FixedOffset = True
10104: stepName = "relation12.Offset"
10105: relation12.Offset = 0.0
10106: stepName = "relation12.NormalsAligned"
10107: relation12.NormalsAligned = False
10108: stepName = "helpers.Dependency"
10109: filename13 = Dependency("P02a")
10110: stepName = "doc.Occurrences.AddByFilename"
10111: occurrence14 = doc.Occurrences.AddByFilename(filename13)
10112: stepName = "helpers.ClearInitialRelations"
10113: ClearInitialRelations(occurrence14)
10114: stepName = "occurrence14.PutTransform"
10115: occurrence14.PutTransform(0.06, 0.0, 0.0, 0, 0, 0)
10116: stepName = "doc.Relations3d.AddGround"
10117: ground15 = doc.Relations3d.AddGround(occurrence14)
10118: stepName = "helpers.SuppressOccurrence"
10119: SuppressOccurrence(occurrence5, True)
10120: stepName = "helpers.CheckPlacements"
10121: array215 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 60.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0})
10122: CheckPlacements(doc, array215)
10123: stepName = "helpers.CheckAssembly"
10124: CheckAssembly(doc, 2, 3, 0)
            Case "A25c"
10126: stepName = "helpers.Dependency"
10127: filename1 = Dependency("P01a")
10128: stepName = "doc.Occurrences.AddByFilename"
10129: occurrence2 = doc.Occurrences.AddByFilename(filename1)
10130: stepName = "helpers.ClearInitialRelations"
10131: ClearInitialRelations(occurrence2)
10132: stepName = "occurrence2.PutTransform"
10133: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
10134: stepName = "doc.Relations3d.AddGround"
10135: ground3 = doc.Relations3d.AddGround(occurrence2)
10136: stepName = "helpers.Dependency"
10137: filename4 = Dependency("P16a")
10138: stepName = "doc.Occurrences.AddByFilename"
10139: occurrence5 = doc.Occurrences.AddByFilename(filename4)
10140: stepName = "helpers.ClearInitialRelations"
10141: ClearInitialRelations(occurrence5)
10142: stepName = "occurrence5.PutTransform"
10143: occurrence5.PutTransform(0.0, 0.0, 0.01, 0, 0, 0)
10144: stepName = "occurrence5.OccurrenceDocument.Models.Item"
10145: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
10146: stepName = "helpers.FaceAt"
10147: face7 = FaceAt(componentmodel6, 0.0, 0.0, 0.0, 0, 0, -1)
10148: stepName = "doc.CreateReference"
10149: reference8 = doc.CreateReference(occurrence5, face7)
10150: stepName = "occurrence2.OccurrenceDocument.Models.Item"
10151: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
10152: stepName = "helpers.FaceAt"
10153: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.01, 0, 0, 1)
10154: stepName = "doc.CreateReference"
10155: reference11 = doc.CreateReference(occurrence2, face10)
10156: stepName = "doc.Relations3d.AddPlanar"
10157: array216 = TypedArray("Double", New Object() {0.0, 0.0, 0.0})
10158: array217 = TypedArray("Double", New Object() {0.0, 0.0, 0.01})
10159: relation12 = doc.Relations3d.AddPlanar(reference8, reference11, False, array216, array217)
10160: stepName = "relation12.FixedOffset"
10161: relation12.FixedOffset = True
10162: stepName = "relation12.Offset"
10163: relation12.Offset = 0.0
10164: stepName = "relation12.NormalsAligned"
10165: relation12.NormalsAligned = False
10166: stepName = "helpers.Dependency"
10167: filename13 = Dependency("P02a")
10168: stepName = "doc.Occurrences.AddByFilename"
10169: occurrence14 = doc.Occurrences.AddByFilename(filename13)
10170: stepName = "helpers.ClearInitialRelations"
10171: ClearInitialRelations(occurrence14)
10172: stepName = "occurrence14.PutTransform"
10173: occurrence14.PutTransform(0.06, 0.0, 0.0, 0, 0, 0)
10174: stepName = "doc.Relations3d.AddGround"
10175: ground15 = doc.Relations3d.AddGround(occurrence14)
10176: stepName = "helpers.SuppressOccurrence"
10177: SuppressOccurrence(occurrence14, True)
10178: stepName = "helpers.CheckJoint"
10179: CheckJoint(relation12, "planar", 0.0, 0.0, False)
10180: stepName = "helpers.CheckFree"
10181: CheckFree(occurrence5, "pin", "Z", "XY")
10182: stepName = "helpers.CheckPlacements"
10183: array218 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 0.0, 0.0, 10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0})
10184: CheckPlacements(doc, array218)
10185: stepName = "helpers.CheckAssembly"
10186: CheckAssembly(doc, 2, 3, 1)
            Case "A25d"
10188: stepName = "helpers.Dependency"
10189: filename1 = Dependency("P01a")
10190: stepName = "doc.Occurrences.AddByFilename"
10191: occurrence2 = doc.Occurrences.AddByFilename(filename1)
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
10205: occurrence5.PutTransform(0.0, 0.0, 0.01, 0, 0, 0)
10206: stepName = "occurrence5.OccurrenceDocument.Models.Item"
10207: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
10208: stepName = "helpers.FaceAt"
10209: face7 = FaceAt(componentmodel6, 0.0, 0.0, 0.0, 0, 0, -1)
10210: stepName = "doc.CreateReference"
10211: reference8 = doc.CreateReference(occurrence5, face7)
10212: stepName = "occurrence2.OccurrenceDocument.Models.Item"
10213: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
10214: stepName = "helpers.FaceAt"
10215: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.01, 0, 0, 1)
10216: stepName = "doc.CreateReference"
10217: reference11 = doc.CreateReference(occurrence2, face10)
10218: stepName = "doc.Relations3d.AddPlanar"
10219: array219 = TypedArray("Double", New Object() {0.0, 0.0, 0.0})
10220: array220 = TypedArray("Double", New Object() {0.0, 0.0, 0.01})
10221: relation12 = doc.Relations3d.AddPlanar(reference8, reference11, False, array219, array220)
10222: stepName = "relation12.FixedOffset"
10223: relation12.FixedOffset = True
10224: stepName = "relation12.Offset"
10225: relation12.Offset = 0.0
10226: stepName = "relation12.NormalsAligned"
10227: relation12.NormalsAligned = False
10228: stepName = "helpers.Dependency"
10229: filename13 = Dependency("P02a")
10230: stepName = "doc.Occurrences.AddByFilename"
10231: occurrence14 = doc.Occurrences.AddByFilename(filename13)
10232: stepName = "helpers.ClearInitialRelations"
10233: ClearInitialRelations(occurrence14)
10234: stepName = "occurrence14.PutTransform"
10235: occurrence14.PutTransform(0.06, 0.0, 0.0, 0, 0, 0)
10236: stepName = "doc.Relations3d.AddGround"
10237: ground15 = doc.Relations3d.AddGround(occurrence14)
10238: stepName = "helpers.SuppressRelation"
10239: SuppressRelation(relation12)
10240: stepName = "helpers.CheckFree"
10241: CheckFree(occurrence5, "pin", "XYZ", "XYZ")
10242: stepName = "helpers.CheckPlacements"
10243: array221 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 0.0, 0.0, 10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0, 60.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0})
10244: CheckPlacements(doc, array221)
10245: stepName = "helpers.CheckAssembly"
10246: CheckAssembly(doc, 3, 3, 0)
            Case "A26a"
10248: stepName = "helpers.FamilyPartFile"
10249: filename1 = FamilyPartFile(doc, "A26-block", 0.02, 0.03, 0.01, 0.002)
10250: stepName = "helpers.PlaceFamilyMember"
10251: occurrence2 = PlaceFamilyMember(doc, filename1, "Tall")
10252: stepName = "helpers.ClearInitialRelations"
10253: ClearInitialRelations(occurrence2)
10254: stepName = "occurrence2.PutTransform"
10255: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
10256: stepName = "doc.Relations3d.AddGround"
10257: ground3 = doc.Relations3d.AddGround(occurrence2)
10258: stepName = "helpers.Dependency"
10259: filename4 = Dependency("P16a")
10260: stepName = "doc.Occurrences.AddByFilename"
10261: occurrence5 = doc.Occurrences.AddByFilename(filename4)
10262: stepName = "helpers.ClearInitialRelations"
10263: ClearInitialRelations(occurrence5)
10264: stepName = "occurrence5.PutTransform"
10265: occurrence5.PutTransform(0.0, 0.0, 0.012, 0, 0, 0)
10266: stepName = "occurrence5.OccurrenceDocument.Models.Item"
10267: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
10268: stepName = "helpers.FaceAt"
10269: face7 = FaceAt(componentmodel6, 0.0, 0.0, 0.0, 0, 0, -1)
10270: stepName = "doc.CreateReference"
10271: reference8 = doc.CreateReference(occurrence5, face7)
10272: stepName = "occurrence2.OccurrenceDocument.Models.Item"
10273: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
10274: stepName = "helpers.FaceAt"
10275: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.012, 0, 0, 1)
10276: stepName = "doc.CreateReference"
10277: reference11 = doc.CreateReference(occurrence2, face10)
10278: stepName = "doc.Relations3d.AddPlanar"
10279: array222 = TypedArray("Double", New Object() {0.0, 0.0, 0.0})
10280: array223 = TypedArray("Double", New Object() {0.0, 0.0, 0.012})
10281: relation12 = doc.Relations3d.AddPlanar(reference8, reference11, False, array222, array223)
10282: stepName = "relation12.FixedOffset"
10283: relation12.FixedOffset = True
10284: stepName = "relation12.Offset"
10285: relation12.Offset = 0.0
10286: stepName = "relation12.NormalsAligned"
10287: relation12.NormalsAligned = False
10288: stepName = "helpers.CheckJoint"
10289: CheckJoint(relation12, "planar", 0.0, 0.0, False)
10290: stepName = "helpers.CheckFree"
10291: CheckFree(occurrence5, "pin", "Z", "XY")
10292: stepName = "helpers.CheckPlacements"
10293: array224 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 0.0, 0.0, 12.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0})
10294: CheckPlacements(doc, array224)
10295: stepName = "helpers.CheckAssembly"
10296: CheckAssembly(doc, 2, 2, 1)
            Case "A26b"
10298: stepName = "helpers.FamilyPartFile"
10299: filename1 = FamilyPartFile(doc, "A26-block", 0.02, 0.03, 0.01, 0.002)
10300: stepName = "helpers.PlaceFamilyMember"
10301: occurrence2 = PlaceFamilyMember(doc, filename1, "Default")
10302: stepName = "helpers.ClearInitialRelations"
10303: ClearInitialRelations(occurrence2)
10304: stepName = "occurrence2.PutTransform"
10305: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
10306: stepName = "doc.Relations3d.AddGround"
10307: ground3 = doc.Relations3d.AddGround(occurrence2)
10308: stepName = "helpers.Dependency"
10309: filename4 = Dependency("P16a")
10310: stepName = "doc.Occurrences.AddByFilename"
10311: occurrence5 = doc.Occurrences.AddByFilename(filename4)
10312: stepName = "helpers.ClearInitialRelations"
10313: ClearInitialRelations(occurrence5)
10314: stepName = "occurrence5.PutTransform"
10315: occurrence5.PutTransform(0.0, 0.0, 0.01, 0, 0, 0)
10316: stepName = "occurrence5.OccurrenceDocument.Models.Item"
10317: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
10318: stepName = "helpers.FaceAt"
10319: face7 = FaceAt(componentmodel6, 0.0, 0.0, 0.0, 0, 0, -1)
10320: stepName = "doc.CreateReference"
10321: reference8 = doc.CreateReference(occurrence5, face7)
10322: stepName = "occurrence2.OccurrenceDocument.Models.Item"
10323: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
10324: stepName = "helpers.FaceAt"
10325: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.01, 0, 0, 1)
10326: stepName = "doc.CreateReference"
10327: reference11 = doc.CreateReference(occurrence2, face10)
10328: stepName = "doc.Relations3d.AddPlanar"
10329: array225 = TypedArray("Double", New Object() {0.0, 0.0, 0.0})
10330: array226 = TypedArray("Double", New Object() {0.0, 0.0, 0.01})
10331: relation12 = doc.Relations3d.AddPlanar(reference8, reference11, False, array225, array226)
10332: stepName = "relation12.FixedOffset"
10333: relation12.FixedOffset = True
10334: stepName = "relation12.Offset"
10335: relation12.Offset = 0.0
10336: stepName = "relation12.NormalsAligned"
10337: relation12.NormalsAligned = False
10338: stepName = "helpers.CheckJoint"
10339: CheckJoint(relation12, "planar", 0.0, 0.0, False)
10340: stepName = "helpers.CheckFree"
10341: CheckFree(occurrence5, "pin", "Z", "XY")
10342: stepName = "helpers.CheckPlacements"
10343: array227 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 0.0, 0.0, 10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0})
10344: CheckPlacements(doc, array227)
10345: stepName = "helpers.CheckAssembly"
10346: CheckAssembly(doc, 2, 2, 1)
            Case "S08a"
10348: stepName = "helpers.BasePlane"
10349: plane1 = BasePlane(doc, "XZ")
10350: stepName = "doc.ProfileSets.Add"
10351: ps2 = doc.ProfileSets.Add()
10352: stepName = "ps2.Profiles.Add"
10353: profile3 = ps2.Profiles.Add(plane1)
10354: stepName = "profile3.Lines2d.AddBy2Points"
10355: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.05, 0.0, 0.0, 0), Coordinate(profile3, 0.05, 0.0, 0.0, 1))
10356: stepName = "profile3.Dimensions.Constraint"
10357: profile3.Dimensions.Constraint = False
10358: stepName = "profile3.Dimensions.AddLength"
10359: dimension5 = profile3.Dimensions.AddLength(line4)
10360: stepName = "profile3.Lines2d.AddBy2Points"
10361: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.05, 0.0, 0.0, 0), Coordinate(profile3, 0.05, 0.0, 0.0, 1), Coordinate(profile3, 0.05, 0.0, 0.03, 0), Coordinate(profile3, 0.05, 0.0, 0.03, 1))
10362: stepName = "profile3.Dimensions.Constraint"
10363: profile3.Dimensions.Constraint = False
10364: stepName = "profile3.Dimensions.AddLength"
10365: dimension7 = profile3.Dimensions.AddLength(line6)
10366: stepName = "profile3.Relations2d.AddKeypoint"
10367: profile3.Relations2d.AddKeypoint(line4, 1, line6, 0)
10368: stepName = "profile3.Relations2d.AddFix"
10369: profile3.Relations2d.AddFix(line4)
10370: stepName = "profile3.End"
10371: validation8 = profile3.[End](12)
10372: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
10373: stepName = "profile3.Visible"
10374: profile3.Visible = False
10375: stepName = "doc.SetGlobalParameter"
10376: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
10377: stepName = "doc.SetGlobalParameter"
10378: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
10379: stepName = "doc.SetGlobalParameter"
10380: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
10381: stepName = "helpers.BodyVolume"
10382: volume9 = BodyVolume(doc)
10383: stepName = "doc.Models.AddBaseContourFlange"
10384: model = InvokeTyped(doc.Models, "Models", "AddBaseContourFlange", New Object() {profile3, ApiConstant("FeaturePropertyConstants", "igLeft"), ApiConstant("FeaturePropertyConstants", "igFinite"), ApiConstant("FeaturePropertyConstants", "igLeft"), 0.04, 0.001, 0.44, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
10385: stepName = "helpers.CheckFeature"
10386: CheckFeature(doc, model, volume9, "add", "doc.Models.AddBaseContourFlange", True)
10387: stepName = "doc.Models.Item"
10388: model = doc.Models.Item(1)
10389: stepName = "helpers.CheckContourBase"
10390: CheckContourBase(doc, model, 0.05, 0.03, 0.04, 0.002, 0.001)
            Case "S08b"
10392: stepName = "helpers.BasePlane"
10393: plane1 = BasePlane(doc, "XZ")
10394: stepName = "doc.ProfileSets.Add"
10395: ps2 = doc.ProfileSets.Add()
10396: stepName = "ps2.Profiles.Add"
10397: profile3 = ps2.Profiles.Add(plane1)
10398: stepName = "profile3.Lines2d.AddBy2Points"
10399: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.05, 0.0, 0.0, 0), Coordinate(profile3, 0.05, 0.0, 0.0, 1))
10400: stepName = "profile3.Dimensions.Constraint"
10401: profile3.Dimensions.Constraint = False
10402: stepName = "profile3.Dimensions.AddLength"
10403: dimension5 = profile3.Dimensions.AddLength(line4)
10404: stepName = "profile3.Lines2d.AddBy2Points"
10405: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.05, 0.0, 0.0, 0), Coordinate(profile3, 0.05, 0.0, 0.0, 1), Coordinate(profile3, 0.05, 0.0, 0.03, 0), Coordinate(profile3, 0.05, 0.0, 0.03, 1))
10406: stepName = "profile3.Dimensions.Constraint"
10407: profile3.Dimensions.Constraint = False
10408: stepName = "profile3.Dimensions.AddLength"
10409: dimension7 = profile3.Dimensions.AddLength(line6)
10410: stepName = "profile3.Relations2d.AddKeypoint"
10411: profile3.Relations2d.AddKeypoint(line4, 1, line6, 0)
10412: stepName = "profile3.Relations2d.AddFix"
10413: profile3.Relations2d.AddFix(line4)
10414: stepName = "profile3.End"
10415: validation8 = profile3.[End](12)
10416: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
10417: stepName = "profile3.Visible"
10418: profile3.Visible = False
10419: stepName = "doc.SetGlobalParameter"
10420: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
10421: stepName = "doc.SetGlobalParameter"
10422: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
10423: stepName = "doc.SetGlobalParameter"
10424: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
10425: stepName = "helpers.BodyVolume"
10426: volume9 = BodyVolume(doc)
10427: stepName = "doc.Models.AddBaseContourFlange"
10428: model = InvokeTyped(doc.Models, "Models", "AddBaseContourFlange", New Object() {profile3, ApiConstant("FeaturePropertyConstants", "igLeft"), ApiConstant("FeaturePropertyConstants", "igFinite"), ApiConstant("FeaturePropertyConstants", "igLeft"), 0.05, 0.001, 0.44, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
10429: stepName = "helpers.CheckFeature"
10430: CheckFeature(doc, model, volume9, "add", "doc.Models.AddBaseContourFlange", True)
10431: stepName = "doc.Models.Item"
10432: model = doc.Models.Item(1)
10433: stepName = "helpers.CheckContourBase"
10434: CheckContourBase(doc, model, 0.05, 0.03, 0.05, 0.002, 0.001)
            Case "S11a"
10436: stepName = "helpers.BasePlane"
10437: plane1 = BasePlane(doc, "XY")
10438: stepName = "doc.ProfileSets.Add"
10439: ps2 = doc.ProfileSets.Add()
10440: stepName = "ps2.Profiles.Add"
10441: profile3 = ps2.Profiles.Add(plane1)
10442: stepName = "profile3.Lines2d.AddBy2Points"
10443: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
10444: stepName = "profile3.Lines2d.AddBy2Points"
10445: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
10446: stepName = "profile3.Lines2d.AddBy2Points"
10447: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
10448: stepName = "profile3.Lines2d.AddBy2Points"
10449: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
10450: stepName = "profile3.Relations2d.AddKeypoint"
10451: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
10452: stepName = "profile3.Relations2d.AddKeypoint"
10453: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
10454: stepName = "profile3.Relations2d.AddKeypoint"
10455: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
10456: stepName = "profile3.Relations2d.AddKeypoint"
10457: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
10458: stepName = "profile3.Relations2d.AddFix"
10459: profile3.Relations2d.AddFix(line4)
10460: stepName = "profile3.Relations2d.AddFix"
10461: profile3.Relations2d.AddFix(line6)
10462: stepName = "profile3.Dimensions.Constraint"
10463: profile3.Dimensions.Constraint = False
10464: stepName = "profile3.Dimensions.AddLength"
10465: dimension8 = profile3.Dimensions.AddLength(line4)
10466: stepName = "profile3.Dimensions.AddLength"
10467: dimension9 = profile3.Dimensions.AddLength(line5)
10468: stepName = "profile3.End"
10469: validation10 = profile3.[End](12)
10470: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
10471: stepName = "profile3.Visible"
10472: profile3.Visible = False
10473: stepName = "doc.SetGlobalParameter"
10474: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
10475: stepName = "doc.SetGlobalParameter"
10476: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
10477: stepName = "doc.SetGlobalParameter"
10478: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
10479: stepName = "helpers.BodyVolume"
10480: volume11 = BodyVolume(doc)
10481: stepName = "doc.Models.AddBaseTab"
10482: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
10483: stepName = "helpers.CheckFeature"
10484: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
10485: stepName = "helpers.EdgeAt"
10486: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
10487: stepName = "helpers.FlangeDiagnostic"
10488: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
10489: stepName = "helpers.BodyVolume"
10490: volume15 = BodyVolume(doc)
10491: stepName = "model.MultiEdgeFlanges.Add"
10492: array228 = TypedArray("Object", New Object() {edge12})
10493: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array228, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
10494: stepName = "helpers.CheckFeature"
10495: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
10496: stepName = "helpers.FaceAt"
10497: face17 = FaceAt(model, 0.05, 0.03, 0.002, 0, 0, 1)
10498: stepName = "helpers.BendFace"
10499: bend18 = BendFace(model)
10500: stepName = "helpers.BodyVolume"
10501: volume19 = BodyVolume(doc)
10502: stepName = "model.Unbends.Add"
10503: unbend16 = InvokeTyped(model.Unbends, "Unbends", "Add", New Object() {face17, bend18})
10504: stepName = "helpers.CheckFeature"
10505: CheckFeature(doc, unbend16, volume19, "change", "model.Unbends.Add", False)
            Case "S11b"
10507: stepName = "helpers.BasePlane"
10508: plane1 = BasePlane(doc, "XY")
10509: stepName = "doc.ProfileSets.Add"
10510: ps2 = doc.ProfileSets.Add()
10511: stepName = "ps2.Profiles.Add"
10512: profile3 = ps2.Profiles.Add(plane1)
10513: stepName = "profile3.Lines2d.AddBy2Points"
10514: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
10515: stepName = "profile3.Lines2d.AddBy2Points"
10516: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
10517: stepName = "profile3.Lines2d.AddBy2Points"
10518: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
10519: stepName = "profile3.Lines2d.AddBy2Points"
10520: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
10521: stepName = "profile3.Relations2d.AddKeypoint"
10522: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
10523: stepName = "profile3.Relations2d.AddKeypoint"
10524: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
10525: stepName = "profile3.Relations2d.AddKeypoint"
10526: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
10527: stepName = "profile3.Relations2d.AddKeypoint"
10528: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
10529: stepName = "profile3.Relations2d.AddFix"
10530: profile3.Relations2d.AddFix(line4)
10531: stepName = "profile3.Relations2d.AddFix"
10532: profile3.Relations2d.AddFix(line6)
10533: stepName = "profile3.Dimensions.Constraint"
10534: profile3.Dimensions.Constraint = False
10535: stepName = "profile3.Dimensions.AddLength"
10536: dimension8 = profile3.Dimensions.AddLength(line4)
10537: stepName = "profile3.Dimensions.AddLength"
10538: dimension9 = profile3.Dimensions.AddLength(line5)
10539: stepName = "profile3.End"
10540: validation10 = profile3.[End](12)
10541: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
10542: stepName = "profile3.Visible"
10543: profile3.Visible = False
10544: stepName = "doc.SetGlobalParameter"
10545: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
10546: stepName = "doc.SetGlobalParameter"
10547: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
10548: stepName = "doc.SetGlobalParameter"
10549: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
10550: stepName = "helpers.BodyVolume"
10551: volume11 = BodyVolume(doc)
10552: stepName = "doc.Models.AddBaseTab"
10553: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
10554: stepName = "helpers.CheckFeature"
10555: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
10556: stepName = "helpers.EdgeAt"
10557: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
10558: stepName = "helpers.FlangeDiagnostic"
10559: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
10560: stepName = "helpers.BodyVolume"
10561: volume15 = BodyVolume(doc)
10562: stepName = "model.MultiEdgeFlanges.Add"
10563: array229 = TypedArray("Object", New Object() {edge12})
10564: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array229, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
10565: stepName = "helpers.CheckFeature"
10566: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
10567: stepName = "helpers.FaceAt"
10568: face17 = FaceAt(model, 0.05, 0.03, 0.002, 0, 0, 1)
10569: stepName = "helpers.BendFace"
10570: bend18 = BendFace(model)
10571: stepName = "helpers.BodyVolume"
10572: volume19 = BodyVolume(doc)
10573: stepName = "model.Unbends.Add"
10574: unbend16 = InvokeTyped(model.Unbends, "Unbends", "Add", New Object() {face17, bend18})
10575: stepName = "helpers.CheckFeature"
10576: CheckFeature(doc, unbend16, volume19, "change", "model.Unbends.Add", False)
10577: stepName = "helpers.FlatBendFace"
10578: bend21 = FlatBendFace(model, 0.002)
10579: stepName = "helpers.BodyVolume"
10580: volume22 = BodyVolume(doc)
10581: stepName = "model.Rebends.Add"
10582: rebend20 = InvokeTyped(model.Rebends, "Rebends", "Add", New Object() {bend21})
10583: stepName = "helpers.CheckFeature"
10584: CheckFeature(doc, rebend20, volume22, "change", "model.Rebends.Add", False)
            Case "S12a"
10586: stepName = "helpers.BasePlane"
10587: plane1 = BasePlane(doc, "XY")
10588: stepName = "doc.ProfileSets.Add"
10589: ps2 = doc.ProfileSets.Add()
10590: stepName = "ps2.Profiles.Add"
10591: profile3 = ps2.Profiles.Add(plane1)
10592: stepName = "profile3.Lines2d.AddBy2Points"
10593: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
10594: stepName = "profile3.Lines2d.AddBy2Points"
10595: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
10596: stepName = "profile3.Lines2d.AddBy2Points"
10597: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
10598: stepName = "profile3.Lines2d.AddBy2Points"
10599: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
10600: stepName = "profile3.Relations2d.AddKeypoint"
10601: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
10602: stepName = "profile3.Relations2d.AddKeypoint"
10603: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
10604: stepName = "profile3.Relations2d.AddKeypoint"
10605: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
10606: stepName = "profile3.Relations2d.AddKeypoint"
10607: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
10608: stepName = "profile3.Relations2d.AddFix"
10609: profile3.Relations2d.AddFix(line4)
10610: stepName = "profile3.Relations2d.AddFix"
10611: profile3.Relations2d.AddFix(line6)
10612: stepName = "profile3.Dimensions.Constraint"
10613: profile3.Dimensions.Constraint = False
10614: stepName = "profile3.Dimensions.AddLength"
10615: dimension8 = profile3.Dimensions.AddLength(line4)
10616: stepName = "profile3.Dimensions.AddLength"
10617: dimension9 = profile3.Dimensions.AddLength(line5)
10618: stepName = "profile3.End"
10619: validation10 = profile3.[End](12)
10620: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
10621: stepName = "profile3.Visible"
10622: profile3.Visible = False
10623: stepName = "doc.SetGlobalParameter"
10624: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
10625: stepName = "doc.SetGlobalParameter"
10626: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
10627: stepName = "doc.SetGlobalParameter"
10628: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
10629: stepName = "helpers.BodyVolume"
10630: volume11 = BodyVolume(doc)
10631: stepName = "doc.Models.AddBaseTab"
10632: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
10633: stepName = "helpers.CheckFeature"
10634: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
10635: stepName = "helpers.EdgeAt"
10636: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
10637: stepName = "helpers.FlangeDiagnostic"
10638: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
10639: stepName = "helpers.BodyVolume"
10640: volume15 = BodyVolume(doc)
10641: stepName = "model.MultiEdgeFlanges.Add"
10642: array230 = TypedArray("Object", New Object() {edge12})
10643: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array230, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
10644: stepName = "helpers.CheckFeature"
10645: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
10646: stepName = "helpers.FaceAt"
10647: face17 = FaceAt(model, 0.05, 0.03, 0.002, 0, 0, 1)
10648: stepName = "helpers.BendFace"
10649: bend18 = BendFace(model)
10650: stepName = "helpers.BodyVolume"
10651: volume19 = BodyVolume(doc)
10652: stepName = "model.Unbends.Add"
10653: unbend16 = InvokeTyped(model.Unbends, "Unbends", "Add", New Object() {face17, bend18})
10654: stepName = "helpers.CheckFeature"
10655: CheckFeature(doc, unbend16, volume19, "change", "model.Unbends.Add", False)
10656: stepName = "helpers.FaceAt"
10657: face20 = FaceAt(model, 0.05, 0.055, 0.002, 0, 0, 1)
10658: stepName = "doc.RefPlanes.AddParallelByDistance"
10659: plane21 = doc.RefPlanes.AddParallelByDistance(face20, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
10660: stepName = "doc.ProfileSets.Add"
10661: ps22 = doc.ProfileSets.Add()
10662: stepName = "ps22.Profiles.Add"
10663: profile23 = ps22.Profiles.Add(plane21)
10664: stepName = "profile23.Lines2d.AddBy2Points"
10665: line24 = profile23.Lines2d.AddBy2Points(Coordinate(profile23, 0.04, 0.05, 0.002, 0), Coordinate(profile23, 0.04, 0.05, 0.002, 1), Coordinate(profile23, 0.06, 0.05, 0.002, 0), Coordinate(profile23, 0.06, 0.05, 0.002, 1))
10666: stepName = "profile23.Lines2d.AddBy2Points"
10667: line25 = profile23.Lines2d.AddBy2Points(Coordinate(profile23, 0.06, 0.05, 0.002, 0), Coordinate(profile23, 0.06, 0.05, 0.002, 1), Coordinate(profile23, 0.06, 0.066, 0.002, 0), Coordinate(profile23, 0.06, 0.066, 0.002, 1))
10668: stepName = "profile23.Lines2d.AddBy2Points"
10669: line26 = profile23.Lines2d.AddBy2Points(Coordinate(profile23, 0.06, 0.066, 0.002, 0), Coordinate(profile23, 0.06, 0.066, 0.002, 1), Coordinate(profile23, 0.04, 0.066, 0.002, 0), Coordinate(profile23, 0.04, 0.066, 0.002, 1))
10670: stepName = "profile23.Lines2d.AddBy2Points"
10671: line27 = profile23.Lines2d.AddBy2Points(Coordinate(profile23, 0.04, 0.066, 0.002, 0), Coordinate(profile23, 0.04, 0.066, 0.002, 1), Coordinate(profile23, 0.04, 0.05, 0.002, 0), Coordinate(profile23, 0.04, 0.05, 0.002, 1))
10672: stepName = "profile23.Relations2d.AddKeypoint"
10673: profile23.Relations2d.AddKeypoint(line24, 1, line25, 0)
10674: stepName = "profile23.Relations2d.AddKeypoint"
10675: profile23.Relations2d.AddKeypoint(line25, 1, line26, 0)
10676: stepName = "profile23.Relations2d.AddKeypoint"
10677: profile23.Relations2d.AddKeypoint(line26, 1, line27, 0)
10678: stepName = "profile23.Relations2d.AddKeypoint"
10679: profile23.Relations2d.AddKeypoint(line27, 1, line24, 0)
10680: stepName = "profile23.Relations2d.AddFix"
10681: profile23.Relations2d.AddFix(line24)
10682: stepName = "profile23.Relations2d.AddFix"
10683: profile23.Relations2d.AddFix(line26)
10684: stepName = "profile23.Dimensions.Constraint"
10685: profile23.Dimensions.Constraint = False
10686: stepName = "profile23.Dimensions.AddLength"
10687: dimension28 = profile23.Dimensions.AddLength(line24)
10688: stepName = "profile23.Dimensions.AddLength"
10689: dimension29 = profile23.Dimensions.AddLength(line25)
10690: stepName = "profile23.End"
10691: validation30 = profile23.[End](12)
10692: If CInt(validation30) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation30))
10693: stepName = "profile23.Visible"
10694: profile23.Visible = False
10695: stepName = "helpers.BodyVolume"
10696: volume32 = BodyVolume(doc)
10697: stepName = "model.ExtrudedCutouts.AddThroughAll"
10698: feature31 = model.ExtrudedCutouts.AddThroughAll(profile23, 1, PlaneSide(plane21, 2, 1))
10699: stepName = "helpers.CheckFeature"
10700: CheckFeature(doc, feature31, volume32, "change", "model.ExtrudedCutouts.AddThroughAll", False)
10701: stepName = "helpers.FlatBendFace"
10702: bend34 = FlatBendFace(model, 0.002)
10703: stepName = "helpers.BodyVolume"
10704: volume35 = BodyVolume(doc)
10705: stepName = "model.Rebends.Add"
10706: rebend33 = InvokeTyped(model.Rebends, "Rebends", "Add", New Object() {bend34})
10707: stepName = "helpers.CheckFeature"
10708: CheckFeature(doc, rebend33, volume35, "change", "model.Rebends.Add", False)
            Case "S14a"
10710: stepName = "helpers.BasePlane"
10711: plane1 = BasePlane(doc, "XY")
10712: stepName = "doc.ProfileSets.Add"
10713: ps2 = doc.ProfileSets.Add()
10714: stepName = "ps2.Profiles.Add"
10715: profile3 = ps2.Profiles.Add(plane1)
10716: stepName = "profile3.Lines2d.AddBy2Points"
10717: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
10718: stepName = "profile3.Lines2d.AddBy2Points"
10719: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
10720: stepName = "profile3.Lines2d.AddBy2Points"
10721: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
10722: stepName = "profile3.Lines2d.AddBy2Points"
10723: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
10724: stepName = "profile3.Relations2d.AddKeypoint"
10725: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
10726: stepName = "profile3.Relations2d.AddKeypoint"
10727: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
10728: stepName = "profile3.Relations2d.AddKeypoint"
10729: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
10730: stepName = "profile3.Relations2d.AddKeypoint"
10731: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
10732: stepName = "profile3.Relations2d.AddFix"
10733: profile3.Relations2d.AddFix(line4)
10734: stepName = "profile3.Relations2d.AddFix"
10735: profile3.Relations2d.AddFix(line6)
10736: stepName = "profile3.Dimensions.Constraint"
10737: profile3.Dimensions.Constraint = False
10738: stepName = "profile3.Dimensions.AddLength"
10739: dimension8 = profile3.Dimensions.AddLength(line4)
10740: stepName = "profile3.Dimensions.AddLength"
10741: dimension9 = profile3.Dimensions.AddLength(line5)
10742: stepName = "profile3.End"
10743: validation10 = profile3.[End](12)
10744: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
10745: stepName = "profile3.Visible"
10746: profile3.Visible = False
10747: stepName = "doc.SetGlobalParameter"
10748: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
10749: stepName = "doc.SetGlobalParameter"
10750: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
10751: stepName = "doc.SetGlobalParameter"
10752: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
10753: stepName = "helpers.BodyVolume"
10754: volume11 = BodyVolume(doc)
10755: stepName = "doc.Models.AddBaseTab"
10756: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
10757: stepName = "helpers.CheckFeature"
10758: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
10759: stepName = "helpers.EdgeAt"
10760: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
10761: stepName = "helpers.FlangeDiagnostic"
10762: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
10763: stepName = "helpers.BodyVolume"
10764: volume15 = BodyVolume(doc)
10765: stepName = "model.MultiEdgeFlanges.Add"
10766: array231 = TypedArray("Object", New Object() {edge12})
10767: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array231, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
10768: stepName = "helpers.CheckFeature"
10769: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
10770: stepName = "helpers.BasePlane"
10771: plane16 = BasePlane(doc, "XZ")
10772: stepName = "doc.RefPlanes.AddParallelByDistance"
10773: plane17 = doc.RefPlanes.AddParallelByDistance(plane16, 0.03, PlaneSide(plane16, 1, 2))
10774: stepName = "helpers.BasePlane"
10775: plane18 = BasePlane(doc, "XZ")
10776: stepName = "doc.RefPlanes.AddParallelByDistance"
10777: plane19 = doc.RefPlanes.AddParallelByDistance(plane18, 0.03, PlaneSide(plane18, 1, 2))
10778: stepName = "helpers.BodyVolume"
10779: volume21 = BodyVolume(doc)
10780: stepName = "model.MirrorCopies.Add"
10781: array232 = TypedArray("MultiEdgeFlange", New Object() {flange14})
10782: mirror20 = model.MirrorCopies.Add(plane19, 1, array232)
10783: stepName = "helpers.CheckFeature"
10784: CheckFeature(doc, mirror20, volume21, "change", "model.MirrorCopies.Add", False)
            Case "S15a"
10786: stepName = "helpers.BasePlane"
10787: plane1 = BasePlane(doc, "XY")
10788: stepName = "doc.ProfileSets.Add"
10789: ps2 = doc.ProfileSets.Add()
10790: stepName = "ps2.Profiles.Add"
10791: profile3 = ps2.Profiles.Add(plane1)
10792: stepName = "profile3.Lines2d.AddBy2Points"
10793: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
10794: stepName = "profile3.Lines2d.AddBy2Points"
10795: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
10796: stepName = "profile3.Lines2d.AddBy2Points"
10797: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
10798: stepName = "profile3.Lines2d.AddBy2Points"
10799: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
10800: stepName = "profile3.Relations2d.AddKeypoint"
10801: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
10802: stepName = "profile3.Relations2d.AddKeypoint"
10803: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
10804: stepName = "profile3.Relations2d.AddKeypoint"
10805: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
10806: stepName = "profile3.Relations2d.AddKeypoint"
10807: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
10808: stepName = "profile3.Relations2d.AddFix"
10809: profile3.Relations2d.AddFix(line4)
10810: stepName = "profile3.Relations2d.AddFix"
10811: profile3.Relations2d.AddFix(line6)
10812: stepName = "profile3.Dimensions.Constraint"
10813: profile3.Dimensions.Constraint = False
10814: stepName = "profile3.Dimensions.AddLength"
10815: dimension8 = profile3.Dimensions.AddLength(line4)
10816: stepName = "profile3.Dimensions.AddLength"
10817: dimension9 = profile3.Dimensions.AddLength(line5)
10818: stepName = "profile3.End"
10819: validation10 = profile3.[End](12)
10820: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
10821: stepName = "profile3.Visible"
10822: profile3.Visible = False
10823: stepName = "doc.SetGlobalParameter"
10824: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
10825: stepName = "doc.SetGlobalParameter"
10826: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
10827: stepName = "doc.SetGlobalParameter"
10828: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
10829: stepName = "helpers.BodyVolume"
10830: volume11 = BodyVolume(doc)
10831: stepName = "doc.Models.AddBaseTab"
10832: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
10833: stepName = "helpers.CheckFeature"
10834: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
10835: stepName = "helpers.EdgeAt"
10836: edge12 = EdgeAt(model, 0.1, 0.06, 0.001, 2)
10837: stepName = "helpers.EdgeAt"
10838: edge13 = EdgeAt(model, 0.0, 0.06, 0.001, 2)
10839: stepName = "helpers.BodyVolume"
10840: volume15 = BodyVolume(doc)
10841: stepName = "model.Rounds.Add"
10842: array233 = TypedArray("Edge", New Object() {edge12, edge13})
10843: array234 = TypedArray("Double", New Object() {0.003, 0.003})
10844: round14 = model.Rounds.Add(2, array233, array234)
10845: stepName = "helpers.CheckFeature"
10846: CheckFeature(doc, round14, volume15, "change", "model.Rounds.Add", False)
            Case "S15b"
10848: stepName = "helpers.BasePlane"
10849: plane1 = BasePlane(doc, "XY")
10850: stepName = "doc.ProfileSets.Add"
10851: ps2 = doc.ProfileSets.Add()
10852: stepName = "ps2.Profiles.Add"
10853: profile3 = ps2.Profiles.Add(plane1)
10854: stepName = "profile3.Lines2d.AddBy2Points"
10855: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
10856: stepName = "profile3.Lines2d.AddBy2Points"
10857: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
10858: stepName = "profile3.Lines2d.AddBy2Points"
10859: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
10860: stepName = "profile3.Lines2d.AddBy2Points"
10861: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
10862: stepName = "profile3.Relations2d.AddKeypoint"
10863: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
10864: stepName = "profile3.Relations2d.AddKeypoint"
10865: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
10866: stepName = "profile3.Relations2d.AddKeypoint"
10867: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
10868: stepName = "profile3.Relations2d.AddKeypoint"
10869: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
10870: stepName = "profile3.Relations2d.AddFix"
10871: profile3.Relations2d.AddFix(line4)
10872: stepName = "profile3.Relations2d.AddFix"
10873: profile3.Relations2d.AddFix(line6)
10874: stepName = "profile3.Dimensions.Constraint"
10875: profile3.Dimensions.Constraint = False
10876: stepName = "profile3.Dimensions.AddLength"
10877: dimension8 = profile3.Dimensions.AddLength(line4)
10878: stepName = "profile3.Dimensions.AddLength"
10879: dimension9 = profile3.Dimensions.AddLength(line5)
10880: stepName = "profile3.End"
10881: validation10 = profile3.[End](12)
10882: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
10883: stepName = "profile3.Visible"
10884: profile3.Visible = False
10885: stepName = "doc.SetGlobalParameter"
10886: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
10887: stepName = "doc.SetGlobalParameter"
10888: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
10889: stepName = "doc.SetGlobalParameter"
10890: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
10891: stepName = "helpers.BodyVolume"
10892: volume11 = BodyVolume(doc)
10893: stepName = "doc.Models.AddBaseTab"
10894: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
10895: stepName = "helpers.CheckFeature"
10896: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
10897: stepName = "helpers.EdgeAt"
10898: edge12 = EdgeAt(model, 0.1, 0.06, 0.001, 2)
10899: stepName = "helpers.EdgeAt"
10900: edge13 = EdgeAt(model, 0.0, 0.06, 0.001, 2)
10901: stepName = "helpers.BodyVolume"
10902: volume15 = BodyVolume(doc)
10903: stepName = "model.Rounds.Add"
10904: array235 = TypedArray("Edge", New Object() {edge12, edge13})
10905: array236 = TypedArray("Double", New Object() {0.003, 0.003})
10906: round14 = model.Rounds.Add(2, array235, array236)
10907: stepName = "helpers.CheckFeature"
10908: CheckFeature(doc, round14, volume15, "change", "model.Rounds.Add", False)
10909: stepName = "helpers.FaceAt"
10910: face16 = FaceAt(model, 0.05, 0.03, 0.002, 0, 0, 1)
10911: stepName = "doc.RefPlanes.AddParallelByDistance"
10912: plane17 = doc.RefPlanes.AddParallelByDistance(face16, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
10913: stepName = "doc.ProfileSets.Add"
10914: ps18 = doc.ProfileSets.Add()
10915: stepName = "ps18.Profiles.Add"
10916: profile19 = ps18.Profiles.Add(plane17)
10917: stepName = "profile19.Lines2d.AddBy2Points"
10918: line20 = profile19.Lines2d.AddBy2Points(Coordinate(profile19, -0.005, 0.05, 0.002, 0), Coordinate(profile19, -0.005, 0.05, 0.002, 1), Coordinate(profile19, 0.01, 0.05, 0.002, 0), Coordinate(profile19, 0.01, 0.05, 0.002, 1))
10919: stepName = "profile19.Lines2d.AddBy2Points"
10920: line21 = profile19.Lines2d.AddBy2Points(Coordinate(profile19, 0.01, 0.05, 0.002, 0), Coordinate(profile19, 0.01, 0.05, 0.002, 1), Coordinate(profile19, 0.01, 0.065, 0.002, 0), Coordinate(profile19, 0.01, 0.065, 0.002, 1))
10921: stepName = "profile19.Lines2d.AddBy2Points"
10922: line22 = profile19.Lines2d.AddBy2Points(Coordinate(profile19, 0.01, 0.065, 0.002, 0), Coordinate(profile19, 0.01, 0.065, 0.002, 1), Coordinate(profile19, -0.005, 0.065, 0.002, 0), Coordinate(profile19, -0.005, 0.065, 0.002, 1))
10923: stepName = "profile19.Lines2d.AddBy2Points"
10924: line23 = profile19.Lines2d.AddBy2Points(Coordinate(profile19, -0.005, 0.065, 0.002, 0), Coordinate(profile19, -0.005, 0.065, 0.002, 1), Coordinate(profile19, -0.005, 0.05, 0.002, 0), Coordinate(profile19, -0.005, 0.05, 0.002, 1))
10925: stepName = "profile19.Relations2d.AddKeypoint"
10926: profile19.Relations2d.AddKeypoint(line20, 1, line21, 0)
10927: stepName = "profile19.Relations2d.AddKeypoint"
10928: profile19.Relations2d.AddKeypoint(line21, 1, line22, 0)
10929: stepName = "profile19.Relations2d.AddKeypoint"
10930: profile19.Relations2d.AddKeypoint(line22, 1, line23, 0)
10931: stepName = "profile19.Relations2d.AddKeypoint"
10932: profile19.Relations2d.AddKeypoint(line23, 1, line20, 0)
10933: stepName = "profile19.Relations2d.AddFix"
10934: profile19.Relations2d.AddFix(line20)
10935: stepName = "profile19.Relations2d.AddFix"
10936: profile19.Relations2d.AddFix(line22)
10937: stepName = "profile19.Dimensions.Constraint"
10938: profile19.Dimensions.Constraint = False
10939: stepName = "profile19.Dimensions.AddLength"
10940: dimension24 = profile19.Dimensions.AddLength(line20)
10941: stepName = "profile19.Dimensions.AddLength"
10942: dimension25 = profile19.Dimensions.AddLength(line21)
10943: stepName = "profile19.End"
10944: validation26 = profile19.[End](12)
10945: If CInt(validation26) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation26))
10946: stepName = "profile19.Visible"
10947: profile19.Visible = False
10948: stepName = "helpers.BodyVolume"
10949: volume28 = BodyVolume(doc)
10950: stepName = "model.ExtrudedCutouts.AddThroughAll"
10951: feature27 = model.ExtrudedCutouts.AddThroughAll(profile19, 1, PlaneSide(plane17, 2, 1))
10952: stepName = "helpers.CheckFeature"
10953: CheckFeature(doc, feature27, volume28, "change", "model.ExtrudedCutouts.AddThroughAll", False)
            Case "X01a"
10955: stepName = "helpers.BasePlane"
10956: plane1 = BasePlane(doc, "XY")
10957: stepName = "doc.ProfileSets.Add"
10958: ps2 = doc.ProfileSets.Add()
10959: stepName = "ps2.Profiles.Add"
10960: profile3 = ps2.Profiles.Add(plane1)
10961: stepName = "profile3.Lines2d.AddBy2Points"
10962: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1))
10963: stepName = "profile3.Lines2d.AddBy2Points"
10964: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1), Coordinate(profile3, 0.02, 0.01, 0.0, 0), Coordinate(profile3, 0.02, 0.01, 0.0, 1))
10965: stepName = "profile3.Lines2d.AddBy2Points"
10966: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.01, 0.0, 0), Coordinate(profile3, 0.02, 0.01, 0.0, 1), Coordinate(profile3, 0.0, 0.01, 0.0, 0), Coordinate(profile3, 0.0, 0.01, 0.0, 1))
10967: stepName = "profile3.Lines2d.AddBy2Points"
10968: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.01, 0.0, 0), Coordinate(profile3, 0.0, 0.01, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
10969: stepName = "profile3.Relations2d.AddKeypoint"
10970: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
10971: stepName = "profile3.Relations2d.AddKeypoint"
10972: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
10973: stepName = "profile3.Relations2d.AddKeypoint"
10974: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
10975: stepName = "profile3.Relations2d.AddKeypoint"
10976: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
10977: stepName = "profile3.Relations2d.AddFix"
10978: profile3.Relations2d.AddFix(line4)
10979: stepName = "profile3.Relations2d.AddFix"
10980: profile3.Relations2d.AddFix(line6)
10981: stepName = "profile3.Dimensions.Constraint"
10982: profile3.Dimensions.Constraint = False
10983: stepName = "profile3.Dimensions.AddLength"
10984: dimension8 = profile3.Dimensions.AddLength(line4)
10985: stepName = "profile3.Dimensions.AddLength"
10986: dimension9 = profile3.Dimensions.AddLength(line5)
10987: stepName = "profile3.Lines2d.AddBy2Points"
10988: line10 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1), Coordinate(profile3, 0.05, 0.0, 0.0, 0), Coordinate(profile3, 0.05, 0.0, 0.0, 1))
10989: stepName = "profile3.Lines2d.AddBy2Points"
10990: line11 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.05, 0.0, 0.0, 0), Coordinate(profile3, 0.05, 0.0, 0.0, 1), Coordinate(profile3, 0.05, 0.01, 0.0, 0), Coordinate(profile3, 0.05, 0.01, 0.0, 1))
10991: stepName = "profile3.Lines2d.AddBy2Points"
10992: line12 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.05, 0.01, 0.0, 0), Coordinate(profile3, 0.05, 0.01, 0.0, 1), Coordinate(profile3, 0.03, 0.01, 0.0, 0), Coordinate(profile3, 0.03, 0.01, 0.0, 1))
10993: stepName = "profile3.Lines2d.AddBy2Points"
10994: line13 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.01, 0.0, 0), Coordinate(profile3, 0.03, 0.01, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1))
10995: stepName = "profile3.Relations2d.AddKeypoint"
10996: profile3.Relations2d.AddKeypoint(line10, 1, line11, 0)
10997: stepName = "profile3.Relations2d.AddKeypoint"
10998: profile3.Relations2d.AddKeypoint(line11, 1, line12, 0)
10999: stepName = "profile3.Relations2d.AddKeypoint"
11000: profile3.Relations2d.AddKeypoint(line12, 1, line13, 0)
11001: stepName = "profile3.Relations2d.AddKeypoint"
11002: profile3.Relations2d.AddKeypoint(line13, 1, line10, 0)
11003: stepName = "profile3.Relations2d.AddFix"
11004: profile3.Relations2d.AddFix(line10)
11005: stepName = "profile3.Relations2d.AddFix"
11006: profile3.Relations2d.AddFix(line12)
11007: stepName = "profile3.Dimensions.Constraint"
11008: profile3.Dimensions.Constraint = False
11009: stepName = "profile3.Dimensions.AddLength"
11010: dimension14 = profile3.Dimensions.AddLength(line10)
11011: stepName = "profile3.Dimensions.AddLength"
11012: dimension15 = profile3.Dimensions.AddLength(line11)
11013: stepName = "profile3.End"
11014: validation16 = profile3.[End](1)
11015: If CInt(validation16) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation16))
11016: stepName = "profile3.Visible"
11017: profile3.Visible = False
11018: stepName = "helpers.BodyVolume"
11019: volume17 = BodyVolume(doc)
11020: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
11021: array237 = TypedArray("Profile", New Object() {profile3})
11022: model = doc.Models.AddFiniteExtrudedProtrusion(1, array237, PlaneSide(plane1, 2, 2), 0.005)
11023: stepName = "helpers.CheckFeature"
11024: CheckFeature(doc, model, volume17, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
11025: stepName = "model.ExtrudedProtrusions.Item"
11026: feature18 = model.ExtrudedProtrusions.Item(1)
            Case "X01b"
11028: stepName = "helpers.BasePlane"
11029: plane1 = BasePlane(doc, "XY")
11030: stepName = "doc.ProfileSets.Add"
11031: ps2 = doc.ProfileSets.Add()
11032: stepName = "ps2.Profiles.Add"
11033: profile3 = ps2.Profiles.Add(plane1)
11034: stepName = "profile3.Lines2d.AddBy2Points"
11035: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1))
11036: stepName = "profile3.Lines2d.AddBy2Points"
11037: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1), Coordinate(profile3, 0.02, 0.01, 0.0, 0), Coordinate(profile3, 0.02, 0.01, 0.0, 1))
11038: stepName = "profile3.Lines2d.AddBy2Points"
11039: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.01, 0.0, 0), Coordinate(profile3, 0.02, 0.01, 0.0, 1), Coordinate(profile3, 0.0, 0.01, 0.0, 0), Coordinate(profile3, 0.0, 0.01, 0.0, 1))
11040: stepName = "profile3.Lines2d.AddBy2Points"
11041: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.01, 0.0, 0), Coordinate(profile3, 0.0, 0.01, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
11042: stepName = "profile3.Relations2d.AddKeypoint"
11043: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
11044: stepName = "profile3.Relations2d.AddKeypoint"
11045: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
11046: stepName = "profile3.Relations2d.AddKeypoint"
11047: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
11048: stepName = "profile3.Relations2d.AddKeypoint"
11049: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
11050: stepName = "profile3.Relations2d.AddFix"
11051: profile3.Relations2d.AddFix(line4)
11052: stepName = "profile3.Relations2d.AddFix"
11053: profile3.Relations2d.AddFix(line6)
11054: stepName = "profile3.Dimensions.Constraint"
11055: profile3.Dimensions.Constraint = False
11056: stepName = "profile3.Dimensions.AddLength"
11057: dimension8 = profile3.Dimensions.AddLength(line4)
11058: stepName = "profile3.Dimensions.AddLength"
11059: dimension9 = profile3.Dimensions.AddLength(line5)
11060: stepName = "profile3.Lines2d.AddBy2Points"
11061: line10 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1), Coordinate(profile3, 0.05, 0.0, 0.0, 0), Coordinate(profile3, 0.05, 0.0, 0.0, 1))
11062: stepName = "profile3.Lines2d.AddBy2Points"
11063: line11 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.05, 0.0, 0.0, 0), Coordinate(profile3, 0.05, 0.0, 0.0, 1), Coordinate(profile3, 0.05, 0.01, 0.0, 0), Coordinate(profile3, 0.05, 0.01, 0.0, 1))
11064: stepName = "profile3.Lines2d.AddBy2Points"
11065: line12 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.05, 0.01, 0.0, 0), Coordinate(profile3, 0.05, 0.01, 0.0, 1), Coordinate(profile3, 0.03, 0.01, 0.0, 0), Coordinate(profile3, 0.03, 0.01, 0.0, 1))
11066: stepName = "profile3.Lines2d.AddBy2Points"
11067: line13 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.01, 0.0, 0), Coordinate(profile3, 0.03, 0.01, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1))
11068: stepName = "profile3.Relations2d.AddKeypoint"
11069: profile3.Relations2d.AddKeypoint(line10, 1, line11, 0)
11070: stepName = "profile3.Relations2d.AddKeypoint"
11071: profile3.Relations2d.AddKeypoint(line11, 1, line12, 0)
11072: stepName = "profile3.Relations2d.AddKeypoint"
11073: profile3.Relations2d.AddKeypoint(line12, 1, line13, 0)
11074: stepName = "profile3.Relations2d.AddKeypoint"
11075: profile3.Relations2d.AddKeypoint(line13, 1, line10, 0)
11076: stepName = "profile3.Relations2d.AddFix"
11077: profile3.Relations2d.AddFix(line10)
11078: stepName = "profile3.Relations2d.AddFix"
11079: profile3.Relations2d.AddFix(line12)
11080: stepName = "profile3.Dimensions.Constraint"
11081: profile3.Dimensions.Constraint = False
11082: stepName = "profile3.Dimensions.AddLength"
11083: dimension14 = profile3.Dimensions.AddLength(line10)
11084: stepName = "profile3.Dimensions.AddLength"
11085: dimension15 = profile3.Dimensions.AddLength(line11)
11086: stepName = "profile3.End"
11087: validation16 = profile3.[End](1)
11088: If CInt(validation16) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation16))
11089: stepName = "profile3.Visible"
11090: profile3.Visible = False
11091: stepName = "helpers.BodyVolume"
11092: volume17 = BodyVolume(doc)
11093: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
11094: array238 = TypedArray("Profile", New Object() {profile3})
11095: model = doc.Models.AddFiniteExtrudedProtrusion(1, array238, PlaneSide(plane1, 2, 2), 0.005)
11096: stepName = "helpers.CheckFeature"
11097: CheckFeature(doc, model, volume17, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
11098: stepName = "model.ExtrudedProtrusions.Item"
11099: feature18 = model.ExtrudedProtrusions.Item(1)
            Case "X01c"
11101: stepName = "helpers.BasePlane"
11102: plane1 = BasePlane(doc, "XY")
11103: stepName = "doc.ProfileSets.Add"
11104: ps2 = doc.ProfileSets.Add()
11105: stepName = "ps2.Profiles.Add"
11106: profile3 = ps2.Profiles.Add(plane1)
11107: stepName = "profile3.Lines2d.AddBy2Points"
11108: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1), Coordinate(profile3, 0.05, 0.0, 0.0, 0), Coordinate(profile3, 0.05, 0.0, 0.0, 1))
11109: stepName = "profile3.Lines2d.AddBy2Points"
11110: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.05, 0.0, 0.0, 0), Coordinate(profile3, 0.05, 0.0, 0.0, 1), Coordinate(profile3, 0.05, 0.01, 0.0, 0), Coordinate(profile3, 0.05, 0.01, 0.0, 1))
11111: stepName = "profile3.Lines2d.AddBy2Points"
11112: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.05, 0.01, 0.0, 0), Coordinate(profile3, 0.05, 0.01, 0.0, 1), Coordinate(profile3, 0.03, 0.01, 0.0, 0), Coordinate(profile3, 0.03, 0.01, 0.0, 1))
11113: stepName = "profile3.Lines2d.AddBy2Points"
11114: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.01, 0.0, 0), Coordinate(profile3, 0.03, 0.01, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1))
11115: stepName = "profile3.Relations2d.AddKeypoint"
11116: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
11117: stepName = "profile3.Relations2d.AddKeypoint"
11118: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
11119: stepName = "profile3.Relations2d.AddKeypoint"
11120: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
11121: stepName = "profile3.Relations2d.AddKeypoint"
11122: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
11123: stepName = "profile3.Relations2d.AddFix"
11124: profile3.Relations2d.AddFix(line4)
11125: stepName = "profile3.Relations2d.AddFix"
11126: profile3.Relations2d.AddFix(line6)
11127: stepName = "profile3.End"
11128: validation8 = profile3.[End](1)
11129: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
11130: stepName = "profile3.Visible"
11131: profile3.Visible = False
11132: stepName = "helpers.BodyVolume"
11133: volume9 = BodyVolume(doc)
11134: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
11135: array239 = TypedArray("Profile", New Object() {profile3})
11136: model = doc.Models.AddFiniteExtrudedProtrusion(1, array239, PlaneSide(plane1, 2, 2), 0.005)
11137: stepName = "helpers.CheckFeature"
11138: CheckFeature(doc, model, volume9, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
11139: stepName = "model.ExtrudedProtrusions.Item"
11140: feature10 = model.ExtrudedProtrusions.Item(1)
            Case "X02a"
11142: stepName = "helpers.BasePlane"
11143: plane1 = BasePlane(doc, "XY")
11144: stepName = "doc.ProfileSets.Add"
11145: ps2 = doc.ProfileSets.Add()
11146: stepName = "ps2.Profiles.Add"
11147: profile3 = ps2.Profiles.Add(plane1)
11148: stepName = "profile3.Lines2d.AddBy2Points"
11149: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.02, -0.015, 0.0, 0), Coordinate(profile3, -0.02, -0.015, 0.0, 1), Coordinate(profile3, 0.02, -0.015, 0.0, 0), Coordinate(profile3, 0.02, -0.015, 0.0, 1))
11150: stepName = "profile3.Lines2d.AddBy2Points"
11151: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, -0.015, 0.0, 0), Coordinate(profile3, 0.02, -0.015, 0.0, 1), Coordinate(profile3, 0.02, 0.015, 0.0, 0), Coordinate(profile3, 0.02, 0.015, 0.0, 1))
11152: stepName = "profile3.Lines2d.AddBy2Points"
11153: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.015, 0.0, 0), Coordinate(profile3, 0.02, 0.015, 0.0, 1), Coordinate(profile3, -0.02, 0.015, 0.0, 0), Coordinate(profile3, -0.02, 0.015, 0.0, 1))
11154: stepName = "profile3.Lines2d.AddBy2Points"
11155: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.02, 0.015, 0.0, 0), Coordinate(profile3, -0.02, 0.015, 0.0, 1), Coordinate(profile3, -0.02, -0.015, 0.0, 0), Coordinate(profile3, -0.02, -0.015, 0.0, 1))
11156: stepName = "profile3.Relations2d.AddKeypoint"
11157: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
11158: stepName = "profile3.Relations2d.AddKeypoint"
11159: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
11160: stepName = "profile3.Relations2d.AddKeypoint"
11161: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
11162: stepName = "profile3.Relations2d.AddKeypoint"
11163: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
11164: stepName = "profile3.Relations2d.AddFix"
11165: profile3.Relations2d.AddFix(line4)
11166: stepName = "profile3.Relations2d.AddFix"
11167: profile3.Relations2d.AddFix(line6)
11168: stepName = "profile3.Dimensions.Constraint"
11169: profile3.Dimensions.Constraint = False
11170: stepName = "profile3.Dimensions.AddLength"
11171: dimension8 = profile3.Dimensions.AddLength(line4)
11172: stepName = "profile3.Dimensions.AddLength"
11173: dimension9 = profile3.Dimensions.AddLength(line5)
11174: stepName = "profile3.Circles2d.AddByCenterRadius"
11175: circle10 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), 0.005)
11176: stepName = "profile3.Relations2d.AddFix"
11177: profile3.Relations2d.AddFix(circle10)
11178: stepName = "profile3.Dimensions.Constraint"
11179: profile3.Dimensions.Constraint = False
11180: stepName = "profile3.Dimensions.AddCircularDiameter"
11181: dimension11 = profile3.Dimensions.AddCircularDiameter(circle10)
11182: stepName = "profile3.End"
11183: validation12 = profile3.[End](8193)
11184: If CInt(validation12) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation12))
11185: stepName = "profile3.Visible"
11186: profile3.Visible = False
11187: stepName = "helpers.BodyVolume"
11188: volume13 = BodyVolume(doc)
11189: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
11190: array240 = TypedArray("Profile", New Object() {profile3})
11191: model = doc.Models.AddFiniteExtrudedProtrusion(1, array240, PlaneSide(plane1, 2, 2), 0.005)
11192: stepName = "helpers.CheckFeature"
11193: CheckFeature(doc, model, volume13, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
11194: stepName = "model.ExtrudedProtrusions.Item"
11195: feature14 = model.ExtrudedProtrusions.Item(1)
            Case "X02b"
11197: stepName = "helpers.BasePlane"
11198: plane1 = BasePlane(doc, "XY")
11199: stepName = "doc.ProfileSets.Add"
11200: ps2 = doc.ProfileSets.Add()
11201: stepName = "ps2.Profiles.Add"
11202: profile3 = ps2.Profiles.Add(plane1)
11203: stepName = "profile3.Circles2d.AddByCenterRadius"
11204: circle4 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), 0.005)
11205: stepName = "profile3.Relations2d.AddFix"
11206: profile3.Relations2d.AddFix(circle4)
11207: stepName = "profile3.End"
11208: validation5 = profile3.[End](1)
11209: If CInt(validation5) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation5))
11210: stepName = "profile3.Visible"
11211: profile3.Visible = False
11212: stepName = "helpers.BodyVolume"
11213: volume6 = BodyVolume(doc)
11214: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
11215: array241 = TypedArray("Profile", New Object() {profile3})
11216: model = doc.Models.AddFiniteExtrudedProtrusion(1, array241, PlaneSide(plane1, 2, 2), 0.005)
11217: stepName = "helpers.CheckFeature"
11218: CheckFeature(doc, model, volume6, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
11219: stepName = "model.ExtrudedProtrusions.Item"
11220: feature7 = model.ExtrudedProtrusions.Item(1)
            Case "X02c"
11222: stepName = "helpers.BasePlane"
11223: plane1 = BasePlane(doc, "XY")
11224: stepName = "doc.ProfileSets.Add"
11225: ps2 = doc.ProfileSets.Add()
11226: stepName = "ps2.Profiles.Add"
11227: profile3 = ps2.Profiles.Add(plane1)
11228: stepName = "profile3.Lines2d.AddBy2Points"
11229: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.02, -0.015, 0.0, 0), Coordinate(profile3, -0.02, -0.015, 0.0, 1), Coordinate(profile3, 0.02, -0.015, 0.0, 0), Coordinate(profile3, 0.02, -0.015, 0.0, 1))
11230: stepName = "profile3.Lines2d.AddBy2Points"
11231: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, -0.015, 0.0, 0), Coordinate(profile3, 0.02, -0.015, 0.0, 1), Coordinate(profile3, 0.02, 0.015, 0.0, 0), Coordinate(profile3, 0.02, 0.015, 0.0, 1))
11232: stepName = "profile3.Lines2d.AddBy2Points"
11233: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.015, 0.0, 0), Coordinate(profile3, 0.02, 0.015, 0.0, 1), Coordinate(profile3, -0.02, 0.015, 0.0, 0), Coordinate(profile3, -0.02, 0.015, 0.0, 1))
11234: stepName = "profile3.Lines2d.AddBy2Points"
11235: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.02, 0.015, 0.0, 0), Coordinate(profile3, -0.02, 0.015, 0.0, 1), Coordinate(profile3, -0.02, -0.015, 0.0, 0), Coordinate(profile3, -0.02, -0.015, 0.0, 1))
11236: stepName = "profile3.Relations2d.AddKeypoint"
11237: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
11238: stepName = "profile3.Relations2d.AddKeypoint"
11239: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
11240: stepName = "profile3.Relations2d.AddKeypoint"
11241: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
11242: stepName = "profile3.Relations2d.AddKeypoint"
11243: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
11244: stepName = "profile3.Relations2d.AddFix"
11245: profile3.Relations2d.AddFix(line4)
11246: stepName = "profile3.Relations2d.AddFix"
11247: profile3.Relations2d.AddFix(line6)
11248: stepName = "profile3.End"
11249: validation8 = profile3.[End](1)
11250: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
11251: stepName = "profile3.Visible"
11252: profile3.Visible = False
11253: stepName = "helpers.BodyVolume"
11254: volume9 = BodyVolume(doc)
11255: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
11256: array242 = TypedArray("Profile", New Object() {profile3})
11257: model = doc.Models.AddFiniteExtrudedProtrusion(1, array242, PlaneSide(plane1, 2, 2), 0.005)
11258: stepName = "helpers.CheckFeature"
11259: CheckFeature(doc, model, volume9, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
11260: stepName = "model.ExtrudedProtrusions.Item"
11261: feature10 = model.ExtrudedProtrusions.Item(1)
            Case "X03a"
11263: stepName = "helpers.BasePlane"
11264: plane1 = BasePlane(doc, "XY")
11265: stepName = "doc.ProfileSets.Add"
11266: ps2 = doc.ProfileSets.Add()
11267: stepName = "ps2.Profiles.Add"
11268: profile3 = ps2.Profiles.Add(plane1)
11269: stepName = "profile3.Lines2d.AddBy2Points"
11270: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.01, 0.0, 0), Coordinate(profile3, 0.02, 0.01, 0.0, 1), Coordinate(profile3, 0.03, 0.01, 0.0, 0), Coordinate(profile3, 0.03, 0.01, 0.0, 1))
11271: stepName = "profile3.Lines2d.AddBy2Points"
11272: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.01, 0.0, 0), Coordinate(profile3, 0.03, 0.01, 0.0, 1), Coordinate(profile3, 0.03, 0.02, 0.0, 0), Coordinate(profile3, 0.03, 0.02, 0.0, 1))
11273: stepName = "profile3.Lines2d.AddBy2Points"
11274: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.02, 0.0, 0), Coordinate(profile3, 0.03, 0.02, 0.0, 1), Coordinate(profile3, 0.02, 0.02, 0.0, 0), Coordinate(profile3, 0.02, 0.02, 0.0, 1))
11275: stepName = "profile3.Lines2d.AddBy2Points"
11276: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.02, 0.0, 0), Coordinate(profile3, 0.02, 0.02, 0.0, 1), Coordinate(profile3, 0.02, 0.01, 0.0, 0), Coordinate(profile3, 0.02, 0.01, 0.0, 1))
11277: stepName = "profile3.Relations2d.AddKeypoint"
11278: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
11279: stepName = "profile3.Relations2d.AddKeypoint"
11280: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
11281: stepName = "profile3.Relations2d.AddKeypoint"
11282: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
11283: stepName = "profile3.Relations2d.AddKeypoint"
11284: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
11285: stepName = "profile3.Relations2d.AddFix"
11286: profile3.Relations2d.AddFix(line4)
11287: stepName = "profile3.Relations2d.AddFix"
11288: profile3.Relations2d.AddFix(line6)
11289: stepName = "profile3.End"
11290: validation8 = profile3.[End](1)
11291: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
11292: stepName = "profile3.Visible"
11293: profile3.Visible = False
11294: stepName = "helpers.BodyVolume"
11295: volume9 = BodyVolume(doc)
11296: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
11297: array243 = TypedArray("Profile", New Object() {profile3})
11298: model = doc.Models.AddFiniteExtrudedProtrusion(1, array243, PlaneSide(plane1, 2, 2), 0.005)
11299: stepName = "helpers.CheckFeature"
11300: CheckFeature(doc, model, volume9, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
11301: stepName = "model.ExtrudedProtrusions.Item"
11302: feature10 = model.ExtrudedProtrusions.Item(1)
            Case "X03b"
11304: stepName = "helpers.BasePlane"
11305: plane1 = BasePlane(doc, "XY")
11306: stepName = "doc.ProfileSets.Add"
11307: ps2 = doc.ProfileSets.Add()
11308: stepName = "ps2.Profiles.Add"
11309: profile3 = ps2.Profiles.Add(plane1)
11310: stepName = "profile3.Lines2d.AddBy2Points"
11311: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.02, 0.0, 0), Coordinate(profile3, 0.0, 0.02, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
11312: stepName = "profile3.Lines2d.AddBy2Points"
11313: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1))
11314: stepName = "profile3.Lines2d.AddBy2Points"
11315: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.02, 0.0, 0), Coordinate(profile3, 0.03, 0.02, 0.0, 1))
11316: stepName = "profile3.Lines2d.AddBy2Points"
11317: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.02, 0.0, 0), Coordinate(profile3, 0.03, 0.02, 0.0, 1), Coordinate(profile3, 0.0, 0.02, 0.0, 0), Coordinate(profile3, 0.0, 0.02, 0.0, 1))
11318: stepName = "profile3.Relations2d.AddKeypoint"
11319: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
11320: stepName = "profile3.Relations2d.AddKeypoint"
11321: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
11322: stepName = "profile3.Relations2d.AddKeypoint"
11323: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
11324: stepName = "profile3.Relations2d.AddKeypoint"
11325: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
11326: stepName = "profile3.Relations2d.AddFix"
11327: profile3.Relations2d.AddFix(line4)
11328: stepName = "profile3.Relations2d.AddFix"
11329: profile3.Relations2d.AddFix(line6)
11330: stepName = "profile3.End"
11331: validation8 = profile3.[End](1)
11332: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
11333: stepName = "profile3.Visible"
11334: profile3.Visible = False
11335: stepName = "helpers.BodyVolume"
11336: volume9 = BodyVolume(doc)
11337: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
11338: array244 = TypedArray("Profile", New Object() {profile3})
11339: model = doc.Models.AddFiniteExtrudedProtrusion(1, array244, PlaneSide(plane1, 2, 2), 0.005)
11340: stepName = "helpers.CheckFeature"
11341: CheckFeature(doc, model, volume9, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
11342: stepName = "model.ExtrudedProtrusions.Item"
11343: feature10 = model.ExtrudedProtrusions.Item(1)
            Case "X03c"
11345: stepName = "helpers.BasePlane"
11346: plane1 = BasePlane(doc, "XY")
11347: stepName = "doc.ProfileSets.Add"
11348: ps2 = doc.ProfileSets.Add()
11349: stepName = "ps2.Profiles.Add"
11350: profile3 = ps2.Profiles.Add(plane1)
11351: stepName = "profile3.Lines2d.AddBy2Points"
11352: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.02, 0.0, 0), Coordinate(profile3, 0.02, 0.02, 0.0, 1), Coordinate(profile3, 0.0, 0.02, 0.0, 0), Coordinate(profile3, 0.0, 0.02, 0.0, 1))
11353: stepName = "profile3.Lines2d.AddBy2Points"
11354: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.02, 0.0, 0), Coordinate(profile3, 0.0, 0.02, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
11355: stepName = "profile3.Lines2d.AddBy2Points"
11356: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1))
11357: stepName = "profile3.Lines2d.AddBy2Points"
11358: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.01, 0.0, 0), Coordinate(profile3, 0.03, 0.01, 0.0, 1))
11359: stepName = "profile3.Lines2d.AddBy2Points"
11360: line8 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.01, 0.0, 0), Coordinate(profile3, 0.03, 0.01, 0.0, 1), Coordinate(profile3, 0.05, 0.01, 0.0, 0), Coordinate(profile3, 0.05, 0.01, 0.0, 1))
11361: stepName = "profile3.Lines2d.AddBy2Points"
11362: line9 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.05, 0.01, 0.0, 0), Coordinate(profile3, 0.05, 0.01, 0.0, 1), Coordinate(profile3, 0.05, 0.03, 0.0, 0), Coordinate(profile3, 0.05, 0.03, 0.0, 1))
11363: stepName = "profile3.Lines2d.AddBy2Points"
11364: line10 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.05, 0.03, 0.0, 0), Coordinate(profile3, 0.05, 0.03, 0.0, 1), Coordinate(profile3, 0.02, 0.03, 0.0, 0), Coordinate(profile3, 0.02, 0.03, 0.0, 1))
11365: stepName = "profile3.Lines2d.AddBy2Points"
11366: line11 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.03, 0.0, 0), Coordinate(profile3, 0.02, 0.03, 0.0, 1), Coordinate(profile3, 0.02, 0.02, 0.0, 0), Coordinate(profile3, 0.02, 0.02, 0.0, 1))
11367: stepName = "profile3.Relations2d.AddKeypoint"
11368: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
11369: stepName = "profile3.Relations2d.AddKeypoint"
11370: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
11371: stepName = "profile3.Relations2d.AddKeypoint"
11372: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
11373: stepName = "profile3.Relations2d.AddKeypoint"
11374: profile3.Relations2d.AddKeypoint(line7, 1, line8, 0)
11375: stepName = "profile3.Relations2d.AddKeypoint"
11376: profile3.Relations2d.AddKeypoint(line8, 1, line9, 0)
11377: stepName = "profile3.Relations2d.AddKeypoint"
11378: profile3.Relations2d.AddKeypoint(line9, 1, line10, 0)
11379: stepName = "profile3.Relations2d.AddKeypoint"
11380: profile3.Relations2d.AddKeypoint(line10, 1, line11, 0)
11381: stepName = "profile3.Relations2d.AddKeypoint"
11382: profile3.Relations2d.AddKeypoint(line11, 1, line4, 0)
11383: stepName = "profile3.Relations2d.AddFix"
11384: profile3.Relations2d.AddFix(line4)
11385: stepName = "profile3.Relations2d.AddFix"
11386: profile3.Relations2d.AddFix(line6)
11387: stepName = "profile3.Relations2d.AddFix"
11388: profile3.Relations2d.AddFix(line8)
11389: stepName = "profile3.Relations2d.AddFix"
11390: profile3.Relations2d.AddFix(line10)
11391: stepName = "profile3.End"
11392: validation12 = profile3.[End](1)
11393: If CInt(validation12) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation12))
11394: stepName = "profile3.Visible"
11395: profile3.Visible = False
11396: stepName = "helpers.BodyVolume"
11397: volume13 = BodyVolume(doc)
11398: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
11399: array245 = TypedArray("Profile", New Object() {profile3})
11400: model = doc.Models.AddFiniteExtrudedProtrusion(1, array245, PlaneSide(plane1, 2, 2), 0.005)
11401: stepName = "helpers.CheckFeature"
11402: CheckFeature(doc, model, volume13, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
11403: stepName = "model.ExtrudedProtrusions.Item"
11404: feature14 = model.ExtrudedProtrusions.Item(1)
            Case "X04a"
11406: stepName = "helpers.BasePlane"
11407: plane1 = BasePlane(doc, "XY")
11408: stepName = "doc.ProfileSets.Add"
11409: ps2 = doc.ProfileSets.Add()
11410: stepName = "ps2.Profiles.Add"
11411: profile3 = ps2.Profiles.Add(plane1)
11412: stepName = "profile3.Lines2d.AddBy2Points"
11413: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
11414: stepName = "profile3.Lines2d.AddBy2Points"
11415: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
11416: stepName = "profile3.Lines2d.AddBy2Points"
11417: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
11418: stepName = "profile3.Lines2d.AddBy2Points"
11419: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
11420: stepName = "profile3.Relations2d.AddKeypoint"
11421: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
11422: stepName = "profile3.Relations2d.AddKeypoint"
11423: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
11424: stepName = "profile3.Relations2d.AddKeypoint"
11425: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
11426: stepName = "profile3.Relations2d.AddKeypoint"
11427: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
11428: stepName = "profile3.Relations2d.AddFix"
11429: profile3.Relations2d.AddFix(line4)
11430: stepName = "profile3.Relations2d.AddFix"
11431: profile3.Relations2d.AddFix(line6)
11432: stepName = "profile3.Dimensions.Constraint"
11433: profile3.Dimensions.Constraint = False
11434: stepName = "profile3.Dimensions.AddLength"
11435: dimension8 = profile3.Dimensions.AddLength(line4)
11436: stepName = "profile3.Dimensions.AddLength"
11437: dimension9 = profile3.Dimensions.AddLength(line5)
11438: stepName = "profile3.End"
11439: validation10 = profile3.[End](12)
11440: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
11441: stepName = "profile3.Visible"
11442: profile3.Visible = False
11443: stepName = "helpers.BodyVolume"
11444: volume11 = BodyVolume(doc)
11445: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
11446: array246 = TypedArray("Profile", New Object() {profile3})
11447: model = doc.Models.AddFiniteExtrudedProtrusion(1, array246, PlaneSide(plane1, 2, 2), 0.01)
11448: stepName = "helpers.CheckFeature"
11449: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
11450: stepName = "model.ExtrudedProtrusions.Item"
11451: feature12 = model.ExtrudedProtrusions.Item(1)
11452: stepName = "helpers.FaceAt"
11453: face13 = FaceAt(model, 0.0, 0.0, 0.01, 0, 0, 1)
11454: stepName = "doc.RefPlanes.AddParallelByDistance"
11455: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
11456: stepName = "doc.ProfileSets.Add"
11457: ps15 = doc.ProfileSets.Add()
11458: stepName = "ps15.Profiles.Add"
11459: profile16 = ps15.Profiles.Add(plane14)
11460: stepName = "profile16.Lines2d.AddBy2Points"
11461: line17 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, -0.005, 0.015, 0.01, 0), Coordinate(profile16, -0.005, 0.015, 0.01, 1), Coordinate(profile16, -0.005, 0.005, 0.01, 0), Coordinate(profile16, -0.005, 0.005, 0.01, 1))
11462: stepName = "profile16.Dimensions.Constraint"
11463: profile16.Dimensions.Constraint = False
11464: stepName = "profile16.Dimensions.AddLength"
11465: dimension18 = profile16.Dimensions.AddLength(line17)
11466: stepName = "profile16.Lines2d.AddBy2Points"
11467: line19 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, -0.005, 0.005, 0.01, 0), Coordinate(profile16, -0.005, 0.005, 0.01, 1), Coordinate(profile16, 0.005, 0.005, 0.01, 0), Coordinate(profile16, 0.005, 0.005, 0.01, 1))
11468: stepName = "profile16.Dimensions.Constraint"
11469: profile16.Dimensions.Constraint = False
11470: stepName = "profile16.Dimensions.AddLength"
11471: dimension20 = profile16.Dimensions.AddLength(line19)
11472: stepName = "profile16.Lines2d.AddBy2Points"
11473: line21 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, 0.005, 0.005, 0.01, 0), Coordinate(profile16, 0.005, 0.005, 0.01, 1), Coordinate(profile16, 0.005, 0.015, 0.01, 0), Coordinate(profile16, 0.005, 0.015, 0.01, 1))
11474: stepName = "profile16.Dimensions.Constraint"
11475: profile16.Dimensions.Constraint = False
11476: stepName = "profile16.Dimensions.AddLength"
11477: dimension22 = profile16.Dimensions.AddLength(line21)
11478: stepName = "profile16.Relations2d.AddKeypoint"
11479: profile16.Relations2d.AddKeypoint(line17, 1, line19, 0)
11480: stepName = "profile16.Relations2d.AddKeypoint"
11481: profile16.Relations2d.AddKeypoint(line19, 1, line21, 0)
11482: stepName = "profile16.Relations2d.AddFix"
11483: profile16.Relations2d.AddFix(line17)
11484: stepName = "helpers.EdgeAt"
11485: edge23 = EdgeAt(model, 0.0, 0.015, 0.01, 0)
11486: stepName = "profile16.ProjectEdge"
11487: profile16.ProjectEdge(edge23)
11488: stepName = "profile16.End"
11489: validation24 = profile16.[End](1)
11490: stepName = "profile16.Visible"
11491: profile16.Visible = False
11492: stepName = "helpers.BodyVolume"
11493: volume26 = BodyVolume(doc)
11494: stepName = "model.ExtrudedProtrusions.AddFinite"
11495: feature25 = model.ExtrudedProtrusions.AddFinite(profile16, 1, PlaneSide(plane14, 2, 2), 0.005)
11496: stepName = "helpers.CheckFeature"
11497: CheckFeature(doc, feature25, volume26, "add", "model.ExtrudedProtrusions.AddFinite", False)
            Case "X04b"
11499: stepName = "helpers.BasePlane"
11500: plane1 = BasePlane(doc, "XY")
11501: stepName = "doc.ProfileSets.Add"
11502: ps2 = doc.ProfileSets.Add()
11503: stepName = "ps2.Profiles.Add"
11504: profile3 = ps2.Profiles.Add(plane1)
11505: stepName = "profile3.Lines2d.AddBy2Points"
11506: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
11507: stepName = "profile3.Lines2d.AddBy2Points"
11508: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
11509: stepName = "profile3.Lines2d.AddBy2Points"
11510: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
11511: stepName = "profile3.Lines2d.AddBy2Points"
11512: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
11513: stepName = "profile3.Relations2d.AddKeypoint"
11514: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
11515: stepName = "profile3.Relations2d.AddKeypoint"
11516: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
11517: stepName = "profile3.Relations2d.AddKeypoint"
11518: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
11519: stepName = "profile3.Relations2d.AddKeypoint"
11520: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
11521: stepName = "profile3.Relations2d.AddFix"
11522: profile3.Relations2d.AddFix(line4)
11523: stepName = "profile3.Relations2d.AddFix"
11524: profile3.Relations2d.AddFix(line6)
11525: stepName = "profile3.Dimensions.Constraint"
11526: profile3.Dimensions.Constraint = False
11527: stepName = "profile3.Dimensions.AddLength"
11528: dimension8 = profile3.Dimensions.AddLength(line4)
11529: stepName = "profile3.Dimensions.AddLength"
11530: dimension9 = profile3.Dimensions.AddLength(line5)
11531: stepName = "profile3.End"
11532: validation10 = profile3.[End](12)
11533: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
11534: stepName = "profile3.Visible"
11535: profile3.Visible = False
11536: stepName = "helpers.BodyVolume"
11537: volume11 = BodyVolume(doc)
11538: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
11539: array247 = TypedArray("Profile", New Object() {profile3})
11540: model = doc.Models.AddFiniteExtrudedProtrusion(1, array247, PlaneSide(plane1, 2, 2), 0.01)
11541: stepName = "helpers.CheckFeature"
11542: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
11543: stepName = "model.ExtrudedProtrusions.Item"
11544: feature12 = model.ExtrudedProtrusions.Item(1)
11545: stepName = "helpers.FaceAt"
11546: face13 = FaceAt(model, 0.0, 0.0, 0.01, 0, 0, 1)
11547: stepName = "doc.RefPlanes.AddParallelByDistance"
11548: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
11549: stepName = "doc.ProfileSets.Add"
11550: ps15 = doc.ProfileSets.Add()
11551: stepName = "ps15.Profiles.Add"
11552: profile16 = ps15.Profiles.Add(plane14)
11553: stepName = "profile16.Lines2d.AddBy2Points"
11554: line17 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, -0.005, 0.015, 0.01, 0), Coordinate(profile16, -0.005, 0.015, 0.01, 1), Coordinate(profile16, -0.005, 0.005, 0.01, 0), Coordinate(profile16, -0.005, 0.005, 0.01, 1))
11555: stepName = "profile16.Dimensions.Constraint"
11556: profile16.Dimensions.Constraint = False
11557: stepName = "profile16.Dimensions.AddLength"
11558: dimension18 = profile16.Dimensions.AddLength(line17)
11559: stepName = "profile16.Lines2d.AddBy2Points"
11560: line19 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, -0.005, 0.005, 0.01, 0), Coordinate(profile16, -0.005, 0.005, 0.01, 1), Coordinate(profile16, 0.005, 0.005, 0.01, 0), Coordinate(profile16, 0.005, 0.005, 0.01, 1))
11561: stepName = "profile16.Dimensions.Constraint"
11562: profile16.Dimensions.Constraint = False
11563: stepName = "profile16.Dimensions.AddLength"
11564: dimension20 = profile16.Dimensions.AddLength(line19)
11565: stepName = "profile16.Lines2d.AddBy2Points"
11566: line21 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, 0.005, 0.005, 0.01, 0), Coordinate(profile16, 0.005, 0.005, 0.01, 1), Coordinate(profile16, 0.005, 0.015, 0.01, 0), Coordinate(profile16, 0.005, 0.015, 0.01, 1))
11567: stepName = "profile16.Dimensions.Constraint"
11568: profile16.Dimensions.Constraint = False
11569: stepName = "profile16.Dimensions.AddLength"
11570: dimension22 = profile16.Dimensions.AddLength(line21)
11571: stepName = "profile16.Relations2d.AddKeypoint"
11572: profile16.Relations2d.AddKeypoint(line17, 1, line19, 0)
11573: stepName = "profile16.Relations2d.AddKeypoint"
11574: profile16.Relations2d.AddKeypoint(line19, 1, line21, 0)
11575: stepName = "profile16.Relations2d.AddFix"
11576: profile16.Relations2d.AddFix(line17)
11577: stepName = "helpers.EdgeAt"
11578: edge23 = EdgeAt(model, 0.0, 0.015, 0.01, 0)
11579: stepName = "profile16.ProjectEdge"
11580: profile16.ProjectEdge(edge23)
11581: stepName = "profile16.End"
11582: validation24 = profile16.[End](1)
11583: stepName = "profile16.Visible"
11584: profile16.Visible = False
11585: stepName = "helpers.BodyVolume"
11586: volume26 = BodyVolume(doc)
11587: stepName = "model.ExtrudedCutouts.AddFinite"
11588: feature25 = model.ExtrudedCutouts.AddFinite(profile16, 1, PlaneSide(plane14, 2, 1), 0.003)
11589: stepName = "helpers.CheckFeature"
11590: CheckFeature(doc, feature25, volume26, "change", "model.ExtrudedCutouts.AddFinite", False)
            Case "X05a"
11592: stepName = "helpers.BasePlane"
11593: plane1 = BasePlane(doc, "XY")
11594: stepName = "doc.ProfileSets.Add"
11595: ps2 = doc.ProfileSets.Add()
11596: stepName = "ps2.Profiles.Add"
11597: profile3 = ps2.Profiles.Add(plane1)
11598: stepName = "profile3.Lines2d.AddBy2Points"
11599: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1))
11600: stepName = "profile3.Lines2d.AddBy2Points"
11601: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1), Coordinate(profile3, 0.02, 0.02, 0.0, 0), Coordinate(profile3, 0.02, 0.02, 0.0, 1))
11602: stepName = "profile3.Lines2d.AddBy2Points"
11603: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.02, 0.0, 0), Coordinate(profile3, 0.02, 0.02, 0.0, 1), Coordinate(profile3, 0.0, 0.02, 0.0, 0), Coordinate(profile3, 0.0, 0.02, 0.0, 1))
11604: stepName = "profile3.Lines2d.AddBy2Points"
11605: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.02, 0.0, 0), Coordinate(profile3, 0.0, 0.02, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
11606: stepName = "profile3.Relations2d.AddKeypoint"
11607: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
11608: stepName = "profile3.Relations2d.AddKeypoint"
11609: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
11610: stepName = "profile3.Relations2d.AddKeypoint"
11611: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
11612: stepName = "profile3.Relations2d.AddKeypoint"
11613: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
11614: stepName = "profile3.Relations2d.AddFix"
11615: profile3.Relations2d.AddFix(line4)
11616: stepName = "profile3.Relations2d.AddFix"
11617: profile3.Relations2d.AddFix(line6)
11618: stepName = "profile3.End"
11619: validation8 = profile3.[End](1)
11620: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
11621: stepName = "profile3.Visible"
11622: profile3.Visible = False
11623: stepName = "helpers.BodyVolume"
11624: volume9 = BodyVolume(doc)
11625: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
11626: array248 = TypedArray("Profile", New Object() {profile3})
11627: model = doc.Models.AddFiniteExtrudedProtrusion(1, array248, PlaneSide(plane1, 2, 2), 0.005)
11628: stepName = "helpers.CheckFeature"
11629: CheckFeature(doc, model, volume9, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
11630: stepName = "model.ExtrudedProtrusions.Item"
11631: feature10 = model.ExtrudedProtrusions.Item(1)
11632: stepName = "helpers.BasePlane"
11633: plane11 = BasePlane(doc, "XY")
11634: stepName = "doc.ProfileSets.Add"
11635: ps12 = doc.ProfileSets.Add()
11636: stepName = "ps12.Profiles.Add"
11637: profile13 = ps12.Profiles.Add(plane11)
11638: stepName = "profile13.Lines2d.AddBy2Points"
11639: line14 = profile13.Lines2d.AddBy2Points(Coordinate(profile13, 0.03, 0.0, 0.0, 0), Coordinate(profile13, 0.03, 0.0, 0.0, 1), Coordinate(profile13, 0.05, 0.0, 0.0, 0), Coordinate(profile13, 0.05, 0.0, 0.0, 1))
11640: stepName = "profile13.Lines2d.AddBy2Points"
11641: line15 = profile13.Lines2d.AddBy2Points(Coordinate(profile13, 0.05, 0.0, 0.0, 0), Coordinate(profile13, 0.05, 0.0, 0.0, 1), Coordinate(profile13, 0.05, 0.02, 0.0, 0), Coordinate(profile13, 0.05, 0.02, 0.0, 1))
11642: stepName = "profile13.Lines2d.AddBy2Points"
11643: line16 = profile13.Lines2d.AddBy2Points(Coordinate(profile13, 0.05, 0.02, 0.0, 0), Coordinate(profile13, 0.05, 0.02, 0.0, 1), Coordinate(profile13, 0.03, 0.02, 0.0, 0), Coordinate(profile13, 0.03, 0.02, 0.0, 1))
11644: stepName = "profile13.Lines2d.AddBy2Points"
11645: line17 = profile13.Lines2d.AddBy2Points(Coordinate(profile13, 0.03, 0.02, 0.0, 0), Coordinate(profile13, 0.03, 0.02, 0.0, 1), Coordinate(profile13, 0.03, 0.0, 0.0, 0), Coordinate(profile13, 0.03, 0.0, 0.0, 1))
11646: stepName = "profile13.Relations2d.AddKeypoint"
11647: profile13.Relations2d.AddKeypoint(line14, 1, line15, 0)
11648: stepName = "profile13.Relations2d.AddKeypoint"
11649: profile13.Relations2d.AddKeypoint(line15, 1, line16, 0)
11650: stepName = "profile13.Relations2d.AddKeypoint"
11651: profile13.Relations2d.AddKeypoint(line16, 1, line17, 0)
11652: stepName = "profile13.Relations2d.AddKeypoint"
11653: profile13.Relations2d.AddKeypoint(line17, 1, line14, 0)
11654: stepName = "profile13.Relations2d.AddFix"
11655: profile13.Relations2d.AddFix(line14)
11656: stepName = "profile13.Relations2d.AddFix"
11657: profile13.Relations2d.AddFix(line16)
11658: stepName = "profile13.End"
11659: validation18 = profile13.[End](1)
11660: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
11661: stepName = "profile13.Visible"
11662: profile13.Visible = False
11663: stepName = "helpers.BodyVolume"
11664: volume20 = BodyVolume(doc)
11665: stepName = "model.ExtrudedProtrusions.AddFinite"
11666: feature19 = model.ExtrudedProtrusions.AddFinite(profile13, 1, PlaneSide(plane11, 2, 2), 0.01)
11667: stepName = "helpers.CheckFeature"
11668: CheckFeature(doc, feature19, volume20, "add", "model.ExtrudedProtrusions.AddFinite", False)
            Case "X05b"
11670: stepName = "helpers.BasePlane"
11671: plane1 = BasePlane(doc, "XY")
11672: stepName = "doc.ProfileSets.Add"
11673: ps2 = doc.ProfileSets.Add()
11674: stepName = "ps2.Profiles.Add"
11675: profile3 = ps2.Profiles.Add(plane1)
11676: stepName = "profile3.Lines2d.AddBy2Points"
11677: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1))
11678: stepName = "profile3.Lines2d.AddBy2Points"
11679: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1), Coordinate(profile3, 0.02, 0.02, 0.0, 0), Coordinate(profile3, 0.02, 0.02, 0.0, 1))
11680: stepName = "profile3.Lines2d.AddBy2Points"
11681: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.02, 0.0, 0), Coordinate(profile3, 0.02, 0.02, 0.0, 1), Coordinate(profile3, 0.0, 0.02, 0.0, 0), Coordinate(profile3, 0.0, 0.02, 0.0, 1))
11682: stepName = "profile3.Lines2d.AddBy2Points"
11683: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.02, 0.0, 0), Coordinate(profile3, 0.0, 0.02, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
11684: stepName = "profile3.Relations2d.AddKeypoint"
11685: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
11686: stepName = "profile3.Relations2d.AddKeypoint"
11687: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
11688: stepName = "profile3.Relations2d.AddKeypoint"
11689: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
11690: stepName = "profile3.Relations2d.AddKeypoint"
11691: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
11692: stepName = "profile3.Relations2d.AddFix"
11693: profile3.Relations2d.AddFix(line4)
11694: stepName = "profile3.Relations2d.AddFix"
11695: profile3.Relations2d.AddFix(line6)
11696: stepName = "profile3.End"
11697: validation8 = profile3.[End](1)
11698: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
11699: stepName = "profile3.Visible"
11700: profile3.Visible = False
11701: stepName = "helpers.BodyVolume"
11702: volume9 = BodyVolume(doc)
11703: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
11704: array249 = TypedArray("Profile", New Object() {profile3})
11705: model = doc.Models.AddFiniteExtrudedProtrusion(1, array249, PlaneSide(plane1, 2, 2), 0.005)
11706: stepName = "helpers.CheckFeature"
11707: CheckFeature(doc, model, volume9, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
11708: stepName = "model.ExtrudedProtrusions.Item"
11709: feature10 = model.ExtrudedProtrusions.Item(1)
11710: stepName = "helpers.BasePlane"
11711: plane11 = BasePlane(doc, "XY")
11712: stepName = "doc.ProfileSets.Add"
11713: ps12 = doc.ProfileSets.Add()
11714: stepName = "ps12.Profiles.Add"
11715: profile13 = ps12.Profiles.Add(plane11)
11716: stepName = "profile13.Lines2d.AddBy2Points"
11717: line14 = profile13.Lines2d.AddBy2Points(Coordinate(profile13, 0.03, 0.0, 0.0, 0), Coordinate(profile13, 0.03, 0.0, 0.0, 1), Coordinate(profile13, 0.05, 0.0, 0.0, 0), Coordinate(profile13, 0.05, 0.0, 0.0, 1))
11718: stepName = "profile13.Lines2d.AddBy2Points"
11719: line15 = profile13.Lines2d.AddBy2Points(Coordinate(profile13, 0.05, 0.0, 0.0, 0), Coordinate(profile13, 0.05, 0.0, 0.0, 1), Coordinate(profile13, 0.05, 0.02, 0.0, 0), Coordinate(profile13, 0.05, 0.02, 0.0, 1))
11720: stepName = "profile13.Lines2d.AddBy2Points"
11721: line16 = profile13.Lines2d.AddBy2Points(Coordinate(profile13, 0.05, 0.02, 0.0, 0), Coordinate(profile13, 0.05, 0.02, 0.0, 1), Coordinate(profile13, 0.03, 0.02, 0.0, 0), Coordinate(profile13, 0.03, 0.02, 0.0, 1))
11722: stepName = "profile13.Lines2d.AddBy2Points"
11723: line17 = profile13.Lines2d.AddBy2Points(Coordinate(profile13, 0.03, 0.02, 0.0, 0), Coordinate(profile13, 0.03, 0.02, 0.0, 1), Coordinate(profile13, 0.03, 0.0, 0.0, 0), Coordinate(profile13, 0.03, 0.0, 0.0, 1))
11724: stepName = "profile13.Relations2d.AddKeypoint"
11725: profile13.Relations2d.AddKeypoint(line14, 1, line15, 0)
11726: stepName = "profile13.Relations2d.AddKeypoint"
11727: profile13.Relations2d.AddKeypoint(line15, 1, line16, 0)
11728: stepName = "profile13.Relations2d.AddKeypoint"
11729: profile13.Relations2d.AddKeypoint(line16, 1, line17, 0)
11730: stepName = "profile13.Relations2d.AddKeypoint"
11731: profile13.Relations2d.AddKeypoint(line17, 1, line14, 0)
11732: stepName = "profile13.Relations2d.AddFix"
11733: profile13.Relations2d.AddFix(line14)
11734: stepName = "profile13.Relations2d.AddFix"
11735: profile13.Relations2d.AddFix(line16)
11736: stepName = "profile13.End"
11737: validation18 = profile13.[End](1)
11738: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
11739: stepName = "profile13.Visible"
11740: profile13.Visible = False
11741: stepName = "helpers.BodyVolume"
11742: volume20 = BodyVolume(doc)
11743: stepName = "model.ExtrudedProtrusions.AddFinite"
11744: feature19 = model.ExtrudedProtrusions.AddFinite(profile13, 1, PlaneSide(plane11, 2, 2), 0.015)
11745: stepName = "helpers.CheckFeature"
11746: CheckFeature(doc, feature19, volume20, "add", "model.ExtrudedProtrusions.AddFinite", False)
            Case "X06a"
11748: stepName = "helpers.BasePlane"
11749: plane1 = BasePlane(doc, "XY")
11750: stepName = "doc.ProfileSets.Add"
11751: ps2 = doc.ProfileSets.Add()
11752: stepName = "ps2.Profiles.Add"
11753: profile3 = ps2.Profiles.Add(plane1)
11754: stepName = "profile3.Lines2d.AddBy2Points"
11755: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.0, 0.0, 0), Coordinate(profile3, -0.01, 0.0, 0.0, 1), Coordinate(profile3, 0.01, 0.0, 0.0, 0), Coordinate(profile3, 0.01, 0.0, 0.0, 1))
11756: stepName = "profile3.Dimensions.Constraint"
11757: profile3.Dimensions.Constraint = False
11758: stepName = "profile3.Dimensions.AddLength"
11759: dimension5 = profile3.Dimensions.AddLength(line4)
11760: stepName = "profile3.Arcs2d.AddByCenterStartEnd"
11761: arc6 = profile3.Arcs2d.AddByCenterStartEnd(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.01, 0.0, 0.0, 0), Coordinate(profile3, 0.01, 0.0, 0.0, 1), Coordinate(profile3, -0.01, 0.0, 0.0, 0), Coordinate(profile3, -0.01, 0.0, 0.0, 1))
11762: stepName = "profile3.Dimensions.Constraint"
11763: profile3.Dimensions.Constraint = False
11764: stepName = "profile3.Dimensions.AddCircularDiameter"
11765: dimension7 = profile3.Dimensions.AddCircularDiameter(arc6)
11766: stepName = "profile3.Relations2d.AddKeypoint"
11767: profile3.Relations2d.AddKeypoint(line4, 1, arc6, 1)
11768: stepName = "profile3.Relations2d.AddFix"
11769: profile3.Relations2d.AddFix(line4)
11770: stepName = "profile3.End"
11771: validation8 = profile3.[End](12)
11772: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
11773: stepName = "profile3.Visible"
11774: profile3.Visible = False
11775: stepName = "helpers.BodyVolume"
11776: volume9 = BodyVolume(doc)
11777: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
11778: array250 = TypedArray("Profile", New Object() {profile3})
11779: model = doc.Models.AddFiniteExtrudedProtrusion(1, array250, PlaneSide(plane1, 2, 2), 0.005)
11780: stepName = "helpers.CheckFeature"
11781: CheckFeature(doc, model, volume9, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
11782: stepName = "model.ExtrudedProtrusions.Item"
11783: feature10 = model.ExtrudedProtrusions.Item(1)
            Case "X06b"
11785: stepName = "helpers.BasePlane"
11786: plane1 = BasePlane(doc, "XY")
11787: stepName = "doc.ProfileSets.Add"
11788: ps2 = doc.ProfileSets.Add()
11789: stepName = "ps2.Profiles.Add"
11790: profile3 = ps2.Profiles.Add(plane1)
11791: stepName = "profile3.Lines2d.AddBy2Points"
11792: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.0, 0.0, 0), Coordinate(profile3, -0.01, 0.0, 0.0, 1), Coordinate(profile3, 0.01, 0.0, 0.0, 0), Coordinate(profile3, 0.01, 0.0, 0.0, 1))
11793: stepName = "profile3.Dimensions.Constraint"
11794: profile3.Dimensions.Constraint = False
11795: stepName = "profile3.Dimensions.AddLength"
11796: dimension5 = profile3.Dimensions.AddLength(line4)
11797: stepName = "profile3.Arcs2d.AddByCenterStartEnd"
11798: arc6 = profile3.Arcs2d.AddByCenterStartEnd(Coordinate(profile3, -0.0, -0.0, 0.0, 0), Coordinate(profile3, -0.0, -0.0, 0.0, 1), Coordinate(profile3, 0.01, 0.0, 0.0, 0), Coordinate(profile3, 0.01, 0.0, 0.0, 1), Coordinate(profile3, -0.01, 0.0, 0.0, 0), Coordinate(profile3, -0.01, 0.0, 0.0, 1))
11799: stepName = "profile3.Dimensions.Constraint"
11800: profile3.Dimensions.Constraint = False
11801: stepName = "profile3.Dimensions.AddCircularDiameter"
11802: dimension7 = profile3.Dimensions.AddCircularDiameter(arc6)
11803: stepName = "profile3.Relations2d.AddKeypoint"
11804: profile3.Relations2d.AddKeypoint(line4, 1, arc6, 1)
11805: stepName = "profile3.Relations2d.AddFix"
11806: profile3.Relations2d.AddFix(line4)
11807: stepName = "profile3.End"
11808: validation8 = profile3.[End](12)
11809: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
11810: stepName = "profile3.Visible"
11811: profile3.Visible = False
11812: stepName = "helpers.BodyVolume"
11813: volume9 = BodyVolume(doc)
11814: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
11815: array251 = TypedArray("Profile", New Object() {profile3})
11816: model = doc.Models.AddFiniteExtrudedProtrusion(1, array251, PlaneSide(plane1, 2, 2), 0.005)
11817: stepName = "helpers.CheckFeature"
11818: CheckFeature(doc, model, volume9, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
11819: stepName = "model.ExtrudedProtrusions.Item"
11820: feature10 = model.ExtrudedProtrusions.Item(1)
            Case "X06c"
11822: stepName = "helpers.BasePlane"
11823: plane1 = BasePlane(doc, "XY")
11824: stepName = "doc.ProfileSets.Add"
11825: ps2 = doc.ProfileSets.Add()
11826: stepName = "ps2.Profiles.Add"
11827: profile3 = ps2.Profiles.Add(plane1)
11828: stepName = "profile3.Lines2d.AddBy2Points"
11829: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.005, 0.0, 0), Coordinate(profile3, -0.01, -0.005, 0.0, 1), Coordinate(profile3, 0.01, -0.005, 0.0, 0), Coordinate(profile3, 0.01, -0.005, 0.0, 1))
11830: stepName = "profile3.Dimensions.Constraint"
11831: profile3.Dimensions.Constraint = False
11832: stepName = "profile3.Dimensions.AddLength"
11833: dimension5 = profile3.Dimensions.AddLength(line4)
11834: stepName = "profile3.Arcs2d.AddByCenterStartEnd"
11835: arc6 = profile3.Arcs2d.AddByCenterStartEnd(Coordinate(profile3, 0.01, 0.0, 0.0, 0), Coordinate(profile3, 0.01, 0.0, 0.0, 1), Coordinate(profile3, 0.01, -0.005, 0.0, 0), Coordinate(profile3, 0.01, -0.005, 0.0, 1), Coordinate(profile3, 0.01, 0.005, 0.0, 0), Coordinate(profile3, 0.01, 0.005, 0.0, 1))
11836: stepName = "profile3.Dimensions.Constraint"
11837: profile3.Dimensions.Constraint = False
11838: stepName = "profile3.Dimensions.AddCircularDiameter"
11839: dimension7 = profile3.Dimensions.AddCircularDiameter(arc6)
11840: stepName = "profile3.Lines2d.AddBy2Points"
11841: line8 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.005, 0.0, 0), Coordinate(profile3, 0.01, 0.005, 0.0, 1), Coordinate(profile3, -0.01, 0.005, 0.0, 0), Coordinate(profile3, -0.01, 0.005, 0.0, 1))
11842: stepName = "profile3.Dimensions.Constraint"
11843: profile3.Dimensions.Constraint = False
11844: stepName = "profile3.Dimensions.AddLength"
11845: dimension9 = profile3.Dimensions.AddLength(line8)
11846: stepName = "profile3.Arcs2d.AddByCenterStartEnd"
11847: arc10 = profile3.Arcs2d.AddByCenterStartEnd(Coordinate(profile3, -0.01, 0.0, 0.0, 0), Coordinate(profile3, -0.01, 0.0, 0.0, 1), Coordinate(profile3, -0.01, 0.005, 0.0, 0), Coordinate(profile3, -0.01, 0.005, 0.0, 1), Coordinate(profile3, -0.01, -0.005, 0.0, 0), Coordinate(profile3, -0.01, -0.005, 0.0, 1))
11848: stepName = "profile3.Dimensions.Constraint"
11849: profile3.Dimensions.Constraint = False
11850: stepName = "profile3.Dimensions.AddCircularDiameter"
11851: dimension11 = profile3.Dimensions.AddCircularDiameter(arc10)
11852: stepName = "profile3.Relations2d.AddKeypoint"
11853: profile3.Relations2d.AddKeypoint(line4, 1, arc6, 1)
11854: stepName = "profile3.Relations2d.AddKeypoint"
11855: profile3.Relations2d.AddKeypoint(arc6, 2, line8, 0)
11856: stepName = "profile3.Relations2d.AddKeypoint"
11857: profile3.Relations2d.AddKeypoint(line8, 1, arc10, 1)
11858: stepName = "profile3.Relations2d.AddFix"
11859: profile3.Relations2d.AddFix(line4)
11860: stepName = "profile3.End"
11861: validation12 = profile3.[End](12)
11862: If CInt(validation12) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation12))
11863: stepName = "profile3.Visible"
11864: profile3.Visible = False
11865: stepName = "helpers.BodyVolume"
11866: volume13 = BodyVolume(doc)
11867: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
11868: array252 = TypedArray("Profile", New Object() {profile3})
11869: model = doc.Models.AddFiniteExtrudedProtrusion(1, array252, PlaneSide(plane1, 2, 2), 0.005)
11870: stepName = "helpers.CheckFeature"
11871: CheckFeature(doc, model, volume13, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
11872: stepName = "model.ExtrudedProtrusions.Item"
11873: feature14 = model.ExtrudedProtrusions.Item(1)
            Case "X07a"
11875: stepName = "helpers.BasePlane"
11876: plane1 = BasePlane(doc, "XY")
11877: stepName = "doc.ProfileSets.Add"
11878: ps2 = doc.ProfileSets.Add()
11879: stepName = "ps2.Profiles.Add"
11880: profile3 = ps2.Profiles.Add(plane1)
11881: stepName = "profile3.Lines2d.AddBy2Points"
11882: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
11883: stepName = "profile3.Lines2d.AddBy2Points"
11884: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
11885: stepName = "profile3.Lines2d.AddBy2Points"
11886: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
11887: stepName = "profile3.Lines2d.AddBy2Points"
11888: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
11889: stepName = "profile3.Relations2d.AddKeypoint"
11890: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
11891: stepName = "profile3.Relations2d.AddKeypoint"
11892: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
11893: stepName = "profile3.Relations2d.AddKeypoint"
11894: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
11895: stepName = "profile3.Relations2d.AddKeypoint"
11896: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
11897: stepName = "profile3.Relations2d.AddFix"
11898: profile3.Relations2d.AddFix(line4)
11899: stepName = "profile3.Relations2d.AddFix"
11900: profile3.Relations2d.AddFix(line6)
11901: stepName = "profile3.Dimensions.Constraint"
11902: profile3.Dimensions.Constraint = False
11903: stepName = "profile3.Dimensions.AddLength"
11904: dimension8 = profile3.Dimensions.AddLength(line4)
11905: stepName = "profile3.Dimensions.AddLength"
11906: dimension9 = profile3.Dimensions.AddLength(line5)
11907: stepName = "profile3.Lines2d.AddBy2Points"
11908: line10 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
11909: stepName = "profile3.ToggleConstruction"
11910: profile3.ToggleConstruction(line10)
11911: stepName = "profile3.Relations2d.AddFix"
11912: profile3.Relations2d.AddFix(line10)
11913: stepName = "profile3.Lines2d.AddBy2Points"
11914: line11 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
11915: stepName = "profile3.ToggleConstruction"
11916: profile3.ToggleConstruction(line11)
11917: stepName = "profile3.Relations2d.AddFix"
11918: profile3.Relations2d.AddFix(line11)
11919: stepName = "profile3.End"
11920: validation12 = profile3.[End](1)
11921: If CInt(validation12) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation12))
11922: stepName = "profile3.Visible"
11923: profile3.Visible = False
11924: stepName = "helpers.BodyVolume"
11925: volume13 = BodyVolume(doc)
11926: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
11927: array253 = TypedArray("Profile", New Object() {profile3})
11928: model = doc.Models.AddFiniteExtrudedProtrusion(1, array253, PlaneSide(plane1, 2, 2), 0.01)
11929: stepName = "helpers.CheckFeature"
11930: CheckFeature(doc, model, volume13, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
11931: stepName = "model.ExtrudedProtrusions.Item"
11932: feature14 = model.ExtrudedProtrusions.Item(1)
            Case "X07b"
11934: stepName = "helpers.BasePlane"
11935: plane1 = BasePlane(doc, "XY")
11936: stepName = "doc.ProfileSets.Add"
11937: ps2 = doc.ProfileSets.Add()
11938: stepName = "ps2.Profiles.Add"
11939: profile3 = ps2.Profiles.Add(plane1)
11940: stepName = "profile3.Lines2d.AddBy2Points"
11941: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
11942: stepName = "profile3.Lines2d.AddBy2Points"
11943: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
11944: stepName = "profile3.Lines2d.AddBy2Points"
11945: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
11946: stepName = "profile3.Lines2d.AddBy2Points"
11947: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
11948: stepName = "profile3.Relations2d.AddKeypoint"
11949: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
11950: stepName = "profile3.Relations2d.AddKeypoint"
11951: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
11952: stepName = "profile3.Relations2d.AddKeypoint"
11953: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
11954: stepName = "profile3.Relations2d.AddKeypoint"
11955: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
11956: stepName = "profile3.Relations2d.AddFix"
11957: profile3.Relations2d.AddFix(line4)
11958: stepName = "profile3.Relations2d.AddFix"
11959: profile3.Relations2d.AddFix(line6)
11960: stepName = "profile3.End"
11961: validation8 = profile3.[End](1)
11962: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
11963: stepName = "profile3.Visible"
11964: profile3.Visible = False
11965: stepName = "helpers.BodyVolume"
11966: volume9 = BodyVolume(doc)
11967: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
11968: array254 = TypedArray("Profile", New Object() {profile3})
11969: model = doc.Models.AddFiniteExtrudedProtrusion(1, array254, PlaneSide(plane1, 2, 2), 0.01)
11970: stepName = "helpers.CheckFeature"
11971: CheckFeature(doc, model, volume9, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
11972: stepName = "model.ExtrudedProtrusions.Item"
11973: feature10 = model.ExtrudedProtrusions.Item(1)
            Case "X08a"
11975: stepName = "helpers.BasePlane"
11976: plane1 = BasePlane(doc, "XY")
11977: stepName = "doc.ProfileSets.Add"
11978: ps2 = doc.ProfileSets.Add()
11979: stepName = "ps2.Profiles.Add"
11980: profile3 = ps2.Profiles.Add(plane1)
11981: stepName = "profile3.Lines2d.AddBy2Points"
11982: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
11983: stepName = "profile3.Dimensions.Constraint"
11984: profile3.Dimensions.Constraint = False
11985: stepName = "profile3.Dimensions.AddLength"
11986: dimension5 = profile3.Dimensions.AddLength(line4)
11987: stepName = "profile3.Lines2d.AddBy2Points"
11988: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.012, 0.0, 0), Coordinate(profile3, 0.01, 0.012, 0.0, 1))
11989: stepName = "profile3.Dimensions.Constraint"
11990: profile3.Dimensions.Constraint = False
11991: stepName = "profile3.Dimensions.AddLength"
11992: dimension7 = profile3.Dimensions.AddLength(line6)
11993: stepName = "profile3.Arcs2d.AddByCenterStartEnd"
11994: arc8 = profile3.Arcs2d.AddByCenterStartEnd(Coordinate(profile3, 0.007, 0.012, 0.0, 0), Coordinate(profile3, 0.007, 0.012, 0.0, 1), Coordinate(profile3, 0.01, 0.012, 0.0, 0), Coordinate(profile3, 0.01, 0.012, 0.0, 1), Coordinate(profile3, 0.007, 0.015, 0.0, 0), Coordinate(profile3, 0.007, 0.015, 0.0, 1))
11995: stepName = "profile3.Dimensions.Constraint"
11996: profile3.Dimensions.Constraint = False
11997: stepName = "profile3.Dimensions.AddCircularDiameter"
11998: dimension9 = profile3.Dimensions.AddCircularDiameter(arc8)
11999: stepName = "profile3.Lines2d.AddBy2Points"
12000: line10 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.007, 0.015, 0.0, 0), Coordinate(profile3, 0.007, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
12001: stepName = "profile3.Dimensions.Constraint"
12002: profile3.Dimensions.Constraint = False
12003: stepName = "profile3.Dimensions.AddLength"
12004: dimension11 = profile3.Dimensions.AddLength(line10)
12005: stepName = "profile3.Lines2d.AddBy2Points"
12006: line12 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
12007: stepName = "profile3.Dimensions.Constraint"
12008: profile3.Dimensions.Constraint = False
12009: stepName = "profile3.Dimensions.AddLength"
12010: dimension13 = profile3.Dimensions.AddLength(line12)
12011: stepName = "profile3.Relations2d.AddKeypoint"
12012: profile3.Relations2d.AddKeypoint(line4, 1, line6, 0)
12013: stepName = "profile3.Relations2d.AddKeypoint"
12014: profile3.Relations2d.AddKeypoint(line6, 1, arc8, 1)
12015: stepName = "profile3.Relations2d.AddKeypoint"
12016: profile3.Relations2d.AddKeypoint(arc8, 2, line10, 0)
12017: stepName = "profile3.Relations2d.AddKeypoint"
12018: profile3.Relations2d.AddKeypoint(line10, 1, line12, 0)
12019: stepName = "profile3.Relations2d.AddFix"
12020: profile3.Relations2d.AddFix(line4)
12021: stepName = "profile3.End"
12022: validation14 = profile3.[End](12)
12023: If CInt(validation14) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation14))
12024: stepName = "profile3.Visible"
12025: profile3.Visible = False
12026: stepName = "helpers.BodyVolume"
12027: volume15 = BodyVolume(doc)
12028: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
12029: array255 = TypedArray("Profile", New Object() {profile3})
12030: model = doc.Models.AddFiniteExtrudedProtrusion(1, array255, PlaneSide(plane1, 2, 2), 0.01)
12031: stepName = "helpers.CheckFeature"
12032: CheckFeature(doc, model, volume15, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
12033: stepName = "model.ExtrudedProtrusions.Item"
12034: feature16 = model.ExtrudedProtrusions.Item(1)
            Case "X08b"
12036: stepName = "helpers.BasePlane"
12037: plane1 = BasePlane(doc, "XY")
12038: stepName = "doc.ProfileSets.Add"
12039: ps2 = doc.ProfileSets.Add()
12040: stepName = "ps2.Profiles.Add"
12041: profile3 = ps2.Profiles.Add(plane1)
12042: stepName = "profile3.Lines2d.AddBy2Points"
12043: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
12044: stepName = "profile3.Dimensions.Constraint"
12045: profile3.Dimensions.Constraint = False
12046: stepName = "profile3.Dimensions.AddLength"
12047: dimension5 = profile3.Dimensions.AddLength(line4)
12048: stepName = "profile3.Lines2d.AddBy2Points"
12049: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.01, 0.0, 0), Coordinate(profile3, 0.01, 0.01, 0.0, 1))
12050: stepName = "profile3.Dimensions.Constraint"
12051: profile3.Dimensions.Constraint = False
12052: stepName = "profile3.Dimensions.AddLength"
12053: dimension7 = profile3.Dimensions.AddLength(line6)
12054: stepName = "profile3.Arcs2d.AddByCenterStartEnd"
12055: arc8 = profile3.Arcs2d.AddByCenterStartEnd(Coordinate(profile3, 0.005, 0.01, 0.0, 0), Coordinate(profile3, 0.005, 0.01, 0.0, 1), Coordinate(profile3, 0.01, 0.01, 0.0, 0), Coordinate(profile3, 0.01, 0.01, 0.0, 1), Coordinate(profile3, 0.005, 0.015, 0.0, 0), Coordinate(profile3, 0.005, 0.015, 0.0, 1))
12056: stepName = "profile3.Dimensions.Constraint"
12057: profile3.Dimensions.Constraint = False
12058: stepName = "profile3.Dimensions.AddCircularDiameter"
12059: dimension9 = profile3.Dimensions.AddCircularDiameter(arc8)
12060: stepName = "profile3.Lines2d.AddBy2Points"
12061: line10 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.005, 0.015, 0.0, 0), Coordinate(profile3, 0.005, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
12062: stepName = "profile3.Dimensions.Constraint"
12063: profile3.Dimensions.Constraint = False
12064: stepName = "profile3.Dimensions.AddLength"
12065: dimension11 = profile3.Dimensions.AddLength(line10)
12066: stepName = "profile3.Lines2d.AddBy2Points"
12067: line12 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
12068: stepName = "profile3.Dimensions.Constraint"
12069: profile3.Dimensions.Constraint = False
12070: stepName = "profile3.Dimensions.AddLength"
12071: dimension13 = profile3.Dimensions.AddLength(line12)
12072: stepName = "profile3.Relations2d.AddKeypoint"
12073: profile3.Relations2d.AddKeypoint(line4, 1, line6, 0)
12074: stepName = "profile3.Relations2d.AddKeypoint"
12075: profile3.Relations2d.AddKeypoint(line6, 1, arc8, 1)
12076: stepName = "profile3.Relations2d.AddKeypoint"
12077: profile3.Relations2d.AddKeypoint(arc8, 2, line10, 0)
12078: stepName = "profile3.Relations2d.AddKeypoint"
12079: profile3.Relations2d.AddKeypoint(line10, 1, line12, 0)
12080: stepName = "profile3.Relations2d.AddFix"
12081: profile3.Relations2d.AddFix(line4)
12082: stepName = "profile3.End"
12083: validation14 = profile3.[End](12)
12084: If CInt(validation14) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation14))
12085: stepName = "profile3.Visible"
12086: profile3.Visible = False
12087: stepName = "helpers.BodyVolume"
12088: volume15 = BodyVolume(doc)
12089: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
12090: array256 = TypedArray("Profile", New Object() {profile3})
12091: model = doc.Models.AddFiniteExtrudedProtrusion(1, array256, PlaneSide(plane1, 2, 2), 0.01)
12092: stepName = "helpers.CheckFeature"
12093: CheckFeature(doc, model, volume15, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
12094: stepName = "model.ExtrudedProtrusions.Item"
12095: feature16 = model.ExtrudedProtrusions.Item(1)
            Case "X09a"
12097: stepName = "helpers.BasePlane"
12098: plane1 = BasePlane(doc, "XY")
12099: stepName = "doc.ProfileSets.Add"
12100: ps2 = doc.ProfileSets.Add()
12101: stepName = "ps2.Profiles.Add"
12102: profile3 = ps2.Profiles.Add(plane1)
12103: stepName = "profile3.BSplineCurves2d.AddByPointsWithCloseOption"
12104: array257 = TypedArray("Double", New Object() {Coordinate(profile3, -0.02, 0.0, 0.0, 0), Coordinate(profile3, -0.02, 0.0, 0.0, 1), Coordinate(profile3, 0.0, -0.01, 0.0, 0), Coordinate(profile3, 0.0, -0.01, 0.0, 1), Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1), Coordinate(profile3, 0.0, 0.01, 0.0, 0), Coordinate(profile3, 0.0, 0.01, 0.0, 1)})
12105: spline4 = profile3.BSplineCurves2d.AddByPointsWithCloseOption(4, 4, array257, True)
12106: stepName = "profile3.End"
12107: validation5 = profile3.[End](12)
12108: If CInt(validation5) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation5))
12109: stepName = "profile3.Visible"
12110: profile3.Visible = False
12111: stepName = "helpers.BodyVolume"
12112: volume6 = BodyVolume(doc)
12113: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
12114: array258 = TypedArray("Profile", New Object() {profile3})
12115: model = doc.Models.AddFiniteExtrudedProtrusion(1, array258, PlaneSide(plane1, 2, 2), 0.005)
12116: stepName = "helpers.CheckFeature"
12117: CheckFeature(doc, model, volume6, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
12118: stepName = "model.ExtrudedProtrusions.Item"
12119: feature7 = model.ExtrudedProtrusions.Item(1)
            Case "X10a"
12121: stepName = "helpers.BasePlane"
12122: plane1 = BasePlane(doc, "XY")
12123: stepName = "doc.ProfileSets.Add"
12124: ps2 = doc.ProfileSets.Add()
12125: stepName = "ps2.Profiles.Add"
12126: profile3 = ps2.Profiles.Add(plane1)
12127: stepName = "profile3.Circles2d.AddByCenterRadius"
12128: circle4 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.01, 0.0, 0.0, 0), Coordinate(profile3, 0.01, 0.0, 0.0, 1), 0.001)
12129: stepName = "profile3.Relations2d.AddFix"
12130: profile3.Relations2d.AddFix(circle4)
12131: stepName = "profile3.Dimensions.Constraint"
12132: profile3.Dimensions.Constraint = False
12133: stepName = "profile3.Dimensions.AddCircularDiameter"
12134: dimension5 = profile3.Dimensions.AddCircularDiameter(circle4)
12135: stepName = "profile3.Lines2d.AddBy2Points"
12136: axisline6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.0, 0.1, 0.0, 0), Coordinate(profile3, 0.0, 0.1, 0.0, 1))
12137: stepName = "profile3.SetAxisOfRevolution"
12138: axis7 = profile3.SetAxisOfRevolution(axisline6)
12139: stepName = "profile3.End"
12140: validation8 = profile3.[End](12)
12141: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
12142: stepName = "profile3.Visible"
12143: profile3.Visible = False
12144: stepName = "helpers.BodyVolume"
12145: volume9 = BodyVolume(doc)
12146: stepName = "doc.Models.AddFiniteBaseHelix"
12147: array259 = TypedArray("Profile", New Object() {profile3})
12148: model = doc.Models.AddFiniteBaseHelix(axis7, ApiConstant("FeaturePropertyConstants", "igStart"), 1, array259, ApiConstant("FeaturePropertyConstants", "igLeft"), 0.02, 0.005, 4, ApiConstant("FeaturePropertyConstants", "igRight"))
12149: stepName = "helpers.CheckFeature"
12150: CheckFeature(doc, model, volume9, "add", "doc.Models.AddFiniteBaseHelix", True)
            Case "X10b"
12152: stepName = "helpers.BasePlane"
12153: plane1 = BasePlane(doc, "XY")
12154: stepName = "doc.ProfileSets.Add"
12155: ps2 = doc.ProfileSets.Add()
12156: stepName = "ps2.Profiles.Add"
12157: profile3 = ps2.Profiles.Add(plane1)
12158: stepName = "profile3.Circles2d.AddByCenterRadius"
12159: circle4 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.01, 0.0, 0.0, 0), Coordinate(profile3, 0.01, 0.0, 0.0, 1), 0.001)
12160: stepName = "profile3.Relations2d.AddFix"
12161: profile3.Relations2d.AddFix(circle4)
12162: stepName = "profile3.Dimensions.Constraint"
12163: profile3.Dimensions.Constraint = False
12164: stepName = "profile3.Dimensions.AddCircularDiameter"
12165: dimension5 = profile3.Dimensions.AddCircularDiameter(circle4)
12166: stepName = "profile3.Lines2d.AddBy2Points"
12167: axisline6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.0, 0.1, 0.0, 0), Coordinate(profile3, 0.0, 0.1, 0.0, 1))
12168: stepName = "profile3.SetAxisOfRevolution"
12169: axis7 = profile3.SetAxisOfRevolution(axisline6)
12170: stepName = "profile3.End"
12171: validation8 = profile3.[End](12)
12172: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
12173: stepName = "profile3.Visible"
12174: profile3.Visible = False
12175: stepName = "helpers.BodyVolume"
12176: volume9 = BodyVolume(doc)
12177: stepName = "doc.Models.AddFiniteBaseHelix"
12178: array260 = TypedArray("Profile", New Object() {profile3})
12179: model = doc.Models.AddFiniteBaseHelix(axis7, ApiConstant("FeaturePropertyConstants", "igEnd"), 1, array260, ApiConstant("FeaturePropertyConstants", "igLeft"), 0.02, 0.005, 4, ApiConstant("FeaturePropertyConstants", "igRight"))
12180: stepName = "helpers.CheckFeature"
12181: CheckFeature(doc, model, volume9, "add", "doc.Models.AddFiniteBaseHelix", True)
            Case "X10c"
12183: stepName = "helpers.BasePlane"
12184: plane1 = BasePlane(doc, "XY")
12185: stepName = "doc.ProfileSets.Add"
12186: ps2 = doc.ProfileSets.Add()
12187: stepName = "ps2.Profiles.Add"
12188: profile3 = ps2.Profiles.Add(plane1)
12189: stepName = "profile3.Circles2d.AddByCenterRadius"
12190: circle4 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.01, 0.0, 0.0, 0), Coordinate(profile3, 0.01, 0.0, 0.0, 1), 0.001)
12191: stepName = "profile3.Relations2d.AddFix"
12192: profile3.Relations2d.AddFix(circle4)
12193: stepName = "profile3.Dimensions.Constraint"
12194: profile3.Dimensions.Constraint = False
12195: stepName = "profile3.Dimensions.AddCircularDiameter"
12196: dimension5 = profile3.Dimensions.AddCircularDiameter(circle4)
12197: stepName = "profile3.Lines2d.AddBy2Points"
12198: axisline6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.0, 0.1, 0.0, 0), Coordinate(profile3, 0.0, 0.1, 0.0, 1))
12199: stepName = "profile3.SetAxisOfRevolution"
12200: axis7 = profile3.SetAxisOfRevolution(axisline6)
12201: stepName = "profile3.End"
12202: validation8 = profile3.[End](12)
12203: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
12204: stepName = "profile3.Visible"
12205: profile3.Visible = False
12206: stepName = "helpers.BodyVolume"
12207: volume9 = BodyVolume(doc)
12208: stepName = "doc.Models.AddFiniteBaseHelix"
12209: array261 = TypedArray("Profile", New Object() {profile3})
12210: model = doc.Models.AddFiniteBaseHelix(axis7, ApiConstant("FeaturePropertyConstants", "igStart"), 1, array261, ApiConstant("FeaturePropertyConstants", "igLeft"), 0.02, 0.005, 4, ApiConstant("FeaturePropertyConstants", "igLeft"))
12211: stepName = "helpers.CheckFeature"
12212: CheckFeature(doc, model, volume9, "add", "doc.Models.AddFiniteBaseHelix", True)
            Case "X10d"
12214: stepName = "helpers.BasePlane"
12215: plane1 = BasePlane(doc, "XY")
12216: stepName = "doc.ProfileSets.Add"
12217: ps2 = doc.ProfileSets.Add()
12218: stepName = "ps2.Profiles.Add"
12219: profile3 = ps2.Profiles.Add(plane1)
12220: stepName = "profile3.Circles2d.AddByCenterRadius"
12221: circle4 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.01, 0.0, 0.0, 0), Coordinate(profile3, 0.01, 0.0, 0.0, 1), 0.001)
12222: stepName = "profile3.Relations2d.AddFix"
12223: profile3.Relations2d.AddFix(circle4)
12224: stepName = "profile3.Dimensions.Constraint"
12225: profile3.Dimensions.Constraint = False
12226: stepName = "profile3.Dimensions.AddCircularDiameter"
12227: dimension5 = profile3.Dimensions.AddCircularDiameter(circle4)
12228: stepName = "profile3.Lines2d.AddBy2Points"
12229: axisline6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.0, 0.1, 0.0, 0), Coordinate(profile3, 0.0, 0.1, 0.0, 1))
12230: stepName = "profile3.SetAxisOfRevolution"
12231: axis7 = profile3.SetAxisOfRevolution(axisline6)
12232: stepName = "profile3.End"
12233: validation8 = profile3.[End](12)
12234: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
12235: stepName = "profile3.Visible"
12236: profile3.Visible = False
12237: stepName = "helpers.BodyVolume"
12238: volume9 = BodyVolume(doc)
12239: stepName = "doc.Models.AddFiniteBaseHelix"
12240: array262 = TypedArray("Profile", New Object() {profile3})
12241: model = doc.Models.AddFiniteBaseHelix(axis7, ApiConstant("FeaturePropertyConstants", "igStart"), 1, array262, ApiConstant("FeaturePropertyConstants", "igLeft"), 0.02, 0.005, 4, ApiConstant("FeaturePropertyConstants", "igRight"))
12242: stepName = "helpers.CheckFeature"
12243: CheckFeature(doc, model, volume9, "add", "doc.Models.AddFiniteBaseHelix", True)
            Case "X10e"
12245: stepName = "helpers.BasePlane"
12246: plane1 = BasePlane(doc, "XY")
12247: stepName = "doc.ProfileSets.Add"
12248: ps2 = doc.ProfileSets.Add()
12249: stepName = "ps2.Profiles.Add"
12250: profile3 = ps2.Profiles.Add(plane1)
12251: stepName = "profile3.Circles2d.AddByCenterRadius"
12252: circle4 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.01, 0.0, 0.0, 0), Coordinate(profile3, 0.01, 0.0, 0.0, 1), 0.001)
12253: stepName = "profile3.Relations2d.AddFix"
12254: profile3.Relations2d.AddFix(circle4)
12255: stepName = "profile3.Dimensions.Constraint"
12256: profile3.Dimensions.Constraint = False
12257: stepName = "profile3.Dimensions.AddCircularDiameter"
12258: dimension5 = profile3.Dimensions.AddCircularDiameter(circle4)
12259: stepName = "profile3.Lines2d.AddBy2Points"
12260: axisline6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.0, 0.1, 0.0, 0), Coordinate(profile3, 0.0, 0.1, 0.0, 1))
12261: stepName = "profile3.SetAxisOfRevolution"
12262: axis7 = profile3.SetAxisOfRevolution(axisline6)
12263: stepName = "profile3.End"
12264: validation8 = profile3.[End](12)
12265: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
12266: stepName = "profile3.Visible"
12267: profile3.Visible = False
12268: stepName = "helpers.BodyVolume"
12269: volume9 = BodyVolume(doc)
12270: stepName = "doc.Models.AddFiniteBaseHelix"
12271: array263 = TypedArray("Profile", New Object() {profile3})
12272: model = doc.Models.AddFiniteBaseHelix(axis7, ApiConstant("FeaturePropertyConstants", "igStart"), 1, array263, ApiConstant("FeaturePropertyConstants", "igLeft"), 0.02, 0.005, 4.0, ApiConstant("FeaturePropertyConstants", "igRight"))
12273: stepName = "helpers.CheckFeature"
12274: CheckFeature(doc, model, volume9, "add", "doc.Models.AddFiniteBaseHelix", True)
            Case "X10f"
12276: stepName = "helpers.BasePlane"
12277: plane1 = BasePlane(doc, "XY")
12278: stepName = "doc.ProfileSets.Add"
12279: ps2 = doc.ProfileSets.Add()
12280: stepName = "ps2.Profiles.Add"
12281: profile3 = ps2.Profiles.Add(plane1)
12282: stepName = "profile3.Circles2d.AddByCenterRadius"
12283: circle4 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.01, 0.0, 0.0, 0), Coordinate(profile3, 0.01, 0.0, 0.0, 1), 0.001)
12284: stepName = "profile3.Relations2d.AddFix"
12285: profile3.Relations2d.AddFix(circle4)
12286: stepName = "profile3.Dimensions.Constraint"
12287: profile3.Dimensions.Constraint = False
12288: stepName = "profile3.Dimensions.AddCircularDiameter"
12289: dimension5 = profile3.Dimensions.AddCircularDiameter(circle4)
12290: stepName = "profile3.End"
12291: validation6 = profile3.[End](12)
12292: If CInt(validation6) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation6))
12293: stepName = "profile3.Visible"
12294: profile3.Visible = False
12295: stepName = "helpers.BodyVolume"
12296: volume7 = BodyVolume(doc)
12297: stepName = "helpers.SpiralCoil"
12298: model = SpiralCoil(doc, profile3, "Y", 0.01, 0.0, 0.0, 0.005, 4.0, True)
12299: stepName = "helpers.CheckFeature"
12300: CheckFeature(doc, model, volume7, "add", "doc.Constructions.HelicalCurves.AddSpiralCurve", True)
            Case "X10g"
12302: stepName = "helpers.BasePlane"
12303: plane1 = BasePlane(doc, "XY")
12304: stepName = "doc.ProfileSets.Add"
12305: ps2 = doc.ProfileSets.Add()
12306: stepName = "ps2.Profiles.Add"
12307: profile3 = ps2.Profiles.Add(plane1)
12308: stepName = "profile3.Circles2d.AddByCenterRadius"
12309: circle4 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.008, -0.006, 0.0, 0), Coordinate(profile3, 0.008, -0.006, 0.0, 1), 0.001)
12310: stepName = "profile3.Relations2d.AddFix"
12311: profile3.Relations2d.AddFix(circle4)
12312: stepName = "profile3.Dimensions.Constraint"
12313: profile3.Dimensions.Constraint = False
12314: stepName = "profile3.Dimensions.AddCircularDiameter"
12315: dimension5 = profile3.Dimensions.AddCircularDiameter(circle4)
12316: stepName = "profile3.Lines2d.AddBy2Points"
12317: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.04, 0.0, 0), Coordinate(profile3, 0.03, 0.04, 0.0, 1))
12318: stepName = "profile3.ToggleConstruction"
12319: profile3.ToggleConstruction(line6)
12320: stepName = "profile3.Relations2d.AddFix"
12321: profile3.Relations2d.AddFix(line6)
12322: stepName = "profile3.SetAxisOfRevolution"
12323: axis7 = profile3.SetAxisOfRevolution(line6)
12324: stepName = "profile3.End"
12325: validation8 = profile3.[End](1)
12326: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
12327: stepName = "profile3.Visible"
12328: profile3.Visible = False
12329: stepName = "helpers.BodyVolume"
12330: volume9 = BodyVolume(doc)
12331: stepName = "doc.Models.AddFiniteBaseHelix"
12332: array264 = TypedArray("Profile", New Object() {profile3})
12333: model = doc.Models.AddFiniteBaseHelix(axis7, ApiConstant("FeaturePropertyConstants", "igStart"), 1, array264, ApiConstant("FeaturePropertyConstants", "igLeft"), 0.02, 0.005, 4, ApiConstant("FeaturePropertyConstants", "igRight"))
12334: stepName = "helpers.CheckFeature"
12335: CheckFeature(doc, model, volume9, "add", "doc.Models.AddFiniteBaseHelix", True)
            Case "X11a"
12337: stepName = "helpers.BasePlane"
12338: plane1 = BasePlane(doc, "XY")
12339: stepName = "doc.ProfileSets.Add"
12340: ps2 = doc.ProfileSets.Add()
12341: stepName = "ps2.Profiles.Add"
12342: profile3 = ps2.Profiles.Add(plane1)
12343: stepName = "profile3.Lines2d.AddBy2Points"
12344: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.0, 0.0, 0), Coordinate(profile3, -0.01, 0.0, 0.0, 1), Coordinate(profile3, 0.01, 0.0, 0.0, 0), Coordinate(profile3, 0.01, 0.0, 0.0, 1))
12345: stepName = "profile3.Dimensions.Constraint"
12346: profile3.Dimensions.Constraint = False
12347: stepName = "profile3.Dimensions.AddLength"
12348: dimension5 = profile3.Dimensions.AddLength(line4)
12349: stepName = "profile3.Arcs2d.AddByCenterStartEnd"
12350: arc6 = profile3.Arcs2d.AddByCenterStartEnd(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.01, 0.0, 0.0, 0), Coordinate(profile3, 0.01, 0.0, 0.0, 1), Coordinate(profile3, -0.01, 0.0, 0.0, 0), Coordinate(profile3, -0.01, 0.0, 0.0, 1))
12351: stepName = "profile3.Dimensions.Constraint"
12352: profile3.Dimensions.Constraint = False
12353: stepName = "profile3.Dimensions.AddCircularDiameter"
12354: dimension7 = profile3.Dimensions.AddCircularDiameter(arc6)
12355: stepName = "profile3.Relations2d.AddKeypoint"
12356: profile3.Relations2d.AddKeypoint(line4, 1, arc6, 1)
12357: stepName = "profile3.Relations2d.AddFix"
12358: profile3.Relations2d.AddFix(line4)
12359: stepName = "profile3.End"
12360: validation8 = profile3.[End](12)
12361: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
12362: stepName = "profile3.Visible"
12363: profile3.Visible = False
12364: stepName = "helpers.BodyVolume"
12365: volume9 = BodyVolume(doc)
12366: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
12367: array265 = TypedArray("Profile", New Object() {profile3})
12368: model = doc.Models.AddFiniteExtrudedProtrusion(1, array265, PlaneSide(plane1, 2, 2), 0.03)
12369: stepName = "helpers.CheckFeature"
12370: CheckFeature(doc, model, volume9, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
12371: stepName = "model.ExtrudedProtrusions.Item"
12372: feature10 = model.ExtrudedProtrusions.Item(1)
12373: stepName = "helpers.BasePlane"
12374: plane11 = BasePlane(doc, "XZ")
12375: stepName = "doc.RefPlanes.AddParallelByDistance"
12376: plane12 = doc.RefPlanes.AddParallelByDistance(plane11, 0.03, PlaneSide(plane11, 1, 2))
12377: stepName = "doc.ProfileSets.Add"
12378: ps13 = doc.ProfileSets.Add()
12379: stepName = "ps13.Profiles.Add"
12380: profile14 = ps13.Profiles.Add(plane12)
12381: stepName = "profile14.Lines2d.AddBy2Points"
12382: line15 = profile14.Lines2d.AddBy2Points(Coordinate(profile14, -0.003, 0.03, 0.012, 0), Coordinate(profile14, -0.003, 0.03, 0.012, 1), Coordinate(profile14, 0.003, 0.03, 0.012, 0), Coordinate(profile14, 0.003, 0.03, 0.012, 1))
12383: stepName = "profile14.Lines2d.AddBy2Points"
12384: line16 = profile14.Lines2d.AddBy2Points(Coordinate(profile14, 0.003, 0.03, 0.012, 0), Coordinate(profile14, 0.003, 0.03, 0.012, 1), Coordinate(profile14, 0.003, 0.03, 0.018, 0), Coordinate(profile14, 0.003, 0.03, 0.018, 1))
12385: stepName = "profile14.Lines2d.AddBy2Points"
12386: line17 = profile14.Lines2d.AddBy2Points(Coordinate(profile14, 0.003, 0.03, 0.018, 0), Coordinate(profile14, 0.003, 0.03, 0.018, 1), Coordinate(profile14, -0.003, 0.03, 0.018, 0), Coordinate(profile14, -0.003, 0.03, 0.018, 1))
12387: stepName = "profile14.Lines2d.AddBy2Points"
12388: line18 = profile14.Lines2d.AddBy2Points(Coordinate(profile14, -0.003, 0.03, 0.018, 0), Coordinate(profile14, -0.003, 0.03, 0.018, 1), Coordinate(profile14, -0.003, 0.03, 0.012, 0), Coordinate(profile14, -0.003, 0.03, 0.012, 1))
12389: stepName = "profile14.Relations2d.AddKeypoint"
12390: profile14.Relations2d.AddKeypoint(line15, 1, line16, 0)
12391: stepName = "profile14.Relations2d.AddKeypoint"
12392: profile14.Relations2d.AddKeypoint(line16, 1, line17, 0)
12393: stepName = "profile14.Relations2d.AddKeypoint"
12394: profile14.Relations2d.AddKeypoint(line17, 1, line18, 0)
12395: stepName = "profile14.Relations2d.AddKeypoint"
12396: profile14.Relations2d.AddKeypoint(line18, 1, line15, 0)
12397: stepName = "profile14.Relations2d.AddFix"
12398: profile14.Relations2d.AddFix(line15)
12399: stepName = "profile14.Relations2d.AddFix"
12400: profile14.Relations2d.AddFix(line17)
12401: stepName = "profile14.Dimensions.Constraint"
12402: profile14.Dimensions.Constraint = False
12403: stepName = "profile14.Dimensions.AddLength"
12404: dimension19 = profile14.Dimensions.AddLength(line15)
12405: stepName = "profile14.Dimensions.AddLength"
12406: dimension20 = profile14.Dimensions.AddLength(line16)
12407: stepName = "profile14.End"
12408: validation21 = profile14.[End](12)
12409: If CInt(validation21) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation21))
12410: stepName = "profile14.Visible"
12411: profile14.Visible = False
12412: stepName = "helpers.FaceAt"
12413: face23 = FaceAt(model, 0.0, 0.01, 0.015, 0, 1, 0)
12414: stepName = "helpers.FromToFace"
12415: feature22 = FromToFace(model, "ExtrudedProtrusions", profile14, plane12, face23, PlaneSide(plane12, 1, 1))
            Case "X11b"
12417: stepName = "helpers.BasePlane"
12418: plane1 = BasePlane(doc, "XY")
12419: stepName = "doc.ProfileSets.Add"
12420: ps2 = doc.ProfileSets.Add()
12421: stepName = "ps2.Profiles.Add"
12422: profile3 = ps2.Profiles.Add(plane1)
12423: stepName = "profile3.Lines2d.AddBy2Points"
12424: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.0, 0.0, 0), Coordinate(profile3, -0.01, 0.0, 0.0, 1), Coordinate(profile3, 0.01, 0.0, 0.0, 0), Coordinate(profile3, 0.01, 0.0, 0.0, 1))
12425: stepName = "profile3.Dimensions.Constraint"
12426: profile3.Dimensions.Constraint = False
12427: stepName = "profile3.Dimensions.AddLength"
12428: dimension5 = profile3.Dimensions.AddLength(line4)
12429: stepName = "profile3.Arcs2d.AddByCenterStartEnd"
12430: arc6 = profile3.Arcs2d.AddByCenterStartEnd(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.01, 0.0, 0.0, 0), Coordinate(profile3, 0.01, 0.0, 0.0, 1), Coordinate(profile3, -0.01, 0.0, 0.0, 0), Coordinate(profile3, -0.01, 0.0, 0.0, 1))
12431: stepName = "profile3.Dimensions.Constraint"
12432: profile3.Dimensions.Constraint = False
12433: stepName = "profile3.Dimensions.AddCircularDiameter"
12434: dimension7 = profile3.Dimensions.AddCircularDiameter(arc6)
12435: stepName = "profile3.Relations2d.AddKeypoint"
12436: profile3.Relations2d.AddKeypoint(line4, 1, arc6, 1)
12437: stepName = "profile3.Relations2d.AddFix"
12438: profile3.Relations2d.AddFix(line4)
12439: stepName = "profile3.End"
12440: validation8 = profile3.[End](12)
12441: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
12442: stepName = "profile3.Visible"
12443: profile3.Visible = False
12444: stepName = "helpers.BodyVolume"
12445: volume9 = BodyVolume(doc)
12446: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
12447: array266 = TypedArray("Profile", New Object() {profile3})
12448: model = doc.Models.AddFiniteExtrudedProtrusion(1, array266, PlaneSide(plane1, 2, 2), 0.03)
12449: stepName = "helpers.CheckFeature"
12450: CheckFeature(doc, model, volume9, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
12451: stepName = "model.ExtrudedProtrusions.Item"
12452: feature10 = model.ExtrudedProtrusions.Item(1)
12453: stepName = "helpers.BasePlane"
12454: plane11 = BasePlane(doc, "XZ")
12455: stepName = "doc.RefPlanes.AddParallelByDistance"
12456: plane12 = doc.RefPlanes.AddParallelByDistance(plane11, 0.03, PlaneSide(plane11, 1, 2))
12457: stepName = "doc.ProfileSets.Add"
12458: ps13 = doc.ProfileSets.Add()
12459: stepName = "ps13.Profiles.Add"
12460: profile14 = ps13.Profiles.Add(plane12)
12461: stepName = "profile14.Lines2d.AddBy2Points"
12462: line15 = profile14.Lines2d.AddBy2Points(Coordinate(profile14, -0.003, 0.03, 0.012, 0), Coordinate(profile14, -0.003, 0.03, 0.012, 1), Coordinate(profile14, 0.003, 0.03, 0.012, 0), Coordinate(profile14, 0.003, 0.03, 0.012, 1))
12463: stepName = "profile14.Lines2d.AddBy2Points"
12464: line16 = profile14.Lines2d.AddBy2Points(Coordinate(profile14, 0.003, 0.03, 0.012, 0), Coordinate(profile14, 0.003, 0.03, 0.012, 1), Coordinate(profile14, 0.003, 0.03, 0.018, 0), Coordinate(profile14, 0.003, 0.03, 0.018, 1))
12465: stepName = "profile14.Lines2d.AddBy2Points"
12466: line17 = profile14.Lines2d.AddBy2Points(Coordinate(profile14, 0.003, 0.03, 0.018, 0), Coordinate(profile14, 0.003, 0.03, 0.018, 1), Coordinate(profile14, -0.003, 0.03, 0.018, 0), Coordinate(profile14, -0.003, 0.03, 0.018, 1))
12467: stepName = "profile14.Lines2d.AddBy2Points"
12468: line18 = profile14.Lines2d.AddBy2Points(Coordinate(profile14, -0.003, 0.03, 0.018, 0), Coordinate(profile14, -0.003, 0.03, 0.018, 1), Coordinate(profile14, -0.003, 0.03, 0.012, 0), Coordinate(profile14, -0.003, 0.03, 0.012, 1))
12469: stepName = "profile14.Relations2d.AddKeypoint"
12470: profile14.Relations2d.AddKeypoint(line15, 1, line16, 0)
12471: stepName = "profile14.Relations2d.AddKeypoint"
12472: profile14.Relations2d.AddKeypoint(line16, 1, line17, 0)
12473: stepName = "profile14.Relations2d.AddKeypoint"
12474: profile14.Relations2d.AddKeypoint(line17, 1, line18, 0)
12475: stepName = "profile14.Relations2d.AddKeypoint"
12476: profile14.Relations2d.AddKeypoint(line18, 1, line15, 0)
12477: stepName = "profile14.Relations2d.AddFix"
12478: profile14.Relations2d.AddFix(line15)
12479: stepName = "profile14.Relations2d.AddFix"
12480: profile14.Relations2d.AddFix(line17)
12481: stepName = "profile14.Dimensions.Constraint"
12482: profile14.Dimensions.Constraint = False
12483: stepName = "profile14.Dimensions.AddLength"
12484: dimension19 = profile14.Dimensions.AddLength(line15)
12485: stepName = "profile14.Dimensions.AddLength"
12486: dimension20 = profile14.Dimensions.AddLength(line16)
12487: stepName = "profile14.End"
12488: validation21 = profile14.[End](12)
12489: If CInt(validation21) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation21))
12490: stepName = "profile14.Visible"
12491: profile14.Visible = False
12492: stepName = "helpers.FaceAt"
12493: face23 = FaceAt(model, 0.0, 0.0, 0.015, 0, -1, 0)
12494: stepName = "helpers.FromToFace"
12495: feature22 = FromToFace(model, "ExtrudedProtrusions", profile14, plane12, face23, PlaneSide(plane12, 1, 1))
            Case "X12a"
12497: stepName = "helpers.BasePlane"
12498: plane1 = BasePlane(doc, "XY")
12499: stepName = "doc.ProfileSets.Add"
12500: ps2 = doc.ProfileSets.Add()
12501: stepName = "ps2.Profiles.Add"
12502: profile3 = ps2.Profiles.Add(plane1)
12503: stepName = "profile3.Lines2d.AddBy2Points"
12504: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.03, -0.02, 0.0, 0), Coordinate(profile3, -0.03, -0.02, 0.0, 1), Coordinate(profile3, 0.03, -0.02, 0.0, 0), Coordinate(profile3, 0.03, -0.02, 0.0, 1))
12505: stepName = "profile3.Lines2d.AddBy2Points"
12506: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, -0.02, 0.0, 0), Coordinate(profile3, 0.03, -0.02, 0.0, 1), Coordinate(profile3, 0.03, 0.02, 0.0, 0), Coordinate(profile3, 0.03, 0.02, 0.0, 1))
12507: stepName = "profile3.Lines2d.AddBy2Points"
12508: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.02, 0.0, 0), Coordinate(profile3, 0.03, 0.02, 0.0, 1), Coordinate(profile3, -0.03, 0.02, 0.0, 0), Coordinate(profile3, -0.03, 0.02, 0.0, 1))
12509: stepName = "profile3.Lines2d.AddBy2Points"
12510: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.03, 0.02, 0.0, 0), Coordinate(profile3, -0.03, 0.02, 0.0, 1), Coordinate(profile3, -0.03, -0.02, 0.0, 0), Coordinate(profile3, -0.03, -0.02, 0.0, 1))
12511: stepName = "profile3.Relations2d.AddKeypoint"
12512: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
12513: stepName = "profile3.Relations2d.AddKeypoint"
12514: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
12515: stepName = "profile3.Relations2d.AddKeypoint"
12516: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
12517: stepName = "profile3.Relations2d.AddKeypoint"
12518: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
12519: stepName = "profile3.Relations2d.AddFix"
12520: profile3.Relations2d.AddFix(line4)
12521: stepName = "profile3.Relations2d.AddFix"
12522: profile3.Relations2d.AddFix(line6)
12523: stepName = "profile3.Dimensions.Constraint"
12524: profile3.Dimensions.Constraint = False
12525: stepName = "profile3.Dimensions.AddLength"
12526: dimension8 = profile3.Dimensions.AddLength(line4)
12527: stepName = "profile3.Dimensions.AddLength"
12528: dimension9 = profile3.Dimensions.AddLength(line5)
12529: stepName = "profile3.End"
12530: validation10 = profile3.[End](12)
12531: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
12532: stepName = "profile3.Visible"
12533: profile3.Visible = False
12534: stepName = "helpers.BodyVolume"
12535: volume11 = BodyVolume(doc)
12536: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
12537: array267 = TypedArray("Profile", New Object() {profile3})
12538: model = doc.Models.AddFiniteExtrudedProtrusion(1, array267, PlaneSide(plane1, 2, 2), 0.005)
12539: stepName = "helpers.CheckFeature"
12540: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
12541: stepName = "model.ExtrudedProtrusions.Item"
12542: feature12 = model.ExtrudedProtrusions.Item(1)
12543: stepName = "helpers.FaceAt"
12544: face13 = FaceAt(model, 0.0, 0.0, 0.005, 0, 0, 1)
12545: stepName = "doc.RefPlanes.AddParallelByDistance"
12546: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
12547: stepName = "doc.ProfileSets.Add"
12548: ps15 = doc.ProfileSets.Add()
12549: stepName = "ps15.Profiles.Add"
12550: profile16 = ps15.Profiles.Add(plane14)
12551: stepName = "profile16.Holes2d.Add"
12552: point17 = profile16.Holes2d.Add(Coordinate(profile16, 0.0, 0.0, 0.005, 0), Coordinate(profile16, 0.0, 0.0, 0.005, 1))
12553: stepName = "profile16.End"
12554: validation18 = profile16.[End](1)
12555: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
12556: stepName = "profile16.Visible"
12557: profile16.Visible = False
12558: stepName = "doc.HoleDataCollection.Add"
12559: holedata19 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.004, 0.0, 0.0, 0.0, 0.0, 0)
12560: stepName = "helpers.BodyVolume"
12561: volume21 = BodyVolume(doc)
12562: stepName = "model.Holes.AddThroughAll"
12563: hole20 = model.Holes.AddThroughAll(profile16, 1, holedata19)
12564: stepName = "helpers.CheckFeature"
12565: CheckFeature(doc, hole20, volume21, "change", "model.Holes.AddThroughAll", False)
12566: stepName = "helpers.BasePlane"
12567: plane22 = BasePlane(doc, "XY")
12568: stepName = "helpers.BodyVolume"
12569: volume24 = BodyVolume(doc)
12570: stepName = "model.Patterns.AddByRectangular"
12571: array268 = TypedArray("Hole", New Object() {hole20})
12572: pattern23 = model.Patterns.AddByRectangular(1, array268, plane22, 3, 2, 0.01, 0.01, 0, ApiConstant("PatternOffsetTypeConstants", "sePatternFixedOffset"), 0)
12573: stepName = "helpers.CheckFeature"
12574: CheckFeature(doc, pattern23, volume24, "change", "model.Patterns.AddByRectangular", False)
            Case "X12b"
12576: stepName = "helpers.BasePlane"
12577: plane1 = BasePlane(doc, "XY")
12578: stepName = "doc.ProfileSets.Add"
12579: ps2 = doc.ProfileSets.Add()
12580: stepName = "ps2.Profiles.Add"
12581: profile3 = ps2.Profiles.Add(plane1)
12582: stepName = "profile3.Lines2d.AddBy2Points"
12583: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.03, -0.02, 0.0, 0), Coordinate(profile3, -0.03, -0.02, 0.0, 1), Coordinate(profile3, 0.03, -0.02, 0.0, 0), Coordinate(profile3, 0.03, -0.02, 0.0, 1))
12584: stepName = "profile3.Lines2d.AddBy2Points"
12585: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, -0.02, 0.0, 0), Coordinate(profile3, 0.03, -0.02, 0.0, 1), Coordinate(profile3, 0.03, 0.02, 0.0, 0), Coordinate(profile3, 0.03, 0.02, 0.0, 1))
12586: stepName = "profile3.Lines2d.AddBy2Points"
12587: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.02, 0.0, 0), Coordinate(profile3, 0.03, 0.02, 0.0, 1), Coordinate(profile3, -0.03, 0.02, 0.0, 0), Coordinate(profile3, -0.03, 0.02, 0.0, 1))
12588: stepName = "profile3.Lines2d.AddBy2Points"
12589: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.03, 0.02, 0.0, 0), Coordinate(profile3, -0.03, 0.02, 0.0, 1), Coordinate(profile3, -0.03, -0.02, 0.0, 0), Coordinate(profile3, -0.03, -0.02, 0.0, 1))
12590: stepName = "profile3.Relations2d.AddKeypoint"
12591: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
12592: stepName = "profile3.Relations2d.AddKeypoint"
12593: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
12594: stepName = "profile3.Relations2d.AddKeypoint"
12595: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
12596: stepName = "profile3.Relations2d.AddKeypoint"
12597: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
12598: stepName = "profile3.Relations2d.AddFix"
12599: profile3.Relations2d.AddFix(line4)
12600: stepName = "profile3.Relations2d.AddFix"
12601: profile3.Relations2d.AddFix(line6)
12602: stepName = "profile3.Dimensions.Constraint"
12603: profile3.Dimensions.Constraint = False
12604: stepName = "profile3.Dimensions.AddLength"
12605: dimension8 = profile3.Dimensions.AddLength(line4)
12606: stepName = "profile3.Dimensions.AddLength"
12607: dimension9 = profile3.Dimensions.AddLength(line5)
12608: stepName = "profile3.End"
12609: validation10 = profile3.[End](12)
12610: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
12611: stepName = "profile3.Visible"
12612: profile3.Visible = False
12613: stepName = "helpers.BodyVolume"
12614: volume11 = BodyVolume(doc)
12615: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
12616: array269 = TypedArray("Profile", New Object() {profile3})
12617: model = doc.Models.AddFiniteExtrudedProtrusion(1, array269, PlaneSide(plane1, 2, 2), 0.005)
12618: stepName = "helpers.CheckFeature"
12619: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
12620: stepName = "model.ExtrudedProtrusions.Item"
12621: feature12 = model.ExtrudedProtrusions.Item(1)
12622: stepName = "helpers.FaceAt"
12623: face13 = FaceAt(model, 0.0, 0.0, 0.005, 0, 0, 1)
12624: stepName = "doc.RefPlanes.AddParallelByDistance"
12625: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
12626: stepName = "doc.ProfileSets.Add"
12627: ps15 = doc.ProfileSets.Add()
12628: stepName = "ps15.Profiles.Add"
12629: profile16 = ps15.Profiles.Add(plane14)
12630: stepName = "profile16.Holes2d.Add"
12631: point17 = profile16.Holes2d.Add(Coordinate(profile16, 0.0, 0.0, 0.005, 0), Coordinate(profile16, 0.0, 0.0, 0.005, 1))
12632: stepName = "profile16.End"
12633: validation18 = profile16.[End](1)
12634: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
12635: stepName = "profile16.Visible"
12636: profile16.Visible = False
12637: stepName = "doc.HoleDataCollection.Add"
12638: holedata19 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.004, 0.0, 0.0, 0.0, 0.0, 0)
12639: stepName = "helpers.BodyVolume"
12640: volume21 = BodyVolume(doc)
12641: stepName = "model.Holes.AddThroughAll"
12642: hole20 = model.Holes.AddThroughAll(profile16, 1, holedata19)
12643: stepName = "helpers.CheckFeature"
12644: CheckFeature(doc, hole20, volume21, "change", "model.Holes.AddThroughAll", False)
12645: stepName = "helpers.BasePlane"
12646: plane22 = BasePlane(doc, "XY")
12647: stepName = "helpers.BodyVolume"
12648: volume24 = BodyVolume(doc)
12649: stepName = "model.Patterns.AddByRectangular"
12650: array270 = TypedArray("Hole", New Object() {hole20})
12651: pattern23 = model.Patterns.AddByRectangular(1, array270, plane22, 3, 2, 0.01, 0.01, 0, ApiConstant("PatternOffsetTypeConstants", "sePatternFixedOffset"), 5)
12652: stepName = "helpers.CheckFeature"
12653: CheckFeature(doc, pattern23, volume24, "change", "model.Patterns.AddByRectangular", False)
12654: stepName = "helpers.CheckHolePattern"
12655: CheckHolePattern(model, 0.004, -0.02, 0.0, 0.0, 0.01)
            Case "X12c"
12657: stepName = "helpers.BasePlane"
12658: plane1 = BasePlane(doc, "XY")
12659: stepName = "doc.ProfileSets.Add"
12660: ps2 = doc.ProfileSets.Add()
12661: stepName = "ps2.Profiles.Add"
12662: profile3 = ps2.Profiles.Add(plane1)
12663: stepName = "profile3.Lines2d.AddBy2Points"
12664: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.03, -0.02, 0.0, 0), Coordinate(profile3, -0.03, -0.02, 0.0, 1), Coordinate(profile3, 0.03, -0.02, 0.0, 0), Coordinate(profile3, 0.03, -0.02, 0.0, 1))
12665: stepName = "profile3.Lines2d.AddBy2Points"
12666: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, -0.02, 0.0, 0), Coordinate(profile3, 0.03, -0.02, 0.0, 1), Coordinate(profile3, 0.03, 0.02, 0.0, 0), Coordinate(profile3, 0.03, 0.02, 0.0, 1))
12667: stepName = "profile3.Lines2d.AddBy2Points"
12668: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.02, 0.0, 0), Coordinate(profile3, 0.03, 0.02, 0.0, 1), Coordinate(profile3, -0.03, 0.02, 0.0, 0), Coordinate(profile3, -0.03, 0.02, 0.0, 1))
12669: stepName = "profile3.Lines2d.AddBy2Points"
12670: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.03, 0.02, 0.0, 0), Coordinate(profile3, -0.03, 0.02, 0.0, 1), Coordinate(profile3, -0.03, -0.02, 0.0, 0), Coordinate(profile3, -0.03, -0.02, 0.0, 1))
12671: stepName = "profile3.Relations2d.AddKeypoint"
12672: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
12673: stepName = "profile3.Relations2d.AddKeypoint"
12674: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
12675: stepName = "profile3.Relations2d.AddKeypoint"
12676: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
12677: stepName = "profile3.Relations2d.AddKeypoint"
12678: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
12679: stepName = "profile3.Relations2d.AddFix"
12680: profile3.Relations2d.AddFix(line4)
12681: stepName = "profile3.Relations2d.AddFix"
12682: profile3.Relations2d.AddFix(line6)
12683: stepName = "profile3.Dimensions.Constraint"
12684: profile3.Dimensions.Constraint = False
12685: stepName = "profile3.Dimensions.AddLength"
12686: dimension8 = profile3.Dimensions.AddLength(line4)
12687: stepName = "profile3.Dimensions.AddLength"
12688: dimension9 = profile3.Dimensions.AddLength(line5)
12689: stepName = "profile3.End"
12690: validation10 = profile3.[End](12)
12691: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
12692: stepName = "profile3.Visible"
12693: profile3.Visible = False
12694: stepName = "helpers.BodyVolume"
12695: volume11 = BodyVolume(doc)
12696: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
12697: array271 = TypedArray("Profile", New Object() {profile3})
12698: model = doc.Models.AddFiniteExtrudedProtrusion(1, array271, PlaneSide(plane1, 2, 2), 0.005)
12699: stepName = "helpers.CheckFeature"
12700: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
12701: stepName = "model.ExtrudedProtrusions.Item"
12702: feature12 = model.ExtrudedProtrusions.Item(1)
12703: stepName = "helpers.FaceAt"
12704: face13 = FaceAt(model, 0.0, 0.0, 0.005, 0, 0, 1)
12705: stepName = "doc.RefPlanes.AddParallelByDistance"
12706: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
12707: stepName = "doc.ProfileSets.Add"
12708: ps15 = doc.ProfileSets.Add()
12709: stepName = "ps15.Profiles.Add"
12710: profile16 = ps15.Profiles.Add(plane14)
12711: stepName = "profile16.Holes2d.Add"
12712: point17 = profile16.Holes2d.Add(Coordinate(profile16, 0.0, 0.0, 0.005, 0), Coordinate(profile16, 0.0, 0.0, 0.005, 1))
12713: stepName = "profile16.End"
12714: validation18 = profile16.[End](1)
12715: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
12716: stepName = "profile16.Visible"
12717: profile16.Visible = False
12718: stepName = "doc.HoleDataCollection.Add"
12719: holedata19 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.004, 0.0, 0.0, 0.0, 0.0, 0)
12720: stepName = "helpers.BodyVolume"
12721: volume21 = BodyVolume(doc)
12722: stepName = "model.Holes.AddThroughAll"
12723: hole20 = model.Holes.AddThroughAll(profile16, 1, holedata19)
12724: stepName = "helpers.CheckFeature"
12725: CheckFeature(doc, hole20, volume21, "change", "model.Holes.AddThroughAll", False)
12726: stepName = "helpers.BasePlane"
12727: plane22 = BasePlane(doc, "XY")
12728: stepName = "helpers.BodyVolume"
12729: volume24 = BodyVolume(doc)
12730: stepName = "model.Patterns.AddByRectangular"
12731: array272 = TypedArray("Hole", New Object() {hole20})
12732: pattern23 = model.Patterns.AddByRectangular(1, array272, plane22, 3, 2, 0.01, 0.01, 0, ApiConstant("PatternOffsetTypeConstants", "sePatternFixedOffset"), 2)
12733: stepName = "helpers.CheckFeature"
12734: CheckFeature(doc, pattern23, volume24, "change", "model.Patterns.AddByRectangular", False)
12735: stepName = "helpers.CheckHolePattern"
12736: CheckHolePattern(model, 0.004, 0.0, 0.02, -0.01, 0.0)
            Case "X13a"
12738: stepName = "helpers.BasePlane"
12739: plane1 = BasePlane(doc, "XZ")
12740: stepName = "doc.ProfileSets.Add"
12741: ps2 = doc.ProfileSets.Add()
12742: stepName = "ps2.Profiles.Add"
12743: profile3 = ps2.Profiles.Add(plane1)
12744: stepName = "profile3.Lines2d.AddBy2Points"
12745: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1))
12746: stepName = "profile3.Lines2d.AddBy2Points"
12747: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.04, 0), Coordinate(profile3, 0.03, 0.0, 0.04, 1))
12748: stepName = "profile3.Lines2d.AddBy2Points"
12749: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.0, 0.04, 0), Coordinate(profile3, 0.03, 0.0, 0.04, 1), Coordinate(profile3, 0.02, 0.0, 0.04, 0), Coordinate(profile3, 0.02, 0.0, 0.04, 1))
12750: stepName = "profile3.Lines2d.AddBy2Points"
12751: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.0, 0.04, 0), Coordinate(profile3, 0.02, 0.0, 0.04, 1), Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1))
12752: stepName = "profile3.Relations2d.AddKeypoint"
12753: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
12754: stepName = "profile3.Relations2d.AddKeypoint"
12755: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
12756: stepName = "profile3.Relations2d.AddKeypoint"
12757: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
12758: stepName = "profile3.Relations2d.AddKeypoint"
12759: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
12760: stepName = "profile3.Relations2d.AddFix"
12761: profile3.Relations2d.AddFix(line4)
12762: stepName = "profile3.Relations2d.AddFix"
12763: profile3.Relations2d.AddFix(line6)
12764: stepName = "profile3.Dimensions.Constraint"
12765: profile3.Dimensions.Constraint = False
12766: stepName = "profile3.Dimensions.AddLength"
12767: dimension8 = profile3.Dimensions.AddLength(line4)
12768: stepName = "profile3.Dimensions.AddLength"
12769: dimension9 = profile3.Dimensions.AddLength(line5)
12770: stepName = "profile3.End"
12771: validation10 = profile3.[End](12)
12772: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
12773: stepName = "profile3.Visible"
12774: profile3.Visible = False
12775: stepName = "profile3.Lines2d.AddBy2Points"
12776: axisline11 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.1, 0), Coordinate(profile3, 0.0, 0.0, 0.1, 1))
12777: stepName = "profile3.SetAxisOfRevolution"
12778: axis12 = profile3.SetAxisOfRevolution(axisline11)
12779: stepName = "helpers.BodyVolume"
12780: volume13 = BodyVolume(doc)
12781: stepName = "doc.Models.AddFiniteRevolvedProtrusion"
12782: array273 = TypedArray("Profile", New Object() {profile3})
12783: model = doc.Models.AddFiniteRevolvedProtrusion(1, array273, axis12, 2, 4.71238898038469)
12784: stepName = "helpers.CheckFeature"
12785: CheckFeature(doc, model, volume13, "add", "doc.Models.AddFiniteRevolvedProtrusion", True)
12786: stepName = "model.RevolvedProtrusions.Item"
12787: feature14 = model.RevolvedProtrusions.Item(1)
            Case "X13b"
12789: stepName = "helpers.BasePlane"
12790: plane1 = BasePlane(doc, "XZ")
12791: stepName = "doc.ProfileSets.Add"
12792: ps2 = doc.ProfileSets.Add()
12793: stepName = "ps2.Profiles.Add"
12794: profile3 = ps2.Profiles.Add(plane1)
12795: stepName = "profile3.Lines2d.AddBy2Points"
12796: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1))
12797: stepName = "profile3.Lines2d.AddBy2Points"
12798: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.04, 0), Coordinate(profile3, 0.03, 0.0, 0.04, 1))
12799: stepName = "profile3.Lines2d.AddBy2Points"
12800: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.0, 0.04, 0), Coordinate(profile3, 0.03, 0.0, 0.04, 1), Coordinate(profile3, 0.02, 0.0, 0.04, 0), Coordinate(profile3, 0.02, 0.0, 0.04, 1))
12801: stepName = "profile3.Lines2d.AddBy2Points"
12802: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.0, 0.04, 0), Coordinate(profile3, 0.02, 0.0, 0.04, 1), Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1))
12803: stepName = "profile3.Relations2d.AddKeypoint"
12804: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
12805: stepName = "profile3.Relations2d.AddKeypoint"
12806: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
12807: stepName = "profile3.Relations2d.AddKeypoint"
12808: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
12809: stepName = "profile3.Relations2d.AddKeypoint"
12810: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
12811: stepName = "profile3.Relations2d.AddFix"
12812: profile3.Relations2d.AddFix(line4)
12813: stepName = "profile3.Relations2d.AddFix"
12814: profile3.Relations2d.AddFix(line6)
12815: stepName = "profile3.Dimensions.Constraint"
12816: profile3.Dimensions.Constraint = False
12817: stepName = "profile3.Dimensions.AddLength"
12818: dimension8 = profile3.Dimensions.AddLength(line4)
12819: stepName = "profile3.Dimensions.AddLength"
12820: dimension9 = profile3.Dimensions.AddLength(line5)
12821: stepName = "profile3.End"
12822: validation10 = profile3.[End](12)
12823: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
12824: stepName = "profile3.Visible"
12825: profile3.Visible = False
12826: stepName = "profile3.Lines2d.AddBy2Points"
12827: axisline11 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.1, 0), Coordinate(profile3, 0.0, 0.0, 0.1, 1))
12828: stepName = "profile3.SetAxisOfRevolution"
12829: axis12 = profile3.SetAxisOfRevolution(axisline11)
12830: stepName = "helpers.BodyVolume"
12831: volume13 = BodyVolume(doc)
12832: stepName = "doc.Models.AddFiniteRevolvedProtrusion"
12833: array274 = TypedArray("Profile", New Object() {profile3})
12834: model = doc.Models.AddFiniteRevolvedProtrusion(1, array274, axis12, 1, 4.71238898038469)
12835: stepName = "helpers.CheckFeature"
12836: CheckFeature(doc, model, volume13, "add", "doc.Models.AddFiniteRevolvedProtrusion", True)
12837: stepName = "model.RevolvedProtrusions.Item"
12838: feature14 = model.RevolvedProtrusions.Item(1)
            Case "X14a"
12840: stepName = "helpers.BasePlane"
12841: plane1 = BasePlane(doc, "XY")
12842: stepName = "doc.ProfileSets.Add"
12843: ps2 = doc.ProfileSets.Add()
12844: stepName = "ps2.Profiles.Add"
12845: profile3 = ps2.Profiles.Add(plane1)
12846: stepName = "profile3.Lines2d.AddBy2Points"
12847: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
12848: stepName = "profile3.Lines2d.AddBy2Points"
12849: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
12850: stepName = "profile3.Lines2d.AddBy2Points"
12851: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
12852: stepName = "profile3.Lines2d.AddBy2Points"
12853: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
12854: stepName = "profile3.Relations2d.AddKeypoint"
12855: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
12856: stepName = "profile3.Relations2d.AddKeypoint"
12857: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
12858: stepName = "profile3.Relations2d.AddKeypoint"
12859: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
12860: stepName = "profile3.Relations2d.AddKeypoint"
12861: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
12862: stepName = "profile3.Relations2d.AddFix"
12863: profile3.Relations2d.AddFix(line4)
12864: stepName = "profile3.Relations2d.AddFix"
12865: profile3.Relations2d.AddFix(line6)
12866: stepName = "profile3.Dimensions.Constraint"
12867: profile3.Dimensions.Constraint = False
12868: stepName = "profile3.Dimensions.AddLength"
12869: dimension8 = profile3.Dimensions.AddLength(line4)
12870: stepName = "profile3.Dimensions.AddLength"
12871: dimension9 = profile3.Dimensions.AddLength(line5)
12872: stepName = "profile3.End"
12873: validation10 = profile3.[End](12)
12874: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
12875: stepName = "profile3.Visible"
12876: profile3.Visible = False
12877: stepName = "helpers.BodyVolume"
12878: volume11 = BodyVolume(doc)
12879: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
12880: array275 = TypedArray("Profile", New Object() {profile3})
12881: model = doc.Models.AddFiniteExtrudedProtrusion(1, array275, PlaneSide(plane1, 2, 2), 0.01)
12882: stepName = "helpers.CheckFeature"
12883: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
12884: stepName = "model.ExtrudedProtrusions.Item"
12885: feature12 = model.ExtrudedProtrusions.Item(1)
12886: stepName = "helpers.FaceAt"
12887: face13 = FaceAt(model, 0.0, 0.015, 0.005, 0, 1, 0)
12888: stepName = "doc.RefPlanes.AddParallelByDistance"
12889: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
12890: stepName = "doc.ProfileSets.Add"
12891: ps15 = doc.ProfileSets.Add()
12892: stepName = "ps15.Profiles.Add"
12893: profile16 = ps15.Profiles.Add(plane14)
12894: stepName = "profile16.Lines2d.AddBy2Points"
12895: line17 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, -0.0025, 0.015, 0.0025, 0), Coordinate(profile16, -0.0025, 0.015, 0.0025, 1), Coordinate(profile16, 0.0025, 0.015, 0.0025, 0), Coordinate(profile16, 0.0025, 0.015, 0.0025, 1))
12896: stepName = "profile16.Lines2d.AddBy2Points"
12897: line18 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, 0.0025, 0.015, 0.0025, 0), Coordinate(profile16, 0.0025, 0.015, 0.0025, 1), Coordinate(profile16, 0.0025, 0.015, 0.0075, 0), Coordinate(profile16, 0.0025, 0.015, 0.0075, 1))
12898: stepName = "profile16.Lines2d.AddBy2Points"
12899: line19 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, 0.0025, 0.015, 0.0075, 0), Coordinate(profile16, 0.0025, 0.015, 0.0075, 1), Coordinate(profile16, -0.0025, 0.015, 0.0075, 0), Coordinate(profile16, -0.0025, 0.015, 0.0075, 1))
12900: stepName = "profile16.Lines2d.AddBy2Points"
12901: line20 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, -0.0025, 0.015, 0.0075, 0), Coordinate(profile16, -0.0025, 0.015, 0.0075, 1), Coordinate(profile16, -0.0025, 0.015, 0.0025, 0), Coordinate(profile16, -0.0025, 0.015, 0.0025, 1))
12902: stepName = "profile16.Relations2d.AddKeypoint"
12903: profile16.Relations2d.AddKeypoint(line17, 1, line18, 0)
12904: stepName = "profile16.Relations2d.AddKeypoint"
12905: profile16.Relations2d.AddKeypoint(line18, 1, line19, 0)
12906: stepName = "profile16.Relations2d.AddKeypoint"
12907: profile16.Relations2d.AddKeypoint(line19, 1, line20, 0)
12908: stepName = "profile16.Relations2d.AddKeypoint"
12909: profile16.Relations2d.AddKeypoint(line20, 1, line17, 0)
12910: stepName = "profile16.Relations2d.AddFix"
12911: profile16.Relations2d.AddFix(line17)
12912: stepName = "profile16.Relations2d.AddFix"
12913: profile16.Relations2d.AddFix(line19)
12914: stepName = "profile16.Dimensions.Constraint"
12915: profile16.Dimensions.Constraint = False
12916: stepName = "profile16.Dimensions.AddLength"
12917: dimension21 = profile16.Dimensions.AddLength(line17)
12918: stepName = "profile16.Dimensions.AddLength"
12919: dimension22 = profile16.Dimensions.AddLength(line18)
12920: stepName = "profile16.End"
12921: validation23 = profile16.[End](1)
12922: If CInt(validation23) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation23))
12923: stepName = "profile16.Visible"
12924: profile16.Visible = False
12925: stepName = "helpers.BodyVolume"
12926: volume25 = BodyVolume(doc)
12927: stepName = "model.ExtrudedProtrusions.AddFinite"
12928: feature24 = model.ExtrudedProtrusions.AddFinite(profile16, 1, PlaneSide(plane14, 1, 2), 0.005)
12929: stepName = "helpers.CheckFeature"
12930: CheckFeature(doc, feature24, volume25, "add", "model.ExtrudedProtrusions.AddFinite", False)
12931: stepName = "helpers.EdgeAt"
12932: edge26 = EdgeAt(model, -0.0025, 0.0175, 0.0025, 1)
12933: stepName = "helpers.EdgeAt"
12934: edge27 = EdgeAt(model, -0.0025, 0.0175, 0.0075, 1)
12935: stepName = "helpers.EdgeAt"
12936: edge28 = EdgeAt(model, 0.0025, 0.0175, 0.0025, 1)
12937: stepName = "helpers.EdgeAt"
12938: edge29 = EdgeAt(model, 0.0025, 0.0175, 0.0075, 1)
12939: stepName = "helpers.BodyVolume"
12940: volume31 = BodyVolume(doc)
12941: stepName = "model.Rounds.Add"
12942: array276 = TypedArray("Edge", New Object() {edge26, edge27, edge28, edge29})
12943: array277 = TypedArray("Double", New Object() {0.001, 0.001, 0.001, 0.001})
12944: round30 = model.Rounds.Add(4, array276, array277)
12945: stepName = "helpers.CheckFeature"
12946: CheckFeature(doc, round30, volume31, "change", "model.Rounds.Add", False)
12947: stepName = "helpers.BasePlane"
12948: plane32 = BasePlane(doc, "XZ")
12949: stepName = "helpers.BodyVolume"
12950: volume34 = BodyVolume(doc)
12951: stepName = "model.MirrorCopies.Add"
12952: array278 = TypedArray("Object", New Object() {feature24, round30})
12953: mirror33 = model.MirrorCopies.Add(plane32, 2, array278)
12954: stepName = "helpers.CheckFeature"
12955: CheckFeature(doc, mirror33, volume34, "change", "model.MirrorCopies.Add", False)
            Case "X14b"
12957: stepName = "helpers.BasePlane"
12958: plane1 = BasePlane(doc, "XY")
12959: stepName = "doc.ProfileSets.Add"
12960: ps2 = doc.ProfileSets.Add()
12961: stepName = "ps2.Profiles.Add"
12962: profile3 = ps2.Profiles.Add(plane1)
12963: stepName = "profile3.Lines2d.AddBy2Points"
12964: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
12965: stepName = "profile3.Lines2d.AddBy2Points"
12966: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
12967: stepName = "profile3.Lines2d.AddBy2Points"
12968: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
12969: stepName = "profile3.Lines2d.AddBy2Points"
12970: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
12971: stepName = "profile3.Relations2d.AddKeypoint"
12972: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
12973: stepName = "profile3.Relations2d.AddKeypoint"
12974: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
12975: stepName = "profile3.Relations2d.AddKeypoint"
12976: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
12977: stepName = "profile3.Relations2d.AddKeypoint"
12978: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
12979: stepName = "profile3.Relations2d.AddFix"
12980: profile3.Relations2d.AddFix(line4)
12981: stepName = "profile3.Relations2d.AddFix"
12982: profile3.Relations2d.AddFix(line6)
12983: stepName = "profile3.Dimensions.Constraint"
12984: profile3.Dimensions.Constraint = False
12985: stepName = "profile3.Dimensions.AddLength"
12986: dimension8 = profile3.Dimensions.AddLength(line4)
12987: stepName = "profile3.Dimensions.AddLength"
12988: dimension9 = profile3.Dimensions.AddLength(line5)
12989: stepName = "profile3.End"
12990: validation10 = profile3.[End](12)
12991: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
12992: stepName = "profile3.Visible"
12993: profile3.Visible = False
12994: stepName = "helpers.BodyVolume"
12995: volume11 = BodyVolume(doc)
12996: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
12997: array279 = TypedArray("Profile", New Object() {profile3})
12998: model = doc.Models.AddFiniteExtrudedProtrusion(1, array279, PlaneSide(plane1, 2, 2), 0.01)
12999: stepName = "helpers.CheckFeature"
13000: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
13001: stepName = "model.ExtrudedProtrusions.Item"
13002: feature12 = model.ExtrudedProtrusions.Item(1)
13003: stepName = "helpers.FaceAt"
13004: face13 = FaceAt(model, 0.0, 0.015, 0.005, 0, 1, 0)
13005: stepName = "doc.RefPlanes.AddParallelByDistance"
13006: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
13007: stepName = "doc.ProfileSets.Add"
13008: ps15 = doc.ProfileSets.Add()
13009: stepName = "ps15.Profiles.Add"
13010: profile16 = ps15.Profiles.Add(plane14)
13011: stepName = "profile16.Lines2d.AddBy2Points"
13012: line17 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, -0.0025, 0.015, 0.0025, 0), Coordinate(profile16, -0.0025, 0.015, 0.0025, 1), Coordinate(profile16, 0.0025, 0.015, 0.0025, 0), Coordinate(profile16, 0.0025, 0.015, 0.0025, 1))
13013: stepName = "profile16.Lines2d.AddBy2Points"
13014: line18 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, 0.0025, 0.015, 0.0025, 0), Coordinate(profile16, 0.0025, 0.015, 0.0025, 1), Coordinate(profile16, 0.0025, 0.015, 0.0075, 0), Coordinate(profile16, 0.0025, 0.015, 0.0075, 1))
13015: stepName = "profile16.Lines2d.AddBy2Points"
13016: line19 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, 0.0025, 0.015, 0.0075, 0), Coordinate(profile16, 0.0025, 0.015, 0.0075, 1), Coordinate(profile16, -0.0025, 0.015, 0.0075, 0), Coordinate(profile16, -0.0025, 0.015, 0.0075, 1))
13017: stepName = "profile16.Lines2d.AddBy2Points"
13018: line20 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, -0.0025, 0.015, 0.0075, 0), Coordinate(profile16, -0.0025, 0.015, 0.0075, 1), Coordinate(profile16, -0.0025, 0.015, 0.0025, 0), Coordinate(profile16, -0.0025, 0.015, 0.0025, 1))
13019: stepName = "profile16.Relations2d.AddKeypoint"
13020: profile16.Relations2d.AddKeypoint(line17, 1, line18, 0)
13021: stepName = "profile16.Relations2d.AddKeypoint"
13022: profile16.Relations2d.AddKeypoint(line18, 1, line19, 0)
13023: stepName = "profile16.Relations2d.AddKeypoint"
13024: profile16.Relations2d.AddKeypoint(line19, 1, line20, 0)
13025: stepName = "profile16.Relations2d.AddKeypoint"
13026: profile16.Relations2d.AddKeypoint(line20, 1, line17, 0)
13027: stepName = "profile16.Relations2d.AddFix"
13028: profile16.Relations2d.AddFix(line17)
13029: stepName = "profile16.Relations2d.AddFix"
13030: profile16.Relations2d.AddFix(line19)
13031: stepName = "profile16.Dimensions.Constraint"
13032: profile16.Dimensions.Constraint = False
13033: stepName = "profile16.Dimensions.AddLength"
13034: dimension21 = profile16.Dimensions.AddLength(line17)
13035: stepName = "profile16.Dimensions.AddLength"
13036: dimension22 = profile16.Dimensions.AddLength(line18)
13037: stepName = "profile16.End"
13038: validation23 = profile16.[End](1)
13039: If CInt(validation23) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation23))
13040: stepName = "profile16.Visible"
13041: profile16.Visible = False
13042: stepName = "helpers.BodyVolume"
13043: volume25 = BodyVolume(doc)
13044: stepName = "model.ExtrudedProtrusions.AddFinite"
13045: feature24 = model.ExtrudedProtrusions.AddFinite(profile16, 1, PlaneSide(plane14, 1, 2), 0.005)
13046: stepName = "helpers.CheckFeature"
13047: CheckFeature(doc, feature24, volume25, "add", "model.ExtrudedProtrusions.AddFinite", False)
13048: stepName = "helpers.EdgeAt"
13049: edge26 = EdgeAt(model, -0.0025, 0.0175, 0.0025, 1)
13050: stepName = "helpers.EdgeAt"
13051: edge27 = EdgeAt(model, -0.0025, 0.0175, 0.0075, 1)
13052: stepName = "helpers.EdgeAt"
13053: edge28 = EdgeAt(model, 0.0025, 0.0175, 0.0025, 1)
13054: stepName = "helpers.EdgeAt"
13055: edge29 = EdgeAt(model, 0.0025, 0.0175, 0.0075, 1)
13056: stepName = "helpers.BodyVolume"
13057: volume31 = BodyVolume(doc)
13058: stepName = "model.Rounds.Add"
13059: array280 = TypedArray("Edge", New Object() {edge26, edge27, edge28, edge29})
13060: array281 = TypedArray("Double", New Object() {0.001, 0.001, 0.001, 0.001})
13061: round30 = model.Rounds.Add(4, array280, array281)
13062: stepName = "helpers.CheckFeature"
13063: CheckFeature(doc, round30, volume31, "change", "model.Rounds.Add", False)
13064: stepName = "helpers.BasePlane"
13065: plane32 = BasePlane(doc, "XZ")
13066: stepName = "helpers.BodyVolume"
13067: volume34 = BodyVolume(doc)
13068: stepName = "model.MirrorCopies.Add"
13069: array282 = TypedArray("ExtrudedProtrusion", New Object() {feature24})
13070: mirror33 = model.MirrorCopies.Add(plane32, 1, array282)
13071: stepName = "helpers.CheckFeature"
13072: CheckFeature(doc, mirror33, volume34, "add", "model.MirrorCopies.Add", False)
            Case "X15a"
13074: stepName = "helpers.BasePlane"
13075: plane1 = BasePlane(doc, "XY")
13076: stepName = "doc.ProfileSets.Add"
13077: ps2 = doc.ProfileSets.Add()
13078: stepName = "ps2.Profiles.Add"
13079: profile3 = ps2.Profiles.Add(plane1)
13080: stepName = "profile3.Lines2d.AddBy2Points"
13081: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
13082: stepName = "profile3.Lines2d.AddBy2Points"
13083: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
13084: stepName = "profile3.Lines2d.AddBy2Points"
13085: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
13086: stepName = "profile3.Lines2d.AddBy2Points"
13087: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
13088: stepName = "profile3.Relations2d.AddKeypoint"
13089: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
13090: stepName = "profile3.Relations2d.AddKeypoint"
13091: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
13092: stepName = "profile3.Relations2d.AddKeypoint"
13093: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
13094: stepName = "profile3.Relations2d.AddKeypoint"
13095: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
13096: stepName = "profile3.Relations2d.AddFix"
13097: profile3.Relations2d.AddFix(line4)
13098: stepName = "profile3.Relations2d.AddFix"
13099: profile3.Relations2d.AddFix(line6)
13100: stepName = "profile3.Dimensions.Constraint"
13101: profile3.Dimensions.Constraint = False
13102: stepName = "profile3.Dimensions.AddLength"
13103: dimension8 = profile3.Dimensions.AddLength(line4)
13104: stepName = "profile3.Dimensions.AddLength"
13105: dimension9 = profile3.Dimensions.AddLength(line5)
13106: stepName = "profile3.End"
13107: validation10 = profile3.[End](12)
13108: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
13109: stepName = "profile3.Visible"
13110: profile3.Visible = False
13111: stepName = "helpers.BodyVolume"
13112: volume11 = BodyVolume(doc)
13113: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
13114: array283 = TypedArray("Profile", New Object() {profile3})
13115: model = doc.Models.AddFiniteExtrudedProtrusion(1, array283, PlaneSide(plane1, 2, 2), 0.01)
13116: stepName = "helpers.CheckFeature"
13117: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
13118: stepName = "model.ExtrudedProtrusions.Item"
13119: feature12 = model.ExtrudedProtrusions.Item(1)
13120: stepName = "helpers.EdgeAt"
13121: edge13 = EdgeAt(model, 0.01, 0.0, 0.01, 1)
13122: stepName = "helpers.BodyVolume"
13123: volume15 = BodyVolume(doc)
13124: stepName = "model.Chamfers.AddEqualSetback"
13125: array284 = TypedArray("Edge", New Object() {edge13})
13126: chamfer14 = model.Chamfers.AddEqualSetback(1, array284, 0.001)
13127: stepName = "helpers.CheckFeature"
13128: CheckFeature(doc, chamfer14, volume15, "change", "model.Chamfers.AddEqualSetback", False)
13129: stepName = "helpers.EdgeAt"
13130: edge16 = EdgeAt(model, 0.01, 0.015, 0.005, 2)
13131: stepName = "helpers.BodyVolume"
13132: volume18 = BodyVolume(doc)
13133: stepName = "model.Rounds.Add"
13134: array285 = TypedArray("Edge", New Object() {edge16})
13135: array286 = TypedArray("Double", New Object() {0.002})
13136: round17 = model.Rounds.Add(1, array285, array286)
13137: stepName = "helpers.CheckFeature"
13138: CheckFeature(doc, round17, volume18, "change", "model.Rounds.Add", False)
            Case "X15b"
13140: stepName = "helpers.BasePlane"
13141: plane1 = BasePlane(doc, "XY")
13142: stepName = "doc.ProfileSets.Add"
13143: ps2 = doc.ProfileSets.Add()
13144: stepName = "ps2.Profiles.Add"
13145: profile3 = ps2.Profiles.Add(plane1)
13146: stepName = "profile3.Lines2d.AddBy2Points"
13147: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
13148: stepName = "profile3.Lines2d.AddBy2Points"
13149: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
13150: stepName = "profile3.Lines2d.AddBy2Points"
13151: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
13152: stepName = "profile3.Lines2d.AddBy2Points"
13153: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
13154: stepName = "profile3.Relations2d.AddKeypoint"
13155: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
13156: stepName = "profile3.Relations2d.AddKeypoint"
13157: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
13158: stepName = "profile3.Relations2d.AddKeypoint"
13159: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
13160: stepName = "profile3.Relations2d.AddKeypoint"
13161: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
13162: stepName = "profile3.Relations2d.AddFix"
13163: profile3.Relations2d.AddFix(line4)
13164: stepName = "profile3.Relations2d.AddFix"
13165: profile3.Relations2d.AddFix(line6)
13166: stepName = "profile3.Dimensions.Constraint"
13167: profile3.Dimensions.Constraint = False
13168: stepName = "profile3.Dimensions.AddLength"
13169: dimension8 = profile3.Dimensions.AddLength(line4)
13170: stepName = "profile3.Dimensions.AddLength"
13171: dimension9 = profile3.Dimensions.AddLength(line5)
13172: stepName = "profile3.End"
13173: validation10 = profile3.[End](12)
13174: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
13175: stepName = "profile3.Visible"
13176: profile3.Visible = False
13177: stepName = "helpers.BodyVolume"
13178: volume11 = BodyVolume(doc)
13179: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
13180: array287 = TypedArray("Profile", New Object() {profile3})
13181: model = doc.Models.AddFiniteExtrudedProtrusion(1, array287, PlaneSide(plane1, 2, 2), 0.01)
13182: stepName = "helpers.CheckFeature"
13183: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
13184: stepName = "model.ExtrudedProtrusions.Item"
13185: feature12 = model.ExtrudedProtrusions.Item(1)
13186: stepName = "helpers.EdgeAt"
13187: edge13 = EdgeAt(model, 0.01, 0.015, 0.005, 2)
13188: stepName = "helpers.BodyVolume"
13189: volume15 = BodyVolume(doc)
13190: stepName = "model.Rounds.Add"
13191: array288 = TypedArray("Edge", New Object() {edge13})
13192: array289 = TypedArray("Double", New Object() {0.002})
13193: round14 = model.Rounds.Add(1, array288, array289)
13194: stepName = "helpers.CheckFeature"
13195: CheckFeature(doc, round14, volume15, "change", "model.Rounds.Add", False)
            Case "E01a"
13197: stepName = "helpers.BasePlane"
13198: plane1 = BasePlane(doc, "XY")
13199: stepName = "doc.RefPlanes.AddParallelByDistance"
13200: plane2 = doc.RefPlanes.AddParallelByDistance(plane1, 0.012, PlaneSide(plane1, 2, 2))
13201: stepName = "helpers.BasePlane"
13202: plane3 = BasePlane(doc, "XY")
13203: stepName = "doc.RefPlanes.AddParallelByDistance"
13204: plane4 = doc.RefPlanes.AddParallelByDistance(plane3, 0.003, PlaneSide(plane3, 2, 1))
13205: stepName = "helpers.BasePlane"
13206: plane5 = BasePlane(doc, "XY")
13207: stepName = "doc.ProfileSets.Add"
13208: ps6 = doc.ProfileSets.Add()
13209: stepName = "ps6.Profiles.Add"
13210: profile7 = ps6.Profiles.Add(plane5)
13211: stepName = "profile7.Lines2d.AddBy2Points"
13212: line8 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, -0.01, -0.015, 0.0, 0), Coordinate(profile7, -0.01, -0.015, 0.0, 1), Coordinate(profile7, 0.01, -0.015, 0.0, 0), Coordinate(profile7, 0.01, -0.015, 0.0, 1))
13213: stepName = "profile7.Lines2d.AddBy2Points"
13214: line9 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, 0.01, -0.015, 0.0, 0), Coordinate(profile7, 0.01, -0.015, 0.0, 1), Coordinate(profile7, 0.01, 0.015, 0.0, 0), Coordinate(profile7, 0.01, 0.015, 0.0, 1))
13215: stepName = "profile7.Lines2d.AddBy2Points"
13216: line10 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, 0.01, 0.015, 0.0, 0), Coordinate(profile7, 0.01, 0.015, 0.0, 1), Coordinate(profile7, -0.01, 0.015, 0.0, 0), Coordinate(profile7, -0.01, 0.015, 0.0, 1))
13217: stepName = "profile7.Lines2d.AddBy2Points"
13218: line11 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, -0.01, 0.015, 0.0, 0), Coordinate(profile7, -0.01, 0.015, 0.0, 1), Coordinate(profile7, -0.01, -0.015, 0.0, 0), Coordinate(profile7, -0.01, -0.015, 0.0, 1))
13219: stepName = "profile7.Relations2d.AddKeypoint"
13220: profile7.Relations2d.AddKeypoint(line8, 1, line9, 0)
13221: stepName = "profile7.Relations2d.AddKeypoint"
13222: profile7.Relations2d.AddKeypoint(line9, 1, line10, 0)
13223: stepName = "profile7.Relations2d.AddKeypoint"
13224: profile7.Relations2d.AddKeypoint(line10, 1, line11, 0)
13225: stepName = "profile7.Relations2d.AddKeypoint"
13226: profile7.Relations2d.AddKeypoint(line11, 1, line8, 0)
13227: stepName = "profile7.Relations2d.AddFix"
13228: profile7.Relations2d.AddFix(line8)
13229: stepName = "profile7.Relations2d.AddFix"
13230: profile7.Relations2d.AddFix(line10)
13231: stepName = "profile7.Dimensions.Constraint"
13232: profile7.Dimensions.Constraint = False
13233: stepName = "profile7.Dimensions.AddLength"
13234: dimension12 = profile7.Dimensions.AddLength(line8)
13235: stepName = "profile7.Dimensions.AddLength"
13236: dimension13 = profile7.Dimensions.AddLength(line9)
13237: stepName = "profile7.End"
13238: validation14 = profile7.[End](12)
13239: If CInt(validation14) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation14))
13240: stepName = "profile7.Visible"
13241: profile7.Visible = False
13242: stepName = "helpers.BodyVolume"
13243: volume15 = BodyVolume(doc)
13244: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
13245: array290 = TypedArray("Profile", New Object() {profile7})
13246: model = doc.Models.AddFiniteExtrudedProtrusion(1, array290, PlaneSide(plane5, 2, 2), 0.01)
13247: stepName = "helpers.CheckFeature"
13248: CheckFeature(doc, model, volume15, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
13249: stepName = "model.ExtrudedProtrusions.Item"
13250: feature16 = model.ExtrudedProtrusions.Item(1)
            Case "E01b"
13252: stepName = "helpers.BasePlane"
13253: plane1 = BasePlane(doc, "XY")
13254: stepName = "doc.RefPlanes.AddParallelByDistance"
13255: plane2 = doc.RefPlanes.AddParallelByDistance(plane1, 0.012, PlaneSide(plane1, 2, 2))
13256: stepName = "helpers.BasePlane"
13257: plane3 = BasePlane(doc, "XY")
13258: stepName = "doc.RefPlanes.AddParallelByDistance"
13259: plane4 = doc.RefPlanes.AddParallelByDistance(plane3, 0.003, PlaneSide(plane3, 2, 1))
13260: stepName = "helpers.BasePlane"
13261: plane5 = BasePlane(doc, "XY")
13262: stepName = "doc.ProfileSets.Add"
13263: ps6 = doc.ProfileSets.Add()
13264: stepName = "ps6.Profiles.Add"
13265: profile7 = ps6.Profiles.Add(plane5)
13266: stepName = "profile7.Lines2d.AddBy2Points"
13267: line8 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, -0.01, -0.015, 0.0, 0), Coordinate(profile7, -0.01, -0.015, 0.0, 1), Coordinate(profile7, 0.01, -0.015, 0.0, 0), Coordinate(profile7, 0.01, -0.015, 0.0, 1))
13268: stepName = "profile7.Lines2d.AddBy2Points"
13269: line9 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, 0.01, -0.015, 0.0, 0), Coordinate(profile7, 0.01, -0.015, 0.0, 1), Coordinate(profile7, 0.01, 0.015, 0.0, 0), Coordinate(profile7, 0.01, 0.015, 0.0, 1))
13270: stepName = "profile7.Lines2d.AddBy2Points"
13271: line10 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, 0.01, 0.015, 0.0, 0), Coordinate(profile7, 0.01, 0.015, 0.0, 1), Coordinate(profile7, -0.01, 0.015, 0.0, 0), Coordinate(profile7, -0.01, 0.015, 0.0, 1))
13272: stepName = "profile7.Lines2d.AddBy2Points"
13273: line11 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, -0.01, 0.015, 0.0, 0), Coordinate(profile7, -0.01, 0.015, 0.0, 1), Coordinate(profile7, -0.01, -0.015, 0.0, 0), Coordinate(profile7, -0.01, -0.015, 0.0, 1))
13274: stepName = "profile7.Relations2d.AddKeypoint"
13275: profile7.Relations2d.AddKeypoint(line8, 1, line9, 0)
13276: stepName = "profile7.Relations2d.AddKeypoint"
13277: profile7.Relations2d.AddKeypoint(line9, 1, line10, 0)
13278: stepName = "profile7.Relations2d.AddKeypoint"
13279: profile7.Relations2d.AddKeypoint(line10, 1, line11, 0)
13280: stepName = "profile7.Relations2d.AddKeypoint"
13281: profile7.Relations2d.AddKeypoint(line11, 1, line8, 0)
13282: stepName = "profile7.Relations2d.AddFix"
13283: profile7.Relations2d.AddFix(line8)
13284: stepName = "profile7.Relations2d.AddFix"
13285: profile7.Relations2d.AddFix(line10)
13286: stepName = "profile7.Dimensions.Constraint"
13287: profile7.Dimensions.Constraint = False
13288: stepName = "profile7.Dimensions.AddLength"
13289: dimension12 = profile7.Dimensions.AddLength(line8)
13290: stepName = "profile7.Dimensions.AddLength"
13291: dimension13 = profile7.Dimensions.AddLength(line9)
13292: stepName = "profile7.End"
13293: validation14 = profile7.[End](12)
13294: If CInt(validation14) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation14))
13295: stepName = "profile7.Visible"
13296: profile7.Visible = False
13297: stepName = "helpers.BodyVolume"
13298: volume15 = BodyVolume(doc)
13299: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
13300: array291 = TypedArray("Profile", New Object() {profile7})
13301: model = doc.Models.AddFiniteExtrudedProtrusion(1, array291, PlaneSide(plane5, 2, 3), 0.01)
13302: stepName = "helpers.CheckFeature"
13303: CheckFeature(doc, model, volume15, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
13304: stepName = "model.ExtrudedProtrusions.Item"
13305: feature16 = model.ExtrudedProtrusions.Item(1)
            Case "E01c"
13307: stepName = "helpers.BasePlane"
13308: plane1 = BasePlane(doc, "XY")
13309: stepName = "doc.RefPlanes.AddParallelByDistance"
13310: plane2 = doc.RefPlanes.AddParallelByDistance(plane1, 0.012, PlaneSide(plane1, 2, 2))
13311: stepName = "helpers.BasePlane"
13312: plane3 = BasePlane(doc, "XY")
13313: stepName = "doc.RefPlanes.AddParallelByDistance"
13314: plane4 = doc.RefPlanes.AddParallelByDistance(plane3, 0.003, PlaneSide(plane3, 2, 1))
13315: stepName = "helpers.BasePlane"
13316: plane5 = BasePlane(doc, "XY")
13317: stepName = "doc.ProfileSets.Add"
13318: ps6 = doc.ProfileSets.Add()
13319: stepName = "ps6.Profiles.Add"
13320: profile7 = ps6.Profiles.Add(plane5)
13321: stepName = "profile7.Lines2d.AddBy2Points"
13322: line8 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, -0.01, -0.015, 0.0, 0), Coordinate(profile7, -0.01, -0.015, 0.0, 1), Coordinate(profile7, 0.01, -0.015, 0.0, 0), Coordinate(profile7, 0.01, -0.015, 0.0, 1))
13323: stepName = "profile7.Lines2d.AddBy2Points"
13324: line9 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, 0.01, -0.015, 0.0, 0), Coordinate(profile7, 0.01, -0.015, 0.0, 1), Coordinate(profile7, 0.01, 0.015, 0.0, 0), Coordinate(profile7, 0.01, 0.015, 0.0, 1))
13325: stepName = "profile7.Lines2d.AddBy2Points"
13326: line10 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, 0.01, 0.015, 0.0, 0), Coordinate(profile7, 0.01, 0.015, 0.0, 1), Coordinate(profile7, -0.01, 0.015, 0.0, 0), Coordinate(profile7, -0.01, 0.015, 0.0, 1))
13327: stepName = "profile7.Lines2d.AddBy2Points"
13328: line11 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, -0.01, 0.015, 0.0, 0), Coordinate(profile7, -0.01, 0.015, 0.0, 1), Coordinate(profile7, -0.01, -0.015, 0.0, 0), Coordinate(profile7, -0.01, -0.015, 0.0, 1))
13329: stepName = "profile7.Relations2d.AddKeypoint"
13330: profile7.Relations2d.AddKeypoint(line8, 1, line9, 0)
13331: stepName = "profile7.Relations2d.AddKeypoint"
13332: profile7.Relations2d.AddKeypoint(line9, 1, line10, 0)
13333: stepName = "profile7.Relations2d.AddKeypoint"
13334: profile7.Relations2d.AddKeypoint(line10, 1, line11, 0)
13335: stepName = "profile7.Relations2d.AddKeypoint"
13336: profile7.Relations2d.AddKeypoint(line11, 1, line8, 0)
13337: stepName = "profile7.Relations2d.AddFix"
13338: profile7.Relations2d.AddFix(line8)
13339: stepName = "profile7.Relations2d.AddFix"
13340: profile7.Relations2d.AddFix(line10)
13341: stepName = "profile7.Dimensions.Constraint"
13342: profile7.Dimensions.Constraint = False
13343: stepName = "profile7.Dimensions.AddLength"
13344: dimension12 = profile7.Dimensions.AddLength(line8)
13345: stepName = "profile7.Dimensions.AddLength"
13346: dimension13 = profile7.Dimensions.AddLength(line9)
13347: stepName = "profile7.End"
13348: validation14 = profile7.[End](12)
13349: If CInt(validation14) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation14))
13350: stepName = "profile7.Visible"
13351: profile7.Visible = False
13352: stepName = "helpers.BodyVolume"
13353: volume15 = BodyVolume(doc)
13354: stepName = "helpers.ExtrudeTwoSided"
13355: model = ExtrudeTwoSided(doc, profile7, 0.01, 0.004)
13356: stepName = "helpers.CheckFeature"
13357: CheckFeature(doc, model, volume15, "add", "two-sided extrusion", True)
13358: stepName = "model.ExtrudedProtrusions.Item"
13359: feature16 = model.ExtrudedProtrusions.Item(1)
            Case "E01d"
13361: stepName = "helpers.BasePlane"
13362: plane1 = BasePlane(doc, "XY")
13363: stepName = "doc.RefPlanes.AddParallelByDistance"
13364: plane2 = doc.RefPlanes.AddParallelByDistance(plane1, 0.012, PlaneSide(plane1, 2, 2))
13365: stepName = "helpers.BasePlane"
13366: plane3 = BasePlane(doc, "XY")
13367: stepName = "doc.RefPlanes.AddParallelByDistance"
13368: plane4 = doc.RefPlanes.AddParallelByDistance(plane3, 0.003, PlaneSide(plane3, 2, 1))
13369: stepName = "helpers.BasePlane"
13370: plane5 = BasePlane(doc, "XY")
13371: stepName = "doc.ProfileSets.Add"
13372: ps6 = doc.ProfileSets.Add()
13373: stepName = "ps6.Profiles.Add"
13374: profile7 = ps6.Profiles.Add(plane5)
13375: stepName = "profile7.Lines2d.AddBy2Points"
13376: line8 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, -0.01, -0.015, 0.0, 0), Coordinate(profile7, -0.01, -0.015, 0.0, 1), Coordinate(profile7, 0.01, -0.015, 0.0, 0), Coordinate(profile7, 0.01, -0.015, 0.0, 1))
13377: stepName = "profile7.Lines2d.AddBy2Points"
13378: line9 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, 0.01, -0.015, 0.0, 0), Coordinate(profile7, 0.01, -0.015, 0.0, 1), Coordinate(profile7, 0.01, 0.015, 0.0, 0), Coordinate(profile7, 0.01, 0.015, 0.0, 1))
13379: stepName = "profile7.Lines2d.AddBy2Points"
13380: line10 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, 0.01, 0.015, 0.0, 0), Coordinate(profile7, 0.01, 0.015, 0.0, 1), Coordinate(profile7, -0.01, 0.015, 0.0, 0), Coordinate(profile7, -0.01, 0.015, 0.0, 1))
13381: stepName = "profile7.Lines2d.AddBy2Points"
13382: line11 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, -0.01, 0.015, 0.0, 0), Coordinate(profile7, -0.01, 0.015, 0.0, 1), Coordinate(profile7, -0.01, -0.015, 0.0, 0), Coordinate(profile7, -0.01, -0.015, 0.0, 1))
13383: stepName = "profile7.Relations2d.AddKeypoint"
13384: profile7.Relations2d.AddKeypoint(line8, 1, line9, 0)
13385: stepName = "profile7.Relations2d.AddKeypoint"
13386: profile7.Relations2d.AddKeypoint(line9, 1, line10, 0)
13387: stepName = "profile7.Relations2d.AddKeypoint"
13388: profile7.Relations2d.AddKeypoint(line10, 1, line11, 0)
13389: stepName = "profile7.Relations2d.AddKeypoint"
13390: profile7.Relations2d.AddKeypoint(line11, 1, line8, 0)
13391: stepName = "profile7.Relations2d.AddFix"
13392: profile7.Relations2d.AddFix(line8)
13393: stepName = "profile7.Relations2d.AddFix"
13394: profile7.Relations2d.AddFix(line10)
13395: stepName = "profile7.Dimensions.Constraint"
13396: profile7.Dimensions.Constraint = False
13397: stepName = "profile7.Dimensions.AddLength"
13398: dimension12 = profile7.Dimensions.AddLength(line8)
13399: stepName = "profile7.Dimensions.AddLength"
13400: dimension13 = profile7.Dimensions.AddLength(line9)
13401: stepName = "profile7.End"
13402: validation14 = profile7.[End](12)
13403: If CInt(validation14) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation14))
13404: stepName = "profile7.Visible"
13405: profile7.Visible = False
13406: stepName = "helpers.BasePlane"
13407: plane15 = BasePlane(doc, "XY")
13408: stepName = "doc.RefPlanes.AddParallelByDistance"
13409: plane16 = doc.RefPlanes.AddParallelByDistance(plane15, 0.012, PlaneSide(plane15, 2, 2))
13410: stepName = "helpers.BodyVolume"
13411: volume17 = BodyVolume(doc)
13412: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
13413: array292 = TypedArray("Profile", New Object() {profile7})
13414: model = doc.Models.AddFiniteExtrudedProtrusion(1, array292, PlaneSide(plane5, 2, 2), 0.01, System.Reflection.Missing.Value, System.Reflection.Missing.Value, plane5, plane16)
13415: stepName = "helpers.CheckFeature"
13416: CheckFeature(doc, model, volume17, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
13417: stepName = "model.ExtrudedProtrusions.Item"
13418: feature18 = model.ExtrudedProtrusions.Item(1)
            Case "E01e"
13420: stepName = "helpers.BasePlane"
13421: plane1 = BasePlane(doc, "XY")
13422: stepName = "doc.RefPlanes.AddParallelByDistance"
13423: plane2 = doc.RefPlanes.AddParallelByDistance(plane1, 0.012, PlaneSide(plane1, 2, 2))
13424: stepName = "helpers.BasePlane"
13425: plane3 = BasePlane(doc, "XY")
13426: stepName = "doc.RefPlanes.AddParallelByDistance"
13427: plane4 = doc.RefPlanes.AddParallelByDistance(plane3, 0.003, PlaneSide(plane3, 2, 1))
13428: stepName = "helpers.BasePlane"
13429: plane5 = BasePlane(doc, "XY")
13430: stepName = "doc.ProfileSets.Add"
13431: ps6 = doc.ProfileSets.Add()
13432: stepName = "ps6.Profiles.Add"
13433: profile7 = ps6.Profiles.Add(plane5)
13434: stepName = "profile7.Lines2d.AddBy2Points"
13435: line8 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, -0.01, -0.015, 0.0, 0), Coordinate(profile7, -0.01, -0.015, 0.0, 1), Coordinate(profile7, 0.01, -0.015, 0.0, 0), Coordinate(profile7, 0.01, -0.015, 0.0, 1))
13436: stepName = "profile7.Lines2d.AddBy2Points"
13437: line9 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, 0.01, -0.015, 0.0, 0), Coordinate(profile7, 0.01, -0.015, 0.0, 1), Coordinate(profile7, 0.01, 0.015, 0.0, 0), Coordinate(profile7, 0.01, 0.015, 0.0, 1))
13438: stepName = "profile7.Lines2d.AddBy2Points"
13439: line10 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, 0.01, 0.015, 0.0, 0), Coordinate(profile7, 0.01, 0.015, 0.0, 1), Coordinate(profile7, -0.01, 0.015, 0.0, 0), Coordinate(profile7, -0.01, 0.015, 0.0, 1))
13440: stepName = "profile7.Lines2d.AddBy2Points"
13441: line11 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, -0.01, 0.015, 0.0, 0), Coordinate(profile7, -0.01, 0.015, 0.0, 1), Coordinate(profile7, -0.01, -0.015, 0.0, 0), Coordinate(profile7, -0.01, -0.015, 0.0, 1))
13442: stepName = "profile7.Relations2d.AddKeypoint"
13443: profile7.Relations2d.AddKeypoint(line8, 1, line9, 0)
13444: stepName = "profile7.Relations2d.AddKeypoint"
13445: profile7.Relations2d.AddKeypoint(line9, 1, line10, 0)
13446: stepName = "profile7.Relations2d.AddKeypoint"
13447: profile7.Relations2d.AddKeypoint(line10, 1, line11, 0)
13448: stepName = "profile7.Relations2d.AddKeypoint"
13449: profile7.Relations2d.AddKeypoint(line11, 1, line8, 0)
13450: stepName = "profile7.Relations2d.AddFix"
13451: profile7.Relations2d.AddFix(line8)
13452: stepName = "profile7.Relations2d.AddFix"
13453: profile7.Relations2d.AddFix(line10)
13454: stepName = "profile7.Dimensions.Constraint"
13455: profile7.Dimensions.Constraint = False
13456: stepName = "profile7.Dimensions.AddLength"
13457: dimension12 = profile7.Dimensions.AddLength(line8)
13458: stepName = "profile7.Dimensions.AddLength"
13459: dimension13 = profile7.Dimensions.AddLength(line9)
13460: stepName = "profile7.End"
13461: validation14 = profile7.[End](12)
13462: If CInt(validation14) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation14))
13463: stepName = "profile7.Visible"
13464: profile7.Visible = False
13465: stepName = "helpers.BasePlane"
13466: plane15 = BasePlane(doc, "XY")
13467: stepName = "doc.RefPlanes.AddParallelByDistance"
13468: plane16 = doc.RefPlanes.AddParallelByDistance(plane15, 0.012, PlaneSide(plane15, 2, 2))
13469: stepName = "helpers.BasePlane"
13470: plane17 = BasePlane(doc, "XY")
13471: stepName = "doc.RefPlanes.AddParallelByDistance"
13472: plane18 = doc.RefPlanes.AddParallelByDistance(plane17, 0.003, PlaneSide(plane17, 2, 1))
13473: stepName = "helpers.BodyVolume"
13474: volume19 = BodyVolume(doc)
13475: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
13476: array293 = TypedArray("Profile", New Object() {profile7})
13477: model = doc.Models.AddFiniteExtrudedProtrusion(1, array293, PlaneSide(plane5, 2, 2), 0.01, System.Reflection.Missing.Value, System.Reflection.Missing.Value, plane18, plane16)
13478: stepName = "helpers.CheckFeature"
13479: CheckFeature(doc, model, volume19, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
13480: stepName = "model.ExtrudedProtrusions.Item"
13481: feature20 = model.ExtrudedProtrusions.Item(1)
            Case "E01f"
13483: stepName = "helpers.BasePlane"
13484: plane1 = BasePlane(doc, "XY")
13485: stepName = "doc.RefPlanes.AddParallelByDistance"
13486: plane2 = doc.RefPlanes.AddParallelByDistance(plane1, 0.012, PlaneSide(plane1, 2, 2))
13487: stepName = "helpers.BasePlane"
13488: plane3 = BasePlane(doc, "XY")
13489: stepName = "doc.RefPlanes.AddParallelByDistance"
13490: plane4 = doc.RefPlanes.AddParallelByDistance(plane3, 0.003, PlaneSide(plane3, 2, 1))
13491: stepName = "helpers.BasePlane"
13492: plane5 = BasePlane(doc, "XY")
13493: stepName = "doc.ProfileSets.Add"
13494: ps6 = doc.ProfileSets.Add()
13495: stepName = "ps6.Profiles.Add"
13496: profile7 = ps6.Profiles.Add(plane5)
13497: stepName = "profile7.Lines2d.AddBy2Points"
13498: line8 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, -0.01, -0.015, 0.0, 0), Coordinate(profile7, -0.01, -0.015, 0.0, 1), Coordinate(profile7, 0.01, -0.015, 0.0, 0), Coordinate(profile7, 0.01, -0.015, 0.0, 1))
13499: stepName = "profile7.Lines2d.AddBy2Points"
13500: line9 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, 0.01, -0.015, 0.0, 0), Coordinate(profile7, 0.01, -0.015, 0.0, 1), Coordinate(profile7, 0.01, 0.015, 0.0, 0), Coordinate(profile7, 0.01, 0.015, 0.0, 1))
13501: stepName = "profile7.Lines2d.AddBy2Points"
13502: line10 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, 0.01, 0.015, 0.0, 0), Coordinate(profile7, 0.01, 0.015, 0.0, 1), Coordinate(profile7, -0.01, 0.015, 0.0, 0), Coordinate(profile7, -0.01, 0.015, 0.0, 1))
13503: stepName = "profile7.Lines2d.AddBy2Points"
13504: line11 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, -0.01, 0.015, 0.0, 0), Coordinate(profile7, -0.01, 0.015, 0.0, 1), Coordinate(profile7, -0.01, -0.015, 0.0, 0), Coordinate(profile7, -0.01, -0.015, 0.0, 1))
13505: stepName = "profile7.Relations2d.AddKeypoint"
13506: profile7.Relations2d.AddKeypoint(line8, 1, line9, 0)
13507: stepName = "profile7.Relations2d.AddKeypoint"
13508: profile7.Relations2d.AddKeypoint(line9, 1, line10, 0)
13509: stepName = "profile7.Relations2d.AddKeypoint"
13510: profile7.Relations2d.AddKeypoint(line10, 1, line11, 0)
13511: stepName = "profile7.Relations2d.AddKeypoint"
13512: profile7.Relations2d.AddKeypoint(line11, 1, line8, 0)
13513: stepName = "profile7.Relations2d.AddFix"
13514: profile7.Relations2d.AddFix(line8)
13515: stepName = "profile7.Relations2d.AddFix"
13516: profile7.Relations2d.AddFix(line10)
13517: stepName = "profile7.Dimensions.Constraint"
13518: profile7.Dimensions.Constraint = False
13519: stepName = "profile7.Dimensions.AddLength"
13520: dimension12 = profile7.Dimensions.AddLength(line8)
13521: stepName = "profile7.Dimensions.AddLength"
13522: dimension13 = profile7.Dimensions.AddLength(line9)
13523: stepName = "profile7.End"
13524: validation14 = profile7.[End](12)
13525: If CInt(validation14) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation14))
13526: stepName = "profile7.Visible"
13527: profile7.Visible = False
13528: stepName = "helpers.BodyVolume"
13529: volume15 = BodyVolume(doc)
13530: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
13531: array294 = TypedArray("Profile", New Object() {profile7})
13532: model = doc.Models.AddFiniteExtrudedProtrusion(1, array294, PlaneSide(plane5, 2, 2), 0.01)
13533: stepName = "helpers.CheckFeature"
13534: CheckFeature(doc, model, volume15, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
13535: stepName = "model.ExtrudedProtrusions.Item"
13536: feature16 = model.ExtrudedProtrusions.Item(1)
13537: stepName = "helpers.BodyVolume"
13538: volume17 = BodyVolume(doc)
13539: stepName = "helpers.TaperExtrusion"
13540: TaperExtrusion(doc, feature16, 0.08726646259971647, True)
13541: stepName = "helpers.CheckFeature"
13542: CheckFeature(doc, model, volume17, "change", "taper", True)
            Case "E02a"
13544: stepName = "helpers.BasePlane"
13545: plane1 = BasePlane(doc, "XY")
13546: stepName = "doc.ProfileSets.Add"
13547: ps2 = doc.ProfileSets.Add()
13548: stepName = "ps2.Profiles.Add"
13549: profile3 = ps2.Profiles.Add(plane1)
13550: stepName = "profile3.Lines2d.AddBy2Points"
13551: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
13552: stepName = "profile3.Lines2d.AddBy2Points"
13553: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
13554: stepName = "profile3.Lines2d.AddBy2Points"
13555: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
13556: stepName = "profile3.Lines2d.AddBy2Points"
13557: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
13558: stepName = "profile3.Relations2d.AddKeypoint"
13559: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
13560: stepName = "profile3.Relations2d.AddKeypoint"
13561: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
13562: stepName = "profile3.Relations2d.AddKeypoint"
13563: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
13564: stepName = "profile3.Relations2d.AddKeypoint"
13565: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
13566: stepName = "profile3.Relations2d.AddFix"
13567: profile3.Relations2d.AddFix(line4)
13568: stepName = "profile3.Relations2d.AddFix"
13569: profile3.Relations2d.AddFix(line6)
13570: stepName = "profile3.Dimensions.Constraint"
13571: profile3.Dimensions.Constraint = False
13572: stepName = "profile3.Dimensions.AddLength"
13573: dimension8 = profile3.Dimensions.AddLength(line4)
13574: stepName = "profile3.Dimensions.AddLength"
13575: dimension9 = profile3.Dimensions.AddLength(line5)
13576: stepName = "profile3.End"
13577: validation10 = profile3.[End](12)
13578: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
13579: stepName = "profile3.Visible"
13580: profile3.Visible = False
13581: stepName = "helpers.BodyVolume"
13582: volume11 = BodyVolume(doc)
13583: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
13584: array295 = TypedArray("Profile", New Object() {profile3})
13585: model = doc.Models.AddFiniteExtrudedProtrusion(1, array295, PlaneSide(plane1, 2, 2), 0.01)
13586: stepName = "helpers.CheckFeature"
13587: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
13588: stepName = "model.ExtrudedProtrusions.Item"
13589: feature12 = model.ExtrudedProtrusions.Item(1)
13590: stepName = "helpers.BasePlane"
13591: plane13 = BasePlane(doc, "XY")
13592: stepName = "doc.ProfileSets.Add"
13593: ps14 = doc.ProfileSets.Add()
13594: stepName = "ps14.Profiles.Add"
13595: profile15 = ps14.Profiles.Add(plane13)
13596: stepName = "profile15.Circles2d.AddByCenterRadius"
13597: circle16 = profile15.Circles2d.AddByCenterRadius(Coordinate(profile15, 0.0, 0.0, 0.0, 0), Coordinate(profile15, 0.0, 0.0, 0.0, 1), 0.008)
13598: stepName = "profile15.Relations2d.AddFix"
13599: profile15.Relations2d.AddFix(circle16)
13600: stepName = "profile15.Dimensions.Constraint"
13601: profile15.Dimensions.Constraint = False
13602: stepName = "profile15.Dimensions.AddCircularDiameter"
13603: dimension17 = profile15.Dimensions.AddCircularDiameter(circle16)
13604: stepName = "profile15.End"
13605: validation18 = profile15.[End](12)
13606: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
13607: stepName = "profile15.Visible"
13608: profile15.Visible = False
13609: stepName = "helpers.NewBody"
13610: NewBody(doc, "Body3")
13611: stepName = "helpers.BodyVolume"
13612: volume19 = BodyVolume(doc)
13613: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
13614: array296 = TypedArray("Profile", New Object() {profile15})
13615: model = doc.Models.AddFiniteExtrudedProtrusion(1, array296, PlaneSide(plane13, 2, 2), 0.015)
13616: stepName = "helpers.CheckFeature"
13617: CheckFeature(doc, model, volume19, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
            Case "E02b"
13619: stepName = "helpers.BasePlane"
13620: plane1 = BasePlane(doc, "XY")
13621: stepName = "doc.ProfileSets.Add"
13622: ps2 = doc.ProfileSets.Add()
13623: stepName = "ps2.Profiles.Add"
13624: profile3 = ps2.Profiles.Add(plane1)
13625: stepName = "profile3.Lines2d.AddBy2Points"
13626: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
13627: stepName = "profile3.Lines2d.AddBy2Points"
13628: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
13629: stepName = "profile3.Lines2d.AddBy2Points"
13630: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
13631: stepName = "profile3.Lines2d.AddBy2Points"
13632: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
13633: stepName = "profile3.Relations2d.AddKeypoint"
13634: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
13635: stepName = "profile3.Relations2d.AddKeypoint"
13636: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
13637: stepName = "profile3.Relations2d.AddKeypoint"
13638: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
13639: stepName = "profile3.Relations2d.AddKeypoint"
13640: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
13641: stepName = "profile3.Relations2d.AddFix"
13642: profile3.Relations2d.AddFix(line4)
13643: stepName = "profile3.Relations2d.AddFix"
13644: profile3.Relations2d.AddFix(line6)
13645: stepName = "profile3.Dimensions.Constraint"
13646: profile3.Dimensions.Constraint = False
13647: stepName = "profile3.Dimensions.AddLength"
13648: dimension8 = profile3.Dimensions.AddLength(line4)
13649: stepName = "profile3.Dimensions.AddLength"
13650: dimension9 = profile3.Dimensions.AddLength(line5)
13651: stepName = "profile3.End"
13652: validation10 = profile3.[End](12)
13653: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
13654: stepName = "profile3.Visible"
13655: profile3.Visible = False
13656: stepName = "helpers.BodyVolume"
13657: volume11 = BodyVolume(doc)
13658: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
13659: array297 = TypedArray("Profile", New Object() {profile3})
13660: model = doc.Models.AddFiniteExtrudedProtrusion(1, array297, PlaneSide(plane1, 2, 2), 0.01)
13661: stepName = "helpers.CheckFeature"
13662: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
13663: stepName = "model.ExtrudedProtrusions.Item"
13664: feature12 = model.ExtrudedProtrusions.Item(1)
13665: stepName = "helpers.BasePlane"
13666: plane13 = BasePlane(doc, "XY")
13667: stepName = "doc.ProfileSets.Add"
13668: ps14 = doc.ProfileSets.Add()
13669: stepName = "ps14.Profiles.Add"
13670: profile15 = ps14.Profiles.Add(plane13)
13671: stepName = "profile15.Circles2d.AddByCenterRadius"
13672: circle16 = profile15.Circles2d.AddByCenterRadius(Coordinate(profile15, 0.0, 0.0, 0.0, 0), Coordinate(profile15, 0.0, 0.0, 0.0, 1), 0.008)
13673: stepName = "profile15.Relations2d.AddFix"
13674: profile15.Relations2d.AddFix(circle16)
13675: stepName = "profile15.Dimensions.Constraint"
13676: profile15.Dimensions.Constraint = False
13677: stepName = "profile15.Dimensions.AddCircularDiameter"
13678: dimension17 = profile15.Dimensions.AddCircularDiameter(circle16)
13679: stepName = "profile15.End"
13680: validation18 = profile15.[End](12)
13681: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
13682: stepName = "profile15.Visible"
13683: profile15.Visible = False
13684: stepName = "helpers.BodyVolume"
13685: volume20 = BodyVolume(doc)
13686: stepName = "model.ExtrudedProtrusions.AddFinite"
13687: feature19 = model.ExtrudedProtrusions.AddFinite(profile15, 1, PlaneSide(plane13, 2, 2), 0.015)
13688: stepName = "helpers.CheckFeature"
13689: CheckFeature(doc, feature19, volume20, "add", "model.ExtrudedProtrusions.AddFinite", False)
            Case "E02c"
13691: stepName = "helpers.BasePlane"
13692: plane1 = BasePlane(doc, "XY")
13693: stepName = "doc.ProfileSets.Add"
13694: ps2 = doc.ProfileSets.Add()
13695: stepName = "ps2.Profiles.Add"
13696: profile3 = ps2.Profiles.Add(plane1)
13697: stepName = "profile3.Lines2d.AddBy2Points"
13698: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
13699: stepName = "profile3.Lines2d.AddBy2Points"
13700: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
13701: stepName = "profile3.Lines2d.AddBy2Points"
13702: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
13703: stepName = "profile3.Lines2d.AddBy2Points"
13704: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
13705: stepName = "profile3.Relations2d.AddKeypoint"
13706: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
13707: stepName = "profile3.Relations2d.AddKeypoint"
13708: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
13709: stepName = "profile3.Relations2d.AddKeypoint"
13710: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
13711: stepName = "profile3.Relations2d.AddKeypoint"
13712: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
13713: stepName = "profile3.Relations2d.AddFix"
13714: profile3.Relations2d.AddFix(line4)
13715: stepName = "profile3.Relations2d.AddFix"
13716: profile3.Relations2d.AddFix(line6)
13717: stepName = "profile3.Dimensions.Constraint"
13718: profile3.Dimensions.Constraint = False
13719: stepName = "profile3.Dimensions.AddLength"
13720: dimension8 = profile3.Dimensions.AddLength(line4)
13721: stepName = "profile3.Dimensions.AddLength"
13722: dimension9 = profile3.Dimensions.AddLength(line5)
13723: stepName = "profile3.End"
13724: validation10 = profile3.[End](12)
13725: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
13726: stepName = "profile3.Visible"
13727: profile3.Visible = False
13728: stepName = "helpers.BodyVolume"
13729: volume11 = BodyVolume(doc)
13730: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
13731: array298 = TypedArray("Profile", New Object() {profile3})
13732: model = doc.Models.AddFiniteExtrudedProtrusion(1, array298, PlaneSide(plane1, 2, 2), 0.01)
13733: stepName = "helpers.CheckFeature"
13734: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
13735: stepName = "model.ExtrudedProtrusions.Item"
13736: feature12 = model.ExtrudedProtrusions.Item(1)
13737: stepName = "helpers.BasePlane"
13738: plane13 = BasePlane(doc, "XY")
13739: stepName = "doc.ProfileSets.Add"
13740: ps14 = doc.ProfileSets.Add()
13741: stepName = "ps14.Profiles.Add"
13742: profile15 = ps14.Profiles.Add(plane13)
13743: stepName = "profile15.Circles2d.AddByCenterRadius"
13744: circle16 = profile15.Circles2d.AddByCenterRadius(Coordinate(profile15, 0.0, 0.0, 0.0, 0), Coordinate(profile15, 0.0, 0.0, 0.0, 1), 0.008)
13745: stepName = "profile15.Relations2d.AddFix"
13746: profile15.Relations2d.AddFix(circle16)
13747: stepName = "profile15.Dimensions.Constraint"
13748: profile15.Dimensions.Constraint = False
13749: stepName = "profile15.Dimensions.AddCircularDiameter"
13750: dimension17 = profile15.Dimensions.AddCircularDiameter(circle16)
13751: stepName = "profile15.End"
13752: validation18 = profile15.[End](12)
13753: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
13754: stepName = "profile15.Visible"
13755: profile15.Visible = False
13756: stepName = "helpers.BodyVolume"
13757: volume20 = BodyVolume(doc)
13758: stepName = "model.ExtrudedCutouts.AddFinite"
13759: feature19 = model.ExtrudedCutouts.AddFinite(profile15, 1, PlaneSide(plane13, 2, 2), 0.015)
13760: stepName = "helpers.CheckFeature"
13761: CheckFeature(doc, feature19, volume20, "change", "model.ExtrudedCutouts.AddFinite", False)
            Case "E02d"
13763: stepName = "helpers.BasePlane"
13764: plane1 = BasePlane(doc, "XY")
13765: stepName = "doc.ProfileSets.Add"
13766: ps2 = doc.ProfileSets.Add()
13767: stepName = "ps2.Profiles.Add"
13768: profile3 = ps2.Profiles.Add(plane1)
13769: stepName = "profile3.Lines2d.AddBy2Points"
13770: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
13771: stepName = "profile3.Lines2d.AddBy2Points"
13772: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
13773: stepName = "profile3.Lines2d.AddBy2Points"
13774: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
13775: stepName = "profile3.Lines2d.AddBy2Points"
13776: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
13777: stepName = "profile3.Relations2d.AddKeypoint"
13778: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
13779: stepName = "profile3.Relations2d.AddKeypoint"
13780: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
13781: stepName = "profile3.Relations2d.AddKeypoint"
13782: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
13783: stepName = "profile3.Relations2d.AddKeypoint"
13784: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
13785: stepName = "profile3.Relations2d.AddFix"
13786: profile3.Relations2d.AddFix(line4)
13787: stepName = "profile3.Relations2d.AddFix"
13788: profile3.Relations2d.AddFix(line6)
13789: stepName = "profile3.Dimensions.Constraint"
13790: profile3.Dimensions.Constraint = False
13791: stepName = "profile3.Dimensions.AddLength"
13792: dimension8 = profile3.Dimensions.AddLength(line4)
13793: stepName = "profile3.Dimensions.AddLength"
13794: dimension9 = profile3.Dimensions.AddLength(line5)
13795: stepName = "profile3.End"
13796: validation10 = profile3.[End](12)
13797: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
13798: stepName = "profile3.Visible"
13799: profile3.Visible = False
13800: stepName = "helpers.BodyVolume"
13801: volume11 = BodyVolume(doc)
13802: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
13803: array299 = TypedArray("Profile", New Object() {profile3})
13804: model = doc.Models.AddFiniteExtrudedProtrusion(1, array299, PlaneSide(plane1, 2, 2), 0.01)
13805: stepName = "helpers.CheckFeature"
13806: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
13807: stepName = "model.ExtrudedProtrusions.Item"
13808: feature12 = model.ExtrudedProtrusions.Item(1)
13809: stepName = "helpers.BasePlane"
13810: plane13 = BasePlane(doc, "XY")
13811: stepName = "doc.ProfileSets.Add"
13812: ps14 = doc.ProfileSets.Add()
13813: stepName = "ps14.Profiles.Add"
13814: profile15 = ps14.Profiles.Add(plane13)
13815: stepName = "profile15.Circles2d.AddByCenterRadius"
13816: circle16 = profile15.Circles2d.AddByCenterRadius(Coordinate(profile15, 0.0, 0.0, 0.0, 0), Coordinate(profile15, 0.0, 0.0, 0.0, 1), 0.008)
13817: stepName = "profile15.Relations2d.AddFix"
13818: profile15.Relations2d.AddFix(circle16)
13819: stepName = "profile15.Dimensions.Constraint"
13820: profile15.Dimensions.Constraint = False
13821: stepName = "profile15.Dimensions.AddCircularDiameter"
13822: dimension17 = profile15.Dimensions.AddCircularDiameter(circle16)
13823: stepName = "profile15.End"
13824: validation18 = profile15.[End](12)
13825: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
13826: stepName = "profile15.Visible"
13827: profile15.Visible = False
13828: stepName = "helpers.NewBody"
13829: NewBody(doc, "Body3")
13830: stepName = "helpers.BodyVolume"
13831: volume19 = BodyVolume(doc)
13832: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
13833: array300 = TypedArray("Profile", New Object() {profile15})
13834: model = doc.Models.AddFiniteExtrudedProtrusion(1, array300, PlaneSide(plane13, 2, 2), 0.015)
13835: stepName = "helpers.CheckFeature"
13836: CheckFeature(doc, model, volume19, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
13837: stepName = "helpers.BodyVolume"
13838: volume20 = BodyVolume(doc)
13839: stepName = "helpers.IntersectBodies"
13840: IntersectBodies(doc, 1, 2)
13841: stepName = "helpers.CheckFeature"
13842: CheckFeature(doc, model, volume20, "change", "intersect", True)
            Case "E02e"
13844: stepName = "helpers.BasePlane"
13845: plane1 = BasePlane(doc, "XY")
13846: stepName = "doc.ProfileSets.Add"
13847: ps2 = doc.ProfileSets.Add()
13848: stepName = "ps2.Profiles.Add"
13849: profile3 = ps2.Profiles.Add(plane1)
13850: stepName = "profile3.Lines2d.AddBy2Points"
13851: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
13852: stepName = "profile3.Lines2d.AddBy2Points"
13853: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
13854: stepName = "profile3.Lines2d.AddBy2Points"
13855: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
13856: stepName = "profile3.Lines2d.AddBy2Points"
13857: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
13858: stepName = "profile3.Relations2d.AddKeypoint"
13859: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
13860: stepName = "profile3.Relations2d.AddKeypoint"
13861: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
13862: stepName = "profile3.Relations2d.AddKeypoint"
13863: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
13864: stepName = "profile3.Relations2d.AddKeypoint"
13865: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
13866: stepName = "profile3.Relations2d.AddFix"
13867: profile3.Relations2d.AddFix(line4)
13868: stepName = "profile3.Relations2d.AddFix"
13869: profile3.Relations2d.AddFix(line6)
13870: stepName = "profile3.Dimensions.Constraint"
13871: profile3.Dimensions.Constraint = False
13872: stepName = "profile3.Dimensions.AddLength"
13873: dimension8 = profile3.Dimensions.AddLength(line4)
13874: stepName = "profile3.Dimensions.AddLength"
13875: dimension9 = profile3.Dimensions.AddLength(line5)
13876: stepName = "profile3.End"
13877: validation10 = profile3.[End](12)
13878: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
13879: stepName = "profile3.Visible"
13880: profile3.Visible = False
13881: stepName = "helpers.BodyVolume"
13882: volume11 = BodyVolume(doc)
13883: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
13884: array301 = TypedArray("Profile", New Object() {profile3})
13885: model = doc.Models.AddFiniteExtrudedProtrusion(1, array301, PlaneSide(plane1, 2, 2), 0.01)
13886: stepName = "helpers.CheckFeature"
13887: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
13888: stepName = "model.ExtrudedProtrusions.Item"
13889: feature12 = model.ExtrudedProtrusions.Item(1)
13890: stepName = "helpers.BasePlane"
13891: plane13 = BasePlane(doc, "XY")
13892: stepName = "doc.ProfileSets.Add"
13893: ps14 = doc.ProfileSets.Add()
13894: stepName = "ps14.Profiles.Add"
13895: profile15 = ps14.Profiles.Add(plane13)
13896: stepName = "profile15.Circles2d.AddByCenterRadius"
13897: circle16 = profile15.Circles2d.AddByCenterRadius(Coordinate(profile15, 0.0, 0.0, 0.0, 0), Coordinate(profile15, 0.0, 0.0, 0.0, 1), 0.008)
13898: stepName = "profile15.Relations2d.AddFix"
13899: profile15.Relations2d.AddFix(circle16)
13900: stepName = "profile15.Dimensions.Constraint"
13901: profile15.Dimensions.Constraint = False
13902: stepName = "profile15.Dimensions.AddCircularDiameter"
13903: dimension17 = profile15.Dimensions.AddCircularDiameter(circle16)
13904: stepName = "profile15.End"
13905: validation18 = profile15.[End](12)
13906: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
13907: stepName = "profile15.Visible"
13908: profile15.Visible = False
13909: stepName = "helpers.BodyVolume"
13910: volume20 = BodyVolume(doc)
13911: stepName = "model.ExtrudedCutouts.AddThroughAll"
13912: feature19 = model.ExtrudedCutouts.AddThroughAll(profile15, 1, PlaneSide(plane13, 2, 2))
13913: stepName = "helpers.CheckFeature"
13914: CheckFeature(doc, feature19, volume20, "change", "model.ExtrudedCutouts.AddThroughAll", False)
            Case "E03a"
13916: stepName = "helpers.BasePlane"
13917: plane1 = BasePlane(doc, "XY")
13918: stepName = "doc.ProfileSets.Add"
13919: ps2 = doc.ProfileSets.Add()
13920: stepName = "ps2.Profiles.Add"
13921: profile3 = ps2.Profiles.Add(plane1)
13922: stepName = "profile3.Lines2d.AddBy2Points"
13923: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
13924: stepName = "profile3.Lines2d.AddBy2Points"
13925: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
13926: stepName = "profile3.Lines2d.AddBy2Points"
13927: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
13928: stepName = "profile3.Lines2d.AddBy2Points"
13929: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
13930: stepName = "profile3.Relations2d.AddKeypoint"
13931: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
13932: stepName = "profile3.Relations2d.AddKeypoint"
13933: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
13934: stepName = "profile3.Relations2d.AddKeypoint"
13935: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
13936: stepName = "profile3.Relations2d.AddKeypoint"
13937: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
13938: stepName = "profile3.Relations2d.AddFix"
13939: profile3.Relations2d.AddFix(line4)
13940: stepName = "profile3.Relations2d.AddFix"
13941: profile3.Relations2d.AddFix(line6)
13942: stepName = "profile3.Dimensions.Constraint"
13943: profile3.Dimensions.Constraint = False
13944: stepName = "profile3.Dimensions.AddLength"
13945: dimension8 = profile3.Dimensions.AddLength(line4)
13946: stepName = "profile3.Dimensions.AddLength"
13947: dimension9 = profile3.Dimensions.AddLength(line5)
13948: stepName = "profile3.End"
13949: validation10 = profile3.[End](12)
13950: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
13951: stepName = "profile3.Visible"
13952: profile3.Visible = False
13953: stepName = "helpers.BodyVolume"
13954: volume11 = BodyVolume(doc)
13955: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
13956: array302 = TypedArray("Profile", New Object() {profile3})
13957: model = doc.Models.AddFiniteExtrudedProtrusion(1, array302, PlaneSide(plane1, 2, 2), 0.01)
13958: stepName = "helpers.CheckFeature"
13959: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
13960: stepName = "model.ExtrudedProtrusions.Item"
13961: feature12 = model.ExtrudedProtrusions.Item(1)
13962: stepName = "helpers.BasePlane"
13963: plane13 = BasePlane(doc, "YZ")
13964: stepName = "doc.RefPlanes.AddParallelByDistance"
13965: plane14 = doc.RefPlanes.AddParallelByDistance(plane13, 0.03, PlaneSide(plane13, 0, 2))
13966: stepName = "helpers.BasePlane"
13967: plane15 = BasePlane(doc, "YZ")
13968: stepName = "doc.RefPlanes.AddParallelByDistance"
13969: plane16 = doc.RefPlanes.AddParallelByDistance(plane15, 0.03, PlaneSide(plane15, 0, 2))
13970: stepName = "helpers.SplitBody"
13971: SplitBody(doc, model, plane16)
            Case "E03b"
13973: stepName = "helpers.BasePlane"
13974: plane1 = BasePlane(doc, "XY")
13975: stepName = "doc.ProfileSets.Add"
13976: ps2 = doc.ProfileSets.Add()
13977: stepName = "ps2.Profiles.Add"
13978: profile3 = ps2.Profiles.Add(plane1)
13979: stepName = "profile3.Lines2d.AddBy2Points"
13980: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
13981: stepName = "profile3.Lines2d.AddBy2Points"
13982: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
13983: stepName = "profile3.Lines2d.AddBy2Points"
13984: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
13985: stepName = "profile3.Lines2d.AddBy2Points"
13986: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
13987: stepName = "profile3.Relations2d.AddKeypoint"
13988: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
13989: stepName = "profile3.Relations2d.AddKeypoint"
13990: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
13991: stepName = "profile3.Relations2d.AddKeypoint"
13992: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
13993: stepName = "profile3.Relations2d.AddKeypoint"
13994: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
13995: stepName = "profile3.Relations2d.AddFix"
13996: profile3.Relations2d.AddFix(line4)
13997: stepName = "profile3.Relations2d.AddFix"
13998: profile3.Relations2d.AddFix(line6)
13999: stepName = "profile3.Dimensions.Constraint"
14000: profile3.Dimensions.Constraint = False
14001: stepName = "profile3.Dimensions.AddLength"
14002: dimension8 = profile3.Dimensions.AddLength(line4)
14003: stepName = "profile3.Dimensions.AddLength"
14004: dimension9 = profile3.Dimensions.AddLength(line5)
14005: stepName = "profile3.End"
14006: validation10 = profile3.[End](12)
14007: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
14008: stepName = "profile3.Visible"
14009: profile3.Visible = False
14010: stepName = "helpers.BodyVolume"
14011: volume11 = BodyVolume(doc)
14012: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
14013: array303 = TypedArray("Profile", New Object() {profile3})
14014: model = doc.Models.AddFiniteExtrudedProtrusion(1, array303, PlaneSide(plane1, 2, 2), 0.01)
14015: stepName = "helpers.CheckFeature"
14016: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
14017: stepName = "model.ExtrudedProtrusions.Item"
14018: feature12 = model.ExtrudedProtrusions.Item(1)
14019: stepName = "helpers.BasePlane"
14020: plane13 = BasePlane(doc, "YZ")
14021: stepName = "doc.RefPlanes.AddParallelByDistance"
14022: plane14 = doc.RefPlanes.AddParallelByDistance(plane13, 0.03, PlaneSide(plane13, 0, 2))
14023: stepName = "helpers.BodyVolume"
14024: volume15 = BodyVolume(doc)
14025: stepName = "helpers.BasePlane"
14026: plane16 = BasePlane(doc, "YZ")
14027: stepName = "doc.RefPlanes.AddParallelByDistance"
14028: plane17 = doc.RefPlanes.AddParallelByDistance(plane16, 0.03, PlaneSide(plane16, 0, 2))
14029: stepName = "helpers.TrimBody"
14030: TrimBody(model, plane17, 5)
14031: stepName = "helpers.CheckFeature"
14032: CheckFeature(doc, model, volume15, "change", "trim", True)
            Case "E03c"
14034: stepName = "helpers.BasePlane"
14035: plane1 = BasePlane(doc, "XY")
14036: stepName = "doc.ProfileSets.Add"
14037: ps2 = doc.ProfileSets.Add()
14038: stepName = "ps2.Profiles.Add"
14039: profile3 = ps2.Profiles.Add(plane1)
14040: stepName = "profile3.Lines2d.AddBy2Points"
14041: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
14042: stepName = "profile3.Lines2d.AddBy2Points"
14043: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
14044: stepName = "profile3.Lines2d.AddBy2Points"
14045: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
14046: stepName = "profile3.Lines2d.AddBy2Points"
14047: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
14048: stepName = "profile3.Relations2d.AddKeypoint"
14049: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
14050: stepName = "profile3.Relations2d.AddKeypoint"
14051: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
14052: stepName = "profile3.Relations2d.AddKeypoint"
14053: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
14054: stepName = "profile3.Relations2d.AddKeypoint"
14055: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
14056: stepName = "profile3.Relations2d.AddFix"
14057: profile3.Relations2d.AddFix(line4)
14058: stepName = "profile3.Relations2d.AddFix"
14059: profile3.Relations2d.AddFix(line6)
14060: stepName = "profile3.Dimensions.Constraint"
14061: profile3.Dimensions.Constraint = False
14062: stepName = "profile3.Dimensions.AddLength"
14063: dimension8 = profile3.Dimensions.AddLength(line4)
14064: stepName = "profile3.Dimensions.AddLength"
14065: dimension9 = profile3.Dimensions.AddLength(line5)
14066: stepName = "profile3.End"
14067: validation10 = profile3.[End](12)
14068: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
14069: stepName = "profile3.Visible"
14070: profile3.Visible = False
14071: stepName = "helpers.BodyVolume"
14072: volume11 = BodyVolume(doc)
14073: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
14074: array304 = TypedArray("Profile", New Object() {profile3})
14075: model = doc.Models.AddFiniteExtrudedProtrusion(1, array304, PlaneSide(plane1, 2, 2), 0.01)
14076: stepName = "helpers.CheckFeature"
14077: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
14078: stepName = "model.ExtrudedProtrusions.Item"
14079: feature12 = model.ExtrudedProtrusions.Item(1)
14080: stepName = "helpers.BasePlane"
14081: plane13 = BasePlane(doc, "YZ")
14082: stepName = "doc.RefPlanes.AddParallelByDistance"
14083: plane14 = doc.RefPlanes.AddParallelByDistance(plane13, 0.03, PlaneSide(plane13, 0, 2))
14084: stepName = "helpers.BodyVolume"
14085: volume15 = BodyVolume(doc)
14086: stepName = "helpers.BasePlane"
14087: plane16 = BasePlane(doc, "YZ")
14088: stepName = "doc.RefPlanes.AddParallelByDistance"
14089: plane17 = doc.RefPlanes.AddParallelByDistance(plane16, 0.03, PlaneSide(plane16, 0, 2))
14090: stepName = "helpers.TrimBody"
14091: TrimBody(model, plane17, 4)
14092: stepName = "helpers.CheckFeature"
14093: CheckFeature(doc, model, volume15, "change", "trim", True)
            Case "E03d"
14095: stepName = "helpers.BasePlane"
14096: plane1 = BasePlane(doc, "XY")
14097: stepName = "doc.ProfileSets.Add"
14098: ps2 = doc.ProfileSets.Add()
14099: stepName = "ps2.Profiles.Add"
14100: profile3 = ps2.Profiles.Add(plane1)
14101: stepName = "profile3.Lines2d.AddBy2Points"
14102: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
14103: stepName = "profile3.Lines2d.AddBy2Points"
14104: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
14105: stepName = "profile3.Lines2d.AddBy2Points"
14106: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
14107: stepName = "profile3.Lines2d.AddBy2Points"
14108: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
14109: stepName = "profile3.Relations2d.AddKeypoint"
14110: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
14111: stepName = "profile3.Relations2d.AddKeypoint"
14112: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
14113: stepName = "profile3.Relations2d.AddKeypoint"
14114: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
14115: stepName = "profile3.Relations2d.AddKeypoint"
14116: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
14117: stepName = "profile3.Relations2d.AddFix"
14118: profile3.Relations2d.AddFix(line4)
14119: stepName = "profile3.Relations2d.AddFix"
14120: profile3.Relations2d.AddFix(line6)
14121: stepName = "profile3.Dimensions.Constraint"
14122: profile3.Dimensions.Constraint = False
14123: stepName = "profile3.Dimensions.AddLength"
14124: dimension8 = profile3.Dimensions.AddLength(line4)
14125: stepName = "profile3.Dimensions.AddLength"
14126: dimension9 = profile3.Dimensions.AddLength(line5)
14127: stepName = "profile3.End"
14128: validation10 = profile3.[End](12)
14129: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
14130: stepName = "profile3.Visible"
14131: profile3.Visible = False
14132: stepName = "helpers.BodyVolume"
14133: volume11 = BodyVolume(doc)
14134: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
14135: array305 = TypedArray("Profile", New Object() {profile3})
14136: model = doc.Models.AddFiniteExtrudedProtrusion(1, array305, PlaneSide(plane1, 2, 2), 0.01)
14137: stepName = "helpers.CheckFeature"
14138: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
14139: stepName = "model.ExtrudedProtrusions.Item"
14140: feature12 = model.ExtrudedProtrusions.Item(1)
14141: stepName = "helpers.BasePlane"
14142: plane13 = BasePlane(doc, "YZ")
14143: stepName = "doc.RefPlanes.AddParallelByDistance"
14144: plane14 = doc.RefPlanes.AddParallelByDistance(plane13, 0.03, PlaneSide(plane13, 0, 2))
14145: stepName = "helpers.FaceAt"
14146: face15 = FaceAt(model, 0.05, 0.03, 0.01, 0, 0, 1)
14147: stepName = "helpers.BasePlane"
14148: plane16 = BasePlane(doc, "YZ")
14149: stepName = "doc.RefPlanes.AddParallelByDistance"
14150: plane17 = doc.RefPlanes.AddParallelByDistance(plane16, 0.03, PlaneSide(plane16, 0, 2))
14151: stepName = "helpers.SplitFaceBy"
14152: SplitFaceBy(model, face15, plane17)
            Case "E03e"
14154: stepName = "helpers.BasePlane"
14155: plane1 = BasePlane(doc, "XY")
14156: stepName = "doc.ProfileSets.Add"
14157: ps2 = doc.ProfileSets.Add()
14158: stepName = "ps2.Profiles.Add"
14159: profile3 = ps2.Profiles.Add(plane1)
14160: stepName = "profile3.Lines2d.AddBy2Points"
14161: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
14162: stepName = "profile3.Lines2d.AddBy2Points"
14163: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
14164: stepName = "profile3.Lines2d.AddBy2Points"
14165: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
14166: stepName = "profile3.Lines2d.AddBy2Points"
14167: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
14168: stepName = "profile3.Relations2d.AddKeypoint"
14169: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
14170: stepName = "profile3.Relations2d.AddKeypoint"
14171: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
14172: stepName = "profile3.Relations2d.AddKeypoint"
14173: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
14174: stepName = "profile3.Relations2d.AddKeypoint"
14175: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
14176: stepName = "profile3.Relations2d.AddFix"
14177: profile3.Relations2d.AddFix(line4)
14178: stepName = "profile3.Relations2d.AddFix"
14179: profile3.Relations2d.AddFix(line6)
14180: stepName = "profile3.Dimensions.Constraint"
14181: profile3.Dimensions.Constraint = False
14182: stepName = "profile3.Dimensions.AddLength"
14183: dimension8 = profile3.Dimensions.AddLength(line4)
14184: stepName = "profile3.Dimensions.AddLength"
14185: dimension9 = profile3.Dimensions.AddLength(line5)
14186: stepName = "profile3.End"
14187: validation10 = profile3.[End](12)
14188: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
14189: stepName = "profile3.Visible"
14190: profile3.Visible = False
14191: stepName = "helpers.BodyVolume"
14192: volume11 = BodyVolume(doc)
14193: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
14194: array306 = TypedArray("Profile", New Object() {profile3})
14195: model = doc.Models.AddFiniteExtrudedProtrusion(1, array306, PlaneSide(plane1, 2, 2), 0.01)
14196: stepName = "helpers.CheckFeature"
14197: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
14198: stepName = "model.ExtrudedProtrusions.Item"
14199: feature12 = model.ExtrudedProtrusions.Item(1)
14200: stepName = "helpers.BasePlane"
14201: plane13 = BasePlane(doc, "YZ")
14202: stepName = "doc.RefPlanes.AddParallelByDistance"
14203: plane14 = doc.RefPlanes.AddParallelByDistance(plane13, 0.03, PlaneSide(plane13, 0, 2))
14204: stepName = "helpers.BasePlane"
14205: plane15 = BasePlane(doc, "XY")
14206: stepName = "doc.ProfileSets.Add"
14207: ps16 = doc.ProfileSets.Add()
14208: stepName = "ps16.Profiles.Add"
14209: profile17 = ps16.Profiles.Add(plane15)
14210: stepName = "profile17.Lines2d.AddBy2Points"
14211: line18 = profile17.Lines2d.AddBy2Points(Coordinate(profile17, 0.03, -0.01, 0.0, 0), Coordinate(profile17, 0.03, -0.01, 0.0, 1), Coordinate(profile17, 0.03, 0.07, 0.0, 0), Coordinate(profile17, 0.03, 0.07, 0.0, 1))
14212: stepName = "profile17.Dimensions.Constraint"
14213: profile17.Dimensions.Constraint = False
14214: stepName = "profile17.Dimensions.AddLength"
14215: dimension19 = profile17.Dimensions.AddLength(line18)
14216: stepName = "profile17.Relations2d.AddFix"
14217: profile17.Relations2d.AddFix(line18)
14218: stepName = "profile17.End"
14219: validation20 = profile17.[End](12)
14220: If CInt(validation20) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation20))
14221: stepName = "profile17.Visible"
14222: profile17.Visible = False
14223: stepName = "helpers.SurfaceBody"
14224: surface21 = SurfaceBody(doc, profile17, PlaneSide(plane15, 2, 3), 0.03)
14225: stepName = "helpers.SplitBody"
14226: SplitBody(doc, model, surface21)
            Case "F01a"
14228: stepName = "helpers.BasePlane"
14229: plane1 = BasePlane(doc, "XY")
14230: stepName = "doc.ProfileSets.Add"
14231: ps2 = doc.ProfileSets.Add()
14232: stepName = "ps2.Profiles.Add"
14233: profile3 = ps2.Profiles.Add(plane1)
14234: stepName = "profile3.Lines2d.AddBy2Points"
14235: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
14236: stepName = "profile3.Lines2d.AddBy2Points"
14237: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
14238: stepName = "profile3.Lines2d.AddBy2Points"
14239: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
14240: stepName = "profile3.Lines2d.AddBy2Points"
14241: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
14242: stepName = "profile3.Relations2d.AddKeypoint"
14243: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
14244: stepName = "profile3.Relations2d.AddKeypoint"
14245: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
14246: stepName = "profile3.Relations2d.AddKeypoint"
14247: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
14248: stepName = "profile3.Relations2d.AddKeypoint"
14249: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
14250: stepName = "profile3.Relations2d.AddFix"
14251: profile3.Relations2d.AddFix(line4)
14252: stepName = "profile3.Relations2d.AddFix"
14253: profile3.Relations2d.AddFix(line6)
14254: stepName = "profile3.Dimensions.Constraint"
14255: profile3.Dimensions.Constraint = False
14256: stepName = "profile3.Dimensions.AddLength"
14257: dimension8 = profile3.Dimensions.AddLength(line4)
14258: stepName = "profile3.Dimensions.AddLength"
14259: dimension9 = profile3.Dimensions.AddLength(line5)
14260: stepName = "profile3.End"
14261: validation10 = profile3.[End](12)
14262: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
14263: stepName = "profile3.Visible"
14264: profile3.Visible = False
14265: stepName = "helpers.BodyVolume"
14266: volume11 = BodyVolume(doc)
14267: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
14268: array307 = TypedArray("Profile", New Object() {profile3})
14269: model = doc.Models.AddFiniteExtrudedProtrusion(1, array307, PlaneSide(plane1, 2, 2), 0.01)
14270: stepName = "helpers.CheckFeature"
14271: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
14272: stepName = "model.ExtrudedProtrusions.Item"
14273: feature12 = model.ExtrudedProtrusions.Item(1)
            Case "F01b"
14275: stepName = "helpers.BasePlane"
14276: plane1 = BasePlane(doc, "XY")
14277: stepName = "doc.ProfileSets.Add"
14278: ps2 = doc.ProfileSets.Add()
14279: stepName = "ps2.Profiles.Add"
14280: profile3 = ps2.Profiles.Add(plane1)
14281: stepName = "profile3.Lines2d.AddBy2Points"
14282: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
14283: stepName = "profile3.Lines2d.AddBy2Points"
14284: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
14285: stepName = "profile3.Lines2d.AddBy2Points"
14286: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
14287: stepName = "profile3.Lines2d.AddBy2Points"
14288: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
14289: stepName = "profile3.Relations2d.AddKeypoint"
14290: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
14291: stepName = "profile3.Relations2d.AddKeypoint"
14292: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
14293: stepName = "profile3.Relations2d.AddKeypoint"
14294: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
14295: stepName = "profile3.Relations2d.AddKeypoint"
14296: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
14297: stepName = "profile3.Relations2d.AddFix"
14298: profile3.Relations2d.AddFix(line4)
14299: stepName = "profile3.Relations2d.AddFix"
14300: profile3.Relations2d.AddFix(line6)
14301: stepName = "profile3.Dimensions.Constraint"
14302: profile3.Dimensions.Constraint = False
14303: stepName = "profile3.Dimensions.AddLength"
14304: dimension8 = profile3.Dimensions.AddLength(line4)
14305: stepName = "profile3.Dimensions.AddLength"
14306: dimension9 = profile3.Dimensions.AddLength(line5)
14307: stepName = "profile3.End"
14308: validation10 = profile3.[End](12)
14309: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
14310: stepName = "profile3.Visible"
14311: profile3.Visible = False
14312: stepName = "helpers.BodyVolume"
14313: volume11 = BodyVolume(doc)
14314: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
14315: array308 = TypedArray("Profile", New Object() {profile3})
14316: model = doc.Models.AddFiniteExtrudedProtrusion(1, array308, PlaneSide(plane1, 2, 2), 0.012)
14317: stepName = "helpers.CheckFeature"
14318: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
14319: stepName = "model.ExtrudedProtrusions.Item"
14320: feature12 = model.ExtrudedProtrusions.Item(1)
            Case "F04a"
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
14384: holedata19 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.005, 0.0, 0.0, 0.0, 0.0, 0)
14385: stepName = "helpers.BodyVolume"
14386: volume21 = BodyVolume(doc)
14387: stepName = "model.Holes.AddThroughAll"
14388: hole20 = model.Holes.AddThroughAll(profile16, 1, holedata19)
14389: stepName = "helpers.CheckFeature"
14390: CheckFeature(doc, hole20, volume21, "change", "model.Holes.AddThroughAll", False)
            Case "F04b"
14392: stepName = "helpers.BasePlane"
14393: plane1 = BasePlane(doc, "XY")
14394: stepName = "doc.ProfileSets.Add"
14395: ps2 = doc.ProfileSets.Add()
14396: stepName = "ps2.Profiles.Add"
14397: profile3 = ps2.Profiles.Add(plane1)
14398: stepName = "profile3.Lines2d.AddBy2Points"
14399: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
14400: stepName = "profile3.Lines2d.AddBy2Points"
14401: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
14402: stepName = "profile3.Lines2d.AddBy2Points"
14403: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
14404: stepName = "profile3.Lines2d.AddBy2Points"
14405: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
14406: stepName = "profile3.Relations2d.AddKeypoint"
14407: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
14408: stepName = "profile3.Relations2d.AddKeypoint"
14409: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
14410: stepName = "profile3.Relations2d.AddKeypoint"
14411: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
14412: stepName = "profile3.Relations2d.AddKeypoint"
14413: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
14414: stepName = "profile3.Relations2d.AddFix"
14415: profile3.Relations2d.AddFix(line4)
14416: stepName = "profile3.Relations2d.AddFix"
14417: profile3.Relations2d.AddFix(line6)
14418: stepName = "profile3.Dimensions.Constraint"
14419: profile3.Dimensions.Constraint = False
14420: stepName = "profile3.Dimensions.AddLength"
14421: dimension8 = profile3.Dimensions.AddLength(line4)
14422: stepName = "profile3.Dimensions.AddLength"
14423: dimension9 = profile3.Dimensions.AddLength(line5)
14424: stepName = "profile3.End"
14425: validation10 = profile3.[End](12)
14426: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
14427: stepName = "profile3.Visible"
14428: profile3.Visible = False
14429: stepName = "helpers.BodyVolume"
14430: volume11 = BodyVolume(doc)
14431: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
14432: array310 = TypedArray("Profile", New Object() {profile3})
14433: model = doc.Models.AddFiniteExtrudedProtrusion(1, array310, PlaneSide(plane1, 2, 2), 0.01)
14434: stepName = "helpers.CheckFeature"
14435: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
14436: stepName = "model.ExtrudedProtrusions.Item"
14437: feature12 = model.ExtrudedProtrusions.Item(1)
14438: stepName = "helpers.FaceAt"
14439: face13 = FaceAt(model, 0.0, 0.0, 0.01, 0, 0, 1)
14440: stepName = "doc.RefPlanes.AddParallelByDistance"
14441: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
14442: stepName = "doc.ProfileSets.Add"
14443: ps15 = doc.ProfileSets.Add()
14444: stepName = "ps15.Profiles.Add"
14445: profile16 = ps15.Profiles.Add(plane14)
14446: stepName = "profile16.Holes2d.Add"
14447: point17 = profile16.Holes2d.Add(Coordinate(profile16, 0.0, 0.0, 0.01, 0), Coordinate(profile16, 0.0, 0.0, 0.01, 1))
14448: stepName = "profile16.End"
14449: validation18 = profile16.[End](1)
14450: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
14451: stepName = "profile16.Visible"
14452: profile16.Visible = False
14453: stepName = "doc.HoleDataCollection.Add"
14454: holedata19 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igCounterboreHole"), 0.005, 0.009, 0.003, 0.0, 0.0, 0)
14455: stepName = "helpers.BodyVolume"
14456: volume21 = BodyVolume(doc)
14457: stepName = "model.Holes.AddThroughAll"
14458: hole20 = model.Holes.AddThroughAll(profile16, 1, holedata19)
14459: stepName = "helpers.CheckFeature"
14460: CheckFeature(doc, hole20, volume21, "change", "model.Holes.AddThroughAll", False)
            Case "F04c"
14462: stepName = "helpers.BasePlane"
14463: plane1 = BasePlane(doc, "XY")
14464: stepName = "doc.ProfileSets.Add"
14465: ps2 = doc.ProfileSets.Add()
14466: stepName = "ps2.Profiles.Add"
14467: profile3 = ps2.Profiles.Add(plane1)
14468: stepName = "profile3.Lines2d.AddBy2Points"
14469: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
14470: stepName = "profile3.Lines2d.AddBy2Points"
14471: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
14472: stepName = "profile3.Lines2d.AddBy2Points"
14473: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
14474: stepName = "profile3.Lines2d.AddBy2Points"
14475: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
14476: stepName = "profile3.Relations2d.AddKeypoint"
14477: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
14478: stepName = "profile3.Relations2d.AddKeypoint"
14479: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
14480: stepName = "profile3.Relations2d.AddKeypoint"
14481: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
14482: stepName = "profile3.Relations2d.AddKeypoint"
14483: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
14484: stepName = "profile3.Relations2d.AddFix"
14485: profile3.Relations2d.AddFix(line4)
14486: stepName = "profile3.Relations2d.AddFix"
14487: profile3.Relations2d.AddFix(line6)
14488: stepName = "profile3.Dimensions.Constraint"
14489: profile3.Dimensions.Constraint = False
14490: stepName = "profile3.Dimensions.AddLength"
14491: dimension8 = profile3.Dimensions.AddLength(line4)
14492: stepName = "profile3.Dimensions.AddLength"
14493: dimension9 = profile3.Dimensions.AddLength(line5)
14494: stepName = "profile3.End"
14495: validation10 = profile3.[End](12)
14496: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
14497: stepName = "profile3.Visible"
14498: profile3.Visible = False
14499: stepName = "helpers.BodyVolume"
14500: volume11 = BodyVolume(doc)
14501: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
14502: array311 = TypedArray("Profile", New Object() {profile3})
14503: model = doc.Models.AddFiniteExtrudedProtrusion(1, array311, PlaneSide(plane1, 2, 2), 0.01)
14504: stepName = "helpers.CheckFeature"
14505: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
14506: stepName = "model.ExtrudedProtrusions.Item"
14507: feature12 = model.ExtrudedProtrusions.Item(1)
14508: stepName = "helpers.FaceAt"
14509: face13 = FaceAt(model, 0.0, 0.0, 0.01, 0, 0, 1)
14510: stepName = "doc.RefPlanes.AddParallelByDistance"
14511: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
14512: stepName = "doc.ProfileSets.Add"
14513: ps15 = doc.ProfileSets.Add()
14514: stepName = "ps15.Profiles.Add"
14515: profile16 = ps15.Profiles.Add(plane14)
14516: stepName = "profile16.Holes2d.Add"
14517: point17 = profile16.Holes2d.Add(Coordinate(profile16, 0.0, 0.0, 0.01, 0), Coordinate(profile16, 0.0, 0.0, 0.01, 1))
14518: stepName = "profile16.End"
14519: validation18 = profile16.[End](1)
14520: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
14521: stepName = "profile16.Visible"
14522: profile16.Visible = False
14523: stepName = "doc.HoleDataCollection.Add"
14524: holedata19 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.005, 0.0, 0.0, 0.0, 0.0, 0)
14525: stepName = "helpers.BodyVolume"
14526: volume21 = BodyVolume(doc)
14527: stepName = "model.Holes.AddFinite"
14528: hole20 = model.Holes.AddFinite(profile16, 1, 0.006, holedata19)
14529: stepName = "helpers.CheckFeature"
14530: CheckFeature(doc, hole20, volume21, "change", "model.Holes.AddFinite", False)
            Case "F04d"
14532: stepName = "helpers.BasePlane"
14533: plane1 = BasePlane(doc, "XY")
14534: stepName = "doc.ProfileSets.Add"
14535: ps2 = doc.ProfileSets.Add()
14536: stepName = "ps2.Profiles.Add"
14537: profile3 = ps2.Profiles.Add(plane1)
14538: stepName = "profile3.Lines2d.AddBy2Points"
14539: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
14540: stepName = "profile3.Lines2d.AddBy2Points"
14541: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
14542: stepName = "profile3.Lines2d.AddBy2Points"
14543: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
14544: stepName = "profile3.Lines2d.AddBy2Points"
14545: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
14546: stepName = "profile3.Relations2d.AddKeypoint"
14547: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
14548: stepName = "profile3.Relations2d.AddKeypoint"
14549: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
14550: stepName = "profile3.Relations2d.AddKeypoint"
14551: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
14552: stepName = "profile3.Relations2d.AddKeypoint"
14553: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
14554: stepName = "profile3.Relations2d.AddFix"
14555: profile3.Relations2d.AddFix(line4)
14556: stepName = "profile3.Relations2d.AddFix"
14557: profile3.Relations2d.AddFix(line6)
14558: stepName = "profile3.Dimensions.Constraint"
14559: profile3.Dimensions.Constraint = False
14560: stepName = "profile3.Dimensions.AddLength"
14561: dimension8 = profile3.Dimensions.AddLength(line4)
14562: stepName = "profile3.Dimensions.AddLength"
14563: dimension9 = profile3.Dimensions.AddLength(line5)
14564: stepName = "profile3.End"
14565: validation10 = profile3.[End](12)
14566: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
14567: stepName = "profile3.Visible"
14568: profile3.Visible = False
14569: stepName = "helpers.BodyVolume"
14570: volume11 = BodyVolume(doc)
14571: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
14572: array312 = TypedArray("Profile", New Object() {profile3})
14573: model = doc.Models.AddFiniteExtrudedProtrusion(1, array312, PlaneSide(plane1, 2, 2), 0.01)
14574: stepName = "helpers.CheckFeature"
14575: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
14576: stepName = "model.ExtrudedProtrusions.Item"
14577: feature12 = model.ExtrudedProtrusions.Item(1)
14578: stepName = "helpers.FaceAt"
14579: face13 = FaceAt(model, 0.0, 0.0, 0.01, 0, 0, 1)
14580: stepName = "doc.RefPlanes.AddParallelByDistance"
14581: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
14582: stepName = "doc.ProfileSets.Add"
14583: ps15 = doc.ProfileSets.Add()
14584: stepName = "ps15.Profiles.Add"
14585: profile16 = ps15.Profiles.Add(plane14)
14586: stepName = "profile16.Holes2d.Add"
14587: point17 = profile16.Holes2d.Add(Coordinate(profile16, 0.0, 0.0, 0.01, 0), Coordinate(profile16, 0.0, 0.0, 0.01, 1))
14588: stepName = "profile16.End"
14589: validation18 = profile16.[End](1)
14590: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
14591: stepName = "profile16.Visible"
14592: profile16.Visible = False
14593: stepName = "doc.HoleDataCollection.Add"
14594: holedata19 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.005, 0.0, 0.0, 0.0, 0.0, 0)
14595: stepName = "helpers.FaceAt"
14596: face21 = FaceAt(model, 0.0, 0.0, 0.01, 0, 0, 1)
14597: stepName = "helpers.FaceAt"
14598: face22 = FaceAt(model, 0.0, 0.0, 0.0, 0, 0, -1)
14599: stepName = "helpers.BodyVolume"
14600: volume23 = BodyVolume(doc)
14601: stepName = "model.Holes.AddFromTo"
14602: hole20 = model.Holes.AddFromTo(profile16, face21, face22, holedata19)
14603: stepName = "helpers.CheckFeature"
14604: CheckFeature(doc, hole20, volume23, "change", "model.Holes.AddFromTo", False)
            Case "F04e"
14606: stepName = "helpers.BasePlane"
14607: plane1 = BasePlane(doc, "XY")
14608: stepName = "doc.ProfileSets.Add"
14609: ps2 = doc.ProfileSets.Add()
14610: stepName = "ps2.Profiles.Add"
14611: profile3 = ps2.Profiles.Add(plane1)
14612: stepName = "profile3.Lines2d.AddBy2Points"
14613: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
14614: stepName = "profile3.Lines2d.AddBy2Points"
14615: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
14616: stepName = "profile3.Lines2d.AddBy2Points"
14617: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
14618: stepName = "profile3.Lines2d.AddBy2Points"
14619: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
14620: stepName = "profile3.Relations2d.AddKeypoint"
14621: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
14622: stepName = "profile3.Relations2d.AddKeypoint"
14623: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
14624: stepName = "profile3.Relations2d.AddKeypoint"
14625: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
14626: stepName = "profile3.Relations2d.AddKeypoint"
14627: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
14628: stepName = "profile3.Relations2d.AddFix"
14629: profile3.Relations2d.AddFix(line4)
14630: stepName = "profile3.Relations2d.AddFix"
14631: profile3.Relations2d.AddFix(line6)
14632: stepName = "profile3.Dimensions.Constraint"
14633: profile3.Dimensions.Constraint = False
14634: stepName = "profile3.Dimensions.AddLength"
14635: dimension8 = profile3.Dimensions.AddLength(line4)
14636: stepName = "profile3.Dimensions.AddLength"
14637: dimension9 = profile3.Dimensions.AddLength(line5)
14638: stepName = "profile3.End"
14639: validation10 = profile3.[End](12)
14640: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
14641: stepName = "profile3.Visible"
14642: profile3.Visible = False
14643: stepName = "helpers.BodyVolume"
14644: volume11 = BodyVolume(doc)
14645: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
14646: array313 = TypedArray("Profile", New Object() {profile3})
14647: model = doc.Models.AddFiniteExtrudedProtrusion(1, array313, PlaneSide(plane1, 2, 2), 0.01)
14648: stepName = "helpers.CheckFeature"
14649: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
14650: stepName = "model.ExtrudedProtrusions.Item"
14651: feature12 = model.ExtrudedProtrusions.Item(1)
14652: stepName = "helpers.FaceAt"
14653: face13 = FaceAt(model, 0.0, 0.0, 0.01, 0, 0, 1)
14654: stepName = "doc.RefPlanes.AddParallelByDistance"
14655: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
14656: stepName = "doc.ProfileSets.Add"
14657: ps15 = doc.ProfileSets.Add()
14658: stepName = "ps15.Profiles.Add"
14659: profile16 = ps15.Profiles.Add(plane14)
14660: stepName = "profile16.Holes2d.Add"
14661: point17 = profile16.Holes2d.Add(Coordinate(profile16, 0.0, 0.0, 0.01, 0), Coordinate(profile16, 0.0, 0.0, 0.01, 1))
14662: stepName = "profile16.End"
14663: validation18 = profile16.[End](1)
14664: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
14665: stepName = "profile16.Visible"
14666: profile16.Visible = False
14667: stepName = "doc.HoleDataCollection.Add"
14668: holedata19 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.005, 0.0, 0.0, 0.0, 0.0, 118)
14669: stepName = "helpers.BodyVolume"
14670: volume21 = BodyVolume(doc)
14671: stepName = "model.Holes.AddFinite"
14672: hole20 = model.Holes.AddFinite(profile16, 1, 0.006, holedata19)
14673: stepName = "helpers.CheckFeature"
14674: CheckFeature(doc, hole20, volume21, "change", "model.Holes.AddFinite", False)
            Case "F10a"
14676: stepName = "helpers.ComponentFile"
14677: filename1 = ComponentFile(doc, "F10a-block")
14678: stepName = "doc.Occurrences.AddByFilename"
14679: occurrence2 = doc.Occurrences.AddByFilename(filename1)
14680: stepName = "helpers.ClearInitialRelations"
14681: ClearInitialRelations(occurrence2)
14682: stepName = "occurrence2.PutTransform"
14683: occurrence2.PutTransform(0, 0, 0, 0, 0, 0)
14684: stepName = "doc.Relations3d.AddGround"
14685: ground3 = doc.Relations3d.AddGround(occurrence2)
14686: stepName = "helpers.ComponentFile"
14687: filename4 = ComponentFile(doc, "F10a-pin")
14688: stepName = "doc.Occurrences.AddByFilename"
14689: occurrence5 = doc.Occurrences.AddByFilename(filename4)
14690: stepName = "helpers.ClearInitialRelations"
14691: ClearInitialRelations(occurrence5)
14692: stepName = "occurrence5.PutTransform"
14693: occurrence5.PutTransform(0, 0, 0, 0, 0, 0)
14694: stepName = "helpers.FusionJoint"
14695: FusionJoint(doc, occurrence2, occurrence5, "rigid", 0.0)
14696: stepName = "helpers.CheckAssembly"
14697: CheckAssembly(doc, 2, 4, 3)
            Case "F10b"
14699: stepName = "helpers.ComponentFile"
14700: filename1 = ComponentFile(doc, "F10b-block")
14701: stepName = "doc.Occurrences.AddByFilename"
14702: occurrence2 = doc.Occurrences.AddByFilename(filename1)
14703: stepName = "helpers.ClearInitialRelations"
14704: ClearInitialRelations(occurrence2)
14705: stepName = "occurrence2.PutTransform"
14706: occurrence2.PutTransform(0, 0, 0, 0, 0, 0)
14707: stepName = "doc.Relations3d.AddGround"
14708: ground3 = doc.Relations3d.AddGround(occurrence2)
14709: stepName = "helpers.ComponentFile"
14710: filename4 = ComponentFile(doc, "F10b-pin")
14711: stepName = "doc.Occurrences.AddByFilename"
14712: occurrence5 = doc.Occurrences.AddByFilename(filename4)
14713: stepName = "helpers.ClearInitialRelations"
14714: ClearInitialRelations(occurrence5)
14715: stepName = "occurrence5.PutTransform"
14716: occurrence5.PutTransform(0, 0, 0, 0, 0, 0)
14717: stepName = "helpers.FusionJoint"
14718: FusionJoint(doc, occurrence2, occurrence5, "revolute", 0.0)
14719: stepName = "helpers.CheckAssembly"
14720: CheckAssembly(doc, 2, 3, 2)
            Case "F10c"
14722: stepName = "helpers.ComponentFile"
14723: filename1 = ComponentFile(doc, "F10c-block")
14724: stepName = "doc.Occurrences.AddByFilename"
14725: occurrence2 = doc.Occurrences.AddByFilename(filename1)
14726: stepName = "helpers.ClearInitialRelations"
14727: ClearInitialRelations(occurrence2)
14728: stepName = "occurrence2.PutTransform"
14729: occurrence2.PutTransform(0, 0, 0, 0, 0, 0)
14730: stepName = "doc.Relations3d.AddGround"
14731: ground3 = doc.Relations3d.AddGround(occurrence2)
14732: stepName = "helpers.ComponentFile"
14733: filename4 = ComponentFile(doc, "F10c-pin")
14734: stepName = "doc.Occurrences.AddByFilename"
14735: occurrence5 = doc.Occurrences.AddByFilename(filename4)
14736: stepName = "helpers.ClearInitialRelations"
14737: ClearInitialRelations(occurrence5)
14738: stepName = "occurrence5.PutTransform"
14739: occurrence5.PutTransform(0, 0, 0, 0, 0, 0)
14740: stepName = "helpers.FusionJoint"
14741: FusionJoint(doc, occurrence2, occurrence5, "slider", 0.0)
14742: stepName = "helpers.CheckAssembly"
14743: CheckAssembly(doc, 2, 3, 2)
            Case "F10d"
14745: stepName = "helpers.ComponentFile"
14746: filename1 = ComponentFile(doc, "F10d-block")
14747: stepName = "doc.Occurrences.AddByFilename"
14748: occurrence2 = doc.Occurrences.AddByFilename(filename1)
14749: stepName = "helpers.ClearInitialRelations"
14750: ClearInitialRelations(occurrence2)
14751: stepName = "occurrence2.PutTransform"
14752: occurrence2.PutTransform(0, 0, 0, 0, 0, 0)
14753: stepName = "doc.Relations3d.AddGround"
14754: ground3 = doc.Relations3d.AddGround(occurrence2)
14755: stepName = "helpers.ComponentFile"
14756: filename4 = ComponentFile(doc, "F10d-pin")
14757: stepName = "doc.Occurrences.AddByFilename"
14758: occurrence5 = doc.Occurrences.AddByFilename(filename4)
14759: stepName = "helpers.ClearInitialRelations"
14760: ClearInitialRelations(occurrence5)
14761: stepName = "occurrence5.PutTransform"
14762: occurrence5.PutTransform(0, 0, 0, 0, 0, 0)
14763: stepName = "helpers.FusionJoint"
14764: FusionJoint(doc, occurrence2, occurrence5, "rigid", 0.0)
14765: stepName = "ground3.Delete"
14766: ground3.Delete()
14767: stepName = "helpers.CheckAssembly"
14768: CheckAssembly(doc, 2, 3, 3)
            Case "F10e"
14770: stepName = "helpers.ComponentFile"
14771: filename1 = ComponentFile(doc, "F10e-block")
14772: stepName = "doc.Occurrences.AddByFilename"
14773: occurrence2 = doc.Occurrences.AddByFilename(filename1)
14774: stepName = "helpers.ClearInitialRelations"
14775: ClearInitialRelations(occurrence2)
14776: stepName = "occurrence2.PutTransform"
14777: occurrence2.PutTransform(0, 0, 0, 0, 0, 0)
14778: stepName = "doc.Relations3d.AddGround"
14779: ground3 = doc.Relations3d.AddGround(occurrence2)
14780: stepName = "helpers.ComponentFile"
14781: filename4 = ComponentFile(doc, "F10e-pin")
14782: stepName = "doc.Occurrences.AddByFilename"
14783: occurrence5 = doc.Occurrences.AddByFilename(filename4)
14784: stepName = "helpers.ClearInitialRelations"
14785: ClearInitialRelations(occurrence5)
14786: stepName = "occurrence5.PutTransform"
14787: occurrence5.PutTransform(0, 0, 0, 0, 0, 0)
14788: stepName = "helpers.FusionJoint"
14789: FusionJoint(doc, occurrence2, occurrence5, "rigid", 0.0)
14790: stepName = "occurrence5.Visible"
14791: occurrence5.Visible = False
14792: stepName = "helpers.CheckAssembly"
14793: CheckAssembly(doc, 2, 4, 3)
            Case "F10f"
14795: stepName = "helpers.ComponentFile"
14796: filename1 = ComponentFile(doc, "F10f-block")
14797: stepName = "doc.Occurrences.AddByFilename"
14798: occurrence2 = doc.Occurrences.AddByFilename(filename1)
14799: stepName = "helpers.ClearInitialRelations"
14800: ClearInitialRelations(occurrence2)
14801: stepName = "occurrence2.PutTransform"
14802: occurrence2.PutTransform(0, 0, 0, 0, 0, 0)
14803: stepName = "doc.Relations3d.AddGround"
14804: ground3 = doc.Relations3d.AddGround(occurrence2)
14805: stepName = "helpers.ComponentFile"
14806: filename4 = ComponentFile(doc, "F10f-pin")
14807: stepName = "doc.Occurrences.AddByFilename"
14808: occurrence5 = doc.Occurrences.AddByFilename(filename4)
14809: stepName = "helpers.ClearInitialRelations"
14810: ClearInitialRelations(occurrence5)
14811: stepName = "occurrence5.PutTransform"
14812: occurrence5.PutTransform(0, 0, 0, 0, 0, 0)
14813: stepName = "helpers.FusionJoint"
14814: FusionJoint(doc, occurrence2, occurrence5, "slider", 0.0)
14815: stepName = "helpers.DriveJoint"
14816: DriveJoint(occurrence5, "slider", 0.005, 0)
14817: stepName = "helpers.CheckAssembly"
14818: CheckAssembly(doc, 2, 3, 2)
            Case "F10g"
14820: stepName = "helpers.ComponentFile"
14821: filename1 = ComponentFile(doc, "F10g-block")
14822: stepName = "doc.Occurrences.AddByFilename"
14823: occurrence2 = doc.Occurrences.AddByFilename(filename1)
14824: stepName = "helpers.ClearInitialRelations"
14825: ClearInitialRelations(occurrence2)
14826: stepName = "occurrence2.PutTransform"
14827: occurrence2.PutTransform(0, 0, 0, 0, 0, 0)
14828: stepName = "doc.Relations3d.AddGround"
14829: ground3 = doc.Relations3d.AddGround(occurrence2)
14830: stepName = "helpers.ComponentFile"
14831: filename4 = ComponentFile(doc, "F10g-pin")
14832: stepName = "doc.Occurrences.AddByFilename"
14833: occurrence5 = doc.Occurrences.AddByFilename(filename4)
14834: stepName = "helpers.ClearInitialRelations"
14835: ClearInitialRelations(occurrence5)
14836: stepName = "occurrence5.PutTransform"
14837: occurrence5.PutTransform(0, 0, 0, 0, 0, 0)
14838: stepName = "helpers.FusionJoint"
14839: FusionJoint(doc, occurrence2, occurrence5, "revolute", 0.0)
14840: stepName = "helpers.DriveJoint"
14841: DriveJoint(occurrence5, "revolute", 0.0, 90)
14842: stepName = "helpers.CheckAssembly"
14843: CheckAssembly(doc, 2, 3, 2)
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
14857: stepName = "helpers.BasePlane"
14858: plane1 = BasePlane(doc, "XZ")
14859: stepName = "doc.ProfileSets.Add"
14860: ps2 = doc.ProfileSets.Add()
14861: stepName = "ps2.Profiles.Add"
14862: profile3 = ps2.Profiles.Add(plane1)
14863: stepName = "profile3.Lines2d.AddBy2Points"
14864: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.04, 0.0, 0.0, 0), Coordinate(profile3, 0.04, 0.0, 0.0, 1))
14865: stepName = "profile3.Dimensions.Constraint"
14866: profile3.Dimensions.Constraint = False
14867: stepName = "profile3.Dimensions.AddLength"
14868: dimension5 = profile3.Dimensions.AddLength(line4)
14869: stepName = "profile3.Lines2d.AddBy2Points"
14870: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.04, 0.0, 0.0, 0), Coordinate(profile3, 0.04, 0.0, 0.0, 1), Coordinate(profile3, 0.04, 0.0, 0.005, 0), Coordinate(profile3, 0.04, 0.0, 0.005, 1))
14871: stepName = "profile3.Dimensions.Constraint"
14872: profile3.Dimensions.Constraint = False
14873: stepName = "profile3.Dimensions.AddLength"
14874: dimension7 = profile3.Dimensions.AddLength(line6)
14875: stepName = "profile3.Lines2d.AddBy2Points"
14876: line8 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.04, 0.0, 0.005, 0), Coordinate(profile3, 0.04, 0.0, 0.005, 1), Coordinate(profile3, 0.005, 0.0, 0.005, 0), Coordinate(profile3, 0.005, 0.0, 0.005, 1))
14877: stepName = "profile3.Dimensions.Constraint"
14878: profile3.Dimensions.Constraint = False
14879: stepName = "profile3.Dimensions.AddLength"
14880: dimension9 = profile3.Dimensions.AddLength(line8)
14881: stepName = "profile3.Lines2d.AddBy2Points"
14882: line10 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.005, 0.0, 0.005, 0), Coordinate(profile3, 0.005, 0.0, 0.005, 1), Coordinate(profile3, 0.005, 0.0, 0.03, 0), Coordinate(profile3, 0.005, 0.0, 0.03, 1))
14883: stepName = "profile3.Dimensions.Constraint"
14884: profile3.Dimensions.Constraint = False
14885: stepName = "profile3.Dimensions.AddLength"
14886: dimension11 = profile3.Dimensions.AddLength(line10)
14887: stepName = "profile3.Lines2d.AddBy2Points"
14888: line12 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.005, 0.0, 0.03, 0), Coordinate(profile3, 0.005, 0.0, 0.03, 1), Coordinate(profile3, 0.0, 0.0, 0.03, 0), Coordinate(profile3, 0.0, 0.0, 0.03, 1))
14889: stepName = "profile3.Dimensions.Constraint"
14890: profile3.Dimensions.Constraint = False
14891: stepName = "profile3.Dimensions.AddLength"
14892: dimension13 = profile3.Dimensions.AddLength(line12)
14893: stepName = "profile3.Lines2d.AddBy2Points"
14894: line14 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.03, 0), Coordinate(profile3, 0.0, 0.0, 0.03, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
14895: stepName = "profile3.Dimensions.Constraint"
14896: profile3.Dimensions.Constraint = False
14897: stepName = "profile3.Dimensions.AddLength"
14898: dimension15 = profile3.Dimensions.AddLength(line14)
14899: stepName = "profile3.Relations2d.AddKeypoint"
14900: profile3.Relations2d.AddKeypoint(line4, 1, line6, 0)
14901: stepName = "profile3.Relations2d.AddKeypoint"
14902: profile3.Relations2d.AddKeypoint(line6, 1, line8, 0)
14903: stepName = "profile3.Relations2d.AddKeypoint"
14904: profile3.Relations2d.AddKeypoint(line8, 1, line10, 0)
14905: stepName = "profile3.Relations2d.AddKeypoint"
14906: profile3.Relations2d.AddKeypoint(line10, 1, line12, 0)
14907: stepName = "profile3.Relations2d.AddKeypoint"
14908: profile3.Relations2d.AddKeypoint(line12, 1, line14, 0)
14909: stepName = "profile3.Relations2d.AddFix"
14910: profile3.Relations2d.AddFix(line4)
14911: stepName = "profile3.End"
14912: validation16 = profile3.[End](12)
14913: If CInt(validation16) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation16))
14914: stepName = "profile3.Visible"
14915: profile3.Visible = False
14916: stepName = "helpers.BodyVolume"
14917: volume17 = BodyVolume(doc)
14918: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
14919: array314 = TypedArray("Profile", New Object() {profile3})
14920: model = doc.Models.AddFiniteExtrudedProtrusion(1, array314, PlaneSide(plane1, 1, 2), 0.03)
14921: stepName = "helpers.CheckFeature"
14922: CheckFeature(doc, model, volume17, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
14923: stepName = "model.ExtrudedProtrusions.Item"
14924: feature18 = model.ExtrudedProtrusions.Item(1)
14925: stepName = "helpers.FaceAt"
14926: face19 = FaceAt(model, 0.025, 0.015, 0.005, 0, 0, 1)
14927: stepName = "doc.RefPlanes.AddParallelByDistance"
14928: plane20 = doc.RefPlanes.AddParallelByDistance(face19, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
14929: stepName = "doc.ProfileSets.Add"
14930: ps21 = doc.ProfileSets.Add()
14931: stepName = "ps21.Profiles.Add"
14932: profile22 = ps21.Profiles.Add(plane20)
14933: stepName = "profile22.Holes2d.Add"
14934: point23 = profile22.Holes2d.Add(Coordinate(profile22, 0.025, 0.015, 0.005, 0), Coordinate(profile22, 0.025, 0.015, 0.005, 1))
14935: stepName = "profile22.End"
14936: validation24 = profile22.[End](1)
14937: If CInt(validation24) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation24))
14938: stepName = "profile22.Visible"
14939: profile22.Visible = False
14940: stepName = "doc.HoleDataCollection.Add"
14941: holedata25 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.006, 0.0, 0.0, 0.0, 0.0, 0)
14942: stepName = "helpers.BodyVolume"
14943: volume27 = BodyVolume(doc)
14944: stepName = "model.Holes.AddThroughAll"
14945: hole26 = model.Holes.AddThroughAll(profile22, 1, holedata25)
14946: stepName = "helpers.CheckFeature"
14947: CheckFeature(doc, hole26, volume27, "change", "model.Holes.AddThroughAll", False)
            Case "D05a"
            Case "D06a"
14950: stepName = "helpers.BasePlane"
14951: plane1 = BasePlane(doc, "XY")
14952: stepName = "doc.ProfileSets.Add"
14953: ps2 = doc.ProfileSets.Add()
14954: stepName = "ps2.Profiles.Add"
14955: profile3 = ps2.Profiles.Add(plane1)
14956: stepName = "profile3.Lines2d.AddBy2Points"
14957: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.06, 0.0, 0.0, 0), Coordinate(profile3, 0.06, 0.0, 0.0, 1))
14958: stepName = "profile3.Dimensions.Constraint"
14959: profile3.Dimensions.Constraint = False
14960: stepName = "profile3.Dimensions.AddLength"
14961: dimension5 = profile3.Dimensions.AddLength(line4)
14962: stepName = "profile3.Lines2d.AddBy2Points"
14963: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.06, 0.0, 0.0, 0), Coordinate(profile3, 0.06, 0.0, 0.0, 1), Coordinate(profile3, 0.06, 0.02, 0.0, 0), Coordinate(profile3, 0.06, 0.02, 0.0, 1))
14964: stepName = "profile3.Dimensions.Constraint"
14965: profile3.Dimensions.Constraint = False
14966: stepName = "profile3.Dimensions.AddLength"
14967: dimension7 = profile3.Dimensions.AddLength(line6)
14968: stepName = "profile3.Lines2d.AddBy2Points"
14969: line8 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.06, 0.02, 0.0, 0), Coordinate(profile3, 0.06, 0.02, 0.0, 1), Coordinate(profile3, 0.04, 0.04, 0.0, 0), Coordinate(profile3, 0.04, 0.04, 0.0, 1))
14970: stepName = "profile3.Dimensions.Constraint"
14971: profile3.Dimensions.Constraint = False
14972: stepName = "profile3.Dimensions.AddLength"
14973: dimension9 = profile3.Dimensions.AddLength(line8)
14974: stepName = "profile3.Lines2d.AddBy2Points"
14975: line10 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.04, 0.04, 0.0, 0), Coordinate(profile3, 0.04, 0.04, 0.0, 1), Coordinate(profile3, 0.0, 0.04, 0.0, 0), Coordinate(profile3, 0.0, 0.04, 0.0, 1))
14976: stepName = "profile3.Dimensions.Constraint"
14977: profile3.Dimensions.Constraint = False
14978: stepName = "profile3.Dimensions.AddLength"
14979: dimension11 = profile3.Dimensions.AddLength(line10)
14980: stepName = "profile3.Lines2d.AddBy2Points"
14981: line12 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.04, 0.0, 0), Coordinate(profile3, 0.0, 0.04, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
14982: stepName = "profile3.Dimensions.Constraint"
14983: profile3.Dimensions.Constraint = False
14984: stepName = "profile3.Dimensions.AddLength"
14985: dimension13 = profile3.Dimensions.AddLength(line12)
14986: stepName = "profile3.Relations2d.AddKeypoint"
14987: profile3.Relations2d.AddKeypoint(line4, 1, line6, 0)
14988: stepName = "profile3.Relations2d.AddKeypoint"
14989: profile3.Relations2d.AddKeypoint(line6, 1, line8, 0)
14990: stepName = "profile3.Relations2d.AddKeypoint"
14991: profile3.Relations2d.AddKeypoint(line8, 1, line10, 0)
14992: stepName = "profile3.Relations2d.AddKeypoint"
14993: profile3.Relations2d.AddKeypoint(line10, 1, line12, 0)
14994: stepName = "profile3.Relations2d.AddFix"
14995: profile3.Relations2d.AddFix(line4)
14996: stepName = "profile3.End"
14997: validation14 = profile3.[End](12)
14998: If CInt(validation14) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation14))
14999: stepName = "profile3.Visible"
15000: profile3.Visible = False
15001: stepName = "helpers.BodyVolume"
15002: volume15 = BodyVolume(doc)
15003: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
15004: array315 = TypedArray("Profile", New Object() {profile3})
15005: model = doc.Models.AddFiniteExtrudedProtrusion(1, array315, PlaneSide(plane1, 2, 2), 0.01)
15006: stepName = "helpers.CheckFeature"
15007: CheckFeature(doc, model, volume15, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
15008: stepName = "model.ExtrudedProtrusions.Item"
15009: feature16 = model.ExtrudedProtrusions.Item(1)
15010: stepName = "helpers.FaceAt"
15011: face17 = FaceAt(model, 0.02, 0.02, 0.01, 0, 0, 1)
15012: stepName = "doc.RefPlanes.AddParallelByDistance"
15013: plane18 = doc.RefPlanes.AddParallelByDistance(face17, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
15014: stepName = "doc.ProfileSets.Add"
15015: ps19 = doc.ProfileSets.Add()
15016: stepName = "ps19.Profiles.Add"
15017: profile20 = ps19.Profiles.Add(plane18)
15018: stepName = "profile20.Holes2d.Add"
15019: point21 = profile20.Holes2d.Add(Coordinate(profile20, 0.02, 0.02, 0.01, 0), Coordinate(profile20, 0.02, 0.02, 0.01, 1))
15020: stepName = "profile20.End"
15021: validation22 = profile20.[End](1)
15022: If CInt(validation22) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation22))
15023: stepName = "profile20.Visible"
15024: profile20.Visible = False
15025: stepName = "doc.HoleDataCollection.Add"
15026: holedata23 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.01, 0.0, 0.0, 0.0, 0.0, 0)
15027: stepName = "helpers.BodyVolume"
15028: volume25 = BodyVolume(doc)
15029: stepName = "model.Holes.AddThroughAll"
15030: hole24 = model.Holes.AddThroughAll(profile20, 1, holedata23)
15031: stepName = "helpers.CheckFeature"
15032: CheckFeature(doc, hole24, volume25, "change", "model.Holes.AddThroughAll", False)
            Case "D08a"
            Case "D08b"
            Case "D09a"
            Case "D09b"
            Case "D11a"
            Case "A12a/A12-sub"
15039: stepName = "helpers.Dependency"
15040: filename1 = Dependency("P01a")
15041: stepName = "doc.Occurrences.AddByFilename"
15042: occurrence2 = doc.Occurrences.AddByFilename(filename1)
15043: stepName = "helpers.ClearInitialRelations"
15044: ClearInitialRelations(occurrence2)
15045: stepName = "occurrence2.PutTransform"
15046: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
15047: stepName = "doc.Relations3d.AddGround"
15048: ground3 = doc.Relations3d.AddGround(occurrence2)
15049: stepName = "helpers.Dependency"
15050: filename4 = Dependency("P16a")
15051: stepName = "doc.Occurrences.AddByFilename"
15052: occurrence5 = doc.Occurrences.AddByFilename(filename4)
15053: stepName = "helpers.ClearInitialRelations"
15054: ClearInitialRelations(occurrence5)
15055: stepName = "occurrence5.PutTransform"
15056: occurrence5.PutTransform(0.0, 0.0, 0.01, 0, 0, 0)
15057: stepName = "doc.Relations3d.AddGround"
15058: ground6 = doc.Relations3d.AddGround(occurrence5)
15059: stepName = "helpers.CheckAssembly"
15060: CheckAssembly(doc, 2, 2, 0)
            Case "A12b/A12-sub"
15062: stepName = "helpers.Dependency"
15063: filename1 = Dependency("P01a")
15064: stepName = "doc.Occurrences.AddByFilename"
15065: occurrence2 = doc.Occurrences.AddByFilename(filename1)
15066: stepName = "helpers.ClearInitialRelations"
15067: ClearInitialRelations(occurrence2)
15068: stepName = "occurrence2.PutTransform"
15069: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
15070: stepName = "doc.Relations3d.AddGround"
15071: ground3 = doc.Relations3d.AddGround(occurrence2)
15072: stepName = "helpers.Dependency"
15073: filename4 = Dependency("P16a")
15074: stepName = "doc.Occurrences.AddByFilename"
15075: occurrence5 = doc.Occurrences.AddByFilename(filename4)
15076: stepName = "helpers.ClearInitialRelations"
15077: ClearInitialRelations(occurrence5)
15078: stepName = "occurrence5.PutTransform"
15079: occurrence5.PutTransform(0.0, 0.0, 0.01, 0, 0, 0)
15080: stepName = "doc.Relations3d.AddGround"
15081: ground6 = doc.Relations3d.AddGround(occurrence5)
15082: stepName = "helpers.CheckAssembly"
15083: CheckAssembly(doc, 2, 2, 0)
            Case "A12c/A12-sub"
15085: stepName = "helpers.Dependency"
15086: filename1 = Dependency("P01a")
15087: stepName = "doc.Occurrences.AddByFilename"
15088: occurrence2 = doc.Occurrences.AddByFilename(filename1)
15089: stepName = "helpers.ClearInitialRelations"
15090: ClearInitialRelations(occurrence2)
15091: stepName = "occurrence2.PutTransform"
15092: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
15093: stepName = "doc.Relations3d.AddGround"
15094: ground3 = doc.Relations3d.AddGround(occurrence2)
15095: stepName = "helpers.Dependency"
15096: filename4 = Dependency("P16a")
15097: stepName = "doc.Occurrences.AddByFilename"
15098: occurrence5 = doc.Occurrences.AddByFilename(filename4)
15099: stepName = "helpers.ClearInitialRelations"
15100: ClearInitialRelations(occurrence5)
15101: stepName = "occurrence5.PutTransform"
15102: occurrence5.PutTransform(0.0, 0.0, 0.01, 0, 0, 0)
15103: stepName = "doc.Relations3d.AddGround"
15104: ground6 = doc.Relations3d.AddGround(occurrence5)
15105: stepName = "helpers.CheckAssembly"
15106: CheckAssembly(doc, 2, 2, 0)
            Case "A13a/A13-pair"
15108: stepName = "helpers.Dependency"
15109: filename1 = Dependency("P01a")
15110: stepName = "doc.Occurrences.AddByFilename"
15111: occurrence2 = doc.Occurrences.AddByFilename(filename1)
15112: stepName = "helpers.ClearInitialRelations"
15113: ClearInitialRelations(occurrence2)
15114: stepName = "occurrence2.PutTransform"
15115: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
15116: stepName = "doc.Relations3d.AddGround"
15117: ground3 = doc.Relations3d.AddGround(occurrence2)
15118: stepName = "helpers.Dependency"
15119: filename4 = Dependency("P16a")
15120: stepName = "doc.Occurrences.AddByFilename"
15121: occurrence5 = doc.Occurrences.AddByFilename(filename4)
15122: stepName = "helpers.ClearInitialRelations"
15123: ClearInitialRelations(occurrence5)
15124: stepName = "occurrence5.PutTransform"
15125: occurrence5.PutTransform(0.0, 0.0, 0.01, 0, 0, 0)
15126: stepName = "doc.Relations3d.AddGround"
15127: ground6 = doc.Relations3d.AddGround(occurrence5)
15128: stepName = "helpers.CheckAssembly"
15129: CheckAssembly(doc, 2, 2, 0)
            Case "A13a/A13-mid"
15131: stepName = "helpers.Dependency"
15132: filename1 = Dependency("P02a")
15133: stepName = "doc.Occurrences.AddByFilename"
15134: occurrence2 = doc.Occurrences.AddByFilename(filename1)
15135: stepName = "helpers.ClearInitialRelations"
15136: ClearInitialRelations(occurrence2)
15137: stepName = "occurrence2.PutTransform"
15138: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
15139: stepName = "doc.Relations3d.AddGround"
15140: ground3 = doc.Relations3d.AddGround(occurrence2)
15141: stepName = "helpers.SubAssemblyFile"
15142: filename4 = SubAssemblyFile(doc, "A13a/A13-pair", "A13-pair")
15143: stepName = "doc.Occurrences.AddByFilename"
15144: occurrence5 = doc.Occurrences.AddByFilename(filename4)
15145: stepName = "helpers.ClearInitialRelations"
15146: ClearInitialRelations(occurrence5)
15147: stepName = "occurrence5.PutTransform"
15148: occurrence5.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
15149: stepName = "doc.Relations3d.AddGround"
15150: ground6 = doc.Relations3d.AddGround(occurrence5)
15151: stepName = "helpers.CheckAssembly"
15152: CheckAssembly(doc, 2, 2, 0)
            Case "A13b/A13-pair"
15154: stepName = "helpers.Dependency"
15155: filename1 = Dependency("P01a")
15156: stepName = "doc.Occurrences.AddByFilename"
15157: occurrence2 = doc.Occurrences.AddByFilename(filename1)
15158: stepName = "helpers.ClearInitialRelations"
15159: ClearInitialRelations(occurrence2)
15160: stepName = "occurrence2.PutTransform"
15161: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
15162: stepName = "doc.Relations3d.AddGround"
15163: ground3 = doc.Relations3d.AddGround(occurrence2)
15164: stepName = "helpers.Dependency"
15165: filename4 = Dependency("P16a")
15166: stepName = "doc.Occurrences.AddByFilename"
15167: occurrence5 = doc.Occurrences.AddByFilename(filename4)
15168: stepName = "helpers.ClearInitialRelations"
15169: ClearInitialRelations(occurrence5)
15170: stepName = "occurrence5.PutTransform"
15171: occurrence5.PutTransform(0.0, 0.0, 0.01, 0, 0, 0)
15172: stepName = "doc.Relations3d.AddGround"
15173: ground6 = doc.Relations3d.AddGround(occurrence5)
15174: stepName = "helpers.CheckAssembly"
15175: CheckAssembly(doc, 2, 2, 0)
            Case "A13b/A13-mid"
15177: stepName = "helpers.Dependency"
15178: filename1 = Dependency("P02a")
15179: stepName = "doc.Occurrences.AddByFilename"
15180: occurrence2 = doc.Occurrences.AddByFilename(filename1)
15181: stepName = "helpers.ClearInitialRelations"
15182: ClearInitialRelations(occurrence2)
15183: stepName = "occurrence2.PutTransform"
15184: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
15185: stepName = "doc.Relations3d.AddGround"
15186: ground3 = doc.Relations3d.AddGround(occurrence2)
15187: stepName = "helpers.SubAssemblyFile"
15188: filename4 = SubAssemblyFile(doc, "A13b/A13-pair", "A13-pair")
15189: stepName = "doc.Occurrences.AddByFilename"
15190: occurrence5 = doc.Occurrences.AddByFilename(filename4)
15191: stepName = "helpers.ClearInitialRelations"
15192: ClearInitialRelations(occurrence5)
15193: stepName = "occurrence5.PutTransform"
15194: occurrence5.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
15195: stepName = "doc.Relations3d.AddGround"
15196: ground6 = doc.Relations3d.AddGround(occurrence5)
15197: stepName = "helpers.CheckAssembly"
15198: CheckAssembly(doc, 2, 2, 0)
            Case "A21a/A21-pair"
15200: stepName = "helpers.Dependency"
15201: filename1 = Dependency("P01a")
15202: stepName = "doc.Occurrences.AddByFilename"
15203: occurrence2 = doc.Occurrences.AddByFilename(filename1)
15204: stepName = "helpers.ClearInitialRelations"
15205: ClearInitialRelations(occurrence2)
15206: stepName = "occurrence2.PutTransform"
15207: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
15208: stepName = "doc.Relations3d.AddGround"
15209: ground3 = doc.Relations3d.AddGround(occurrence2)
15210: stepName = "helpers.Dependency"
15211: filename4 = Dependency("P16a")
15212: stepName = "doc.Occurrences.AddByFilename"
15213: occurrence5 = doc.Occurrences.AddByFilename(filename4)
15214: stepName = "helpers.ClearInitialRelations"
15215: ClearInitialRelations(occurrence5)
15216: stepName = "occurrence5.PutTransform"
15217: occurrence5.PutTransform(0.0, 0.0, 0.01, 0, 0, 0)
15218: stepName = "doc.Relations3d.AddGround"
15219: ground6 = doc.Relations3d.AddGround(occurrence5)
15220: stepName = "helpers.CheckAssembly"
15221: CheckAssembly(doc, 2, 2, 0)
            Case "A21b/A21-pair"
15223: stepName = "helpers.Dependency"
15224: filename1 = Dependency("P01a")
15225: stepName = "doc.Occurrences.AddByFilename"
15226: occurrence2 = doc.Occurrences.AddByFilename(filename1)
15227: stepName = "helpers.ClearInitialRelations"
15228: ClearInitialRelations(occurrence2)
15229: stepName = "occurrence2.PutTransform"
15230: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
15231: stepName = "doc.Relations3d.AddGround"
15232: ground3 = doc.Relations3d.AddGround(occurrence2)
15233: stepName = "helpers.Dependency"
15234: filename4 = Dependency("P16a")
15235: stepName = "doc.Occurrences.AddByFilename"
15236: occurrence5 = doc.Occurrences.AddByFilename(filename4)
15237: stepName = "helpers.ClearInitialRelations"
15238: ClearInitialRelations(occurrence5)
15239: stepName = "occurrence5.PutTransform"
15240: occurrence5.PutTransform(0.0, 0.0, 0.01, 0, 0, 0)
15241: stepName = "doc.Relations3d.AddGround"
15242: ground6 = doc.Relations3d.AddGround(occurrence5)
15243: stepName = "helpers.CheckAssembly"
15244: CheckAssembly(doc, 2, 2, 0)
            Case "A21c/A21-pair"
15246: stepName = "helpers.Dependency"
15247: filename1 = Dependency("P01a")
15248: stepName = "doc.Occurrences.AddByFilename"
15249: occurrence2 = doc.Occurrences.AddByFilename(filename1)
15250: stepName = "helpers.ClearInitialRelations"
15251: ClearInitialRelations(occurrence2)
15252: stepName = "occurrence2.PutTransform"
15253: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
15254: stepName = "doc.Relations3d.AddGround"
15255: ground3 = doc.Relations3d.AddGround(occurrence2)
15256: stepName = "helpers.Dependency"
15257: filename4 = Dependency("P16a")
15258: stepName = "doc.Occurrences.AddByFilename"
15259: occurrence5 = doc.Occurrences.AddByFilename(filename4)
15260: stepName = "helpers.ClearInitialRelations"
15261: ClearInitialRelations(occurrence5)
15262: stepName = "occurrence5.PutTransform"
15263: occurrence5.PutTransform(0.0, 0.0, 0.01, 0, 0, 0)
15264: stepName = "doc.Relations3d.AddGround"
15265: ground6 = doc.Relations3d.AddGround(occurrence5)
15266: stepName = "helpers.CheckAssembly"
15267: CheckAssembly(doc, 2, 2, 0)
            Case "A22a/A21-pair"
15269: stepName = "helpers.Dependency"
15270: filename1 = Dependency("P01a")
15271: stepName = "doc.Occurrences.AddByFilename"
15272: occurrence2 = doc.Occurrences.AddByFilename(filename1)
15273: stepName = "helpers.ClearInitialRelations"
15274: ClearInitialRelations(occurrence2)
15275: stepName = "occurrence2.PutTransform"
15276: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
15277: stepName = "doc.Relations3d.AddGround"
15278: ground3 = doc.Relations3d.AddGround(occurrence2)
15279: stepName = "helpers.Dependency"
15280: filename4 = Dependency("P16a")
15281: stepName = "doc.Occurrences.AddByFilename"
15282: occurrence5 = doc.Occurrences.AddByFilename(filename4)
15283: stepName = "helpers.ClearInitialRelations"
15284: ClearInitialRelations(occurrence5)
15285: stepName = "occurrence5.PutTransform"
15286: occurrence5.PutTransform(0.0, 0.0, 0.01, 0, 0, 0)
15287: stepName = "doc.Relations3d.AddGround"
15288: ground6 = doc.Relations3d.AddGround(occurrence5)
15289: stepName = "helpers.CheckAssembly"
15290: CheckAssembly(doc, 2, 2, 0)
            Case "A22b/A21-pair"
15292: stepName = "helpers.Dependency"
15293: filename1 = Dependency("P01a")
15294: stepName = "doc.Occurrences.AddByFilename"
15295: occurrence2 = doc.Occurrences.AddByFilename(filename1)
15296: stepName = "helpers.ClearInitialRelations"
15297: ClearInitialRelations(occurrence2)
15298: stepName = "occurrence2.PutTransform"
15299: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
15300: stepName = "doc.Relations3d.AddGround"
15301: ground3 = doc.Relations3d.AddGround(occurrence2)
15302: stepName = "helpers.Dependency"
15303: filename4 = Dependency("P16a")
15304: stepName = "doc.Occurrences.AddByFilename"
15305: occurrence5 = doc.Occurrences.AddByFilename(filename4)
15306: stepName = "helpers.ClearInitialRelations"
15307: ClearInitialRelations(occurrence5)
15308: stepName = "occurrence5.PutTransform"
15309: occurrence5.PutTransform(0.0, 0.0, 0.01, 0, 0, 0)
15310: stepName = "doc.Relations3d.AddGround"
15311: ground6 = doc.Relations3d.AddGround(occurrence5)
15312: stepName = "helpers.CheckAssembly"
15313: CheckAssembly(doc, 2, 2, 0)
            Case "A24a/A24-pair"
15315: stepName = "helpers.Dependency"
15316: filename1 = Dependency("P01a")
15317: stepName = "doc.Occurrences.AddByFilename"
15318: occurrence2 = doc.Occurrences.AddByFilename(filename1)
15319: stepName = "helpers.ClearInitialRelations"
15320: ClearInitialRelations(occurrence2)
15321: stepName = "occurrence2.PutTransform"
15322: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
15323: stepName = "doc.Relations3d.AddGround"
15324: ground3 = doc.Relations3d.AddGround(occurrence2)
15325: stepName = "helpers.Dependency"
15326: filename4 = Dependency("P16a")
15327: stepName = "doc.Occurrences.AddByFilename"
15328: occurrence5 = doc.Occurrences.AddByFilename(filename4)
15329: stepName = "helpers.ClearInitialRelations"
15330: ClearInitialRelations(occurrence5)
15331: stepName = "occurrence5.PutTransform"
15332: occurrence5.PutTransform(0.0, 0.0, 0.01, 0, 0, 0)
15333: stepName = "occurrence5.OccurrenceDocument.Models.Item"
15334: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
15335: stepName = "helpers.FaceAt"
15336: face7 = FaceAt(componentmodel6, 0.0, 0.0, 0.0, 0, 0, -1)
15337: stepName = "doc.CreateReference"
15338: reference8 = doc.CreateReference(occurrence5, face7)
15339: stepName = "occurrence2.OccurrenceDocument.Models.Item"
15340: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
15341: stepName = "helpers.FaceAt"
15342: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.01, 0, 0, 1)
15343: stepName = "doc.CreateReference"
15344: reference11 = doc.CreateReference(occurrence2, face10)
15345: stepName = "doc.Relations3d.AddPlanar"
15346: array316 = TypedArray("Double", New Object() {0.0, 0.0, 0.0})
15347: array317 = TypedArray("Double", New Object() {0.0, 0.0, 0.01})
15348: relation12 = doc.Relations3d.AddPlanar(reference8, reference11, False, array316, array317)
15349: stepName = "relation12.FixedOffset"
15350: relation12.FixedOffset = True
15351: stepName = "relation12.Offset"
15352: relation12.Offset = 0.0
15353: stepName = "relation12.NormalsAligned"
15354: relation12.NormalsAligned = False
15355: stepName = "helpers.CheckJoint"
15356: CheckJoint(relation12, "planar", 0.0, 0.0, False)
15357: stepName = "helpers.CheckAssembly"
15358: CheckAssembly(doc, 2, 2, 1)
            Case "A24b/A24-pair"
15360: stepName = "helpers.Dependency"
15361: filename1 = Dependency("P01a")
15362: stepName = "doc.Occurrences.AddByFilename"
15363: occurrence2 = doc.Occurrences.AddByFilename(filename1)
15364: stepName = "helpers.ClearInitialRelations"
15365: ClearInitialRelations(occurrence2)
15366: stepName = "occurrence2.PutTransform"
15367: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
15368: stepName = "doc.Relations3d.AddGround"
15369: ground3 = doc.Relations3d.AddGround(occurrence2)
15370: stepName = "helpers.Dependency"
15371: filename4 = Dependency("P16a")
15372: stepName = "doc.Occurrences.AddByFilename"
15373: occurrence5 = doc.Occurrences.AddByFilename(filename4)
15374: stepName = "helpers.ClearInitialRelations"
15375: ClearInitialRelations(occurrence5)
15376: stepName = "occurrence5.PutTransform"
15377: occurrence5.PutTransform(0.0, 0.0, 0.01, 0, 0, 0)
15378: stepName = "occurrence5.OccurrenceDocument.Models.Item"
15379: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
15380: stepName = "helpers.FaceAt"
15381: face7 = FaceAt(componentmodel6, 0.0, 0.0, 0.0, 0, 0, -1)
15382: stepName = "doc.CreateReference"
15383: reference8 = doc.CreateReference(occurrence5, face7)
15384: stepName = "occurrence2.OccurrenceDocument.Models.Item"
15385: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
15386: stepName = "helpers.FaceAt"
15387: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.01, 0, 0, 1)
15388: stepName = "doc.CreateReference"
15389: reference11 = doc.CreateReference(occurrence2, face10)
15390: stepName = "doc.Relations3d.AddPlanar"
15391: array318 = TypedArray("Double", New Object() {0.0, 0.0, 0.0})
15392: array319 = TypedArray("Double", New Object() {0.0, 0.0, 0.01})
15393: relation12 = doc.Relations3d.AddPlanar(reference8, reference11, False, array318, array319)
15394: stepName = "relation12.FixedOffset"
15395: relation12.FixedOffset = True
15396: stepName = "relation12.Offset"
15397: relation12.Offset = 0.0
15398: stepName = "relation12.NormalsAligned"
15399: relation12.NormalsAligned = False
15400: stepName = "helpers.CheckJoint"
15401: CheckJoint(relation12, "planar", 0.0, 0.0, False)
15402: stepName = "helpers.CheckAssembly"
15403: CheckAssembly(doc, 2, 2, 1)
            Case "F10a-block"
15405: stepName = "helpers.BasePlane"
15406: plane1 = BasePlane(doc, "XY")
15407: stepName = "doc.ProfileSets.Add"
15408: ps2 = doc.ProfileSets.Add()
15409: stepName = "ps2.Profiles.Add"
15410: profile3 = ps2.Profiles.Add(plane1)
15411: stepName = "profile3.Lines2d.AddBy2Points"
15412: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
15413: stepName = "profile3.Lines2d.AddBy2Points"
15414: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
15415: stepName = "profile3.Lines2d.AddBy2Points"
15416: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
15417: stepName = "profile3.Lines2d.AddBy2Points"
15418: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
15419: stepName = "profile3.Relations2d.AddKeypoint"
15420: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
15421: stepName = "profile3.Relations2d.AddKeypoint"
15422: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
15423: stepName = "profile3.Relations2d.AddKeypoint"
15424: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
15425: stepName = "profile3.Relations2d.AddKeypoint"
15426: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
15427: stepName = "profile3.Relations2d.AddFix"
15428: profile3.Relations2d.AddFix(line4)
15429: stepName = "profile3.Relations2d.AddFix"
15430: profile3.Relations2d.AddFix(line6)
15431: stepName = "profile3.Dimensions.Constraint"
15432: profile3.Dimensions.Constraint = False
15433: stepName = "profile3.Dimensions.AddLength"
15434: dimension8 = profile3.Dimensions.AddLength(line4)
15435: stepName = "profile3.Dimensions.AddLength"
15436: dimension9 = profile3.Dimensions.AddLength(line5)
15437: stepName = "profile3.End"
15438: validation10 = profile3.[End](12)
15439: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
15440: stepName = "profile3.Visible"
15441: profile3.Visible = False
15442: stepName = "helpers.BodyVolume"
15443: volume11 = BodyVolume(doc)
15444: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
15445: array320 = TypedArray("Profile", New Object() {profile3})
15446: model = doc.Models.AddFiniteExtrudedProtrusion(1, array320, PlaneSide(plane1, 2, 2), 0.01)
15447: stepName = "helpers.CheckFeature"
15448: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
15449: stepName = "model.ExtrudedProtrusions.Item"
15450: feature12 = model.ExtrudedProtrusions.Item(1)
            Case "F10a-pin"
15452: stepName = "helpers.BasePlane"
15453: plane1 = BasePlane(doc, "XY")
15454: stepName = "doc.ProfileSets.Add"
15455: ps2 = doc.ProfileSets.Add()
15456: stepName = "ps2.Profiles.Add"
15457: profile3 = ps2.Profiles.Add(plane1)
15458: stepName = "profile3.Circles2d.AddByCenterRadius"
15459: circle4 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), 0.0025)
15460: stepName = "profile3.Relations2d.AddFix"
15461: profile3.Relations2d.AddFix(circle4)
15462: stepName = "profile3.Dimensions.Constraint"
15463: profile3.Dimensions.Constraint = False
15464: stepName = "profile3.Dimensions.AddCircularDiameter"
15465: dimension5 = profile3.Dimensions.AddCircularDiameter(circle4)
15466: stepName = "profile3.End"
15467: validation6 = profile3.[End](12)
15468: If CInt(validation6) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation6))
15469: stepName = "profile3.Visible"
15470: profile3.Visible = False
15471: stepName = "helpers.BodyVolume"
15472: volume7 = BodyVolume(doc)
15473: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
15474: array321 = TypedArray("Profile", New Object() {profile3})
15475: model = doc.Models.AddFiniteExtrudedProtrusion(1, array321, PlaneSide(plane1, 2, 2), 0.02)
15476: stepName = "helpers.CheckFeature"
15477: CheckFeature(doc, model, volume7, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
15478: stepName = "model.ExtrudedProtrusions.Item"
15479: feature8 = model.ExtrudedProtrusions.Item(1)
            Case "F10b-block"
15481: stepName = "helpers.BasePlane"
15482: plane1 = BasePlane(doc, "XY")
15483: stepName = "doc.ProfileSets.Add"
15484: ps2 = doc.ProfileSets.Add()
15485: stepName = "ps2.Profiles.Add"
15486: profile3 = ps2.Profiles.Add(plane1)
15487: stepName = "profile3.Lines2d.AddBy2Points"
15488: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
15489: stepName = "profile3.Lines2d.AddBy2Points"
15490: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
15491: stepName = "profile3.Lines2d.AddBy2Points"
15492: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
15493: stepName = "profile3.Lines2d.AddBy2Points"
15494: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
15495: stepName = "profile3.Relations2d.AddKeypoint"
15496: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
15497: stepName = "profile3.Relations2d.AddKeypoint"
15498: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
15499: stepName = "profile3.Relations2d.AddKeypoint"
15500: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
15501: stepName = "profile3.Relations2d.AddKeypoint"
15502: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
15503: stepName = "profile3.Relations2d.AddFix"
15504: profile3.Relations2d.AddFix(line4)
15505: stepName = "profile3.Relations2d.AddFix"
15506: profile3.Relations2d.AddFix(line6)
15507: stepName = "profile3.Dimensions.Constraint"
15508: profile3.Dimensions.Constraint = False
15509: stepName = "profile3.Dimensions.AddLength"
15510: dimension8 = profile3.Dimensions.AddLength(line4)
15511: stepName = "profile3.Dimensions.AddLength"
15512: dimension9 = profile3.Dimensions.AddLength(line5)
15513: stepName = "profile3.End"
15514: validation10 = profile3.[End](12)
15515: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
15516: stepName = "profile3.Visible"
15517: profile3.Visible = False
15518: stepName = "helpers.BodyVolume"
15519: volume11 = BodyVolume(doc)
15520: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
15521: array322 = TypedArray("Profile", New Object() {profile3})
15522: model = doc.Models.AddFiniteExtrudedProtrusion(1, array322, PlaneSide(plane1, 2, 2), 0.01)
15523: stepName = "helpers.CheckFeature"
15524: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
15525: stepName = "model.ExtrudedProtrusions.Item"
15526: feature12 = model.ExtrudedProtrusions.Item(1)
            Case "F10b-pin"
15528: stepName = "helpers.BasePlane"
15529: plane1 = BasePlane(doc, "XY")
15530: stepName = "doc.ProfileSets.Add"
15531: ps2 = doc.ProfileSets.Add()
15532: stepName = "ps2.Profiles.Add"
15533: profile3 = ps2.Profiles.Add(plane1)
15534: stepName = "profile3.Circles2d.AddByCenterRadius"
15535: circle4 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), 0.0025)
15536: stepName = "profile3.Relations2d.AddFix"
15537: profile3.Relations2d.AddFix(circle4)
15538: stepName = "profile3.Dimensions.Constraint"
15539: profile3.Dimensions.Constraint = False
15540: stepName = "profile3.Dimensions.AddCircularDiameter"
15541: dimension5 = profile3.Dimensions.AddCircularDiameter(circle4)
15542: stepName = "profile3.End"
15543: validation6 = profile3.[End](12)
15544: If CInt(validation6) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation6))
15545: stepName = "profile3.Visible"
15546: profile3.Visible = False
15547: stepName = "helpers.BodyVolume"
15548: volume7 = BodyVolume(doc)
15549: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
15550: array323 = TypedArray("Profile", New Object() {profile3})
15551: model = doc.Models.AddFiniteExtrudedProtrusion(1, array323, PlaneSide(plane1, 2, 2), 0.02)
15552: stepName = "helpers.CheckFeature"
15553: CheckFeature(doc, model, volume7, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
15554: stepName = "model.ExtrudedProtrusions.Item"
15555: feature8 = model.ExtrudedProtrusions.Item(1)
            Case "F10c-block"
15557: stepName = "helpers.BasePlane"
15558: plane1 = BasePlane(doc, "XY")
15559: stepName = "doc.ProfileSets.Add"
15560: ps2 = doc.ProfileSets.Add()
15561: stepName = "ps2.Profiles.Add"
15562: profile3 = ps2.Profiles.Add(plane1)
15563: stepName = "profile3.Lines2d.AddBy2Points"
15564: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
15565: stepName = "profile3.Lines2d.AddBy2Points"
15566: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
15567: stepName = "profile3.Lines2d.AddBy2Points"
15568: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
15569: stepName = "profile3.Lines2d.AddBy2Points"
15570: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
15571: stepName = "profile3.Relations2d.AddKeypoint"
15572: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
15573: stepName = "profile3.Relations2d.AddKeypoint"
15574: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
15575: stepName = "profile3.Relations2d.AddKeypoint"
15576: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
15577: stepName = "profile3.Relations2d.AddKeypoint"
15578: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
15579: stepName = "profile3.Relations2d.AddFix"
15580: profile3.Relations2d.AddFix(line4)
15581: stepName = "profile3.Relations2d.AddFix"
15582: profile3.Relations2d.AddFix(line6)
15583: stepName = "profile3.Dimensions.Constraint"
15584: profile3.Dimensions.Constraint = False
15585: stepName = "profile3.Dimensions.AddLength"
15586: dimension8 = profile3.Dimensions.AddLength(line4)
15587: stepName = "profile3.Dimensions.AddLength"
15588: dimension9 = profile3.Dimensions.AddLength(line5)
15589: stepName = "profile3.End"
15590: validation10 = profile3.[End](12)
15591: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
15592: stepName = "profile3.Visible"
15593: profile3.Visible = False
15594: stepName = "helpers.BodyVolume"
15595: volume11 = BodyVolume(doc)
15596: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
15597: array324 = TypedArray("Profile", New Object() {profile3})
15598: model = doc.Models.AddFiniteExtrudedProtrusion(1, array324, PlaneSide(plane1, 2, 2), 0.01)
15599: stepName = "helpers.CheckFeature"
15600: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
15601: stepName = "model.ExtrudedProtrusions.Item"
15602: feature12 = model.ExtrudedProtrusions.Item(1)
            Case "F10c-pin"
15604: stepName = "helpers.BasePlane"
15605: plane1 = BasePlane(doc, "XY")
15606: stepName = "doc.ProfileSets.Add"
15607: ps2 = doc.ProfileSets.Add()
15608: stepName = "ps2.Profiles.Add"
15609: profile3 = ps2.Profiles.Add(plane1)
15610: stepName = "profile3.Circles2d.AddByCenterRadius"
15611: circle4 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), 0.0025)
15612: stepName = "profile3.Relations2d.AddFix"
15613: profile3.Relations2d.AddFix(circle4)
15614: stepName = "profile3.Dimensions.Constraint"
15615: profile3.Dimensions.Constraint = False
15616: stepName = "profile3.Dimensions.AddCircularDiameter"
15617: dimension5 = profile3.Dimensions.AddCircularDiameter(circle4)
15618: stepName = "profile3.End"
15619: validation6 = profile3.[End](12)
15620: If CInt(validation6) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation6))
15621: stepName = "profile3.Visible"
15622: profile3.Visible = False
15623: stepName = "helpers.BodyVolume"
15624: volume7 = BodyVolume(doc)
15625: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
15626: array325 = TypedArray("Profile", New Object() {profile3})
15627: model = doc.Models.AddFiniteExtrudedProtrusion(1, array325, PlaneSide(plane1, 2, 2), 0.02)
15628: stepName = "helpers.CheckFeature"
15629: CheckFeature(doc, model, volume7, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
15630: stepName = "model.ExtrudedProtrusions.Item"
15631: feature8 = model.ExtrudedProtrusions.Item(1)
            Case "F10d-block"
15633: stepName = "helpers.BasePlane"
15634: plane1 = BasePlane(doc, "XY")
15635: stepName = "doc.ProfileSets.Add"
15636: ps2 = doc.ProfileSets.Add()
15637: stepName = "ps2.Profiles.Add"
15638: profile3 = ps2.Profiles.Add(plane1)
15639: stepName = "profile3.Lines2d.AddBy2Points"
15640: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
15641: stepName = "profile3.Lines2d.AddBy2Points"
15642: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
15643: stepName = "profile3.Lines2d.AddBy2Points"
15644: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
15645: stepName = "profile3.Lines2d.AddBy2Points"
15646: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
15647: stepName = "profile3.Relations2d.AddKeypoint"
15648: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
15649: stepName = "profile3.Relations2d.AddKeypoint"
15650: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
15651: stepName = "profile3.Relations2d.AddKeypoint"
15652: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
15653: stepName = "profile3.Relations2d.AddKeypoint"
15654: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
15655: stepName = "profile3.Relations2d.AddFix"
15656: profile3.Relations2d.AddFix(line4)
15657: stepName = "profile3.Relations2d.AddFix"
15658: profile3.Relations2d.AddFix(line6)
15659: stepName = "profile3.Dimensions.Constraint"
15660: profile3.Dimensions.Constraint = False
15661: stepName = "profile3.Dimensions.AddLength"
15662: dimension8 = profile3.Dimensions.AddLength(line4)
15663: stepName = "profile3.Dimensions.AddLength"
15664: dimension9 = profile3.Dimensions.AddLength(line5)
15665: stepName = "profile3.End"
15666: validation10 = profile3.[End](12)
15667: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
15668: stepName = "profile3.Visible"
15669: profile3.Visible = False
15670: stepName = "helpers.BodyVolume"
15671: volume11 = BodyVolume(doc)
15672: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
15673: array326 = TypedArray("Profile", New Object() {profile3})
15674: model = doc.Models.AddFiniteExtrudedProtrusion(1, array326, PlaneSide(plane1, 2, 2), 0.01)
15675: stepName = "helpers.CheckFeature"
15676: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
15677: stepName = "model.ExtrudedProtrusions.Item"
15678: feature12 = model.ExtrudedProtrusions.Item(1)
            Case "F10d-pin"
15680: stepName = "helpers.BasePlane"
15681: plane1 = BasePlane(doc, "XY")
15682: stepName = "doc.ProfileSets.Add"
15683: ps2 = doc.ProfileSets.Add()
15684: stepName = "ps2.Profiles.Add"
15685: profile3 = ps2.Profiles.Add(plane1)
15686: stepName = "profile3.Circles2d.AddByCenterRadius"
15687: circle4 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), 0.0025)
15688: stepName = "profile3.Relations2d.AddFix"
15689: profile3.Relations2d.AddFix(circle4)
15690: stepName = "profile3.Dimensions.Constraint"
15691: profile3.Dimensions.Constraint = False
15692: stepName = "profile3.Dimensions.AddCircularDiameter"
15693: dimension5 = profile3.Dimensions.AddCircularDiameter(circle4)
15694: stepName = "profile3.End"
15695: validation6 = profile3.[End](12)
15696: If CInt(validation6) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation6))
15697: stepName = "profile3.Visible"
15698: profile3.Visible = False
15699: stepName = "helpers.BodyVolume"
15700: volume7 = BodyVolume(doc)
15701: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
15702: array327 = TypedArray("Profile", New Object() {profile3})
15703: model = doc.Models.AddFiniteExtrudedProtrusion(1, array327, PlaneSide(plane1, 2, 2), 0.02)
15704: stepName = "helpers.CheckFeature"
15705: CheckFeature(doc, model, volume7, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
15706: stepName = "model.ExtrudedProtrusions.Item"
15707: feature8 = model.ExtrudedProtrusions.Item(1)
            Case "F10e-block"
15709: stepName = "helpers.BasePlane"
15710: plane1 = BasePlane(doc, "XY")
15711: stepName = "doc.ProfileSets.Add"
15712: ps2 = doc.ProfileSets.Add()
15713: stepName = "ps2.Profiles.Add"
15714: profile3 = ps2.Profiles.Add(plane1)
15715: stepName = "profile3.Lines2d.AddBy2Points"
15716: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
15717: stepName = "profile3.Lines2d.AddBy2Points"
15718: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
15719: stepName = "profile3.Lines2d.AddBy2Points"
15720: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
15721: stepName = "profile3.Lines2d.AddBy2Points"
15722: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
15723: stepName = "profile3.Relations2d.AddKeypoint"
15724: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
15725: stepName = "profile3.Relations2d.AddKeypoint"
15726: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
15727: stepName = "profile3.Relations2d.AddKeypoint"
15728: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
15729: stepName = "profile3.Relations2d.AddKeypoint"
15730: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
15731: stepName = "profile3.Relations2d.AddFix"
15732: profile3.Relations2d.AddFix(line4)
15733: stepName = "profile3.Relations2d.AddFix"
15734: profile3.Relations2d.AddFix(line6)
15735: stepName = "profile3.Dimensions.Constraint"
15736: profile3.Dimensions.Constraint = False
15737: stepName = "profile3.Dimensions.AddLength"
15738: dimension8 = profile3.Dimensions.AddLength(line4)
15739: stepName = "profile3.Dimensions.AddLength"
15740: dimension9 = profile3.Dimensions.AddLength(line5)
15741: stepName = "profile3.End"
15742: validation10 = profile3.[End](12)
15743: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
15744: stepName = "profile3.Visible"
15745: profile3.Visible = False
15746: stepName = "helpers.BodyVolume"
15747: volume11 = BodyVolume(doc)
15748: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
15749: array328 = TypedArray("Profile", New Object() {profile3})
15750: model = doc.Models.AddFiniteExtrudedProtrusion(1, array328, PlaneSide(plane1, 2, 2), 0.01)
15751: stepName = "helpers.CheckFeature"
15752: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
15753: stepName = "model.ExtrudedProtrusions.Item"
15754: feature12 = model.ExtrudedProtrusions.Item(1)
            Case "F10e-pin"
15756: stepName = "helpers.BasePlane"
15757: plane1 = BasePlane(doc, "XY")
15758: stepName = "doc.ProfileSets.Add"
15759: ps2 = doc.ProfileSets.Add()
15760: stepName = "ps2.Profiles.Add"
15761: profile3 = ps2.Profiles.Add(plane1)
15762: stepName = "profile3.Circles2d.AddByCenterRadius"
15763: circle4 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), 0.0025)
15764: stepName = "profile3.Relations2d.AddFix"
15765: profile3.Relations2d.AddFix(circle4)
15766: stepName = "profile3.Dimensions.Constraint"
15767: profile3.Dimensions.Constraint = False
15768: stepName = "profile3.Dimensions.AddCircularDiameter"
15769: dimension5 = profile3.Dimensions.AddCircularDiameter(circle4)
15770: stepName = "profile3.End"
15771: validation6 = profile3.[End](12)
15772: If CInt(validation6) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation6))
15773: stepName = "profile3.Visible"
15774: profile3.Visible = False
15775: stepName = "helpers.BodyVolume"
15776: volume7 = BodyVolume(doc)
15777: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
15778: array329 = TypedArray("Profile", New Object() {profile3})
15779: model = doc.Models.AddFiniteExtrudedProtrusion(1, array329, PlaneSide(plane1, 2, 2), 0.02)
15780: stepName = "helpers.CheckFeature"
15781: CheckFeature(doc, model, volume7, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
15782: stepName = "model.ExtrudedProtrusions.Item"
15783: feature8 = model.ExtrudedProtrusions.Item(1)
            Case "F10f-block"
15785: stepName = "helpers.BasePlane"
15786: plane1 = BasePlane(doc, "XY")
15787: stepName = "doc.ProfileSets.Add"
15788: ps2 = doc.ProfileSets.Add()
15789: stepName = "ps2.Profiles.Add"
15790: profile3 = ps2.Profiles.Add(plane1)
15791: stepName = "profile3.Lines2d.AddBy2Points"
15792: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
15793: stepName = "profile3.Lines2d.AddBy2Points"
15794: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
15795: stepName = "profile3.Lines2d.AddBy2Points"
15796: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
15797: stepName = "profile3.Lines2d.AddBy2Points"
15798: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
15799: stepName = "profile3.Relations2d.AddKeypoint"
15800: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
15801: stepName = "profile3.Relations2d.AddKeypoint"
15802: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
15803: stepName = "profile3.Relations2d.AddKeypoint"
15804: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
15805: stepName = "profile3.Relations2d.AddKeypoint"
15806: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
15807: stepName = "profile3.Relations2d.AddFix"
15808: profile3.Relations2d.AddFix(line4)
15809: stepName = "profile3.Relations2d.AddFix"
15810: profile3.Relations2d.AddFix(line6)
15811: stepName = "profile3.Dimensions.Constraint"
15812: profile3.Dimensions.Constraint = False
15813: stepName = "profile3.Dimensions.AddLength"
15814: dimension8 = profile3.Dimensions.AddLength(line4)
15815: stepName = "profile3.Dimensions.AddLength"
15816: dimension9 = profile3.Dimensions.AddLength(line5)
15817: stepName = "profile3.End"
15818: validation10 = profile3.[End](12)
15819: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
15820: stepName = "profile3.Visible"
15821: profile3.Visible = False
15822: stepName = "helpers.BodyVolume"
15823: volume11 = BodyVolume(doc)
15824: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
15825: array330 = TypedArray("Profile", New Object() {profile3})
15826: model = doc.Models.AddFiniteExtrudedProtrusion(1, array330, PlaneSide(plane1, 2, 2), 0.01)
15827: stepName = "helpers.CheckFeature"
15828: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
15829: stepName = "model.ExtrudedProtrusions.Item"
15830: feature12 = model.ExtrudedProtrusions.Item(1)
            Case "F10f-pin"
15832: stepName = "helpers.BasePlane"
15833: plane1 = BasePlane(doc, "XY")
15834: stepName = "doc.ProfileSets.Add"
15835: ps2 = doc.ProfileSets.Add()
15836: stepName = "ps2.Profiles.Add"
15837: profile3 = ps2.Profiles.Add(plane1)
15838: stepName = "profile3.Circles2d.AddByCenterRadius"
15839: circle4 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), 0.0025)
15840: stepName = "profile3.Relations2d.AddFix"
15841: profile3.Relations2d.AddFix(circle4)
15842: stepName = "profile3.Dimensions.Constraint"
15843: profile3.Dimensions.Constraint = False
15844: stepName = "profile3.Dimensions.AddCircularDiameter"
15845: dimension5 = profile3.Dimensions.AddCircularDiameter(circle4)
15846: stepName = "profile3.End"
15847: validation6 = profile3.[End](12)
15848: If CInt(validation6) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation6))
15849: stepName = "profile3.Visible"
15850: profile3.Visible = False
15851: stepName = "helpers.BodyVolume"
15852: volume7 = BodyVolume(doc)
15853: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
15854: array331 = TypedArray("Profile", New Object() {profile3})
15855: model = doc.Models.AddFiniteExtrudedProtrusion(1, array331, PlaneSide(plane1, 2, 2), 0.02)
15856: stepName = "helpers.CheckFeature"
15857: CheckFeature(doc, model, volume7, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
15858: stepName = "model.ExtrudedProtrusions.Item"
15859: feature8 = model.ExtrudedProtrusions.Item(1)
            Case "F10g-block"
15861: stepName = "helpers.BasePlane"
15862: plane1 = BasePlane(doc, "XY")
15863: stepName = "doc.ProfileSets.Add"
15864: ps2 = doc.ProfileSets.Add()
15865: stepName = "ps2.Profiles.Add"
15866: profile3 = ps2.Profiles.Add(plane1)
15867: stepName = "profile3.Lines2d.AddBy2Points"
15868: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
15869: stepName = "profile3.Lines2d.AddBy2Points"
15870: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
15871: stepName = "profile3.Lines2d.AddBy2Points"
15872: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
15873: stepName = "profile3.Lines2d.AddBy2Points"
15874: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
15875: stepName = "profile3.Relations2d.AddKeypoint"
15876: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
15877: stepName = "profile3.Relations2d.AddKeypoint"
15878: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
15879: stepName = "profile3.Relations2d.AddKeypoint"
15880: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
15881: stepName = "profile3.Relations2d.AddKeypoint"
15882: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
15883: stepName = "profile3.Relations2d.AddFix"
15884: profile3.Relations2d.AddFix(line4)
15885: stepName = "profile3.Relations2d.AddFix"
15886: profile3.Relations2d.AddFix(line6)
15887: stepName = "profile3.Dimensions.Constraint"
15888: profile3.Dimensions.Constraint = False
15889: stepName = "profile3.Dimensions.AddLength"
15890: dimension8 = profile3.Dimensions.AddLength(line4)
15891: stepName = "profile3.Dimensions.AddLength"
15892: dimension9 = profile3.Dimensions.AddLength(line5)
15893: stepName = "profile3.End"
15894: validation10 = profile3.[End](12)
15895: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
15896: stepName = "profile3.Visible"
15897: profile3.Visible = False
15898: stepName = "helpers.BodyVolume"
15899: volume11 = BodyVolume(doc)
15900: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
15901: array332 = TypedArray("Profile", New Object() {profile3})
15902: model = doc.Models.AddFiniteExtrudedProtrusion(1, array332, PlaneSide(plane1, 2, 2), 0.01)
15903: stepName = "helpers.CheckFeature"
15904: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
15905: stepName = "model.ExtrudedProtrusions.Item"
15906: feature12 = model.ExtrudedProtrusions.Item(1)
            Case "F10g-pin"
15908: stepName = "helpers.BasePlane"
15909: plane1 = BasePlane(doc, "XY")
15910: stepName = "doc.ProfileSets.Add"
15911: ps2 = doc.ProfileSets.Add()
15912: stepName = "ps2.Profiles.Add"
15913: profile3 = ps2.Profiles.Add(plane1)
15914: stepName = "profile3.Circles2d.AddByCenterRadius"
15915: circle4 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), 0.0025)
15916: stepName = "profile3.Relations2d.AddFix"
15917: profile3.Relations2d.AddFix(circle4)
15918: stepName = "profile3.Dimensions.Constraint"
15919: profile3.Dimensions.Constraint = False
15920: stepName = "profile3.Dimensions.AddCircularDiameter"
15921: dimension5 = profile3.Dimensions.AddCircularDiameter(circle4)
15922: stepName = "profile3.End"
15923: validation6 = profile3.[End](12)
15924: If CInt(validation6) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation6))
15925: stepName = "profile3.Visible"
15926: profile3.Visible = False
15927: stepName = "helpers.BodyVolume"
15928: volume7 = BodyVolume(doc)
15929: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
15930: array333 = TypedArray("Profile", New Object() {profile3})
15931: model = doc.Models.AddFiniteExtrudedProtrusion(1, array333, PlaneSide(plane1, 2, 2), 0.02)
15932: stepName = "helpers.CheckFeature"
15933: CheckFeature(doc, model, volume7, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
15934: stepName = "model.ExtrudedProtrusions.Item"
15935: feature8 = model.ExtrudedProtrusions.Item(1)
            Case "D09a-D09-part"
15937: stepName = "helpers.BasePlane"
15938: plane1 = BasePlane(doc, "XY")
15939: stepName = "doc.ProfileSets.Add"
15940: ps2 = doc.ProfileSets.Add()
15941: stepName = "ps2.Profiles.Add"
15942: profile3 = ps2.Profiles.Add(plane1)
15943: stepName = "profile3.Lines2d.AddBy2Points"
15944: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
15945: stepName = "profile3.Lines2d.AddBy2Points"
15946: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
15947: stepName = "profile3.Lines2d.AddBy2Points"
15948: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
15949: stepName = "profile3.Lines2d.AddBy2Points"
15950: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
15951: stepName = "profile3.Relations2d.AddKeypoint"
15952: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
15953: stepName = "profile3.Relations2d.AddKeypoint"
15954: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
15955: stepName = "profile3.Relations2d.AddKeypoint"
15956: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
15957: stepName = "profile3.Relations2d.AddKeypoint"
15958: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
15959: stepName = "profile3.Relations2d.AddFix"
15960: profile3.Relations2d.AddFix(line4)
15961: stepName = "profile3.Relations2d.AddFix"
15962: profile3.Relations2d.AddFix(line6)
15963: stepName = "profile3.Dimensions.Constraint"
15964: profile3.Dimensions.Constraint = False
15965: stepName = "profile3.Dimensions.AddLength"
15966: dimension8 = profile3.Dimensions.AddLength(line4)
15967: stepName = "profile3.Dimensions.AddLength"
15968: dimension9 = profile3.Dimensions.AddLength(line5)
15969: stepName = "profile3.End"
15970: validation10 = profile3.[End](12)
15971: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
15972: stepName = "profile3.Visible"
15973: profile3.Visible = False
15974: stepName = "helpers.BodyVolume"
15975: volume11 = BodyVolume(doc)
15976: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
15977: array334 = TypedArray("Profile", New Object() {profile3})
15978: model = doc.Models.AddFiniteExtrudedProtrusion(1, array334, PlaneSide(plane1, 2, 2), 0.01)
15979: stepName = "helpers.CheckFeature"
15980: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
15981: stepName = "model.ExtrudedProtrusions.Item"
15982: feature12 = model.ExtrudedProtrusions.Item(1)
            Case "D09b-D09-part"
15984: stepName = "helpers.BasePlane"
15985: plane1 = BasePlane(doc, "XY")
15986: stepName = "doc.ProfileSets.Add"
15987: ps2 = doc.ProfileSets.Add()
15988: stepName = "ps2.Profiles.Add"
15989: profile3 = ps2.Profiles.Add(plane1)
15990: stepName = "profile3.Lines2d.AddBy2Points"
15991: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
15992: stepName = "profile3.Lines2d.AddBy2Points"
15993: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
15994: stepName = "profile3.Lines2d.AddBy2Points"
15995: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
15996: stepName = "profile3.Lines2d.AddBy2Points"
15997: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
15998: stepName = "profile3.Relations2d.AddKeypoint"
15999: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
16000: stepName = "profile3.Relations2d.AddKeypoint"
16001: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
16002: stepName = "profile3.Relations2d.AddKeypoint"
16003: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
16004: stepName = "profile3.Relations2d.AddKeypoint"
16005: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
16006: stepName = "profile3.Relations2d.AddFix"
16007: profile3.Relations2d.AddFix(line4)
16008: stepName = "profile3.Relations2d.AddFix"
16009: profile3.Relations2d.AddFix(line6)
16010: stepName = "profile3.Dimensions.Constraint"
16011: profile3.Dimensions.Constraint = False
16012: stepName = "profile3.Dimensions.AddLength"
16013: dimension8 = profile3.Dimensions.AddLength(line4)
16014: stepName = "profile3.Dimensions.AddLength"
16015: dimension9 = profile3.Dimensions.AddLength(line5)
16016: stepName = "profile3.End"
16017: validation10 = profile3.[End](12)
16018: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
16019: stepName = "profile3.Visible"
16020: profile3.Visible = False
16021: stepName = "helpers.BodyVolume"
16022: volume11 = BodyVolume(doc)
16023: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
16024: array335 = TypedArray("Profile", New Object() {profile3})
16025: model = doc.Models.AddFiniteExtrudedProtrusion(1, array335, PlaneSide(plane1, 2, 2), 0.01)
16026: stepName = "helpers.CheckFeature"
16027: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
16028: stepName = "model.ExtrudedProtrusions.Item"
16029: feature12 = model.ExtrudedProtrusions.Item(1)
            Case Else
16031: Throw New Exception("No emitted design: " & id)
        End Select
        Catch ex As Exception
16034: If flangeDiagnosticText <> "" Then LogMessage(id & ": " & flangeDiagnosticText)
16035: If Not ex.Data.Contains("FixtureLine") Then ex.Data("FixtureLine") = Erl()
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
16046: Return ConvertLibrary(DirectCast(library, System.Runtime.InteropServices.ComTypes.ITypeLib))
    End Function
    Public Shared Function ConvertLibrary(ByVal library As System.Runtime.InteropServices.ComTypes.ITypeLib) As System.Reflection.Assembly
16049: Dim name As String = System.Runtime.InteropServices.Marshal.GetTypeLibName(library)
16050: If Cache.ContainsKey(name) Then Return Cache(name)
16051: Dim converter As New System.Runtime.InteropServices.TypeLibConverter()
16052: Dim result As System.Reflection.Assembly = converter.ConvertTypeLibToAssembly(library, "Interop." & name & ".dll", System.Runtime.InteropServices.TypeLibImporterFlags.None, New InteropSink(), Nothing, Nothing, "Interop." & name, Nothing)
        Cache.Add(name, result)
16054: Return result
    End Function
End Class

'@
Add-Type -TypeDefinition $source -Language VisualBasic -ReferencedAssemblies 'System.dll','System.Core.dll','Microsoft.VisualBasic.dll','System.Web.Extensions.dll'
[SolidEdgeFixtureBuilder]::DiagnoseFlange($OutputFolder)
